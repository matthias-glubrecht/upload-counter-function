# Architektur — Upload Counter Function

Dieses Dokument beleuchtet die Architektur tiefer als die [README](../README.md). Es ist als Begleitmaterial für die Workshop-Diskussion gedacht.

## Komponentendiagramm

```mermaid
flowchart TB
    subgraph SPO[SharePoint Online]
        LIB[(WorkshopUploads<br/>Document Library)]
        LIST[(UploadCounters<br/>List)]
    end

    subgraph TENANT[Microsoft Entra ID]
        MI[Managed Identity<br/>System-Assigned]
        SP_PERM[Site-Permission<br/>roles: write]
        APP_ROLE[Graph App Role<br/>Sites.Selected]
    end

    subgraph AZ[Azure Resource Group]
        FA[Function App<br/>PowerShell 7.4 / Flex Consumption]
        AI[Application Insights]
        SA[Storage Account]
        Q[(Queue<br/>upload-events)]
        B[(Blob<br/>state/changetoken.txt)]
    end

    FA -. nutzt .-> MI
    MI -. AppRole .-> APP_ROLE
    MI -. Permission .-> SP_PERM
    SP_PERM -. gilt für .-> LIB
    SP_PERM -. gilt für .-> LIST
    FA -- liest/schreibt --> Q
    FA -- liest/schreibt --> B
    FA -- Telemetrie --> AI
    FA <-- PnP/Graph --> SPO
    SA -. enthält .-> Q
    SA -. enthält .-> B
```

## Datenfluss — SharePoint-Webhook (Variante A)

```mermaid
sequenceDiagram
    autonumber
    actor User as Uploader
    participant LIB as Bibliothek
    participant SP as SharePoint-Webhook-Service
    participant WHR as WebhookReceiver
    participant Q as Storage Queue
    participant PROC as ProcessUpload
    participant B as State Blob
    participant SPAPI as SP-REST API
    participant LIST as UploadCounters

    User->>LIB: Datei hochladen
    LIB->>SP: ChangeLog-Eintrag
    SP->>WHR: POST /api/WebhookReceiver<br/>{ value: [{ subscriptionId, resource, clientState }] }
    WHR->>WHR: clientState validieren
    WHR->>Q: Enqueue { source:'webhook', listId }
    WHR-->>SP: 200 OK (< 1 s)
    Q->>PROC: Trigger
    PROC->>B: TokenIn lesen (Blob-Binding)
    PROC->>SPAPI: List.GetChanges(ChangeQuery) via CSOM
    SPAPI-->>PROC: Liste neuer Add-Changes
    PROC->>SPAPI: Get-PnPListItem (Author)
    SPAPI-->>PROC: Author.Email
    PROC->>LIST: Insert-or-Update Counter
    PROC->>B: TokenOut schreiben (Blob-Binding)
```

## Datenfluss — Graph Change Notification (Variante B)

```mermaid
sequenceDiagram
    autonumber
    actor User as Uploader
    participant LIB as Bibliothek
    participant GS as Graph Notification Service
    participant GNR as GraphNotificationReceiver
    participant Q as Storage Queue
    participant PROC as ProcessUpload

    User->>LIB: Datei hochladen
    LIB->>GS: Drive Event
    GS->>GNR: POST /api/GraphNotificationReceiver<br/>{ value: [{ resource: drives/.../root, ... }] }
    GNR->>GNR: clientState validieren
    GNR->>Q: Enqueue { source:'graph', resource }
    GNR-->>GS: 200 OK
    Q->>PROC: Trigger
    Note over PROC: gleicher Pfad wie Variante A<br/>(ChangeLog + Author + Counter)
```

## Datenfluss — Power Automate (Variante C)

```mermaid
sequenceDiagram
    autonumber
    actor User as Uploader
    participant LIB as Bibliothek
    participant FLOW as Power-Automate-Flow
    participant FE as FlowEndpoint
    participant LIST as UploadCounters

    User->>LIB: Datei hochladen
    LIB->>FLOW: When file is created (properties only)
    Note right of FLOW: Trigger liefert Author/Email mit
    FLOW->>FE: POST { userUpn, displayName, uploadTime }
    FE->>FE: Connect-PnPOnline -ManagedIdentity
    FE->>LIST: Insert-or-Update Counter
    FE-->>FLOW: 200 OK
```

## Warum Queue zwischen Receiver und Verarbeitung?

Das SharePoint-Webhook-Protokoll erwartet **innerhalb von 5 Sekunden** eine Bestätigung der `notificationUrl`. Auch mit Flex Consumption und einer Always-Ready-Instance (kein Cold-Start) bleibt die Receiver/Worker-Trennung das **robustere Cloud-Native-Pattern**:

- **Always-Ready entschärft das Cold-Start-Problem** — aber wenn z.B. PnP.PowerShell beim ersten Aufruf 3–5 s zum Laden braucht, ist das Limit immer noch eng.
- **Storage-Queue liefert Retry kostenlos**: Storage-Queues retryen 5×; danach landet die Message in `upload-events-poison`.
- **Lastpufferung**: Bursts (z.B. 100 Datei-Uploads in 5 s) erzeugen keinen Druck auf den Receiver.
- **Pattern-Wiederverwendbarkeit**: Dieselbe Receiver/Worker-Trennung funktioniert nahtlos in App Service, Container Apps oder bei einem späteren Wechsel auf Y1, falls jemand kosten- oder regionsbedingt nicht auf Flex Consumption gehen kann.

## Idempotenz & ChangeToken

Das ChangeLog-Verfahren stellt sicher, dass wir **kein Event doppelt verarbeiten**, selbst wenn:

- der Webhook-Service dieselbe Notification re-tried (passiert beim 5xx vom Receiver),
- der Queue-Trigger eine Message wegen Worker-Crash erneut zustellt.

Persistenz des Tokens:

Der zuletzt verarbeitete ChangeToken wird als reiner String im Blob `state/changetoken.txt`
abgelegt — über ein Input-/Output-Blob-Binding des Function-Hosts (`TokenIn`/`TokenOut`),
nicht über eigenen Storage-SDK-Code. Beim allerersten Lauf existiert das Blob noch nicht,
weshalb `TokenIn` dann `$null` ist.

Im Worst-Case (Token verloren / Blob gelöscht) startet der nächste Lauf ohne Token → SharePoint liefert dann den **gesamten** ChangeLog der Library. Bei einer leeren Workshop-Library ist das harmlos; in Produktion würde man entweder den Token aus einem Backup einspielen oder einen "Anfangs-Token = jetzt" setzen.

## Sicherheitsmodell

| Komponente               | Auth                                                | Notiz                                              |
| ------------------------ | --------------------------------------------------- | -------------------------------------------------- |
| Function App ↔ SharePoint | Managed Identity + `Sites.Selected` + Site-Permission | Best-Practice                              |
| WebhookReceiver          | `authLevel: anonymous` + `clientState`-Shared-Secret | SP-Webhooks unterstützen kein anderes Modell      |
| GraphNotificationReceiver | `authLevel: anonymous` + `clientState`-Shared-Secret | analog                                            |
| FlowEndpoint             | `authLevel: function` (Function-Key in URL)         | Für Workshop OK; Produktion: Easy Auth + Entra ID |
| Storage Queue / Blob     | `AzureWebJobsStorage` Connection-String             | Liegt in App Settings, idealerweise via Key Vault |

## Trade-off-Tabelle

| Entscheidung               | Gewählt                  | Alternative                | Warum                                                   |
| -------------------------- | ------------------------ | -------------------------- | ------------------------------------------------------- |
| Sprache                    | PowerShell               | C# / TypeScript            | Zielgruppe ist mit PowerShell aus der SharePoint-on-premises-Administration vertraut |
| Plan                       | Flex Consumption         | Y1 (Classic) / Premium     | Microsoft-Empfehlung 2026 (Linux), schnellere Skalierung, Always-Ready entschärft Cold-Start |
| State                      | Azure Blob Storage       | Cosmos DB / SP-Liste       | Inklusive im Storage Account; latenzarm                 |
| Provisioning               | PnP Site Template (XML)  | Bicep / Imperativ          | Deklarativ, idempotent, gut zum Erklären                |
| Auth Function → SP         | Managed Identity         | Cert-basiert / Client Secret | Keine Secrets, kein Rotation-Aufwand                  |
| Permission-Modell          | `Sites.Selected`         | `Sites.FullControl.All`    | Least Privilege; Anti-Pattern wird im Lab demonstriert  |
| Trigger                    | drei parallele Varianten | nur eine                   | Lerneffekt durch Vergleich                              |
