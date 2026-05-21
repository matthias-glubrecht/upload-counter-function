# Workshop-Sample: Upload Counter Function

> **Zielgruppe:** SharePoint-on-Premises-Entwickler:innen, die den Schritt nach Microsoft 365 / Azure machen.
>
> **Lernziele:**
>
> 1. Eine Azure Function (PowerShell + PnP.PowerShell) entwickeln und deployen
> 2. Einer **Managed Identity** SharePoint-Berechtigungen erteilen — sauber (`Sites.Selected`) und als Anti-Pattern (`Sites.FullControl.All`) zum Vergleich
> 3. Auf Datei-Uploads in einer Dokumentbibliothek reagieren — über **drei verschiedene Trigger-Mechanismen**
> 4. Pro Uploader einen Zähler in einer SharePoint-Liste idempotent fortschreiben

## Szenario

Eine Dokumentbibliothek (`WorkshopUploads`) in einer SharePoint-Site nimmt Datei-Uploads entgegen. Eine Azure Function reagiert auf jeden Upload, ermittelt den Uploader (Feld `Author`) und inkrementiert in einer separaten Liste (`UploadCounters`) den Zähler für genau diesen Benutzer.

Bibliothek und Liste sind über **App Settings** der Function App konfigurierbar — der Code bleibt unverändert, wenn der Workshop für eine andere Site/Liste wiederholt wird.

## Architektur

```mermaid
flowchart LR
    subgraph SPO[SharePoint Online]
        LIB[(Dokumentbibliothek<br/>WorkshopUploads)]
        LIST[(Liste<br/>UploadCounters)]
    end

    subgraph Triggers[Drei Trigger-Varianten]
        WH[SP Webhook]
        GR[Graph Change<br/>Notification]
        FL[Power Automate<br/>Cloud Flow]
    end

    subgraph FuncApp[Azure Function App<br/>PowerShell 7.4 · Flex Consumption · System-Assigned MI]
        WHR[WebhookReceiver<br/>HTTP]
        GNR[GraphNotificationReceiver<br/>HTTP]
        FLE[FlowEndpoint<br/>HTTP + Function-Key]
        PROC[ProcessUpload<br/>Queue-Trigger]
        REN[RenewSubscriptions<br/>Timer]
    end

    subgraph Storage[Storage Account]
        Q[(Queue<br/>upload-events)]
        T[(Table<br/>WebhookState)]
    end

    LIB -- ändert sich --> WH --> WHR
    LIB -- ändert sich --> GR --> GNR
    LIB -- ändert sich --> FL --> FLE

    WHR --> Q
    GNR --> Q
    Q --> PROC
    PROC <-- ChangeToken --> T
    PROC -- liest Author --> LIB
    FLE -- aktualisiert --> LIST
    PROC -- aktualisiert --> LIST

    REN -. verlängert .-> WH
    REN -. verlängert .-> GR
```

**Warum drei Varianten?** Damit Workshop-Teilnehmer:innen dieselbe Aufgabe in unterschiedlichen Cloud-Stilen sehen und Trade-offs (Kosten, Latenz, Komplexität, Berechtigungsmodell, Wartbarkeit) selbst diskutieren können.

**Warum eine Queue dazwischen?** SharePoint-Webhooks erwarten innerhalb von **5 Sekunden** eine Bestätigung. Auch mit Flex Consumption (deutlich schnelleren Cold-Starts und optionalen Always-Ready-Instances) ist die saubere Trennung zwischen quittierendem Receiver und entkoppeltem Worker das robustere Cloud-Native-Pattern: Sie liefert Retry, Lastpufferung und Resilienz "for free". Zusätzlicher Pluspunkt im Workshop: Die Variante kann auch bei Y1-Hosting weiterhin produktiv genutzt werden.

## Repo-Struktur

```
upload-counter-function/
├── README.md                                # diese Datei
├── docs/
│   ├── lab-anleitung.md                     # Schritt-für-Schritt-Lab (Hauptdokument)
│   ├── architektur.md                       # Vertiefte Architektur + Sequenzdiagramme
│   ├── portal-walkthrough.md                # Setup im Azure Portal (Alternative zu Skripten)
│   ├── lab-enrichment.md                    # Optionale Live-Coding-Erweiterung (Graph-Lookup)
│   ├── slides.pptx                          # Workshop-Slides (PowerPoint)
│   └── build-slides.py                      # Reproduzierbarer Slide-Generator (python-pptx)
├── infra/
│   ├── deploy.ps1                           # Az-CLI: RG, Storage, Function App, MI, Queue, Table
│   ├── grant-sites-selected.ps1             # MI auf eine Site berechtigen (Best Practice)
│   ├── grant-sites-fullcontrol.ps1          # Anti-Pattern (mit dicker Warnung)
│   ├── register-sp-webhook.ps1              # SP-Webhook auf Library registrieren
│   └── register-graph-subscription.ps1      # Graph-Subscription auf Drive registrieren
├── provisioning/
│   ├── site-template.xml                    # PnP Site Template (Library + Counter-Liste)
│   └── apply-template.ps1                   # Wendet Template auf eine Site an
├── flow/
│   ├── README.md                            # Bauanleitung Power-Automate-Flow
│   └── flow-definition.json                 # Referenz-Export
└── src/functions/
    ├── host.json
    ├── requirements.psd1
    ├── profile.ps1
    ├── Modules/
    │   ├── PnPConnection.psm1               # Connect-PnPOnline -ManagedIdentity
    │   ├── StateStore.psm1                  # ChangeToken in Table Storage
    │   └── CounterUpdater.psm1              # Idempotenter Counter-Update in Liste
    ├── WebhookReceiver/                     # Variante A: SP-Webhook → Queue
    ├── GraphNotificationReceiver/           # Variante B: Graph Notification → Queue
    ├── FlowEndpoint/                        # Variante C: Power Automate → direkt
    ├── ProcessUpload/                       # Queue-Trigger (gemeinsame Verarbeitung)
    └── RenewSubscriptions/                  # Timer-Trigger (täglich)
```

## Voraussetzungen

| Werkzeug                                 | Version             | Zweck                                              |
| ---------------------------------------- | ------------------- | -------------------------------------------------- |
| PowerShell                               | 7.4+                | Skripte ausführen                                  |
| Azure CLI                                | 2.60+               | Azure-Ressourcen anlegen                           |
| Azure Functions Core Tools               | 4.x                 | `func azure functionapp publish` (Deployment)      |
| `PnP.PowerShell`                         | 3.0+                | SharePoint provisionieren / Webhook registrieren (PS 7.4+ erforderlich) |
| `Microsoft.Graph` PS-Modul               | 2.x                 | MI-Berechtigungen via Graph setzen                 |
| `Az.Accounts`, `Az.Resources`, `Az.Storage` | 2.x              | Storage-Operationen aus Skripten                   |
| Azure-Subscription                       | Contributor + UAA   | Function App + Role Assignments anlegen            |
| SharePoint-Site                          | Site Owner          | Provisioning + Webhook-Registrierung               |
| Microsoft-365-Tenant                     | Global Admin (1×)   | Einmaliger Admin-Consent für `Sites.Selected`      |

**PowerShell-Module** installieren (einmalig, in PS 7.4+):

```pwsh
Install-Module PnP.PowerShell, Microsoft.Graph, Az.Accounts, Az.Resources, Az.Storage -Scope CurrentUser
```

**Azure CLI und Azure Functions Core Tools** installieren (falls noch nicht vorhanden):

```pwsh
# Windows
winget install --id Microsoft.AzureCLI -e
winget install --id Microsoft.Azure.FunctionsCoreTools -e

# macOS
brew install azure-cli
brew tap azure/functions && brew install azure-functions-core-tools@4

# Linux (Debian/Ubuntu)
curl -sL https://aka.ms/InstallAzureCLIDeb | sudo bash
# Functions Core Tools auf Linux: siehe Lab-Anleitung (mehrstufige apt-Setup-Befehle)
```

Details + alternative Installationspfade in [docs/lab-anleitung.md](docs/lab-anleitung.md#installation-der-nicht-powershell-tools).

> **Didaktischer Hinweis:** Das Sample verzichtet bewusst auf eine **lokale Debug-Session** der Function (kein `func start`-Workflow im Lab). Wir deployen direkt nach Azure und nutzen Application Insights für Diagnose — das spiegelt den realen DevOps-Workflow vieler Cloud-Teams wider. Die Functions Core Tools werden trotzdem benötigt, weil `func azure functionapp publish` das Deployment-Werkzeug ist.

## Loslegen

Vollständige Schritt-für-Schritt-Anleitung: **[docs/lab-anleitung.md](docs/lab-anleitung.md)**

Schnellüberblick:

1. **Provisionieren:** SharePoint-Library + Counter-Liste anlegen
   ```pwsh
    ./provisioning/apply-template.ps1 -SiteUrl https://contoso.sharepoint.com/sites/workshop -ClientId <entra-app-client-id>
   ```
2. **Azure deployen:** Function App + Storage + Managed Identity
   ```pwsh
   ./infra/deploy.ps1 -ResourceGroup rg-workshop -Location westeurope -BaseName workshopsample
   ```
3. **Permissions:** MI auf Site berechtigen (Best Practice)
   ```pwsh
   ./infra/grant-sites-selected.ps1 -FunctionAppName <name> -SiteUrl <url>
   ```
4. **Subscription registrieren** (eine der Varianten wählen oder alle drei probieren):
   ```pwsh
    ./infra/register-sp-webhook.ps1 -SiteUrl <url> -LibraryName WorkshopUploads -ClientId <entra-app-client-id> -FunctionAppName <name>
   ```
5. **Testen:** Datei in `WorkshopUploads` hochladen → Counter in `UploadCounters` beobachten.

## Anti-Pattern-Vergleich

Im Lab gibt es einen bewussten Schwenk: Wir deployen das Sample erst mit `Sites.Selected` (least privilege), zeigen den Erfolg — und dann wechseln wir testweise auf `Sites.FullControl.All`, um zu demonstrieren, was die MI dann *alles* darf (Tenant-weiter Schreibzugriff). Dieser Aha-Effekt ist Teil des Lerndesigns.

> ⚠️ Das Skript `infra/grant-sites-fullcontrol.ps1` ist **nur für Workshop-Demos** gedacht. Niemals in produktiven Umgebungen verwenden.

## Lizenz

MIT — siehe [LICENSE](LICENSE) (sofern vorhanden).
