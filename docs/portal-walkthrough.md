# Setup im Azure Portal — Walkthrough

Diese Anleitung ist die **klick-basierte Alternative** zu den Skripten in `infra/`. Empfohlen für Teilnehmer:innen, die das Portal-Erlebnis bevorzugen oder visuell lernen möchten.

> **Hinweis:** Screenshots sind im Ordner `docs/bilder/` abzulegen. Die Anleitung verweist auf platzhaltende Dateinamen (`portal-01.png` etc.) — bitte beim ersten Workshop-Durchlauf einmal aktualisieren.

## 1. Resource Group anlegen

1. Azure Portal → *Resource groups* → *+ Create*.
2. Subscription wählen, **Name** = `rg-workshop`, **Region** = `West Europe`.
3. *Review + create* → *Create*.

![Resource Group anlegen](bilder/portal-01.png)

## 2. Storage Account

1. *Create a resource* → *Storage account*.
2. **Resource group** = `rg-workshop`, **Name** = z.B. `stacwsupload` (global eindeutig, 3–24 Zeichen, kleinbuchstaben).
3. **Region** = `West Europe`, **Performance** = Standard, **Redundancy** = LRS.
4. *Networking* → Defaults belassen.
5. *Data protection* → Defaults belassen.
6. *Review* → *Create*.

![Storage Account](bilder/portal-02.png)

Nach Anlage:

7. *Queues* → *+ Queue* → Name `upload-events`.
![Storage Queue](bilder/portal-03.png)

8. *Container* → *+ Container* → Name `state` (nimmt das Blob `changetoken.txt` für die ChangeToken-Persistenz auf; das Output-Binding würde ihn sonst beim ersten Lauf selbst anlegen).


## 3. Application Insights

1. *Create a resource* → *Application Insights*.
2. **Resource group** = `rg-workshop`, **Name** = z.B. `appi-wsupld`.
3. **Region** = West Europe, **Resource Mode** = Classic (für Workshop ausreichend).
4. *Review* → *Create*.

## 4. Function App

1. *Create a resource* → *Function App*.
2. **Resource group** = `rg-workshop`, **Name** = `func-wsupload` (eindeutig).
3. **Hosting plan** = **Flex Consumption** (Microsoft-Empfehlung 2026; Linux-only, schnellere Skalierung als Y1).
4. **Runtime stack** = PowerShell Core 7.4, **Region** = West Europe.
5. **Instance memory** = 2048 MB (4 GB nur bei grösseren Workloads nötig).
6. **Maximum instance count** = 40 (Default reicht für den Workshop).
7. *Storage* → wähle den oben angelegten Storage Account.
8. *Networking* → Defaults belassen:
    - **Öffentlichen Zugriff aktivieren = Ein** (notwendig, damit SharePoint-Webhook-Service, Microsoft-Graph-Notifications und Power Automate die Function aus dem Internet aufrufen können — Authentifizierung erfolgt über `clientState` bzw. Function-Key, nicht über Netzwerksperre).
    - **Integration virtueller Netzwerke = Aus** (die Function spricht ausschliesslich öffentliche Endpunkte an: SharePoint Online, Storage Account, App Insights — VNet wäre overkill für dieses Sample).
    - Der blaue Hinweis-Banner *„Einer oder mehrere Dienste haben keine Einschränkungen für den Netzwerkzugang"* bezieht sich auf den Storage Account und ist im Workshop-Kontext gewollt; produktiv wäre hier Private Endpoint + VNet-Integration angebracht.
9. *Monitoring* → *Application Insights* aktivieren, oben angelegtes AI auswählen.
10. *Durable Functions* → **Bring Your Own: Azure Storage** wählen.
    - Wir nutzen **keine Durable Functions** in diesem Sample (alle Trigger sind klassische HTTP-, Queue- und Timer-Trigger), aber der Wizard erzwingt eine Auswahl.
    - „Bring Your Own" verwendet den Storage Account, der ohnehin existiert → keine zusätzlichen Kosten.
    - Die Alternative *„Von Azure verwaltet: Langlebiger Aufgabenplaner"* (Durable Task Scheduler) wäre ein eigener kostenpflichtiger PaaS-Dienst — für unser Szenario unnötig.
11. *Bereitstellung* (Deployment) → Defaults belassen:
    - **Continuous Deployment = Deaktivieren** (wir deployen im Workshop manuell aus VS Code bzw. via `func azure functionapp publish`; eine GitHub-Actions-Pipeline ist als Hausaufgabe für nach dem Workshop vorgesehen).
    - **Standardauthentifizierung = Deaktivieren** (Microsoft empfiehlt seit 2024 Entra-ID-basiertes Deployment; sowohl die VS Code Azure-Extension als auch `func publish` nutzen den Token aus `az login` — Basic Auth wird nicht mehr gebraucht).
12. *Authentifizierung* (Ressourcenauthentifizierung) — hier konfigurierst du, wie die Function App **selbst** mit ihren Hilfsressourcen redet (Hostspeicher, Bereitstellungsspeicher, Application Insights). Drei Einträge, jeweils Dropdown:
    - **Hostspeicher** (`AzureWebJobsStorage`) — Trigger-State, Singleton-Locks, Function-Keys.
    - **Bereitstellungsspeicher** (`app-package-...`) — enthält das deployte Code-ZIP.
    - **Application Insights** — Telemetrie/Logs.

    Für den Workshop alle drei auf **Geheimnisse** lassen — der Pfad bleibt geradlinig und die App startet ohne zusätzliche Role-Assignments.

    > **Lehr-Hinweis:** Die Microsoft-Empfehlung lautet hier explizit *„Verwaltete Identität"*. Genau das Prinzip, das wir gleich für SharePoint anwenden — Managed Identity statt Connection-Strings/Keys. Im Lab wären dafür 4–5 zusätzliche Role-Assignments nötig (Storage Blob Data Owner, Storage Queue/Table Data Contributor, Monitoring Metrics Publisher), weshalb wir das hier pragmatisch überspringen — bleibt als Hausaufgabe für nach dem Workshop.
13. *Tags* → leer lassen.
14. *Review* → *Create*.

> **Optional — Always-Ready aktivieren** (nach Anlage):
> *Settings → Scale and concurrency → Always Ready instances* → Gruppe `http` = 1.
> Damit ist immer eine Instance „warm" → kein Cold-Start für den `WebhookReceiver`. Kostet pro Stunde, im Workshop aber harmlos.

## 5. Managed Identity aktivieren

1. Function App → *Settings → Identity*.
2. Tab **System assigned** → *Status* = **On** → *Save*.
3. Notiere die **Object (principal) ID** — du brauchst sie in Schritt 7.

![MI aktivieren](bilder/portal-04.png)

## 6. App Settings setzen

Function App → *Settings → Environment variables → App settings* → *+ Add*:

| Name                          | Wert                                                                |
| ----------------------------- | ------------------------------------------------------------------- |
| `SiteUrl`                     | `https://notforsale.sharepoint.com/sites/workshop`                  |
| `LibraryName`                 | `WorkshopUploads`                                                   |
| `CounterListName`             | `UploadCounters`                                                    |
| `WebhookClientState`          | beliebige neue GUID    ([Guid]::NewGuid())                          |
| `GraphSubscriptionClientState`| beliebige neue GUID    ([Guid]::NewGuid())                          |
| `UploadEventsQueue`           | `upload-events`                                                     |

→ *Apply* → Function App neu starten.

## 7. Sites.Selected — App-Permission auf MI

> Dieser Schritt **muss** im PowerShell erfolgen — das Portal hat kein UI für App-Role-Assignments auf Managed Identities.

```pwsh
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All'

$miPrincipalId = '<Object-ID aus Schritt 5>'
$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$role    = $graphSp.AppRoles | Where-Object Value -eq 'Sites.Selected'

New-MgServicePrincipalAppRoleAssignment `
    -ServicePrincipalId $miPrincipalId `
    -PrincipalId $miPrincipalId `
    -ResourceId $graphSp.Id `
    -AppRoleId $role.Id
```

## 8. Site-Permission setzen

```pwsh
$site = Invoke-MgGraphRequest -Method GET `
    -Uri 'https://graph.microsoft.com/v1.0/sites/notforsale.sharepoint.com:/sites/workshop'

$body = @{
    roles = @('write')
    # Im POST-Body heisst das Feld "grantedToIdentities" (nicht ...V2).
    # ...V2 ist nur im Response-Body gueltig; im Request fuehrt es zu HTTP 400.
    grantedToIdentities = @(@{
        application = @{
            id          = (Get-MgServicePrincipal -ServicePrincipalId $miPrincipalId).AppId
            displayName = 'func-wsupld-XYZ'
        }
    })
} | ConvertTo-Json -Depth 10

Invoke-MgGraphRequest -Method POST `
    -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/permissions" `
    -Body $body -ContentType 'application/json'
```

## 9. Function-Code deployen

Visual Studio Code mit Azure Functions Extension:

1. Im Workspace `src/functions/` öffnen.
2. *Azure*-Sidebar → *Workspace* → *Deploy to Function App* → Function App auswählen.
3. Deployment dauert 2–5 min.

Alternativ: Right-Click auf den `src/functions/`-Ordner → *Deploy to Function App*.

## 10. Webhook / Subscription registrieren

Empfehlung: für Schritt 10 die Skripte `register-sp-webhook.ps1` bzw. `register-graph-subscription.ps1` aus `infra/` verwenden — Portal hat keine UI für SP-Webhooks bzw. Graph-Subscriptions.

## 11. Testen

1. SharePoint-Site → `WorkshopUploads` → Datei hochladen.
2. Azure Portal → Function App → *Application Insights* → *Live Metrics*.
3. Browser → `UploadCounters`-Liste → Counter sollte aktualisiert sein.
