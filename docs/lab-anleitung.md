# Lab-Anleitung: Upload Counter Function

> **Dauer:** ca. 90–120 Minuten · **Format:** Hands-on, geführt
>
> **Ziel:** Du implementierst und deployst eine PowerShell-Azure-Function, die Datei-Uploads in einer SharePoint-Bibliothek pro Benutzer zählt — mit Managed Identity, drei Trigger-Varianten und Best-Practice-Berechtigungen.

## Inhalt

- [Lab-Anleitung: Upload Counter Function](#lab-anleitung-upload-counter-function)
  - [Inhalt](#inhalt)
  - [0. Voraussetzungen](#0-voraussetzungen)
  - [1. SharePoint-Site provisionieren](#1-sharepoint-site-provisionieren)
  - [2. Azure-Infrastruktur deployen](#2-azure-infrastruktur-deployen)
  - [3. Berechtigungen erteilen (Best Practice)](#3-berechtigungen-erteilen-best-practice)
  - [4. Function-Code deployen](#4-function-code-deployen)
  - [5. Variante A — SharePoint-Webhook](#5-variante-a--sharepoint-webhook)
  - [6. Variante B — Microsoft Graph Change Notification](#6-variante-b--microsoft-graph-change-notification)
  - [7. Variante C — Power Automate Cloud Flow](#7-variante-c--power-automate-cloud-flow)
  - [8. Vergleich der drei Trigger-Varianten](#8-vergleich-der-drei-trigger-varianten)
  - [8a. Optional — Enrichment-Übung (Graph-Lookup)](#8a-optional--enrichment-übung-graph-lookup)
  - [9. Anti-Pattern-Vergleich: `Sites.Selected` vs. `Sites.FullControl.All`](#9-anti-pattern-vergleich-sitesselected-vs-sitesfullcontrolall)
  - [10. Renewals (Timer-Trigger) prüfen](#10-renewals-timer-trigger-prüfen)
  - [11. Aufräumen](#11-aufräumen)
  - [Troubleshooting](#troubleshooting)

## 0. Voraussetzungen

| Tool                    | Version | Hinweis                                                |
| ----------------------- | ------- | ------------------------------------------------------ |
| PowerShell              | 7.4+    | `pwsh --version`                                       |
| Azure CLI               | 2.60+   | `az --version`                                         |
| `PnP.PowerShell`        | 3.0+    | `Install-Module PnP.PowerShell -Scope CurrentUser` (setzt PowerShell 7.4+ voraus) |
| `Microsoft.Graph` (PS)  | 2.x     | `Install-Module Microsoft.Graph -Scope CurrentUser`    |
| Azure Functions Core Tools | 4.x  | nur für `func azure functionapp publish` (Schritt 4)   |

### Installation der Nicht-PowerShell-Tools

Falls Azure CLI oder Functions Core Tools noch fehlen — die jeweils plattform-typische Variante reicht:

```pwsh
# Windows (Windows Terminal / PowerShell 7)
winget install --id Microsoft.AzureCLI -e
winget install --id Microsoft.Azure.FunctionsCoreTools -e
```

```bash
# macOS (Homebrew)
brew install azure-cli
brew tap azure/functions && brew install azure-functions-core-tools@4
```

```bash
# Linux (Debian/Ubuntu)
curl -sL https://aka.ms/InstallAzureCLIDeb | sudo bash
curl https://packages.microsoft.com/keys/microsoft.asc | gpg --dearmor > microsoft.gpg
sudo mv microsoft.gpg /etc/apt/trusted.gpg.d/
sudo sh -c 'echo "deb [arch=amd64] https://packages.microsoft.com/repos/microsoft-debian-$(lsb_release -cs)-prod $(lsb_release -cs) main" > /etc/apt/sources.list.d/dotnetdev.list'
sudo apt update && sudo apt install azure-functions-core-tools-4
```

> **Hinweis:** Die offizielle Microsoft-Doku ([Azure CLI](https://learn.microsoft.com/cli/azure/install-azure-cli), [Functions Core Tools](https://learn.microsoft.com/azure/azure-functions/functions-run-local)) hat darüber hinaus eine MSI-Variante (Windows), .pkg (macOS) und alternative Distros-Pakete (RHEL/SUSE) — falls Du keinen Paketmanager nutzen kannst oder willst.

Nach der Installation einmal neue PowerShell-Session öffnen, dann mit `az --version` und `func --version` verifizieren.

**Berechtigungen**
- Azure: Contributor + User Access Administrator auf der Subscription (für Role-Assignments).
- M365: Site Owner auf der Workshop-Site, Tenant-Admin **einmalig** für `Sites.Selected`-Consent.

**PnP Interactive Login (wichtig für Schritte 1 und 5)**
- Für `Connect-PnPOnline -Interactive` brauchst du eine eigene Entra App-Registration (Public Client, Redirect `http://localhost`) und ihre `ClientId`.
- Einmalig pro Tenant anlegen (mit Tenant-Admin):
    ```pwsh
    Register-PnPEntraIDAppForInteractiveLogin `
            -ApplicationName 'PnP-Workshop' `
            -Tenant '<tenant>.onmicrosoft.com' `
            -Interactive
    ```
- Die ausgegebene `ClientId` in Schritt 1 (`apply-template.ps1`) und Schritt 5 (`register-sp-webhook.ps1`) verwenden.

## 1. SharePoint-Site provisionieren

Wir legen eine Document Library `WorkshopUploads` und eine Counter-Liste `UploadCounters` an.

```pwsh
cd .\provisioning

./apply-template.ps1 `
    -SiteUrl https://notforsale.sharepoint.com/sites/workshop `
    -ClientId 11111111-2222-3333-4444-555555555555
```

**Verifikation:** Browser → Site öffnen → Bibliothek + Liste sind im linken Navigationsbereich sichtbar. Die Liste hat die Spalten `Title` (UPN), `DisplayName`, `UploadCount`, `LastUpload`.

## 2. Azure-Infrastruktur deployen

```pwsh
cd ..\infra

az login

./deploy.ps1 `
    -ResourceGroup rg-workshop `
    -Location westeurope `
    -BaseName wsupld `
    -SiteUrl https://notforsale.sharepoint.com/sites/workshop
```

Das Skript schreibt am Ende eine `infra/.deployment-output.json` mit allen abgeleiteten Namen — diese Datei wird in den nächsten Schritten verwendet.

**Verifikation (im Portal oder per CLI):**
```pwsh
az functionapp show --name <functionAppName> --resource-group rg-workshop --query "{state:state, identity:identity.principalId}"
```
→ `state` = `Running`, `identity.principalId` ist eine Guid.

> **Diskussionspunkt:** Warum Flex Consumption + Storage Queue?
> *Antwort:* Flex Consumption (Linux-only, seit 2024 GA) ist Microsofts neue Default-Empfehlung — schnellere Skalierung als Y1, optionale Always-Ready-Instances entschärfen Cold-Starts. Die Queue bleibt trotzdem: Sie macht Receiver/Worker-Trennung explizit und liefert Retry + Lastpufferung als Bonus.

## 3. Berechtigungen erteilen (Best Practice)

```pwsh
./grant-sites-selected.ps1 `
    -FunctionAppName func-wsupld-<hash> `
    -ResourceGroup rg-workshop `
    -SiteUrl https://notforsale.sharepoint.com/sites/workshop
```

Das Skript:
1. Weist der MI die **Microsoft Graph App-Permission `Sites.Selected`** zu (Tenant-Admin-Consent erforderlich beim ersten Mal).
2. Setzt eine **site-spezifische Permission** (`POST /sites/{id}/permissions`) mit `roles: ["write"]` für genau diese eine Site.

**Verifikation:**
```pwsh
$miId = az functionapp identity show -n func-wsupld-<hash> -g rg-workshop --query principalId -o tsv

# Welche Graph-AppRoles hat die MI?
Connect-MgGraph -Scopes 'AppRoleAssignment.Read.All','Application.Read.All'
Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId | Select AppRoleId, ResourceDisplayName
# → Sollte 'Sites.Selected' enthalten.
```

**Alle vergebenen Site-Permissions anzeigen (nur lesend):**
```pwsh
./show-sites-permissions.ps1 -SiteUrl https://notforsale.sharepoint.com/sites/workshop
# → Tabelle mit Identitaet, AppId und Rolle(n) aller berechtigten Application-Identitaeten.
```

## 4. Function-Code deployen

> **Wichtig (Flex Consumption / Linux):** Auf dem **Flex-Consumption**-Plan werden
> *Managed Dependencies* (Auto-Download via `requirements.psd1`) **nicht** unterstützt.
> Das benötigte Modul (PnP.PowerShell — die einzige Laufzeit-Abhängigkeit) muss
> deshalb **mit dem App-Inhalt** ausgeliefert werden. Das Skript `infra/restore-modules.ps1`
> befüllt dafür den Ordner `src/functions/Modules` per `Save-Module`.

```pwsh
# 4a. Module einmalig in src/functions/Modules befüllen (~150 MB, dauert ein paar Minuten):
pwsh -NoProfile -File .\infra\restore-modules.ps1

# 4b. Deployen (Package enthält jetzt die Module):
cd ..\src\functions
func azure functionapp publish func-wsupld-<hash> --powershell
```

**Verifikation:** Im Portal → Function App → *Functions*: Es müssen **5 Functions** aufgelistet sein:

- `WebhookReceiver`
- `GraphNotificationReceiver`
- `FlowEndpoint`
- `ProcessUpload`
- `RenewSubscriptions`

Der erste Cold-Start kann 30–60 s dauern (Worker lädt die gebündelten Module).

**Schnelltest (ohne SharePoint):** Der `WebhookReceiver` beantwortet einen
Validation-Handshake. Ein **POST** mit `?validationtoken=...` muss `200` + Echo liefern:

```pwsh
$base = 'https://func-wsupld-<hash>.westeurope-01.azurewebsites.net'
Invoke-WebRequest -Uri "$base/api/webhookreceiver?validationtoken=ping" -Method POST |
    Select-Object StatusCode, Content
# → StatusCode 200, Content 'ping'   (ein GET im Browser ergibt 404 — die Function akzeptiert nur POST!)
```

## 5. Variante A — SharePoint-Webhook

```pwsh
cd ..\..\infra

./register-sp-webhook.ps1 `
    -SiteUrl https://notforsale.sharepoint.com/sites/workshop `
    -ClientId 11111111-2222-3333-4444-555555555555 `
    -FunctionAppName func-wsupld-<hash> `
    -ResourceGroup rg-workshop
```

Das Skript ruft `Add-PnPWebhookSubscription` auf, SharePoint validiert die `notificationUrl` mit `?validationtoken=...` → der `WebhookReceiver` antwortet mit dem Token → Subscription wird angelegt.

**Test:**
1. Datei in `WorkshopUploads` hochladen (über Browser oder Drag-and-Drop).
2. Application Insights → *Live Metrics* → der Receiver erhält den POST in <1 s.
3. Application Insights → *Logs*:
   ```kusto
   traces
   | where operation_Name in ('WebhookReceiver','ProcessUpload')
   | order by timestamp desc
   | take 50
   ```
4. Browser → Liste `UploadCounters` öffnen → dein UPN steht dort mit `UploadCount = 1`.
5. Zweite Datei hochladen → `UploadCount = 2`, `LastUpload` aktualisiert.

## 6. Variante B — Microsoft Graph Change Notification

```pwsh
./register-graph-subscription.ps1 `
    -SiteUrl https://notforsale.sharepoint.com/sites/workshop `
    -FunctionAppName func-wsupld-<hash> `
    -ResourceGroup rg-workshop
```

Diese Variante nutzt denselben `ProcessUpload`-Queue-Trigger — du wirst also keinen funktionalen Unterschied im Counter merken. Der Lerneffekt liegt in den **Receiver-Unterschieden**:

- Querystring heisst `validationToken` (camelCase) statt `validationtoken`.
- Body-Schema liefert `resource = drives/{id}/root`, nicht `lists('{id}')`.
- Die Subscription lebt **maximal ~3 Tage** (statt 6 Monate beim SP-Webhook).

> **Hinweis:** Für eine sauber getrennte Demo kannst du vorher die SP-Webhook-Subscription wieder entfernen (`Remove-PnPWebhookSubscription`), damit beide nicht parallel feuern.

## 7. Variante C — Power Automate Cloud Flow

Folge der Anleitung in [`flow/README.md`](../flow/README.md) — sie zeigt im Designer Schritt für Schritt, wie:

1. der Trigger *„When a file is created (properties only)"* eingerichtet wird,
2. eine **HTTP-POST-Action** an `FlowEndpoint` mit dem `userUpn` aus `triggerOutputs()?['body/Author/Email']` gebaut wird.

**Test:** Datei hochladen → Run im Flow ist grün → Counter aktualisiert.

## 8. Vergleich der drei Trigger-Varianten

| Aspekt                | SP-Webhook        | Graph Change Notification | Power-Automate-Flow      |
| --------------------- | ----------------- | ------------------------- | ------------------------ |
| Komplexität Receiver  | mittel (5s, Validation, Queue) | mittel (analog)   | trivial (Body-Mapping)   |
| Wer ist der Uploader? | ChangeLog → Author | ChangeLog → Author       | Trigger liefert es schon |
| Renewal nötig?        | alle 6 Monate     | alle 3 Tage               | nein                     |
| Latenz bis Counter    | ~5–30 s           | ~5–30 s                   | ~10–60 s                 |
| Kosten                | nur Function Run | nur Function Run          | Flow-Lizenz + Function Run |
| Beste für …           | Migration aus on-prem | moderne Cloud-Apps   | Citizen-Dev / Bridge     |

> **Diskussionsfragen:**
> 1. Welche Variante würdest du in einem grossen Tenant mit hunderten Bibliotheken wählen? *(Hinweis: Wartung der Subscriptions skaliert)*
> 2. Welche ist am robustesten gegen einen Function-App-Ausfall? *(Hinweis: Retry-Verhalten unterscheidet sich)*

## 8a. Optional — Enrichment-Übung (Graph-Lookup)

In dieser optionalen Erweiterung baust du die Worker-Function so um, dass sie pro Upload zusätzlich die **Abteilung des Uploaders** aus Entra ID via Microsoft Graph holt und in eine neue Spalte `Department` auf dem hochgeladenen Item schreibt. Damit zeigst du am bestehenden Sample, wie man *event-getriggert externe Daten holt und SP anreichert* — exakt das Muster, das auch für Lookups gegen SAP, ein API-Management-Backend oder andere Line-of-Business-Systeme genutzt wird.

Komplette Schritt-für-Schritt-Anleitung mit allen Code-Bausteinen: [lab-enrichment.md](lab-enrichment.md).

## 9. Anti-Pattern-Vergleich: `Sites.Selected` vs. `Sites.FullControl.All`

```pwsh
# Anti-Pattern aktivieren (ACHTUNG: nur Demo!)
./grant-sites-fullcontrol.ps1 `
    -FunctionAppName func-wsupld-<hash> `
    -ResourceGroup rg-workshop `
    -Confirm $true
```

**Was ist passiert?** Die MI hat jetzt `Sites.FullControl.All` — sie kann auf **jede** Site im Tenant lesen und schreiben. Der Workshop-Test funktioniert weiterhin (das ist der trügerische Teil), aber das Risiko-Profil ist drastisch grösser.

**Beweis (im PowerShell):**
```pwsh
Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId | Select ResourceDisplayName, AppRoleId
# → Sites.FullControl.All ist jetzt drin.
```

**Aufräumen — zurück zum least-privilege-Modell:**
```pwsh
$role = (Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'").AppRoles |
        Where-Object Value -eq 'Sites.FullControl.All'
$assn = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId | Where-Object AppRoleId -eq $role.Id
Remove-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId -AppRoleAssignmentId $assn.Id
```

## 10. Renewals (Timer-Trigger) prüfen

`RenewSubscriptions` läuft täglich um 02:00 UTC. Für die Demo trigger ihn manuell:

1. Portal → Function App → `RenewSubscriptions` → *Code + Test* → *Test/Run*.
2. Logs zeigen entweder „noch frisch" oder „verlaengert" pro Subscription.

## 11. Aufräumen

```pwsh
# Webhooks/Subscriptions vorher manuell entfernen, sonst feuern Geister-Subs ins Leere.
# Dann:
az group delete --name rg-workshop --yes --no-wait
```

PnP-/Graph-AppRole-Assignments verschwinden mit dem Service Principal automatisch, sobald die Function App gelöscht wird.

## Troubleshooting

| Symptom                              | Mögliche Ursache                                  | Behebung                                                    |
| ------------------------------------ | ------------------------------------------------- | ----------------------------------------------------------- |
| Webhook-Registrierung schlägt mit 400 fehl | NotificationUrl nicht erreichbar in 5 s (Cold-Start) | In Flex Consumption eine **Always Ready Instance** konfigurieren: Function App → *Scale and concurrency* → *Always Ready instances* → Gruppe `http` = 1. Danach Registrierung wiederholen. |
| `Connect-PnPOnline -ManagedIdentity` 401 | `Sites.Selected` nicht zugewiesen oder Site-Permission fehlt | Schritt 3 erneut ausführen                  |
| Counter wird nicht aktualisiert      | `ProcessUpload` Queue-Trigger feuert nicht        | Storage-Queue im Portal prüfen, Poison-Queue checken         |
| ChangeLog liefert nichts             | ChangeToken zu jung oder Library-ID falsch        | Blob `state/changetoken.txt` löschen → erstmaliger Lauf re-startet |
| Counter-Wert unsinnig hoch           | Mehrere Trigger-Varianten gleichzeitig aktiv      | Nur eine Variante registriert lassen                        |
