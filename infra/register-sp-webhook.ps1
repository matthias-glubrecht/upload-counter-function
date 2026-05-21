<#
.SYNOPSIS
    Registriert einen SharePoint-Webhook auf der Workshop-Bibliothek.

.DESCRIPTION
    Erstellt ein neues Webhook-Abonnement mit:
      notificationUrl    = WebhookReceiver-URL der Function App
      expirationDateTime = +6 Monate (SP-Maximum)
      clientState        = Wert aus App Setting "WebhookClientState" der Function App

    Beim Registrieren ruft SharePoint die notificationUrl einmal mit
    "?validationtoken=..." auf — der WebhookReceiver muss innerhalb 5s
    den Token zurueckgeben (siehe WebhookReceiver/run.ps1).

.PARAMETER SiteUrl
    Vollständige Site-URL.

.PARAMETER LibraryName
    Anzeigename der Bibliothek (Default: WorkshopUploads).

.PARAMETER FunctionAppName
    Name der Function App, die den WebhookReceiver hostet.

.PARAMETER ResourceGroup
    Resource Group der Function App (zum Auslesen des clientState aus den App Settings).

.PARAMETER ClientId
    Application (Client) ID einer Entra-App-Reg fuer interaktives PnP-Login
    (Public Client mit Redirect-URI http://localhost).

.EXAMPLE
    ./register-sp-webhook.ps1 -SiteUrl https://contoso.sharepoint.com/sites/workshop `
                              -ClientId 11111111-2222-3333-4444-555555555555 `
                              -FunctionAppName func-wsupld-abc123 `
                              -ResourceGroup rg-workshop
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $SiteUrl,
    [Parameter()] [string] $LibraryName     = "WorkshopUploads",
    [Parameter(Mandatory = $true)] [string] $ClientId,
    [Parameter(Mandatory = $true)] [string] $FunctionAppName,
    [Parameter(Mandatory = $true)] [string] $ResourceGroup
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

Import-Module PnP.PowerShell -ErrorAction Stop

# --- App Settings auslesen ---------------------------------------------------
Write-Step "Lese App Settings (clientState, Function-Default-Key) ..."
$appSettings = az functionapp config appsettings list `
                  --name $FunctionAppName `
                  --resource-group $ResourceGroup | ConvertFrom-Json

$clientState = ($appSettings | Where-Object { $_.name -eq 'WebhookClientState' }).value
if (-not $clientState) { throw "App Setting 'WebhookClientState' nicht gesetzt." }

# --- Notification-URL bauen --------------------------------------------------
# WebhookReceiver hat authLevel=anonymous → kein ?code= noetig.
$notificationUrl = "https://$FunctionAppName.azurewebsites.net/api/WebhookReceiver"
Write-Ok "NotificationUrl: $notificationUrl"

# --- Library-ID ermitteln ----------------------------------------------------
Write-Step "Verbinde mit $SiteUrl ..."
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId -ErrorAction Stop
$list = Get-PnPList -Identity $LibraryName -ErrorAction Stop
if (-not $list) { throw "Bibliothek '$LibraryName' nicht gefunden." }

# --- Subscription anlegen ----------------------------------------------------
$expiration = (Get-Date).ToUniversalTime().AddMonths(6).AddDays(-1).ToString('o')

Write-Step "Lege Webhook-Subscription an (expiration=$expiration) ..."
$sub = Add-PnPWebhookSubscription `
          -List $list `
          -NotificationUrl $notificationUrl `
          -ExpirationDate $expiration `
          -ClientState $clientState
Write-Ok "Subscription-ID: $($sub.Id)"

Write-Host ""
Write-Host "Webhook registriert." -ForegroundColor Green
Write-Host ""
Write-Host "Test:" -ForegroundColor Yellow
Write-Host "  1. Datei in '$LibraryName' hochladen."
Write-Host "  2. App-Insights -> Live-Metrics: WebhookReceiver erhaelt POST <1s"
Write-Host "  3. Kurz spaeter: Counter in 'UploadCounters' aktualisiert."

Disconnect-PnPOnline
