<#
.SYNOPSIS
    Registriert eine Microsoft Graph Change Notification Subscription auf das
    Drive (= Bibliothek) der Workshop-Site.

.DESCRIPTION
    Subscriptions auf driveItem-Resources haben:
      - changeType: "updated" (Add/Modify/Move; Graph aggregiert das so)
      - max. expirationDateTime ~ 3 Tage in der Zukunft
      - clientState: Validierung im Receiver
      - notificationUrl: GraphNotificationReceiver-URL der Function App

    Anders als beim SP-Webhook authentifiziert sich der Aufrufer dieses
    Skripts via Microsoft Graph (Sites.ReadWrite.All oder hoeher).

.PARAMETER SiteUrl
    Site-URL.

.PARAMETER LibraryName
    Bibliotheks-Name (Default: WorkshopUploads).

.PARAMETER FunctionAppName
    Function App, die den GraphNotificationReceiver hostet.

.PARAMETER ResourceGroup
    Resource Group der Function App.

.EXAMPLE
    ./register-graph-subscription.ps1 -SiteUrl https://contoso.sharepoint.com/sites/workshop `
                                      -FunctionAppName func-wsupld-abc123 `
                                      -ResourceGroup rg-workshop
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $SiteUrl,
    [Parameter()] [string] $LibraryName     = "WorkshopUploads",
    [Parameter(Mandatory = $true)] [string] $FunctionAppName,
    [Parameter(Mandatory = $true)] [string] $ResourceGroup
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

# --- App Settings auslesen ---------------------------------------------------
Write-Step "Lese clientState aus App Settings ..."
$appSettings = az functionapp config appsettings list `
                  --name $FunctionAppName `
                  --resource-group $ResourceGroup | ConvertFrom-Json
$clientState = ($appSettings | Where-Object { $_.name -eq 'GraphSubscriptionClientState' }).value
if (-not $clientState) { throw "App Setting 'GraphSubscriptionClientState' nicht gesetzt." }

# --- Connect Graph -----------------------------------------------------------
Connect-MgGraph -Scopes 'Sites.ReadWrite.All','Files.ReadWrite.All','Subscription.Read.All' -NoWelcome | Out-Null

# --- Drive-ID der Library ermitteln ------------------------------------------
$uri       = [Uri]$SiteUrl
$hostName  = $uri.Host
$serverRel = $uri.AbsolutePath.TrimEnd('/')
$site      = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/${hostName}:${serverRel}"
$drives    = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/drives"
$drive     = $drives.value | Where-Object { $_.name -eq $LibraryName }
if (-not $drive) { throw "Drive '$LibraryName' nicht gefunden." }
Write-Ok "Drive-ID: $($drive.id)"

# --- Subscription-Body bauen -------------------------------------------------
$notificationUrl = "https://$FunctionAppName.azurewebsites.net/api/GraphNotificationReceiver"
$expiration      = (Get-Date).ToUniversalTime().AddDays(2).AddHours(23).ToString('o')

$body = @{
    changeType         = 'updated'
    notificationUrl    = $notificationUrl
    resource           = "drives/$($drive.id)/root"
    expirationDateTime = $expiration
    clientState        = $clientState
} | ConvertTo-Json

Write-Step "Erstelle Graph-Subscription ..."
$sub = Invoke-MgGraphRequest -Method POST `
        -Uri 'https://graph.microsoft.com/v1.0/subscriptions' `
        -Body $body -ContentType 'application/json'
Write-Ok "Subscription-ID: $($sub.id)  (gueltig bis $($sub.expirationDateTime))"

Write-Host ""
Write-Host "Graph-Subscription registriert." -ForegroundColor Green
Write-Host ""
Write-Host "Hinweis: Lebt nur ~3 Tage — der Timer-Trigger 'RenewSubscriptions' verlaengert automatisch." -ForegroundColor Yellow

Disconnect-MgGraph | Out-Null
