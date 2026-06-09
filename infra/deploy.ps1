<#
.SYNOPSIS
    Deployt die Azure-Infrastruktur für das Upload-Counter-Workshop-Sample.

.DESCRIPTION
    Erzeugt idempotent (mehrfaches Ausführen aktualisiert, statt zu fehlschlagen):
      - Resource Group
      - Storage Account             (für Function App Runtime + Queue + Blob)
      - Application Insights
      - Function App                (PowerShell 7.4, Linux, Consumption Y1)
      - System-Assigned Managed Identity an der Function App
      - Storage Queue               "upload-events"
      - Blob Container              "state" (ChangeToken-Persistenz)
      - App Settings                (SiteUrl, LibraryName, CounterListName, ClientStates, UploadEventsQueue)

    Nutzt ausschließlich Azure CLI (kein Bicep) — bewusst imperativ gehalten,
    damit Workshop-Teilnehmer:innen jeden Schritt einzeln nachvollziehen können.

.PARAMETER ResourceGroup
    Name der Resource Group. Wird angelegt, falls nicht vorhanden.

.PARAMETER Location
    Azure-Region (z.B. westeurope, germanywestcentral).

.PARAMETER BaseName
    Basisname für alle Ressourcen. Aus diesem werden Storage-Account-Name,
    Function-App-Name und Insights-Name abgeleitet (Storage muss global eindeutig
    und 3-24 Zeichen sein → wir hängen einen kurzen Hash an).

.PARAMETER SiteUrl
    SharePoint-Site-URL für App Setting (kann später überschrieben werden).

.PARAMETER LibraryName
    Default: "WorkshopUploads".

.PARAMETER CounterListName
    Default: "UploadCounters".

.EXAMPLE
    ./deploy.ps1 -ResourceGroup rg-workshop -Location westeurope -BaseName wsupld `
                 -SiteUrl https://notforsale.sharepoint.com/sites/workshop
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $ResourceGroup,
    [Parameter(Mandatory = $true)] [string] $Location,
    [Parameter(Mandatory = $true)] [ValidateLength(3,12)] [string] $BaseName,
    [Parameter(Mandatory = $true)] [string] $SiteUrl,
    [Parameter()] [string] $LibraryName     = "WorkshopUploads",
    [Parameter()] [string] $CounterListName = "UploadCounters"
)

$ErrorActionPreference = 'Stop'

# --- Helpers -----------------------------------------------------------------
function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

# --- Azure-CLI-Check ---------------------------------------------------------
Write-Step "Prüfe Azure CLI ..."
$null = az account show 2>$null
if ($LASTEXITCODE -ne 0) {
    throw "Nicht angemeldet. Bitte 'az login' ausführen."
}
$account = az account show | ConvertFrom-Json
Write-Ok ("Subscription: {0} ({1})" -f $account.name, $account.id)

# --- Namen ableiten (Storage muss global eindeutig sein) ---------------------
# Hash aus Subscription-ID + BaseName, damit derselbe BaseName in verschiedenen
# Subscriptions nicht kollidiert (Workshop-Teilnehmer nutzen denselben Namen).
$hashSource = "$($account.id)-$BaseName"
$shortHash  = ([System.BitConverter]::ToString(
                 [System.Security.Cryptography.SHA1]::Create().ComputeHash(
                     [System.Text.Encoding]::UTF8.GetBytes($hashSource))
               ) -replace '-','').Substring(0,6).ToLower()

$storageAccount = ("st{0}{1}" -f $BaseName.ToLower(), $shortHash)
if ($storageAccount.Length -gt 24) { $storageAccount = $storageAccount.Substring(0,24) }

$functionApp    = ("func-{0}-{1}" -f $BaseName.ToLower(), $shortHash)
$appInsights    = ("appi-{0}-{1}" -f $BaseName.ToLower(), $shortHash)

Write-Host ""
Write-Host "Geplante Ressourcen:" -ForegroundColor Yellow
Write-Host "  Resource Group     : $ResourceGroup"
Write-Host "  Location           : $Location"
Write-Host "  Storage Account    : $storageAccount"
Write-Host "  Function App       : $functionApp"
Write-Host "  Application Insights: $appInsights"
Write-Host ""

# --- Resource Group ----------------------------------------------------------
Write-Step "Resource Group '$ResourceGroup' ..."
az group create --name $ResourceGroup --location $Location --output none
Write-Ok "Resource Group bereit"

# --- Storage Account ---------------------------------------------------------
Write-Step "Storage Account '$storageAccount' ..."
az storage account create `
    --name $storageAccount `
    --resource-group $ResourceGroup `
    --location $Location `
    --sku Standard_LRS `
    --kind StorageV2 `
    --allow-blob-public-access false `
    --min-tls-version TLS1_2 `
    --output none
Write-Ok "Storage Account bereit"

# Connection-String für spätere App-Setting + lokale Operationen
$storageConn = az storage account show-connection-string `
                  --name $storageAccount `
                  --resource-group $ResourceGroup `
                  --query connectionString -o tsv

# --- Queue + Blob ------------------------------------------------------------
Write-Step "Storage Queue 'upload-events' ..."
az storage queue create `
    --name "upload-events" `
    --connection-string $storageConn `
    --output none
Write-Ok "Queue bereit"

# ChangeToken-Persistenz laeuft ueber ein Blob-Output-Binding (state/changetoken.txt).
# Das Binding wuerde den Container beim ersten Schreiben automatisch anlegen; wir
# erstellen ihn hier dennoch explizit, damit die Infrastruktur vollstaendig sichtbar ist.
Write-Step "Blob Container 'state' (ChangeToken-Persistenz) ..."
az storage container create `
    --name "state" `
    --connection-string $storageConn `
    --output none
Write-Ok "Blob Container bereit"

# --- Application Insights ----------------------------------------------------
Write-Step "Application Insights '$appInsights' ..."
# Workspace-basiertes AI braucht einen Log Analytics Workspace; für ein Workshop-
# Sample ist Classic AI ausreichend und einfacher (kein zusätzlicher Schritt).
az extension add --name application-insights --only-show-errors --output none 2>$null
az monitor app-insights component create `
    --app $appInsights `
    --location $Location `
    --resource-group $ResourceGroup `
    --kind web `
    --application-type web `
    --output none
$aiConnString = az monitor app-insights component show `
                  --app $appInsights `
                  --resource-group $ResourceGroup `
                  --query connectionString -o tsv
Write-Ok "Application Insights bereit"

# --- Function App ------------------------------------------------------------
# Flex Consumption: Linux-only, PS 7.4, Always-Ready optional, instance-memory wählbar.
# Vorteile gegenüber Y1: schnellere Skalierung, kein Cold-Start (mit Always-Ready),
# VNet-Integration möglich. Nachteil: noch keine Deployment Slots.
Write-Step "Function App '$functionApp' (PowerShell 7.4 / Flex Consumption) ..."
az functionapp create `
    --name $functionApp `
    --resource-group $ResourceGroup `
    --flexconsumption-location $Location `
    --runtime powershell `
    --runtime-version 7.4 `
    --instance-memory 2048 `
    --maximum-instance-count 40 `
    --storage-account $storageAccount `
    --output none
Write-Ok "Function App bereit"

# Application-Insights-Connection-String per App Setting verbinden
# (Flex Consumption setzt --app-insights bei 'create' nicht).
az functionapp config appsettings set `
    --name $functionApp `
    --resource-group $ResourceGroup `
    --settings "APPLICATIONINSIGHTS_CONNECTION_STRING=$aiConnString" `
    --output none
Write-Ok "Application Insights an Function App verbunden"

# Always-Ready aktivieren (1 Instance immer warm) — eliminiert Cold-Start für
# zeitkritische Trigger (z.B. SP-Webhook 5s-Limit). Kostet pro Stunde,
# ist im Workshop aber harmlos und didaktisch wertvoll.
az functionapp scale config always-ready set `
    --name $functionApp `
    --resource-group $ResourceGroup `
    --settings http=1 `
    --output none 2>$null
Write-Ok "Always-Ready: 1 Instance für HTTP-Gruppe"

# --- Managed Identity --------------------------------------------------------
Write-Step "System-Assigned Managed Identity aktivieren ..."
$miInfo = az functionapp identity assign `
              --name $functionApp `
              --resource-group $ResourceGroup `
              | ConvertFrom-Json
Write-Ok ("MI Principal-ID: {0}" -f $miInfo.principalId)

# --- App Settings ------------------------------------------------------------
Write-Step "App Settings setzen ..."
# Zwei zufällige ClientStates (geheim, dienen als Webhook-Validierung)
$webhookClientState = [Guid]::NewGuid().ToString()
$graphClientState   = [Guid]::NewGuid().ToString()

az functionapp config appsettings set `
    --name $functionApp `
    --resource-group $ResourceGroup `
    --settings `
        "SiteUrl=$SiteUrl" `
        "LibraryName=$LibraryName" `
        "CounterListName=$CounterListName" `
        "WebhookClientState=$webhookClientState" `
        "GraphSubscriptionClientState=$graphClientState" `
        "UploadEventsQueue=upload-events" `
    --output none
Write-Ok "App Settings gesetzt"

# --- Zusammenfassung ---------------------------------------------------------
Write-Host ""
Write-Host "Deployment abgeschlossen." -ForegroundColor Green
Write-Host ""
Write-Host "Wichtige Werte (bitte notieren):" -ForegroundColor Yellow
Write-Host "  Function App              : $functionApp"
Write-Host "  MI Principal-ID           : $($miInfo.principalId)"
Write-Host "  WebhookClientState        : $webhookClientState"
Write-Host "  GraphSubscriptionClientState: $graphClientState"
Write-Host ""
Write-Host "Naechste Schritte:" -ForegroundColor Yellow
Write-Host "  1. MI auf Site berechtigen (Best Practice):"
Write-Host "       ./infra/grant-sites-selected.ps1 -FunctionAppName $functionApp -SiteUrl $SiteUrl -ResourceGroup $ResourceGroup"
Write-Host "  2. Module buendeln (Flex Consumption unterstuetzt KEINE Managed Dependencies):"
Write-Host "       pwsh -NoProfile -File ./infra/restore-modules.ps1"
Write-Host "  3. Function-Code deployen: 'func azure functionapp publish $functionApp --powershell'."
Write-Host "  4. Webhook/Graph-Subscription registrieren (siehe ./infra/register-*.ps1)."

# Werte in einer JSON-Datei für nachfolgende Skripte ablegen
$outputFile = Join-Path $PSScriptRoot ".deployment-output.json"
@{
    resourceGroup        = $ResourceGroup
    location             = $Location
    storageAccount       = $storageAccount
    functionApp          = $functionApp
    appInsights          = $appInsights
    miPrincipalId        = $miInfo.principalId
    webhookClientState   = $webhookClientState
    graphClientState     = $graphClientState
    siteUrl              = $SiteUrl
    libraryName          = $LibraryName
    counterListName      = $CounterListName
} | ConvertTo-Json | Set-Content -Path $outputFile -Encoding UTF8
Write-Host ""
Write-Host "Werte gespeichert in: $outputFile" -ForegroundColor DarkGray
