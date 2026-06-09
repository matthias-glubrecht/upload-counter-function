<#
.SYNOPSIS
    Wendet das PnP Site Template (Library + Counter-Liste) auf eine SharePoint-Site an.

.DESCRIPTION
    Erstellt zwei Artefakte über die PnP Provisioning Engine:
      - Dokumentbibliothek (Default: WorkshopUploads)
      - Counter-Liste     (Default: UploadCounters)

    Anmeldung erfolgt interaktiv (Browser-Popup). Für Workshop-Setups ist
    das pragmatisch — produktiv würde man hier App-Only oder Cert-Auth
    verwenden.

.PARAMETER SiteUrl
    Vollständige URL der Ziel-SharePoint-Site (z.B. https://notforsale.sharepoint.com/sites/workshop).

.PARAMETER ClientId
    Application (Client) ID einer Entra-App-Reg im Tenant, die als Public Client
    konfiguriert ist (Redirect-URI http://localhost). Pflicht seit PnP.PowerShell 2.12+,
    weil die eingebaute "PnP Management Shell"-Multi-Tenant-App von Microsoft
    deaktiviert wurde.
    Tipp: Einmalig in der eigenen Sitzung anlegen mit
        Register-PnPEntraIDAppForInteractiveLogin -ApplicationName 'PnP-Workshop' -Tenant '<tenant>.onmicrosoft.com'
    Das Cmdlet legt die App-Reg an, vergibt Sites.FullControl.All (delegated) und
    gibt die ClientId zurück.

.PARAMETER LibraryTitle
    Anzeigename der Dokumentbibliothek. Default: "WorkshopUploads".
    Dieser Wert muss später als App Setting "LibraryName" in der Function App gesetzt werden.

.PARAMETER CounterListTitle
    Anzeigename der Counter-Liste. Default: "UploadCounters".
    Dieser Wert muss später als App Setting "CounterListName" in der Function App gesetzt werden.

.EXAMPLE
    ./apply-template.ps1 -SiteUrl https://notforsale.sharepoint.com/sites/workshop `
                        -ClientId 11111111-2222-3333-4444-555555555555

.EXAMPLE
    ./apply-template.ps1 -SiteUrl https://notforsale.sharepoint.com/sites/team42 `
                        -ClientId 11111111-2222-3333-4444-555555555555 `
                        -LibraryTitle "Vertragsdokumente" `
                        -CounterListTitle "VertragsUploadStats"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string] $SiteUrl,

    [Parameter(Mandatory = $true)]
    [string] $ClientId,

    [Parameter()]
    [string] $LibraryTitle = "WorkshopUploads",

    [Parameter()]
    [string] $CounterListTitle = "UploadCounters"
)

$ErrorActionPreference = 'Stop'

# --- Modul-Check -------------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    throw "PnP.PowerShell ist nicht installiert. Bitte installieren mit: Install-Module PnP.PowerShell -Scope CurrentUser"
}
Import-Module PnP.PowerShell -ErrorAction Stop

# --- Connect -----------------------------------------------------------------
Write-Host "Verbinde mit $SiteUrl ..." -ForegroundColor Cyan
# -Interactive öffnet Browser-Popup; -ClientId zwingend seit PnP.PowerShell 2.12+
# (eigene Entra-App-Reg, Public Client, Redirect-URI http://localhost).
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId -ErrorAction Stop

# --- Template-Pfad -----------------------------------------------------------
$templatePath = Join-Path $PSScriptRoot 'site-template.xml'
if (-not (Test-Path $templatePath)) {
    throw "Template nicht gefunden: $templatePath"
}

# --- Apply -------------------------------------------------------------------
Write-Host "Wende Template an (LibraryTitle='$LibraryTitle', CounterListTitle='$CounterListTitle') ..." -ForegroundColor Cyan

$parameters = @{
    LibraryTitle     = $LibraryTitle
    CounterListTitle = $CounterListTitle
}

Invoke-PnPSiteTemplate -Path $templatePath -Parameters $parameters -ErrorAction Stop

# --- Verification ------------------------------------------------------------
Write-Host ""
Write-Host "Verifiziere Provisioning ..." -ForegroundColor Cyan

$lib  = Get-PnPList -Identity $LibraryTitle     -ErrorAction SilentlyContinue
$list = Get-PnPList -Identity $CounterListTitle -ErrorAction SilentlyContinue

if (-not $lib)  { throw "Bibliothek '$LibraryTitle' wurde nicht angelegt." }
if (-not $list) { throw "Liste '$CounterListTitle' wurde nicht angelegt." }

Write-Host ("  [OK] Bibliothek '{0}' (Items: {1})" -f $lib.Title, $lib.ItemCount) -ForegroundColor Green
Write-Host ("  [OK] Liste      '{0}' (Items: {1})" -f $list.Title, $list.ItemCount) -ForegroundColor Green

# Felder der Counter-Liste prüfen
$expectedFields = @('DisplayName', 'UploadCount', 'LastUpload')
foreach ($fieldName in $expectedFields) {
    $field = Get-PnPField -List $CounterListTitle -Identity $fieldName -ErrorAction SilentlyContinue
    if (-not $field) {
        throw "Feld '$fieldName' fehlt in Liste '$CounterListTitle'."
    }
    Write-Host ("    [OK] Feld '{0}' ({1})" -f $field.InternalName, $field.TypeAsString) -ForegroundColor Green
}

Write-Host ""
Write-Host "Provisioning abgeschlossen." -ForegroundColor Green
Write-Host ""
Write-Host "Naechste Schritte:" -ForegroundColor Yellow
Write-Host "  1. Azure-Infrastruktur deployen:  ./infra/deploy.ps1 -ResourceGroup <rg> -Location <loc> -BaseName <name>"
Write-Host "  2. Diese Werte als App Settings setzen:"
Write-Host "       SiteUrl         = $SiteUrl"
Write-Host "       LibraryName     = $LibraryTitle"
Write-Host "       CounterListName = $CounterListTitle"

Disconnect-PnPOnline
