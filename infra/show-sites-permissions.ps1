<#
.SYNOPSIS
    Zeigt (nur lesend) alle nach dem "Sites.Selected"-Modell vergebenen
    Berechtigungen einer SharePoint-Site an.

.DESCRIPTION
    PowerShell-Gegenstueck zu Tab B der Role-Admin-Web-App.

    Das Skript ist rein lesend (GET) und veraendert nichts:

      1. Site-ID der Ziel-Site ueber Microsoft Graph ermitteln.

      2. Eintraege unter /sites/{site-id}/permissions abrufen und je Eintrag
         Identitaet (Application), AppId und vergebene Rolle(n) als Tabelle
         ausgeben.

    Es werden ausschliesslich Application-Identitaeten angezeigt (Managed
    Identities und App-Registrierungen) - das ist genau das, was das
    Sites.Selected-Modell vergibt.

.PARAMETER SiteUrl
    Vollstaendige URL der Ziel-Site, z.B. https://notforsale.sharepoint.com/sites/workshop.

.EXAMPLE
    ./show-sites-permissions.ps1 -SiteUrl https://notforsale.sharepoint.com/sites/workshop
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $SiteUrl
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

# --- Prerequisites -----------------------------------------------------------
Write-Step "Pruefe Module und Anmeldung ..."

# PnP.PowerShell und Microsoft.Graph bringen INKOMPATIBLE Versionen von
# Microsoft.Identity.Client.dll mit. Pro .NET-Session kann nur eine geladen
# sein - wer zuerst laedt, gewinnt. Ist PnP bereits geladen, scheitert
# Connect-MgGraph mit "Could not load type 'IMsalSFHttpClientFactory'".
# Darum hier frueh und mit klarer Meldung abbrechen.
if (Get-Module -Name 'PnP.PowerShell') {
    throw "PnP.PowerShell ist in dieser Session geladen - das verursacht einen Assembly-Konflikt mit Microsoft.Graph. Bitte dieses Skript in einer FRISCHEN PowerShell-Session ausfuehren, z.B.: pwsh -NoProfile -File '$PSCommandPath' -SiteUrl <url>"
}

foreach ($mod in @('Microsoft.Graph.Authentication','Microsoft.Graph.Sites')) {
    if (-not (Get-Module -ListAvailable -Name $mod)) {
        throw "Modul '$mod' nicht installiert. Installiere mit: Install-Module Microsoft.Graph -Scope CurrentUser"
    }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Sites          -ErrorAction Stop

# --- Connect Graph (nur Lesen) ----------------------------------------------
Write-Step "Verbinde mit Microsoft Graph ..."
# Sites.FullControl.All ist die einzige delegierte Permission, die GET
# /sites/{id}/permissions zulaesst (gleicher Scope wie das Lesen in der Web-App).
Connect-MgGraph -Scopes 'Sites.FullControl.All' -NoWelcome | Out-Null
$ctx = Get-MgContext
Write-Ok "Tenant: $($ctx.TenantId)"

# --- 1. Site-ID ermitteln ----------------------------------------------------
Write-Step "Ermittle Site-ID fuer '$SiteUrl' ..."
# Format: https://<tenant>.sharepoint.com/sites/<sitename>
$uri = [Uri]$SiteUrl
$hostName = $uri.Host
$serverRel = $uri.AbsolutePath.TrimEnd('/')
$site = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/${hostName}:${serverRel}"
$siteId = $site.id  # Format: hostname,siteCollectionId,webId
if (-not $siteId) { throw "Konnte Site-ID nicht ermitteln." }
Write-Ok "Site-ID: $siteId"

# --- 2. Permissions abrufen --------------------------------------------------
Write-Step "Lese /sites/{id}/permissions ..."
$perms = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions"
$items = @($perms.value)

if (-not $items -or $items.Count -eq 0) {
    Write-Host ""
    Write-Host "Keine Sites.Selected-Permissions auf dieser Site vergeben." -ForegroundColor Yellow
    Disconnect-MgGraph | Out-Null
    return
}

Write-Ok "$($items.Count) Permission(s) gefunden."

# --- 3. Tabelle aufbereiten --------------------------------------------------
$rows = foreach ($perm in $items) {
    # Eine Permission kann mehrere Identitaeten enthalten (i.d.R. genau eine App).
    $ids = @($perm.grantedToIdentitiesV2)
    if (-not $ids -or $ids.Count -eq 0) { $ids = @($perm.grantedToIdentityV2) }

    foreach ($identity in $ids) {
        $app = $identity.application
        [pscustomobject]@{
            Identitaet = if ($app -and $app.displayName) { $app.displayName } else { '(unbekannt)' }
            AppId      = if ($app -and $app.id)          { $app.id }          else { '(unbekannt)' }
            Rolle      = ($perm.roles -join ', ')
            PermId     = $perm.id
        }
    }
}

Write-Host ""
$rows | Format-Table Identitaet, AppId, Rolle, PermId -AutoSize

Disconnect-MgGraph | Out-Null
