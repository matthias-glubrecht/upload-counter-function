<#
.SYNOPSIS
    Berechtigt die Managed Identity der Function App auf GENAU EINE SharePoint-Site
    (Sites.Selected — least privilege, Best Practice).

.DESCRIPTION
    Setup-Schritte (das Skript macht alle drei nacheinander):

      1. Sicherstellen, dass die MI die App-Permission "Sites.Selected" auf der
         Microsoft Graph hat. Dieser Schritt erfordert einmalig Tenant-Admin-Rechte
         und wird via App-Role-Assignment auf den Graph-Service-Principal gesetzt.

      2. Site-ID der Ziel-Site über Microsoft Graph ermitteln.

      3. Eintrag /sites/{site-id}/permissions anlegen, der der MI den
         Rollen-Typ "write" auf genau diese Site gewährt.

    Wichtig: "Sites.Selected" alleine reicht NICHT — es muss zusätzlich pro
    Site explizit eine Permission gesetzt werden. Genau diese Kombination
    aus App-Permission + Site-Permission ist das Lernziel.

.PARAMETER FunctionAppName
    Name der Function App (deren System-Assigned MI berechtigt wird).

.PARAMETER ResourceGroup
    Resource Group der Function App.

.PARAMETER SiteUrl
    Vollständige URL der Ziel-Site, z.B. https://notforsale.sharepoint.com/sites/workshop.

.PARAMETER Role
    "write" (Default) oder "read". Für unser Sample brauchen wir "write".

.EXAMPLE
    ./grant-sites-selected.ps1 -FunctionAppName func-wsupld-abc123 `
                               -ResourceGroup rg-workshop `
                               -SiteUrl https://notforsale.sharepoint.com/sites/workshop
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $FunctionAppName,
    [Parameter(Mandatory = $true)] [string] $ResourceGroup,
    [Parameter(Mandatory = $true)] [string] $SiteUrl,
    [Parameter()] [ValidateSet('read','write','owner')] [string] $Role = 'write'
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

# --- Prerequisites -----------------------------------------------------------
Write-Step "Prüfe Module und Anmeldung ..."

# PnP.PowerShell und Microsoft.Graph bringen INKOMPATIBLE Versionen von
# Microsoft.Identity.Client.dll mit. Pro .NET-Session kann nur eine geladen
# sein - ist PnP bereits geladen, scheitert Connect-MgGraph mit
# "Could not load type 'IMsalSFHttpClientFactory'". Darum frueh abbrechen.
if (Get-Module -Name 'PnP.PowerShell') {
    throw "PnP.PowerShell ist in dieser Session geladen - das verursacht einen Assembly-Konflikt mit Microsoft.Graph. Bitte dieses Skript in einer FRISCHEN PowerShell-Session ausfuehren, z.B.: pwsh -NoProfile -File '$PSCommandPath' ..."
}
foreach ($mod in @('Microsoft.Graph.Authentication','Microsoft.Graph.Applications','Microsoft.Graph.Sites')) {
    if (-not (Get-Module -ListAvailable -Name $mod)) {
        throw "Modul '$mod' nicht installiert. Installiere mit: Install-Module Microsoft.Graph -Scope CurrentUser"
    }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Applications   -ErrorAction Stop
Import-Module Microsoft.Graph.Sites          -ErrorAction Stop

# Az CLI für MI-Lookup
$null = az account show 2>$null
if ($LASTEXITCODE -ne 0) { throw "Bitte 'az login' ausführen." }

# --- 1. MI Principal-ID ermitteln --------------------------------------------
Write-Step "Hole Managed-Identity der Function App '$FunctionAppName' ..."
$mi = az functionapp identity show `
        --name $FunctionAppName `
        --resource-group $ResourceGroup `
        | ConvertFrom-Json
if (-not $mi -or -not $mi.principalId) {
    throw "Function App '$FunctionAppName' hat keine System-Assigned Managed Identity."
}
$miPrincipalId = $mi.principalId
Write-Ok "MI Principal-ID: $miPrincipalId"

# --- Connect Graph -----------------------------------------------------------
Write-Step "Verbinde mit Microsoft Graph (Tenant-Admin nötig) ..."
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Sites.FullControl.All','Application.Read.All' -NoWelcome | Out-Null
$ctx = Get-MgContext
Write-Ok "Tenant: $($ctx.TenantId)"

# --- 2. Sites.Selected App-Permission auf MI ---------------------------------
Write-Step "Stelle 'Sites.Selected' (Microsoft Graph) Permission auf MI sicher ..."

# Microsoft-Graph-Service-Principal (App ID 00000003-0000-0000-c000-000000000000)
$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
if (-not $graphSp) { throw "Microsoft Graph Service Principal nicht gefunden." }

# AppRole "Sites.Selected" finden
$role = $graphSp.AppRoles | Where-Object { $_.Value -eq 'Sites.Selected' -and $_.AllowedMemberTypes -contains 'Application' }
if (-not $role) { throw "AppRole 'Sites.Selected' nicht gefunden." }

# Bereits zugewiesen?
$existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miPrincipalId `
            | Where-Object { $_.AppRoleId -eq $role.Id -and $_.ResourceId -eq $graphSp.Id }
if ($existing) {
    Write-Ok "'Sites.Selected' war bereits zugewiesen"
} else {
    $null = New-MgServicePrincipalAppRoleAssignment `
              -ServicePrincipalId $miPrincipalId `
              -PrincipalId $miPrincipalId `
              -ResourceId  $graphSp.Id `
              -AppRoleId   $role.Id
    Write-Ok "'Sites.Selected' zugewiesen"
}

# --- 3. Site-ID ermitteln ----------------------------------------------------
Write-Step "Ermittle Site-ID für '$SiteUrl' ..."
# Format: https://<tenant>.sharepoint.com/sites/<sitename>
$uri = [Uri]$SiteUrl
$hostName = $uri.Host
$serverRel = $uri.AbsolutePath.TrimEnd('/')
$site = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/${hostName}:${serverRel}"
$siteId = $site.id  # Format: hostname,siteCollectionId,webId
if (-not $siteId) { throw "Konnte Site-ID nicht ermitteln." }
Write-Ok "Site-ID: $siteId"

# --- 4. Site-Permission anlegen ----------------------------------------------
Write-Step "Lege /sites/{id}/permissions Eintrag mit Rolle '$Role' an ..."

# Vorhandene Permissions checken (Idempotenz)
$existingPerms = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions"
$alreadyGranted = $existingPerms.value | Where-Object {
    $_.grantedToIdentitiesV2 |
        Where-Object { $_.application -and $_.application.id -eq $mi.principalId } |
        ForEach-Object { $true }
}
# grantedToIdentitiesV2.application.id ist die App-ID (Client-ID), nicht die Object-ID.
# Für MIs ist die App-ID = displayName/principalId-Kontext nicht direkt verfügbar.
# Robuster Check: über displayName der Function App.
$alreadyGranted = $existingPerms.value | Where-Object {
    $_.grantedToIdentitiesV2 | Where-Object {
        $_.application -and $_.application.displayName -eq $FunctionAppName
    }
}

if ($alreadyGranted) {
    Write-Ok "Permission war bereits gesetzt — überschreibe Rolle '$Role'."
    foreach ($perm in $alreadyGranted) {
        Invoke-MgGraphRequest -Method PATCH `
            -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions/$($perm.id)" `
            -Body (@{ roles = @($Role) } | ConvertTo-Json)
    }
} else {
    # Für MI brauchen wir die App-ID (Client-ID), nicht die Object-ID des SP.
    $miSp = Get-MgServicePrincipal -ServicePrincipalId $miPrincipalId
    $body = @{
        roles                = @($Role)
        # Im POST-Body heißt das Feld "grantedToIdentities" (nicht ...V2).
        # ...V2 ist nur im Response-Body gültig; im Request führt es zu HTTP 400 invalidRequest.
        grantedToIdentities  = @(
            @{
                application = @{
                    id          = $miSp.AppId
                    displayName = $FunctionAppName
                }
            }
        )
    } | ConvertTo-Json -Depth 10

    $null = Invoke-MgGraphRequest -Method POST `
              -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions" `
              -Body $body -ContentType 'application/json'
    Write-Ok "Permission gesetzt"
}

# --- Verification ------------------------------------------------------------
Write-Step "Verifiziere ..."
$perms = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/permissions"
$ourPerm = $perms.value | Where-Object {
    $_.grantedToIdentitiesV2 | Where-Object {
        $_.application -and $_.application.displayName -eq $FunctionAppName
    }
}
if (-not $ourPerm) { throw "Verifikation fehlgeschlagen — keine Permission für '$FunctionAppName' gefunden." }
Write-Ok ("Aktive Rolle(n) für '{0}' auf Site: {1}" -f $FunctionAppName, ($ourPerm.roles -join ', '))

Write-Host ""
Write-Host "Sites.Selected-Setup abgeschlossen." -ForegroundColor Green
Write-Host ""
Write-Host "Hinweis: Die MI hat jetzt '$Role'-Zugriff auf GENAU diese Site." -ForegroundColor Yellow
Write-Host "Andere Sites im Tenant sind weiterhin unzugänglich (least privilege)." -ForegroundColor Yellow

Disconnect-MgGraph | Out-Null
