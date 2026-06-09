<#
.SYNOPSIS
    !!! ANTI-PATTERN — NUR FÜR WORKSHOP-DEMOS !!!

    Berechtigt die Managed Identity der Function App tenantweit auf ALLE
    SharePoint-Sites mit "Sites.FullControl.All" — die maximale Berechtigung.

.DESCRIPTION
    Dieses Skript existiert AUSSCHLIESSLICH zu didaktischen Zwecken im Workshop:

      - Es zeigt, wie wenig Code es braucht, um eine MI komplett zu überprivilegieren.
      - Es ermöglicht den Vergleich mit dem Best-Practice-Skript
        (grant-sites-selected.ps1).
      - Im Lab-Schritt "Anti-Pattern" demonstrieren wir, dass die Function jetzt
        AUF JEDE Site im Tenant schreiben könnte — und diskutieren das Risiko.

    PRODUKTIV NIEMALS VERWENDEN. Nach der Demo unbedingt revoken
    (siehe Abschnitt am Ende dieses Skripts oder grant-sites-selected.ps1
    erneut ausführen, um zum least-privilege-Modell zurückzukehren).

.PARAMETER FunctionAppName
    Name der Function App (deren System-Assigned MI berechtigt wird).

.PARAMETER ResourceGroup
    Resource Group der Function App.

.PARAMETER Confirm
    Muss explizit auf $true gesetzt werden — verhindert versehentliche Ausführung.

.EXAMPLE
    ./grant-sites-fullcontrol.ps1 -FunctionAppName func-wsupld-abc123 `
                                  -ResourceGroup rg-workshop `
                                  -Confirm $true
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $FunctionAppName,
    [Parameter(Mandatory = $true)] [string] $ResourceGroup,
    [Parameter(Mandatory = $true)] [bool]   $Confirm
)

$ErrorActionPreference = 'Stop'

# --- HARTE BREMSE ------------------------------------------------------------
if (-not $Confirm) {
    Write-Host ""
    Write-Host "ABBRUCH: -Confirm ist nicht auf `$true gesetzt." -ForegroundColor Red
    Write-Host ""
    Write-Host "Dieses Skript würde der Managed Identity 'Sites.FullControl.All' geben —" -ForegroundColor Yellow
    Write-Host "tenantweiten Schreibzugriff auf JEDE SharePoint-Site." -ForegroundColor Yellow
    Write-Host "Nutze stattdessen ./grant-sites-selected.ps1 für Best Practice." -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "*****************************************************************" -ForegroundColor Red
Write-Host "* ANTI-PATTERN-DEMO: Sites.FullControl.All wird gleich gesetzt. *" -ForegroundColor Red
Write-Host "* Tenantweiter Schreibzugriff fuer die MI. NIEMALS PRODUKTIV.   *" -ForegroundColor Red
Write-Host "*****************************************************************" -ForegroundColor Red
Write-Host ""

function Write-Step { param($Msg) Write-Host "==> $Msg" -ForegroundColor Cyan }
function Write-Ok   { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }

# PnP.PowerShell und Microsoft.Graph bringen INKOMPATIBLE Versionen von
# Microsoft.Identity.Client.dll mit. Pro .NET-Session kann nur eine geladen
# sein - ist PnP bereits geladen, scheitert Connect-MgGraph mit
# "Could not load type 'IMsalSFHttpClientFactory'". Darum frueh abbrechen.
if (Get-Module -Name 'PnP.PowerShell') {
    throw "PnP.PowerShell ist in dieser Session geladen - das verursacht einen Assembly-Konflikt mit Microsoft.Graph. Bitte dieses Skript in einer FRISCHEN PowerShell-Session ausfuehren, z.B.: pwsh -NoProfile -File '$PSCommandPath' ..."
}

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Applications   -ErrorAction Stop

$null = az account show 2>$null
if ($LASTEXITCODE -ne 0) { throw "Bitte 'az login' ausführen." }

# --- MI Principal-ID ---------------------------------------------------------
Write-Step "Hole MI der Function App ..."
$mi = az functionapp identity show --name $FunctionAppName --resource-group $ResourceGroup | ConvertFrom-Json
if (-not $mi.principalId) { throw "Keine MI an der Function App." }
$miPrincipalId = $mi.principalId
Write-Ok "MI Principal-ID: $miPrincipalId"

# --- Connect Graph -----------------------------------------------------------
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All' -NoWelcome | Out-Null

# --- Sites.FullControl.All zuweisen ------------------------------------------
Write-Step "Weise 'Sites.FullControl.All' zu ..."
$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$role    = $graphSp.AppRoles | Where-Object { $_.Value -eq 'Sites.FullControl.All' -and $_.AllowedMemberTypes -contains 'Application' }
if (-not $role) { throw "AppRole 'Sites.FullControl.All' nicht gefunden." }

$existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miPrincipalId `
            | Where-Object { $_.AppRoleId -eq $role.Id -and $_.ResourceId -eq $graphSp.Id }
if ($existing) {
    Write-Ok "'Sites.FullControl.All' war bereits zugewiesen"
} else {
    $null = New-MgServicePrincipalAppRoleAssignment `
              -ServicePrincipalId $miPrincipalId `
              -PrincipalId $miPrincipalId `
              -ResourceId  $graphSp.Id `
              -AppRoleId   $role.Id
    Write-Ok "'Sites.FullControl.All' zugewiesen"
}

Write-Host ""
Write-Host "Anti-Pattern angewandt." -ForegroundColor Yellow
Write-Host ""
Write-Host "Lab-Diskussion:" -ForegroundColor Yellow
Write-Host "  Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miPrincipalId | Format-Table"
Write-Host "  -> zeigt jetzt 'Sites.FullControl.All' = tenantweiter Schreibzugriff."
Write-Host ""
Write-Host "Revoken (zurück zum least-privilege-Modell):" -ForegroundColor Yellow
Write-Host "  `$assn = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miPrincipalId | Where { `$_.AppRoleId -eq '$($role.Id)' }"
Write-Host "  Remove-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miPrincipalId -AppRoleAssignmentId `$assn.Id"

Disconnect-MgGraph | Out-Null
