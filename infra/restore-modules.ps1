<#
.SYNOPSIS
    Befuellt src/functions/Modules mit den benoetigten PowerShell-Modulen,
    damit sie MIT dem Function-App-Inhalt ausgeliefert werden.

.DESCRIPTION
    Flex Consumption (Linux, "Legion") unterstuetzt KEINE Managed Dependencies
    (requirements.psd1 + host.json managedDependency). Stattdessen muessen die
    Module im Ordner ./Modules liegen, der zur Laufzeit automatisch auf den
    PSModulePath gelegt wird.

    Dieses Skript laedt die Module per Save-Module aus der PSGallery in genau
    diesen Ordner. Danach: `func azure functionapp publish <app> --powershell`.

    Hinweis: PnP.PowerShell ist gross (~250 MB) -> Download/Publish dauern.
#>
[CmdletBinding()]
param(
    # Ziel-Ordner (Standard: ../src/functions/Modules relativ zu diesem Skript).
    [string] $ModulesPath = (Join-Path $PSScriptRoot '..\src\functions\Modules')
)

$ErrorActionPreference = 'Stop'

# Nur PnP.PowerShell wird zur Laufzeit gebraucht (SharePoint-Zugriff per MI).
# Den ChangeToken persistieren wir ueber ein Blob-Output-Binding des Function-
# Hosts (Extension Bundle) -> KEINE Az.Storage/AzTable/Az.Accounts noetig.
$modules = @(
    @{ Name = 'PnP.PowerShell'; MaximumVersion = '3.99.99' }
)

$ModulesPath = (Resolve-Path -Path $ModulesPath).Path
Write-Host "Ziel-Ordner: $ModulesPath" -ForegroundColor Cyan

foreach ($m in $modules) {
    Write-Host ("-> Save-Module {0} (<= {1}) ..." -f $m.Name, $m.MaximumVersion) -ForegroundColor Yellow
    Save-Module -Name $m.Name `
                -MaximumVersion $m.MaximumVersion `
                -Path $ModulesPath `
                -Repository PSGallery `
                -Force
}

Write-Host "`nFertig. Inhalt von Modules/:" -ForegroundColor Green
Get-ChildItem -Path $ModulesPath -Directory | Select-Object Name | Format-Table -AutoSize
$sizeMB = [math]::Round((Get-ChildItem -Path $ModulesPath -Recurse -File |
            Measure-Object -Property Length -Sum).Sum / 1MB, 1)
Write-Host ("Gesamtgroesse Modules/: {0} MB" -f $sizeMB) -ForegroundColor Green
Write-Host "`nNaechster Schritt: in src/functions/ ->" -ForegroundColor Cyan
Write-Host "  func azure functionapp publish func-wsupload --powershell" -ForegroundColor White
