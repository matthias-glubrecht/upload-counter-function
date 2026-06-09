# profile.ps1 — laeuft beim Cold-Start der Function-Worker-Instanz.
# Hier werden gemeinsame Module importiert und ein paar Defaults gesetzt.

# Strict-Mode hilft, undefinierte Variablen frueh zu erkennen.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Eigene Helper-Module (liegen im Modules/-Ordner direkt unter wwwroot).
$moduleRoot = Join-Path $PSScriptRoot 'Modules'
Get-ChildItem -Path $moduleRoot -Filter '*.psm1' -ErrorAction SilentlyContinue | ForEach-Object {
    Import-Module $_.FullName -Force
}

# Hinweis: Es ist KEIN Az-Login noetig. SharePoint-Zugriff laeuft ueber
# PnP.PowerShell mit Managed Identity (Connect-ToSharePoint), und der
# ChangeToken wird ueber ein Blob-Binding des Hosts persistiert.
