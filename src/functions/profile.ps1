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

# Wenn die System-MI vorhanden ist, gleich Az PowerShell anmelden — wird
# fuer Storage-Operationen (Table/Queue) nicht zwingend gebraucht (wir nutzen
# Connection-String), aber praktisch fuer Diagnose / Erweiterungen.
if ($env:MSI_SECRET) {
    try {
        Disable-AzContextAutosave -Scope Process | Out-Null
        Connect-AzAccount -Identity -ErrorAction Stop | Out-Null
    } catch {
        Write-Warning "Az-Login mit MI fehlgeschlagen: $($_.Exception.Message)"
    }
}
