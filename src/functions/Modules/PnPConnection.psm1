# PnPConnection.psm1
# ==================
# Kapselt die Verbindung zu SharePoint Online via Managed Identity.
#
# Der wichtige Teil fuer Workshop-Teilnehmer:
#   Connect-PnPOnline -Url $url -ManagedIdentity
#
# Das funktioniert NUR, wenn:
#   1. Die Function App eine System-Assigned MI hat (siehe deploy.ps1).
#   2. Die MI die Graph-Permission "Sites.Selected" oder "Sites.FullControl.All" hat.
#   3. Bei "Sites.Selected" zusaetzlich eine site-spezifische Permission gesetzt ist
#      (siehe grant-sites-selected.ps1).
#
# Warum der Try/Disconnect-Wrapper?
# Connect-PnPOnline cached die Verbindung pro Worker. Bei Worker-Reuse koennen
# alte Tokens noch im Cache liegen; bei Wechsel der Site-URL ist ein Disconnect
# gefolgt von Connect die sicherste Option.

function Connect-ToSharePoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string] $Url
    )

    Write-Information "[PnPConnection] Verbinde zu $Url via Managed Identity ..."

    try {
        # Falls bereits verbunden (anderer Url): aufraeumen.
        try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}

        Connect-PnPOnline -Url $Url -ManagedIdentity -ErrorAction Stop
        Write-Information "[PnPConnection] Verbunden."
    }
    catch {
        Write-Error "[PnPConnection] Verbindung zu '$Url' fehlgeschlagen: $($_.Exception.Message)"
        throw
    }
}

function Disconnect-FromSharePoint {
    [CmdletBinding()]
    param()
    try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
}

Export-ModuleMember -Function Connect-ToSharePoint, Disconnect-FromSharePoint
