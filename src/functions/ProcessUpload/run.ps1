# ProcessUpload/run.ps1
# =====================
# Queue-Trigger fuer "upload-events".
#
# Hier passiert die eigentliche Arbeit, die wegen des 5s-Webhook-Limits
# NICHT im HTTP-Receiver passieren darf:
#
#   1. Mit Managed Identity an SharePoint anmelden.
#   2. Den letzten gespeicherten ChangeToken aus Table Storage holen.
#   3. Get-PnPChanges (mit ChangeToken) auf der Library aufrufen.
#   4. Nur Add-Changes auf Items (nicht List/Folder) verarbeiten.
#   5. Pro neuer Datei: Author lesen, Counter inkrementieren.
#   6. Den hoechsten gesehenen ChangeToken zurueckschreiben.
#
# Quelle der Wahrheit fuer den User: das "Author"-Feld des Items
# (= Ersteller, was bei Datei-Uploads dem Uploader entspricht).
#
# Robustheit:
# - Wenn die Verarbeitung fehlschlaegt, wird die Queue-Message gemaess
#   Storage-Queue-Defaults bis zu 5x re-tried, danach landet sie in
#   "upload-events-poison" — gut fuer Diagnose-Demos im Workshop.

param([string]$QueueItem, $TriggerMetadata)

Write-Information "[ProcessUpload] Queue-Message empfangen: $QueueItem"

try { $msg = $QueueItem | ConvertFrom-Json -ErrorAction Stop } catch {
    Write-Warning "[ProcessUpload] Message ist kein JSON — uebersprungen."
    return
}

$siteUrl         = $env:SiteUrl
$libraryName     = $env:LibraryName
$counterListName = $env:CounterListName

if (-not $siteUrl -or -not $libraryName -or -not $counterListName) {
    throw "[ProcessUpload] App Settings unvollstaendig (SiteUrl/LibraryName/CounterListName)."
}

# --- Verbinden ---------------------------------------------------------------
Connect-ToSharePoint -Url $siteUrl

try {
    $library = Get-PnPList -Identity $libraryName -ErrorAction Stop
    if (-not $library) { throw "Bibliothek '$libraryName' nicht gefunden." }
    $libraryId = $library.Id.ToString()

    # --- Source-spezifische Logik --------------------------------------------
    # source = 'webhook' | 'graph'
    # In beiden Faellen reicht uns der ChangeLog der Library — wir vertrauen
    # dem ChangeToken aus dem Table-Store.
    $lastToken = Get-LastChangeToken -LibraryId $libraryId

    $changeQuery = New-Object Microsoft.SharePoint.Client.ChangeQuery($false, $true)  # listScope=false, item=true
    $changeQuery.Add  = $true
    $changeQuery.Item = $true

    if ($lastToken) {
        $tokenObj = New-Object Microsoft.SharePoint.Client.ChangeToken
        $tokenObj.StringValue = $lastToken
        $changeQuery.ChangeTokenStart = $tokenObj
    }

    Write-Information "[ProcessUpload] Lese ChangeLog der Library $libraryName ..."
    $changes = Get-PnPChanges -List $libraryName -Query $changeQuery -ErrorAction Stop

    if (-not $changes -or $changes.Count -eq 0) {
        Write-Information "[ProcessUpload] Keine neuen Changes."
        return
    }

    # Pro neuen ChangeItem.Add das Item nachladen und Counter erhoehen.
    $maxToken = $lastToken
    $processedItems = New-Object System.Collections.Generic.HashSet[int]

    foreach ($change in $changes) {
        # Kandidaten: ChangeItem mit ChangeType 'Add'
        if ($change.GetType().Name -ne 'ChangeItem') { continue }
        if ($change.ChangeType -ne 'Add')             { continue }

        $itemId = $change.ItemId
        if ($processedItems.Contains($itemId)) { continue }   # Duplikat in derselben Batch
        [void]$processedItems.Add($itemId)

        try {
            $item = Get-PnPListItem -List $libraryName -Id $itemId -Fields 'Author','FileLeafRef' -ErrorAction Stop
        } catch {
            Write-Warning "[ProcessUpload] Item $itemId nicht (mehr) lesbar — uebersprungen."
            continue
        }

        $author = $item['Author']
        if (-not $author) {
            Write-Warning "[ProcessUpload] Item $itemId hat kein Author-Feld — uebersprungen."
            continue
        }

        # Author ist ein FieldUserValue — Email = UPN.
        $upn  = $author.Email
        $name = $author.LookupValue
        if (-not $upn) {
            Write-Warning "[ProcessUpload] Author ohne Email — uebersprungen."
            continue
        }

        Update-UploadCounter -CounterListName $counterListName `
                             -UserUpn $upn `
                             -UserDisplayName $name `
                             -UploadTimestamp (Get-Date).ToUniversalTime()

        # ChangeToken merken (letzter gewinnt)
        if ($change.ChangeToken -and $change.ChangeToken.StringValue) {
            $maxToken = $change.ChangeToken.StringValue
        }
    }

    # --- Token speichern -----------------------------------------------------
    if ($maxToken -and $maxToken -ne $lastToken) {
        Set-LastChangeToken -LibraryId $libraryId -ChangeToken $maxToken
    }

    Write-Information "[ProcessUpload] Fertig — $($processedItems.Count) Add-Item(s) verarbeitet."
}
finally {
    Disconnect-FromSharePoint
}
