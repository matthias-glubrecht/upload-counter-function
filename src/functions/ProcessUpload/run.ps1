# ProcessUpload/run.ps1
# =====================
# Queue-Trigger fuer "upload-events".
#
# Hier passiert die eigentliche Arbeit, die wegen des 5s-Webhook-Limits
# NICHT im HTTP-Receiver passieren darf:
#
#   1. Mit Managed Identity an SharePoint anmelden.
#   2. Den letzten gespeicherten ChangeToken aus dem Blob-Binding holen.
#   3. List.GetChanges(ChangeQuery) via CSOM + Invoke-PnPQuery auf der Library
#      aufrufen. (Es gibt KEIN Get-PnPChanges-Cmdlet in PnP.PowerShell!)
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

# $TokenIn = Inhalt des Blobs state/changetoken.txt (vom Host gelesen; $null beim
# allerersten Lauf, weil das Blob dann noch nicht existiert).
param($QueueItem, $TriggerMetadata, $TokenIn)

Write-Information "[ProcessUpload] Queue-Message empfangen (Typ: $($QueueItem.GetType().Name))."

# Der PowerShell-Worker liefert JSON-Queue-Messages je nach Inhalt entweder als
# String ODER bereits deserialisiert als Hashtable/PSObject. Beide Faelle abfangen.
if ($QueueItem -is [string]) {
    try { $msg = $QueueItem | ConvertFrom-Json -ErrorAction Stop } catch {
        Write-Warning "[ProcessUpload] Message ist kein JSON — uebersprungen."
        return
    }
} elseif ($QueueItem -is [System.Collections.IDictionary]) {
    $msg = [pscustomobject]$QueueItem
} else {
    $msg = $QueueItem
}

if (-not $msg) {
    Write-Warning "[ProcessUpload] Leere Message — uebersprungen."
    return
}

$siteUrl         = $env:SiteUrl
$libraryName     = $env:LibraryName
$counterListName = $env:CounterListName

if (-not $siteUrl -or -not $libraryName -or -not $counterListName) {
    throw "[ProcessUpload] App Settings unvollstaendig (SiteUrl/LibraryName/CounterListName)."
}

# --- Verbinden ---------------------------------------------------------------
try {
    Connect-ToSharePoint -Url $siteUrl

    $library = Get-PnPList -Identity $libraryName -ErrorAction Stop
    if (-not $library) { throw "Bibliothek '$libraryName' nicht gefunden." }

    # --- ChangeToken aus dem Input-Blob-Binding ------------------------------
    # Beim allerersten Lauf existiert das Blob noch nicht -> $TokenIn ist $null
    # -> GetChanges liest dann das gesamte ChangeLog von Anfang an.
    $lastToken = if ([string]::IsNullOrWhiteSpace($TokenIn)) { $null } else { ([string]$TokenIn).Trim() }

    $changeQuery = New-Object Microsoft.SharePoint.Client.ChangeQuery($false, $true)  # listScope=false, item=true
    $changeQuery.Add  = $true
    $changeQuery.Item = $true

    if ($lastToken) {
        $tokenObj = New-Object Microsoft.SharePoint.Client.ChangeToken
        $tokenObj.StringValue = $lastToken
        $changeQuery.ChangeTokenStart = $tokenObj
    }

    Write-Information "[ProcessUpload] Lese ChangeLog der Library $libraryName ..."
    # WICHTIG: Es gibt KEIN Get-PnPChanges-Cmdlet in PnP.PowerShell. Den ChangeLog
    # liest man ueber die CSOM-Methode List.GetChanges(ChangeQuery) und
    # materialisiert ihn dann mit Invoke-PnPQuery.
    $ctx        = Get-PnPContext
    $changeColl = $library.GetChanges($changeQuery)
    $ctx.Load($changeColl)
    Invoke-PnPQuery
    $changes = @($changeColl)

    # Pro neuen ChangeItem.Add das Item nachladen und Counter erhoehen.
    $maxToken = $lastToken
    $processedItems = New-Object System.Collections.Generic.HashSet[int]

    foreach ($change in $changes) {
        $ctype = $change.GetType().Name
        # Kandidaten: ChangeItem mit ChangeType 'Add'
        if ($ctype -ne 'ChangeItem') { continue }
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
            Write-Warning "[ProcessUpload] Item $itemId ohne Author — uebersprungen."
            continue
        }

        # Uploader ueber den Anzeigenamen identifizieren. Der Anzeigename (LookupValue)
        # kommt bereits mit dem Author-Feld mit — kein zusaetzlicher Get-PnPUser-Aufruf
        # noetig, und er ist im Gegensatz zur Email IMMER gefuellt (auch bei reinen
        # Cloud-/Gastkonten ohne mail-Attribut).
        # Hinweis: Anzeigenamen sind nicht garantiert eindeutig/stabil. Fuer dieses
        # Workshop-Sample ist das ausreichend; fuer einen produktiven Identitaets-
        # Schluessel waere der UPN die robustere Wahl.
        $uploader = $author.LookupValue
        if ([string]::IsNullOrWhiteSpace($uploader)) {
            Write-Warning "[ProcessUpload] Item $itemId Author ohne Anzeigename — uebersprungen."
            continue
        }

        Update-UploadCounter -CounterListName $counterListName `
                             -UserUpn $uploader `
                             -UserDisplayName $uploader `
                             -UploadTimestamp (Get-Date).ToUniversalTime()
        Write-Information "[ProcessUpload] +1 fuer $uploader (Item $itemId, $($item['FileLeafRef']))."

        # ChangeToken merken (letzter gewinnt)
        if ($change.ChangeToken -and $change.ChangeToken.StringValue) {
            $maxToken = $change.ChangeToken.StringValue
        }
    }

    # --- Token speichern -----------------------------------------------------
    # In das Output-Blob-Binding schreiben = state/changetoken.txt ueberschreiben.
    # Passiert nur bei fehlerfreiem Durchlauf; bei einer Exception vorher wird
    # NICHTS geschrieben -> der naechste Retry liest wieder den alten Token.
    if ($maxToken -and $maxToken -ne $lastToken) {
        Push-OutputBinding -Name TokenOut -Value $maxToken
        Write-Information "[ProcessUpload] ChangeToken aktualisiert."
    }

    Write-Information "[ProcessUpload] Fertig — $($processedItems.Count) Add-Item(s) verarbeitet."
}
finally {
    Disconnect-FromSharePoint
}
