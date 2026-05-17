# StateStore.psm1
# ===============
# Persistiert den letzten gesehenen ChangeToken pro Bibliothek in Azure Table Storage.
#
# Schema:
#   PartitionKey = "library"
#   RowKey       = <Library-ID (Guid)>
#   ChangeToken  = serialisierter SP-ChangeToken (String)
#   UpdatedAt    = ISO8601 Timestamp
#
# Warum Table Storage und nicht z.B. Cosmos DB oder eine SP-Liste?
#   - Kommt mit dem Storage Account, den die Function App eh hat (kein neues Resource).
#   - Sehr guenstig, latenzarm, transaktional auf einer Row.
#   - Native ETag-Concurrency-Kontrolle.

# Helper: Get-CloudTable wird von AzTable bereitgestellt.

function Get-LastChangeToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string] $LibraryId
    )

    $ctx       = New-AzStorageContext -ConnectionString $env:StorageConnectionString
    $tableName = $env:StateTableName
    $table     = (Get-AzStorageTable -Name $tableName -Context $ctx).CloudTable

    $row = Get-AzTableRow -Table $table -PartitionKey 'library' -RowKey $LibraryId -ErrorAction SilentlyContinue
    if ($row) {
        Write-Information "[StateStore] LastChangeToken fuer $LibraryId vorhanden."
        return $row.ChangeToken
    }
    Write-Information "[StateStore] Kein ChangeToken fuer $LibraryId gefunden (erster Lauf)."
    return $null
}

function Set-LastChangeToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string] $LibraryId,
        [Parameter(Mandatory = $true)] [string] $ChangeToken
    )

    $ctx       = New-AzStorageContext -ConnectionString $env:StorageConnectionString
    $tableName = $env:StateTableName
    $table     = (Get-AzStorageTable -Name $tableName -Context $ctx).CloudTable

    $row = Get-AzTableRow -Table $table -PartitionKey 'library' -RowKey $LibraryId -ErrorAction SilentlyContinue
    if ($row) {
        $row.ChangeToken = $ChangeToken
        $row.UpdatedAt   = (Get-Date).ToString('o')
        $null = $row | Update-AzTableRow -Table $table
    } else {
        $null = Add-AzTableRow -Table $table `
                              -PartitionKey 'library' `
                              -RowKey $LibraryId `
                              -property @{
                                  ChangeToken = $ChangeToken
                                  UpdatedAt   = (Get-Date).ToString('o')
                              }
    }
    Write-Information "[StateStore] ChangeToken fuer $LibraryId gespeichert."
}

Export-ModuleMember -Function Get-LastChangeToken, Set-LastChangeToken
