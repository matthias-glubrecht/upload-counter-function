# CounterUpdater.psm1
# ===================
# Idempotenter Insert-or-Update auf der Counter-Liste.
#
# Vorgehen pro Uploader (UPN):
#   1. Suche das Listen-Item, dessen "Title" = UPN ist.
#   2. Falls vorhanden: UploadCount += 1, LastUpload = jetzt.
#      Falls nicht vorhanden: neues Item mit UploadCount = 1.
#
# Concurrency-Hinweis:
#   In einem Workshop-Sample mit ueberschaubarem Last-Profil ist das
#   "Read-Modify-Write" ohne ETag-Check ausreichend. Fuer Produktion
#   wuerde man hier z.B. ServerObjectReducer / ETag verwenden, oder
#   serverseitige Inkrement-Logik via SP-Workflow / Power Automate.
#   Wir lassen das bewusst einfach, damit der Lerneffekt nicht im
#   Concurrency-Code untergeht.
#
# Voraussetzung: Connect-ToSharePoint wurde bereits aufgerufen.

function Update-UploadCounter {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string] $CounterListName,
        [Parameter(Mandatory = $true)] [string] $UserUpn,
        [Parameter()]                  [string] $UserDisplayName = '',
        [Parameter()]                  [DateTime] $UploadTimestamp = (Get-Date).ToUniversalTime()
    )

    if ([string]::IsNullOrWhiteSpace($UserUpn)) {
        throw "[CounterUpdater] UserUpn ist leer — abgebrochen."
    }

    Write-Information "[CounterUpdater] Aktualisiere Counter fuer '$UserUpn' in '$CounterListName' ..."

    # CAML-Query: Eintrag mit Title = UPN suchen.
    $caml = @"
<View>
  <Query>
    <Where>
      <Eq>
        <FieldRef Name='Title' />
        <Value Type='Text'>$([System.Security.SecurityElement]::Escape($UserUpn))</Value>
      </Eq>
    </Where>
  </Query>
  <RowLimit>1</RowLimit>
</View>
"@

    # @(...) erzwingt ein Array: ein einzelnes Get-PnPListItem-Resultat ist KEIN
    # Array, daher wuerde $existing.Count / $existing[0] unter Set-StrictMode werfen.
    $existing = @(Get-PnPListItem -List $CounterListName -Query $caml -ErrorAction Stop)

    if ($existing.Count -gt 0) {
        $item       = $existing[0]
        $currentVal = $item['UploadCount']
        if ($null -eq $currentVal) { $currentVal = 0 }
        $newVal     = [int]$currentVal + 1

        $values = @{
            UploadCount = $newVal
            LastUpload  = $UploadTimestamp
        }
        if ($UserDisplayName) { $values['DisplayName'] = $UserDisplayName }

        $null = Set-PnPListItem -List $CounterListName -Identity $item.Id -Values $values
        Write-Information "[CounterUpdater] '$UserUpn': UploadCount $currentVal -> $newVal"
    }
    else {
        $values = @{
            Title       = $UserUpn
            DisplayName = $UserDisplayName
            UploadCount = 1
            LastUpload  = $UploadTimestamp
        }
        $null = Add-PnPListItem -List $CounterListName -Values $values
        Write-Information "[CounterUpdater] '$UserUpn': neuer Eintrag, UploadCount = 1"
    }
}

Export-ModuleMember -Function Update-UploadCounter
