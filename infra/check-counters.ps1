param(
    [string] $SiteUrl         = 'https://notforsale.sharepoint.com/sites/bgphoenics',
    [string] $CounterListName = 'UploadCounters',
    [string] $LibraryName     = 'WorkshopUploads',
    [string] $ClientId        = '714d9fec-9966-499b-bf66-dadaad989c0c'
)

Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId | Out-Null

Write-Host '--- UploadCounters JETZT ---' -ForegroundColor Cyan
$items = @(Get-PnPListItem -List $CounterListName)
if ($items.Count -eq 0) {
    Write-Host '(leer)'
} else {
    foreach ($it in $items) {
        '{0,-42} Count={1}  Last={2}' -f $it['Title'], $it['UploadCount'], $it['LastUpload']
    }
}

$files = @(Get-PnPListItem -List $LibraryName)
Write-Host ("--- {0}: {1} Datei(en) ---" -f $LibraryName, $files.Count) -ForegroundColor Cyan
