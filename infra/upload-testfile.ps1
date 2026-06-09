param(
    [string] $SiteUrl     = 'https://notforsale.sharepoint.com/sites/bgphoenics',
    [string] $LibraryName = 'WorkshopUploads',
    [string] $ClientId    = '714d9fec-9966-499b-bf66-dadaad989c0c'
)

Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId | Out-Null

# Frische Testdatei erzeugen und hochladen -> erzeugt einen neuen Add-Change.
$tmp = Join-Path $env:TEMP ("e2e-test-{0}.txt" -f (Get-Date -Format 'HHmmss'))
"E2E-Test $(Get-Date -Format o)" | Out-File -FilePath $tmp -Encoding utf8
$file = Add-PnPFile -Path $tmp -Folder $LibraryName -ErrorAction Stop
Write-Host ("Hochgeladen: {0}" -f $file.Name) -ForegroundColor Green
Remove-Item $tmp -Force
