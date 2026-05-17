# RenewSubscriptions/run.ps1
# ==========================
# Timer-Trigger (taeglich 02:00 UTC).
#
# Verlaengert ablaufende Subscriptions:
#
#   - SharePoint Webhooks   (max. 6 Monate)
#       PATCH https://<site>/_api/web/lists('<id>')/subscriptions('<sid>')
#       Body: { "expirationDateTime": "<iso8601>" }
#       → wir setzen +6 Monate, sobald < 30 Tage Restlaufzeit.
#
#   - Graph Subscriptions auf driveItem (max. ~3 Tage)
#       PATCH https://graph.microsoft.com/v1.0/subscriptions/<id>
#       Body: { "expirationDateTime": "<iso8601>" }
#       → wir setzen 2 Tage 23 Stunden in Zukunft, sobald < 12 Stunden Restlaufzeit.
#
# Hinweis: Wir verwenden Invoke-PnPSPRestMethod / Invoke-MgGraphRequest, jeweils
# mit Managed-Identity-Auth (PnP) bzw. Az.Account-Token (Graph).

param($Timer)

Write-Information "[RenewSubscriptions] Start (UTC: $((Get-Date).ToUniversalTime().ToString('o')))"

$siteUrl     = $env:SiteUrl
$libraryName = $env:LibraryName

if (-not $siteUrl -or -not $libraryName) {
    throw "[RenewSubscriptions] App Settings unvollstaendig."
}

# ============================================================================
# 1) SharePoint-Webhooks
# ============================================================================
try {
    Connect-ToSharePoint -Url $siteUrl
    $list = Get-PnPList -Identity $libraryName -ErrorAction Stop

    $subs = Invoke-PnPSPRestMethod -Method Get `
              -Url ("/_api/web/lists('{0}')/subscriptions" -f $list.Id)
    $now      = (Get-Date).ToUniversalTime()
    $threshold = $now.AddDays(30)

    foreach ($sub in @($subs.value)) {
        $exp = [DateTime]::Parse($sub.expirationDateTime).ToUniversalTime()
        if ($exp -gt $threshold) {
            Write-Information "[RenewSubscriptions] SP-Sub $($sub.id) — $($exp.ToString('o')) — noch frisch."
            continue
        }
        $newExp = $now.AddMonths(6).AddDays(-1).ToString('o')
        $body   = @{ expirationDateTime = $newExp } | ConvertTo-Json
        $null = Invoke-PnPSPRestMethod -Method Patch `
                    -Url ("/_api/web/lists('{0}')/subscriptions('{1}')" -f $list.Id, $sub.id) `
                    -Content $body -ContentType 'application/json'
        Write-Information "[RenewSubscriptions] SP-Sub $($sub.id) verlaengert -> $newExp"
    }
}
catch {
    Write-Warning "[RenewSubscriptions] SP-Webhook-Renewal fehlgeschlagen: $($_.Exception.Message)"
}
finally {
    Disconnect-FromSharePoint
}

# ============================================================================
# 2) Graph-Subscriptions
# ============================================================================
try {
    # Token via MI fuer Graph holen.
    $tokenResp = Invoke-RestMethod -Method Get `
                    -Uri 'http://169.254.169.254/metadata/identity/oauth2/token?api-version=2018-02-01&resource=https%3A%2F%2Fgraph.microsoft.com' `
                    -Headers @{ Metadata = 'true' }
    $accessToken = $tokenResp.access_token

    $graphSubs = Invoke-RestMethod -Method Get `
                    -Uri 'https://graph.microsoft.com/v1.0/subscriptions' `
                    -Headers @{ Authorization = "Bearer $accessToken" }

    $now      = (Get-Date).ToUniversalTime()
    $threshold = $now.AddHours(12)

    foreach ($gs in @($graphSubs.value)) {
        $exp = [DateTime]::Parse($gs.expirationDateTime).ToUniversalTime()
        if ($exp -gt $threshold) {
            Write-Information "[RenewSubscriptions] Graph-Sub $($gs.id) noch frisch ($($exp.ToString('o')))."
            continue
        }

        # Drive-Subscriptions: max ~3 Tage. Wir setzen 2d 23h in Zukunft.
        $newExp = $now.AddDays(2).AddHours(23).ToString('o')
        $body   = @{ expirationDateTime = $newExp } | ConvertTo-Json
        $null = Invoke-RestMethod -Method Patch `
                    -Uri "https://graph.microsoft.com/v1.0/subscriptions/$($gs.id)" `
                    -Headers @{
                        Authorization  = "Bearer $accessToken"
                        'Content-Type' = 'application/json'
                    } `
                    -Body $body
        Write-Information "[RenewSubscriptions] Graph-Sub $($gs.id) verlaengert -> $newExp"
    }
}
catch {
    Write-Warning "[RenewSubscriptions] Graph-Sub-Renewal fehlgeschlagen: $($_.Exception.Message)"
}

Write-Information "[RenewSubscriptions] Ende."
