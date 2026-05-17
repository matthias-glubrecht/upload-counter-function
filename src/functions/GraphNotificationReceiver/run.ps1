# GraphNotificationReceiver/run.ps1
# =================================
# HTTP-Trigger fuer Microsoft Graph Change Notifications.
#
# Unterschiede zum SharePoint-Webhook:
#   - Validation-Querystring heisst hier "validationToken" (camelCase).
#   - Body-Schema ist anders: {"value": [{ "subscriptionId": ..., "resource":
#     "drives/{driveId}/items/{itemId}", "changeType": "updated", ... }]}.
#   - Resource-Pfad enthaelt Drive- und Item-IDs (Graph-Welt), nicht Listen-IDs.
#
# Die Mechanik (Validation + Queue + 200) ist identisch.

using namespace System.Net

param($Request, $TriggerMetadata)

# --- 1. Validation-Handshake -------------------------------------------------
$validationToken = $Request.Query['validationToken']
if (-not $validationToken) { $validationToken = $Request.Query['validationtoken'] }
if ($validationToken) {
    Write-Information "[GraphNotificationReceiver] Validation-Handshake erkannt."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::OK
        Body       = $validationToken
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

# --- 2. Notification-Verarbeitung --------------------------------------------
$expectedClientState = $env:GraphSubscriptionClientState
$body                = $Request.Body
if ($body -is [string]) {
    try { $body = $body | ConvertFrom-Json } catch {
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::BadRequest })
        return
    }
}

$notifications = @()
if ($body -is [System.Collections.IDictionary]) {
    if ($body.Contains('value')) { $notifications = @($body['value']) }
} elseif ($body.PSObject.Properties.Name -contains 'value') {
    $notifications = @($body.value)
}
if (-not $notifications -or $notifications.Count -eq 0) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::OK })
    return
}

if ($expectedClientState -and $notifications[0].clientState -ne $expectedClientState) {
    Write-Warning "[GraphNotificationReceiver] clientState mismatch — Request ignoriert."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::Unauthorized })
    return
}

foreach ($n in $notifications) {
    $msg = @{
        source         = 'graph'
        siteUrl        = $env:SiteUrl
        resource       = $n.resource          # z.B. "drives/<id>/root"
        changeType     = $n.changeType
        subscriptionId = $n.subscriptionId
        receivedAt     = (Get-Date).ToUniversalTime().ToString('o')
    } | ConvertTo-Json -Compress
    Push-OutputBinding -Name OutputQueueItem -Value $msg
    Write-Information "[GraphNotificationReceiver] Queue-Message fuer $($n.resource) erstellt."
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = 'Accepted'
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
