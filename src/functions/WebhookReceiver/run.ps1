# WebhookReceiver/run.ps1
# =======================
# HTTP-Trigger fuer SharePoint-Webhook-Notifications.
#
# Zwei Verantwortlichkeiten:
#   1. Validation-Handshake: Beim Registrieren ruft SharePoint die URL einmal mit
#      dem Querystring-Parameter "validationtoken" auf. Wir muessen diesen Wert
#      innerhalb von 5 Sekunden als text/plain zurueckgeben — sonst wird die
#      Subscription nicht akzeptiert.
#
#   2. Notification-Empfang: Bei jeder Aenderung in der Library bekommen wir
#      einen JSON-POST (kein Wer/Was, nur eine Subscription-Referenz und ein
#      ChangeToken-Hinweis). Wir verifizieren den clientState (Shared Secret),
#      legen die Notification in die Queue und antworten 200 OK.
#
# Wichtig: Hier wird NICHT mit SharePoint kommuniziert — das wuerde die 5s reissen.

using namespace System.Net

param($Request, $TriggerMetadata)

# --- 1. Validation-Handshake -------------------------------------------------
$validationToken = $Request.Query['validationtoken']
if ($validationToken) {
    Write-Information "[WebhookReceiver] Validation-Handshake erkannt."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::OK
        Body       = $validationToken
        Headers    = @{ 'Content-Type' = 'text/plain' }
    })
    return
}

# --- 2. Notification-Verarbeitung --------------------------------------------
$expectedClientState = $env:WebhookClientState
$body                = $Request.Body

# $Request.Body ist je nach Worker entweder string oder Hashtable.
if ($body -is [string]) {
    try { $body = $body | ConvertFrom-Json } catch {
        Write-Warning "[WebhookReceiver] JSON-Parse fehlgeschlagen."
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::BadRequest })
        return
    }
}

# 'value' kann je nach Worker als Hashtable-Key oder PSObject-Property kommen.
$notifications = @()
if ($body -is [System.Collections.IDictionary]) {
    if ($body.Contains('value')) { $notifications = @($body['value']) }
} elseif ($body.PSObject.Properties.Name -contains 'value') {
    $notifications = @($body.value)
}

if (-not $notifications -or $notifications.Count -eq 0) {
    Write-Warning "[WebhookReceiver] Leere Notification-Payload."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::OK })
    return
}

# clientState gegen App-Setting validieren — nur fuer den ersten Eintrag
# pruefen reicht (alle Eintraege gehoeren zur selben Subscription).
$firstClientState = $notifications[0].clientState
if ($expectedClientState -and $firstClientState -ne $expectedClientState) {
    Write-Warning "[WebhookReceiver] clientState mismatch — Request ignoriert."
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{ StatusCode = [HttpStatusCode]::Unauthorized })
    return
}

# --- 3. Pro Notification eine Queue-Message ----------------------------------
foreach ($n in $notifications) {
    $msg = @{
        source         = 'webhook'
        siteUrl        = $env:SiteUrl
        listId         = $n.resource          # SP liefert hier die Listen-ID
        subscriptionId = $n.subscriptionId
        receivedAt     = (Get-Date).ToUniversalTime().ToString('o')
    } | ConvertTo-Json -Compress
    Push-OutputBinding -Name OutputQueueItem -Value $msg
    Write-Information "[WebhookReceiver] Queue-Message fuer Liste $($n.resource) erstellt."
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = 'Accepted'
    Headers    = @{ 'Content-Type' = 'text/plain' }
})
