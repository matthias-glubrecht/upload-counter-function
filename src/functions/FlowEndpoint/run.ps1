# FlowEndpoint/run.ps1
# ====================
# HTTP-Trigger fuer Power-Automate-Flows.
#
# Im Gegensatz zu Webhook/Graph kennt der Flow den Uploader bereits
# (Trigger "When a file is created — properties only" liefert das Author-Feld
# direkt mit). Daher kein ChangeLog-Roundtrip noetig — das macht diese Variante
# zur einfachsten von den dreien.
#
# Erwartete JSON-Payload (POST Body):
#   {
#     "userUpn":         "alice@notforsale.com",   (Pflicht)
#     "userDisplayName": "Alice Adams",          (optional, Anzeige)
#     "uploadTime":      "2026-05-08T12:34:56Z"  (optional, Default = jetzt)
#   }
#
# Authentifizierung: Function-Key (siehe authLevel: "function" in function.json).
# Im Power-Automate-Flow wird der Function-Key als Querystring "?code=..." gesendet.

using namespace System.Net

param($Request, $TriggerMetadata)

# --- Payload validieren ------------------------------------------------------
$payload = $Request.Body
if ($payload -is [string]) {
    try { $payload = $payload | ConvertFrom-Json } catch {
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
            StatusCode = [HttpStatusCode]::BadRequest
            Body       = 'Invalid JSON.'
        })
        return
    }
}

if (-not $payload -or -not $payload.userUpn) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::BadRequest
        Body       = "Pflichtfeld 'userUpn' fehlt."
    })
    return
}

$siteUrl         = $env:SiteUrl
$counterListName = $env:CounterListName

if (-not $siteUrl -or -not $counterListName) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::InternalServerError
        Body       = "App Settings 'SiteUrl' oder 'CounterListName' fehlen."
    })
    return
}

$uploadTime = (Get-Date).ToUniversalTime()
if ($payload.uploadTime) {
    try { $uploadTime = [DateTime]::Parse($payload.uploadTime).ToUniversalTime() } catch {}
}

# --- Counter aktualisieren ---------------------------------------------------
try {
    Connect-ToSharePoint -Url $siteUrl
    Update-UploadCounter -CounterListName $counterListName `
                         -UserUpn         $payload.userUpn `
                         -UserDisplayName ($payload.userDisplayName ?? '') `
                         -UploadTimestamp $uploadTime
}
catch {
    Write-Error "[FlowEndpoint] Update fehlgeschlagen: $($_.Exception.Message)"
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::InternalServerError
        Body       = "Update fehlgeschlagen: $($_.Exception.Message)"
    })
    return
}
finally {
    Disconnect-FromSharePoint
}

Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = @{ ok = $true; user = $payload.userUpn } | ConvertTo-Json
    Headers    = @{ 'Content-Type' = 'application/json' }
})
