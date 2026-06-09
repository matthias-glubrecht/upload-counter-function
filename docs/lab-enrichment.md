# Lab — Enrichment-Erweiterung (Live-Coding)

> Diese Vorlage gehört zu **Modul 5** des Tagesworkshops. Sie ist als **Live-Coding-Skript für die Trainer:in** geschrieben — die fertige Lösung steht am Ende als Fallback („wenn die Zeit knapp wird" oder „wenn live etwas hängt").

## Lernziel & Use-Case-Brücke

**Was die Teilnehmer:innen mitnehmen:**
- Eine Function kann nicht nur SP schreiben, sondern auch **externe Daten lesen** und anreichern.
- Application-Permissions auf einer Managed Identity stapeln sich problemlos: zu `Sites.Selected` (für SP) kommt `User.Read.All` (für Graph-Userdaten) — beide auf demselben MI-Principal, beide via `New-MgServicePrincipalAppRoleAssignment`.
- Microsoft Graph für REST-Erfahrene ist nichts Mystisches: Bearer-Token rein, OData raus.

**Use-Case-Brücke zum echten Kunden-Szenario:**
Der ursprünglich angefragte Use-Case war „Function fragt Kostenstelle aus SAP ab und schreibt sie in SP". Wir tauschen in dieser Übung „SAP-Kostenstelle" gegen **„Entra-ID-Abteilung des Uploaders"** aus, weil:

- exakt dieselbe Architektur (event-getriggert → externer Lookup → SP-Anreicherung),
- ohne neue Infrastruktur (Entra ID ist schon da, MI ist schon da),
- mit einer Authentifizierung, die die Teilnehmer:innen gerade gelernt haben.

**Im Workshop:** Diese Brücke explizit aussprechen — *„Tauscht in eurem Kopf jetzt `User.Read.All` gegen einen API-Management-Endpoint mit Client-Credentials-Flow gegen SAP. Tauscht `GET /users/{upn}` gegen `GET /api/v1/employees/{upn}`. Der gesamte Rest des Codes ändert sich nicht."*

## Voraussetzungen

- Counter-Sample ist deployed und funktioniert (Modul 3+4 abgeschlossen). Upload triggert sichtbar einen Counter-Increment.
- App Insights ist verbunden und zeigt Logs.
- Im Test-Tenant haben die Test-User:innen eine gefüllte Eigenschaft `department` (in den meisten Workshop-Tenants standardmässig leer — vor dem Workshop einmal prüfen!). Falls leer → im Entra-ID-Portal kurz für die Demo-User:innen setzen (*Users → User → Edit properties → Job info → Department*).

## Geschätzte Zeit: 45 min

| Phase | Dauer | Inhalt |
|---|---|---|
| 1 | 5 min | Spalte `Department` zur Library hinzufügen |
| 2 | 10 min | Graph-Permission `User.Read.All` auf MI granten |
| 3 | 5 min | Graph-Crashkurs für REST-Erfahrene |
| 4 | 20 min | Worker-Code erweitern (live coden) |
| 5 | 5 min | Verifikation + Diskussion „Was wäre mit SAP?" |

---

## Phase 1 — Spalte `Department` zur Library

**Erzähl-Linie:** „Damit wir die Abteilung schreiben können, brauchen wir erstmal ein Feld dafür. Im echten Leben kommt das mit ins Provisioning-Template — heute machen wir's für die Sichtbarkeit im Portal."

**Schritte (Portal-Variante, sichtbar für alle):**

1. SharePoint-Site → `WorkshopUploads` → *+ Spalte hinzufügen* → **Single line of text**.
2. **Name:** `Department`, **Beschreibung:** „Abteilung des Uploaders, automatisch aus Entra ID gesetzt".
3. *Speichern*.

**Trainer-Tipp:** Während die Teilnehmer:innen klicken, kurz im Browser den Entra-ID-User aufrufen und auf die `Department`-Eigenschaft zeigen — *„genau das holen wir gleich raus."*

> **Alternative — Code:** Wer das Provisioning-Template synchron halten will, fügt unten gezeigten `<Field>`-Block in `provisioning/site-template.xml` ein. Im Workshop normalerweise zu viel Reibung; nur für Repo-Sauberkeit am Ende relevant.
>
> ```xml
> <Field
>     ID="{B6F8B6B0-3F5E-4C2C-8E7F-1B0E2C8A8F21}"
>     Name="Department"
>     DisplayName="Abteilung"
>     Type="Text"
>     MaxLength="100"
>     Required="FALSE"
>     Group="Workshop" />
> ```
> Im `<pnp:ListInstance>` der Library als zusätzliches `<pnp:Fields>`-Element ergänzen (das `ListInstance` für die Library hat aktuell noch keinen — also komplett neu anlegen).

---

## Phase 2 — Graph-Permission `User.Read.All` auf die MI granten

**Erzähl-Linie:** „Ihr habt vorhin gesehen, wie `Sites.Selected` auf die MI gemappt wird. Genau dieselbe Mechanik nochmal — andere AppRole, dieselbe API. Das ist der Punkt: Application-Permissions sind ein **Komposit-Modell**, ihr stapelt einfach drauf, was die App tun können soll."

**Schritte:**

1. PowerShell-Session mit dem Trainer-Account öffnen, der vorhin schon `Connect-MgGraph` für `grant-sites-selected.ps1` verwendet hat.
2. Den folgenden Block **live tippen** (nicht aus dem Repo kopieren — das ist der pädagogische Wert):

   ```powershell
   # Variablen — passen die Teilnehmer:innen an ihren Tenant an:
   $FunctionAppName = 'func-wsupload'
   $ResourceGroup   = 'rg-workshop'

   # 1. MI-Principal-ID holen (wie schon bei Sites.Selected):
   $mi = az functionapp identity show `
           --name $FunctionAppName --resource-group $ResourceGroup `
           | ConvertFrom-Json
   $miPrincipalId = $mi.principalId

   # 2. Mit Graph verbinden:
   Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All' -NoWelcome

   # 3. Microsoft-Graph-Service-Principal holen (App ID ist konstant):
   $graphSp = Get-MgServicePrincipal `
                -Filter "appId eq '00000003-0000-0000-c000-000000000000'"

   # 4. Die richtige AppRole rausfischen — wir wollen User.Read.All:
   $role = $graphSp.AppRoles | Where-Object {
       $_.Value -eq 'User.Read.All' -and
       $_.AllowedMemberTypes -contains 'Application'
   }
   $role.Description   # zeigen: "Allows the app to read user profiles..."

   # 5. AppRole-Assignment auf die MI setzen:
   New-MgServicePrincipalAppRoleAssignment `
       -ServicePrincipalId $miPrincipalId `
       -PrincipalId        $miPrincipalId `
       -ResourceId         $graphSp.Id `
       -AppRoleId          $role.Id
   ```

3. **Verifizieren:** Im Entra-ID-Portal → *Enterprise applications* → Filter „Managed Identity" → die MI suchen → *Permissions*. Dort tauchen jetzt **zwei** App-Permissions auf: `Sites.Selected` und `User.Read.All`.

**Diskussion an dieser Stelle (3 min):**
- *„Warum `User.Read.All` und nicht `User.Read.Basic.All`?"* — Letzteres würde reichen, weil `department` zu den Basic-Properties zählt. Zeigt: **Least Privilege** ist auch innerhalb von Graph-Permissions noch ein Spektrum.
- *„Warum kein Admin-Consent-Dialog?"* — Application-Permissions auf MIs werden **direkt** als AppRole-Assignment gesetzt; es gibt keinen Login-Flow, also nichts zum „Zustimmen". Der `New-MgServicePrincipalAppRoleAssignment` ist effektiv das Admin-Consent.

> **Optional — als wiederverwendbares Skript:** Wer das aus dem Live-Coding mitnehmen will, packt es als `infra/grant-graph-permission.ps1` mit Parameter `-PermissionName` (Default: `User.Read.All`) ein. Im Workshop bewusst weggelassen, damit niemand das Skript-Copy-Paste statt Verstehens macht.

---

## Phase 3 — Graph-Crashkurs für REST-Erfahrene

**Erzähl-Linie:** „Bevor wir den Worker erweitern, einmal drei Minuten Graph für REST-Erfahrene. Ihr werdet euch zuhause denken: *„Ach, das ist ja alles, was Graph ist?"*"

**Live im Graph Explorer** (https://developer.microsoft.com/graph/graph-explorer):

1. Einloggen mit dem Trainer-Account.
2. `GET https://graph.microsoft.com/v1.0/me` → zeigen, was rauskommt.
3. `GET https://graph.microsoft.com/v1.0/me?$select=displayName,department,jobTitle` → OData-Projection wie aus SP-REST bekannt.
4. `GET https://graph.microsoft.com/v1.0/users/<UPN-eines-Teilnehmers>?$select=displayName,department` → genau die Form, die wir gleich aus dem Worker callen.

**Pro Schritt eine Erklärzeile:**
- Endpunkt-Schema: `/v1.0/<entity>/<id>` — stabil, GA. `/beta/` wäre die Vorab-Version.
- `$select`, `$filter`, `$expand`, `$top` — OData-Standard, wie SP-REST.
- Throttling: 429 + `Retry-After`-Header. In PowerShell normalerweise transparent über das HTTP-Modul gehandled.
- Permissions: **Application** (App im eigenen Namen, kein User) vs. **Delegated** (im Namen eines Users). Wir nutzen ausschliesslich Application.

---

## Phase 4 — Worker erweitern (Live Coding)

**Zieldatei:** [`src/functions/ProcessUpload/run.ps1`](../src/functions/ProcessUpload/run.ps1)

**Erzähl-Linie:** „Jetzt das Kernstück. Wir bauen genau drei Sachen ein: Token holen, Graph-Call, SP-Update."

### Schritt 4.1 — Helper für Graph-Token (3 min)

**Wo:** Idealerweise neue Datei `src/functions/Modules/GraphClient.psm1`. Im Live-Coding ggf. erst inline im Worker, am Ende refaktorieren.

```powershell
# Modules/GraphClient.psm1
function Get-GraphAccessToken {
    [CmdletBinding()]
    param()

    # Im Function-Host steht IDENTITY_ENDPOINT + IDENTITY_HEADER bereit
    # (anders als bei klassischen Azure-VMs, wo es 169.254.169.254 ist).
    $endpoint = $env:IDENTITY_ENDPOINT
    $header   = $env:IDENTITY_HEADER
    if (-not $endpoint -or -not $header) {
        throw "Keine Managed Identity verfuegbar (IDENTITY_ENDPOINT/IDENTITY_HEADER fehlen)."
    }

    $uri = "${endpoint}?api-version=2019-08-01&resource=https%3A%2F%2Fgraph.microsoft.com"
    $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers @{ 'X-IDENTITY-HEADER' = $header }
    return $resp.access_token
}

function Get-UserDepartment {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] [string] $UserPrincipalName,
        [Parameter(Mandatory)] [string] $AccessToken
    )

    $url = "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($UserPrincipalName))?`$select=department,displayName"
    try {
        $user = Invoke-RestMethod -Method Get -Uri $url `
                  -Headers @{ Authorization = "Bearer $AccessToken" } -ErrorAction Stop
        return $user.department    # kann $null sein, das ist OK
    } catch {
        Write-Warning "[Graph] User '$UserPrincipalName' nicht lesbar: $($_.Exception.Message)"
        return $null
    }
}

Export-ModuleMember -Function Get-GraphAccessToken, Get-UserDepartment
```

**Trainer-Hinweis (kurz erwähnen):**
- *Im Function-Host nicht `169.254.169.254` verwenden!* Dort ist die MI-Endpoint-API via `IDENTITY_ENDPOINT`/`IDENTITY_HEADER` abstrahiert. Häufiger Stolperstein, weil viele Azure-Doku-Beispiele die VM-Variante zeigen.
- `[uri]::EscapeDataString($upn)` — UPNs können `+` und `'` enthalten, das muss URL-codiert werden, sonst gibt's 400er.
- `try/catch` und `return $null` — Defensive: ein User ohne Department-Eintrag darf den Upload-Counter nicht verhindern.

### Schritt 4.2 — Worker erweitern (15 min)

**Wo:** [`src/functions/ProcessUpload/run.ps1`](../src/functions/ProcessUpload/run.ps1), innerhalb der `foreach ($change in $changes)`-Schleife, nach dem `Update-UploadCounter`-Call, vor dem `ChangeToken merken`.

**Erst Token einmal pro Worker-Run holen (vor der Schleife):**

```powershell
# --- Graph-Token einmal pro Worker-Run holen ---------------------------------
$graphToken = $null
try {
    $graphToken = Get-GraphAccessToken
} catch {
    Write-Warning "[ProcessUpload] Graph-Token nicht verfuegbar — Enrichment uebersprungen: $($_.Exception.Message)"
}
```

**Dann pro Item innerhalb der Schleife — direkt nach `Update-UploadCounter`:**

```powershell
        # --- Enrichment: Abteilung aus Entra ID lesen und in SP schreiben ---
        if ($graphToken) {
            $department = Get-UserDepartment -UserPrincipalName $upn -AccessToken $graphToken
            if ($department) {
                try {
                    Set-PnPListItem -List $libraryName -Identity $itemId `
                                    -Values @{ Department = $department } `
                                    -UpdateType SystemUpdate -ErrorAction Stop | Out-Null
                    Write-Information "[ProcessUpload] Item $itemId: Department = '$department'"
                } catch {
                    Write-Warning "[ProcessUpload] Konnte Department auf Item $itemId nicht setzen: $($_.Exception.Message)"
                }
            } else {
                Write-Information "[ProcessUpload] Item $itemId: keine Department-Information fuer $upn — uebersprungen."
            }
        }
```

**An jeder Stelle 1-2 Sätze Begründung mitsprechen:**
- *„`SystemUpdate` statt normalem Update — sonst würde das `Modified`/`Editor`-Feld auf die Function-App-Identität gesetzt. Das wollen wir nicht, der Author bleibt der Mensch."*
- *„`if ($graphToken)` als äussere Klammer — wenn Graph kurzzeitig zickt, läuft der Counter trotzdem weiter. Enrichment ist *nice to have*, der Counter ist *must have*. Diese Reihenfolge ist eine Architektur-Entscheidung."*

### Schritt 4.3 — Deployen und testen (2 min)

```powershell
# Im Function-Projektordner:
func azure functionapp publish func-wsupload
```

Danach: Datei in `WorkshopUploads` hochladen → 30 Sekunden warten → Library-View neu laden → Spalte `Department` ist gefüllt.

**Parallel im zweiten Browser-Tab:** App Insights → *Transactions search* → die Operation aufrufen, dort sieht man jetzt **drei** Dependencies: zwei zu SharePoint (Counter + Item-Update) und eine zu Graph (`/users/{upn}`). Die ChangeToken-Persistenz taucht bewusst *nicht* als Dependency auf — sie läuft über das Blob-Binding des Hosts (`state/changetoken.txt`), nicht über getrackten Storage-Code im Worker.

---

## Phase 5 — Verifikation + Diskussion

**Kurze Verifikations-Checkliste mit den Teilnehmer:innen:**

- [ ] Counter geht weiter hoch (Regression-Check).
- [ ] Spalte `Department` ist beim neuen Item gefüllt.
- [ ] Im App Insights ist der Graph-Call als Dependency sichtbar (Latenz ~50–200 ms typisch).
- [ ] Bei einem User ohne `department` in Entra (zum Beispiel: einen Test-Account vorher leer lassen) erscheint die Warning im Log, der Counter erhöht sich aber trotzdem.

**Diskussions-Brücke zum echten Use-Case (5 min):**

1. Frage an die Runde: *„Was müsstet ihr ändern, wenn der Wert nicht aus Entra, sondern aus eurem SAP-System käme?"*
2. Mit den Teilnehmer:innen das Mapping bauen:
   - `IDENTITY_ENDPOINT` → bleibt (anderer `resource`-Parameter, z. B. `api://<sap-app-id>`).
   - `User.Read.All` → andere AppRole, an der **SAP-App-Registration** zugewiesen (nicht Graph).
   - `GET /v1.0/users/{upn}` → `GET https://sap-apim.notforsale.com/employees/{upn}`.
   - `$user.department` → `$response.costCenter`.
   - `Set-PnPListItem -Values @{ Department = ... }` → `@{ CostCenter = ... }`.
3. **Pointe:** Aus dem 35 Zeilen Enrichment-Code werden 35 Zeilen SAP-Enrichment-Code. Das Architektur-Pattern bleibt 1:1.

---

## Fallback — Wenn die Zeit knapp wird oder live etwas hängt

Wenn die Live-Coding-Session in der Praxis nicht klappt (Tenant nicht da, Modul-Auflösung hängt, Tippfehler-Kaskade), die Teilnehmer:innen einfach diese Datei aufrufen lassen und die fertige Lösung **gemeinsam lesen statt schreiben**. Das ist immer noch ein wertvolles Modul-5-Erlebnis: man hat die Mechanik gesehen und versteht die Brücke zum SAP-Szenario.

## Was im Repo noch fehlt (für vollständige Produktiv-Sample-Version)

Dies sind die offenen Punkte, falls du das Enrichment-Sample dauerhaft im Repo verankern willst, nicht nur als Live-Coding-Vorlage:

1. `provisioning/site-template.xml` um das `Department`-Field auf der Library erweitern (XML-Snippet siehe Phase 1).
2. `infra/grant-graph-permission.ps1` als wiederverwendbares Skript für die AppRole-Vergabe (Code siehe Phase 2).
3. `src/functions/Modules/GraphClient.psm1` als neues Helper-Modul (Code siehe Phase 4.1).
4. `src/functions/ProcessUpload/run.ps1` mit den beiden Code-Blöcken aus Phase 4.2.
5. README/Lab-Anleitung um den Enrichment-Schritt ergänzen.

Gib im Workshop-Repo bescheid, wenn du das gebaut haben willst — die Bausteine sind oben alle vorhanden, müssten nur committet werden.
