"""
build-slides.py
===============
Reproduzierbarer Generator für docs/slides.pptx.

Erzeugt aus dem hier eingebetteten Slide-Skript ein Workshop-Deck.
Das Deck ist bewusst sparsam (kein Branding, keine Bilder) — die
Trainer:innen sollen darüber schreiben können.

Voraussetzungen:
    pip install python-pptx

Aufruf:
    python build-slides.py
        -> erzeugt docs/slides.pptx im selben Verzeichnis
    python build-slides.py --output slides.new.pptx
        -> erzeugt eine alternative Datei (nützlich, wenn slides.pptx in
           PowerPoint geöffnet und damit gesperrt ist)
"""

import argparse
import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------------------------------------------------------------------------
# Slide-Definitionen
# ---------------------------------------------------------------------------
# Pro Folie ein Dict mit:
#   title   — Überschrift (bzw. Haupttitel bei Folie 1)
#   bullets — Body-Zeilen (oder Subtitle-Zeilen bei Folie 1)
#   notes   — Speaker Notes für den Trainer (Stichpunkte, keine Fließtexte).
#             Sprachregelung aus docs/_internal/trainer-notes.md eingearbeitet.
SLIDES = [
    # 1. Title-Slide
    {
        "title": "Developer Workshop: Azure & Microsoft 365",
        "bullets": [
            "Code, Identität, Berechtigungen",
            "Eigenen Code in Azure ausführen, der Zugriff auf M365 braucht",
            "App-Registration vs. Managed Identity · OAuth-Token · SharePoint-Zugriff",
            "Durchgehendes Beispiel: eine Upload-Counter-Function",
        ],
        "notes": [
            "Begrüßung, kurze Vorstellungsrunde — Hintergrund jedes Teilnehmers (SP-Version, Cloud-Erfahrung).",
            "Worum es WIRKLICH geht: Ihr sollt lernen, eigenen Code in Azure auszuführen, der bestimmte Berechtigungen braucht — und wie ihr dabei vorgeht. Das ist die transferierbare Kern-Kompetenz, nicht ein einzelnes Sample.",
            "Die drei roten Fäden: (1) Welche Identität führt meinen Code aus — App-Registration mit Secret/Zertifikat oder Managed Identity? (2) Wie kommt mein Code an ein OAuth-Token und wo kommt das her? (3) Wie greife ich damit least-privilege auf SharePoint Online zu?",
            "Tagesablauf: 5 Module Vormittag (Theorie + Demo), 3 Module Nachmittag (Hands-On).",
            "Erwartungssetzung: Kein Production-Code, sondern Denkmuster-Übersetzung on-prem -> Cloud.",
            "Das Upload-Counter-Sample ist unser durchgehendes Beispiel — konkret genug zum Anfassen, aber die Muster (Identität, Token, Permissions) gelten für JEDEN Azure-Code, der auf M365 zugreift.",
            "PnP.PowerShell-Brücke betonen: Werkzeug bleibt, Kontext ändert sich.",
        ],
    },

    # 2. Was ihr mitnehmt (Lernziele)
    {
        "title": "Was ihr mitnehmt",
        "bullets": [
            "Eigenen Code in Azure ausführen, der Berechtigungen braucht — der Standard-Weg",
            "Identität wählen: App-Registration (Secret/Zertifikat) vs. Managed Identity",
            "Verstehen, wie euer Code an ein OAuth-Token kommt und wo es herkommt",
            "Least-Privilege-Zugriff auf SharePoint Online (Sites.Selected statt FullControl)",
            "Einordnen, wo SPFx-Web-Parts ihre Berechtigungen deklarieren",
            "Transferierbar auf JEDEN Azure-Workload mit M365-Zugriff — nicht nur unser Beispiel",
        ],
        "notes": [
            "Diese Folie setzt die Erwartung: Es geht um übertragbare Muster, nicht um ein einzelnes Sample. Wer das hier verstanden hat, kann danach jeden eigenen Azure-Code bauen, der auf M365 zugreift.",
            "Lernziel 1 — eigener Code in Azure: Der Normalfall, in den die Teilnehmer laufen werden — eine Function, ein Worker, ein Script in Azure, das 'irgendwas' in M365 tun soll und dafür Rechte braucht. Wir zeigen den sauberen Standard-Weg.",
            "Lernziel 2 — Identitätswahl: Die erste Architektur-Entscheidung. App-Registration mit Client-Secret/Zertifikat (überall nutzbar, aber Secret-Management) vs. Managed Identity (nur für Azure-gehostete Workloads, dafür kein Secret). Wir machen die Entscheidung explizit.",
            "Lernziel 3 — Token-Herkunft: Viele Devs behandeln OAuth-Token als Magie. Wir machen sichtbar, WO das Token herkommt (Token-Endpoint bzw. lokaler IMDS-Endpoint bei MI) und WAS drinsteht (JWT-Claims).",
            "Lernziel 4 — Least-Privilege auf SPO: Sites.Selected + site-spezifische Permission statt Sites.FullControl.All. Das ist das konkrete SharePoint-Online-Permission-Modell, das die meisten zum ersten Mal sehen.",
            "Lernziel 5 — SPFx-Einordnung: Wo deklariert ein SPFx-Web-Part eigentlich seine API-Berechtigungen? Antwort kommt später im Auth-Block — hier nur als Lernziel ankündigen, damit SPFx-Devs wissen, dass ihr Kontext vorkommt.",
            "Lernziel 6 — Transfer: Immer wieder betonen — das Upload-Counter-Beispiel ist Mittel zum Zweck. Die Muster gelten für Logic Apps, Worker, CI-Pipelines, andere Clouds.",
        ],
    },

    # 3. Unser Beispiel-Szenario
    {
        "title": "Unser Beispiel-Szenario",
        "bullets": [
            "Durchgehendes Beispiel: eine Upload-Counter-Function",
            "Datei-Upload in einer SP-Bibliothek",
            "→ Azure Function reagiert (3 Trigger-Varianten)",
            "→ Counter pro Uploader in einer SP-Liste",
            "Alles konfigurierbar (Library, Liste, Site via App Settings)",
            "Der Use-Case ist klein — die Muster dahinter sind universell",
        ],
        "notes": [
            "WICHTIG zur Rahmung: Das hier ist UNSER konkretes Beispiel, an dem wir die Muster zeigen — nicht der Star der Show. Der Star sind Identität, Token und Permissions.",
            "Szenario malen: Datei in 'WorkshopUploads' -> Function reagiert -> SP-Liste 'UploadCounters' wird inkrementiert.",
            "Warum dieses Szenario? Es ist klein genug, um in einem Tag durchzuspielen, braucht aber GENAU die Bausteine, um die es geht: eine Identität für den Code, ein Token, einen least-privilege-Zugriff auf SharePoint.",
            "3 Trigger-Varianten = derselbe Use-Case aus 3 Welten.",
            "Library / Liste / Site sind App Settings — Variabilität zum Selbstausprobieren.",
            "Transfer-Satz: 'Tauscht in Gedanken den Upload-Counter gegen euren echten Use-Case aus — das Auth- und Permission-Gerüst bleibt identisch.'",
        ],
    },

    # 3. IaaS / PaaS / SaaS (Glossar-Block)
    {
        "title": "IaaS / PaaS / SaaS — wo läuft was?",
        "bullets": [
            "IaaS: 'gib mir eine VM' — du verwaltest OS, Patches, Runtime, App",
            "PaaS: 'gib mir eine App-Plattform' — Azure verwaltet OS+Runtime, du nur App",
            "SaaS: 'gib mir die App' — Azure verwaltet alles, du nur Konfiguration + Daten",
            "Beispiele: VM (IaaS) · Azure Function (PaaS) · SharePoint Online (SaaS)",
            "Unser Workshop: Function App = PaaS. Wir liefern Code, Microsoft den Rest",
            "On-Prem-Brücke: SP-on-prem ist 'IaaS-mäßig' (eigene Server) — SP Online ist SaaS",
        ],
        "notes": [
            "Mentale Verortung — wer aus on-prem kommt, denkt oft noch im IaaS-Modell ('ich brauch eine VM').",
            "PaaS-Trick: weniger Kontrolle = weniger Verantwortung. Patches, OS-Updates, Runtime-Versionen — alles Microsofts Job.",
            "Function App ist PaaS+: noch mehr abstrahiert, auch das App-Hosting wird automatisch skaliert.",
            "On-Prem-Brücke: 'Was ihr 10 Jahre selbst gepflegt habt (SP-Farm) läuft jetzt als SaaS (SP Online) — die Function ist PaaS dazwischen.'",
            "FAUSTREGEL: 'So weit oben im Stack wie möglich.' Nur runter zur IaaS, wenn PaaS nicht reicht (z.B. spezielle Network-Anforderungen).",
        ],
    },

    # 4. Serverless / FaaS (Glossar-Block)
    {
        "title": "Serverless / FaaS — was ist das Zauberwort?",
        "bullets": [
            "'Serverless' = Marketing-Begriff. Natürlich sind Server da, man sieht sie nur nicht.",
            "Genauer technischer Begriff: FaaS (Function-as-a-Service)",
            "Eine Spielart von PaaS mit drei Zusatzmerkmalen:",
            "   → Pay-per-Execution (nicht pay-per-Hosting-Stunde)",
            "   → Auto-Scale von 0 bis n Instanzen, ohne Konfiguration",
            "   → Kein dauerhaft laufender Prozess zwischen Requests (Cold-Start als Folge)",
            "Azure-Beispiele: Azure Functions (Consumption/Flex), Logic Apps, Event Grid",
            "Nicht serverless: App Service in Premium-Plan, Container Apps mit minReplicas>0",
            "Unser Sample = serverless (Flex Consumption Plan, scale-to-zero)",
        ],
        "notes": [
            "WICHTIGE FOLIE — den Begriff bringen die Teilnehmer 100% mit. 'Cloud heißt doch serverless, oder?' — diese Folie räumt mit der Marketing-Begriffsnebel auf. 5-7 Minuten einplanen.",
            "Die ehrliche Definition zuerst: 'Serverless' bedeutet NICHT, dass es keine Server gibt. Es bedeutet, dass IHR euch nicht um den Server kümmert. Hinter den Kulissen laufen sehr wohl Linux- oder Windows-VMs, in denen euer Code in Containern landet — aber Provisioning, Patching, Skalierung, Hardware-Lifecycle macht der Cloud-Anbieter komplett für euch. Ihr seht den Server NIE, könnt euch nicht draufschalten, könnt OS-Updates nicht steuern. Genau das ist der Punkt.",
            "FaaS — der präzisere Begriff: 'Function-as-a-Service'. Im akademischen/technischen Kontext meint man das, wenn man 'serverless' sagt. Drei Definitions-Merkmale, die zusammen FaaS ausmachen:",
            "1. PAY-PER-EXECUTION: Ihr zahlt pro Function-Aufruf (millisekunden-genau) plus Memory-Verbrauch — nicht pro Stunde, dass die Plattform 'läuft'. Ein Cron-Trigger, der alle 24h einmal feuert und 200ms läuft, kostet im Monat keine 5 Cent. Vergleicht das mit einer 24/7-laufenden VM. Genau das ist der Cost-Killer für event-getriebene Workloads.",
            "2. AUTO-SCALE 0 BIS n: Die Plattform startet automatisch neue Instanzen, wenn die Last steigt, und fährt sie wieder runter, wenn die Last weg ist. Bei Flex Consumption skaliert das bis ~1000 Instanzen pro Function App. Ihr konfiguriert keine 'minReplicas=2' oder 'autoscale-rules' — die Plattform macht das. Und ganz wichtig: scale-to-zero. Wenn 10 Minuten nichts kommt, läuft KEINE Instanz mehr, ihr zahlt nichts.",
            "3. KEIN DAUER-PROZESS: Zwischen zwei Function-Aufrufen gibt es keinen garantiert laufenden Prozess. Eure Function startet bei Aufruf, läuft, beendet sich (oder bleibt eine Weile 'warm' für Folge-Aufrufe — aber ohne Garantie). Konsequenz: COLD-START. Wenn lange nichts kam, dauert der nächste Aufruf länger, weil Container neu starten, Runtime laden, Code initialisieren muss. Bei PowerShell-Functions besonders spürbar (5-15s Cold-Start vs <1s Warm). Genau dafür gibt es Always-Ready-Instanzen — kommt im Cold-Start-Glossar.",
            "Abgrenzung zu 'normalem' PaaS: Klassischer App Service (Premium-Plan) ist PaaS, aber NICHT serverless — ihr bucht eine feste VM-Instanz, die 24/7 läuft, zahlt pro Stunde, könnt manuell oder per Regel skalieren. Container Apps mit minReplicas>0 ist KaaS-light, auch nicht serverless. AKS ist erst recht nicht serverless. Die Grenze: Wenn ihr 'Anzahl Instanzen' oder 'Hosting-Plan-Größe' konfiguriert → nicht serverless.",
            "Andere Cloud-Anbieter: Das Konzept gibt's überall — AWS Lambda, Google Cloud Functions, Cloudflare Workers. Alle nach gleichem Muster (event-getriggert, pay-per-execution, scale-to-zero). Code-Portabilität meist beschränkt (Trigger-APIs unterschiedlich), Konzept-Portabilität sehr hoch.",
            "FaaS != serverless im breiten Sinne: 'Serverless' wird mittlerweile auch für DBs (Cosmos DB serverless, Aurora Serverless) und Container (Container Apps consumption) verwendet — gemeint ist immer das gleiche Versprechen: scale-to-zero, pay-per-use, keine Infrastruktur-Sorgen. Bei strikter Sprache ist FaaS die Untermenge von serverless, in der euer Code als kleine Function läuft.",
            "Unser Workshop-Beispiel: Wir nutzen Azure Functions im FLEX CONSUMPTION Plan — das ist 100% serverless im engsten Sinne. Pay-per-execution, scale-to-zero, kein Hosting-Plan-Idle-Cost. Plus: 1 Always-Ready-Instanz (kommt im Cold-Start-Glossar) → wir bekommen Warm-Start für die HTTP-Function und behalten Cost-Vorteil für Queue/Timer.",
            "TRAINER-WARNUNG vor Übersimplifizierung: 'Serverless' verleitet Devs zu Annahmen wie 'dann brauche ich kein Monitoring' oder 'dann gibt's keine Limits'. Falsch — gerade weil ihr die Infrastruktur nicht seht, braucht ihr GUTES Monitoring (Application Insights, kommt später). Limits gibt's auch: Max-Execution-Time (10min Consumption, länger Flex), Memory-Limit pro Instanz, Storage-IOPS-Limit für /tmp, etc.",
            "On-Prem-Brücke: 'Auf eurem alten SP-Server lief der IIS-Worker-Process 24/7, hat Speicher gehalten, ist nicht runtergefahren. Serverless dreht das um — der Worker startet erst, wenn was zu tun ist, und beendet sich danach. Anderer Mental-Model: euer Code ist nicht mehr ein 'laufender Server', sondern ein 'Event-Handler, der aufwacht'.'",
            "Brücke zur nächsten Folie: 'Genau diese Function-as-a-Service-Idee bauen wir jetzt aus — was ist die Function App, was ist eine Function darin, wie hängt das alles zusammen.'",
        ],
    },

    # 5. Azure-Hierarchie (Glossar-Block)
    {
        "title": "Azure-Hierarchie — wo lebt was?",
        "bullets": [
            "Tenant — eure M365-Welt (eindeutig per Domain, z.B. contoso.onmicrosoft.com)",
            "   → Subscription — Abrechnungs-Einheit + Quota-Grenze (mehrere pro Tenant möglich)",
            "   → Resource Group — Lebenszyklus-Container (löschen = alles drin löschen)",
            "   → Resource — Function App, Storage Account, Identity, ...",
            "On-Prem-Brücke: SP-Farm > WebApp > SiteCollection > Site — gleiche Container-Logik",
            "CLI: az account show  ·  az group create -n rg-uc -l westeurope  ·  az resource list -g rg-uc",
        ],
        "notes": [
            "WICHTIGSTE Hierarchie-Folie — wer die Ebenen nicht sortiert, verläuft sich später.",
            "Tenant ≠ Subscription: ein Tenant kann viele Subscriptions haben (Dev/Test/Prod, Kostenstellen).",
            "Resource Group ist die zentrale Verwaltungs-Einheit: RBAC, Tags, Kosten-Reports, Lifecycle.",
            "FAUSTREGEL: Eine RG pro Lebenszyklus-Einheit. Unser Workshop = EINE RG für alles.",
            "Region (westeurope) hängt an der RG, kann aber pro Resource überschrieben werden.",
        ],
    },

    # 6. Entra ID & App-Registration (Glossar-Block)
    {
        "title": "Entra ID & App-Registration — Identity-Layer",
        "bullets": [
            "Entra ID (früher Azure AD) = der Identity-Provider für M365 + Azure",
            "Verwaltet: User, Gruppen, Apps, Permissions, Tokens",
            "App-Registration = 'eine App existiert' — bekommt ClientId + (Secret/Cert ODER MI)",
            "Bekommt Permissions zugewiesen: App-Permission ODER Delegated",
            "On-Prem-Brücke: AppRegNew.aspx + AppInv.aspx + ACS = das alte PHA-Modell",
            "CLI: az ad app create  ·  az ad sp list --filter \"displayName eq 'func-uc'\"",
        ],
        "notes": [
            "PHA-BRÜCKE: 'Wer früher in AppRegNew.aspx eine ClientId beantragt hat — das war im Prinzip eine App-Registration. Entra ID macht dasselbe, nur tenant-übergreifend und mit modernem OAuth2.'",
            "Entra ID ist KEIN Domain Controller — kann kein Kerberos, kein NTLM. Pure SAML/OAuth2/OIDC.",
            "Synchronisation on-prem AD ↔ Entra ID: via Entra Connect (Service auf einem DC).",
            "App-Permission vs Delegated kommt auf der nächsten Folien sauberer rein.",
            "WICHTIG: 'App Registration' und 'Enterprise Application' sind im Portal zwei Seiten DERSELBEN Sache — die App-Reg ist die 'Vorlage', die EA ist die 'Instanz' (Service Principal) im Tenant.",
        ],
    },

    # 7. Service Principal vs. Managed Identity (Glossar-Block)
    {
        "title": "Service Principal vs. Managed Identity",
        "bullets": [
            "Service Principal (SP) = 'eine App handelt im Namen ihrer selbst' in einem Tenant",
            "Jede App-Registration → bekommt einen SP pro Tenant, wo sie consent erhält",
            "Klassisch: ClientId + Secret/Certificate als Anmelde-Daten",
            "Managed Identity = ein SP, dessen Credentials Azure verwaltet (kein Secret)",
            "System-Assigned: lebt+stirbt mit der Resource — unsere Function App nutzt das",
            "User-Assigned: eigene Resource, mehreren Apps zuweisbar",
            "Merksatz: 'MI ist eine spezielle Sorte SP — eine ohne Secret-Wartung'",
        ],
        "notes": [
            "Häufige Verwechslung: 'Service Principal' und 'Managed Identity' sind keine Gegensätze — MI ist ein TYP von SP.",
            "System-Assigned: einfacher, automatisches Cleanup beim Löschen der Function App. Default für 99% der Fälle.",
            "User-Assigned: brauchst du, wenn mehrere Apps DIESELBE Identity teilen sollen (z.B. mehrere Functions, eine MI).",
            "Wer 'Service Principal' liest, soll an 'App-Identity' denken — der Begriff 'Principal' kommt aus Kerberos (Principals haben Tickets).",
            "Beispiel-CLI: 'az functionapp identity assign -g rg-uc -n func-uc' aktiviert System-Assigned MI.",
        ],
    },

    # 8. Azure RBAC vs. Microsoft Graph App-Permissions (Glossar-Block)
    {
        "title": "Azure RBAC vs. Microsoft Graph App-Permissions",
        "bullets": [
            "ZWEI verschiedene Permission-Modelle, oft verwechselt:",
            "Azure RBAC: 'wer darf was auf AZURE-Ressourcen?' (Function App, Storage, RG)",
            "   → Rollen: Reader, Contributor, Owner, Storage Blob Data Contributor, ...",
            "Graph App-Permissions: 'wer darf was auf M365-DATEN?' (Sites, Mails, Files)",
            "   → Permissions: Sites.Selected, Sites.Read.All, Mail.Send, ...",
            "Unser Workshop nutzt BEIDE: RBAC für Storage-Zugriff, Graph für SharePoint",
            "Vergeben über: RBAC=az-CLI/Portal · Graph=Entra-Portal + Site-Permission-Call",
        ],
        "notes": [
            "Trennung: RBAC steuert AZURE-Ressourcen (Sub/RG/Resource-Ebene), Graph App-Permissions steuern M365-DATEN.",
            "Beispiel: Function braucht (a) RBAC 'Storage Queue Data Contributor' auf den Storage Account UND (b) Graph 'Sites.Selected' + Site-Permission write auf die SharePoint-Site.",
            "RBAC ist Azure-internes Modell — sichtbar im IAM-Blade jeder Resource.",
            "Graph App-Permissions sind im Entra-ID-Portal sichtbar. Consent ist Tenant-Admin-Job (für App-Permissions, anders als Delegated).",
            "Auditor-Falle: Wer nur RBAC anschaut, sieht die SharePoint-Permissions nicht. Beide getrennt prüfen.",
        ],
    },

    # 9. OAuth2 / JWT Bearer Token (Glossar-Block)
    {
        "title": "OAuth2 / JWT Bearer Token — Basics",
        "bullets": [
            "OAuth2 = der Standard für 'App holt Token, App benutzt Token gegen API'",
            "JWT = das Token-Format (JSON Web Token, signiert, ablesbar, Base64-codiert)",
            "Flow: App → Token-Endpoint → JWT → HTTP-Header 'Authorization: Bearer eyJ...'",
            "Wichtige Claims: aud (für welche API?), exp (wann läuft es ab?), roles (was darf es?)",
            "Lebensdauer typisch: ~1 Stunde, Refresh über erneuten Token-Call",
            "On-Prem-Brücke: wie Kerberos-Ticket, nur über HTTPS statt eigenes Protokoll",
            "Decoder: jwt.ms — Token reinpasten, Claims sehen (NICHT für Production-Tokens!)",
        ],
        "notes": [
            "Konzept kommt beim Token-Bezug-Block wieder — hier nur Grundlagen.",
            "Bearer = 'wer das Token in der Hand hält, darf'. KEINE zusätzliche Identitätsprüfung beim API-Call.",
            "Daher: Tokens NIEMALS in Logs/Mails, immer HTTPS, kurze Lifetimes.",
            "aud-Claim ist die wichtigste Schutz-Eigenschaft: Token für Graph funktioniert NICHT gegen SP-API.",
            "Demo-Tipp: 1x in der Enrichment-Übung Token-String aus IDENTITY_ENDPOINT extrahieren und auf jwt.ms anschauen — eindrucksvoll.",
        ],
    },

    # 10. Storage Account (Glossar-Block)
    {
        "title": "Storage Account — viele Dienste in einem Konto",
        "bullets": [
            "EINE Azure-Ressource, VIER Sub-Dienste:",
            "   → Blob   (Files, große Objekte)",
            "   → Queue  (FIFO-Nachrichten, ≤ 64 KB)",
            "   → Table  (NoSQL Key/Value-Store, schema-less)",
            "   → File   (SMB-Share, hier nicht genutzt)",
            "Wir nutzen: Queue 'upload-events' (Entkopplung) + Table 'WebhookState' (ChangeToken)",
            "On-Prem-Brücke: wie SQL-Tabelle + MSMQ-Queue + File-Share in einer Ressource",
            "CLI: az storage account create -n stuploadcounter -g rg-uc --sku Standard_LRS",
        ],
        "notes": [
            "Ein Storage Account ist ein 'Multi-Dienst-Container' — viele unterlaufen damit, dass sie nicht wissen, dass Queue und Table im selben Account sitzen.",
            "Globaler Namespace! Der Name muss tenant-übergreifend einmalig sein → 3-24 Kleinbuchstaben+Zahlen, keine Sonderzeichen.",
            "SKU Standard_LRS = Lokal-Redundant (3 Kopien in einem Rechenzentrum). Workshop reicht. Production: ZRS/GRS.",
            "Verbindung zur Function: per Connection String ODER MI — wir nutzen MI (kein Secret im App Setting).",
            "Kosten Workshop-Größe: ~0.05 €/Monat. Mit Workshop-Last vernachlässigbar.",
        ],
    },

    # 11. Function App vs. Function (Glossar-Block)
    {
        "title": "Function App vs. Function — Container und Inhalt",
        "bullets": [
            "Function App = Hosting-Container (eine Ressource, eine URL, eine Identity)",
            "Function = einzelner Handler (Trigger + Code) — viele Functions in einer App",
            "Unsere App enthält 6 Functions: Receiver, Worker, Renewer, ...",
            "Hosting-Pläne (was skaliert wie + was kostet wie?):",
            "   → Consumption (Y1)      — scale-to-zero, Cold-Start, billig (Legacy)",
            "   → Flex Consumption      — UNSER PLAN: scale-to-zero + Always-Ready (GA 2024)",
            "   → Premium / App Service — dedizierte Instanzen, VNet-fähig, teurer",
            "On-Prem-Brücke: Function App ≈ IIS App-Pool · Function ≈ ein Handler darin",
            "CLI: az functionapp create --flexconsumption-location westeurope ...",
        ],
        "notes": [
            "Begriffsklarheit muss sein — 'die Function deployen' ist mehrdeutig: meinst du die App (Hosting) oder einen einzelnen Handler?",
            "Unsere 6 Functions: WebhookReceiver, GraphNotificationReceiver, FlowEndpoint, ProcessUpload (Worker), RenewSubscriptions (Timer), Health-Check.",
            "Flex Consumption (GA 2024): vereint Cold-Start-freie Always-Ready-Instanzen MIT scale-to-zero — vorher musste man wählen zwischen Premium (teuer, kein Zero) und Consumption (billig, Cold-Start).",
            "Always-Ready=1 in unserer Demo: eine HTTP-Instanz immer warm, weitere skalieren bei Last.",
            "On-Prem-Brücke: 'eine Function App = ein Worker-Prozess, viele Functions = viele Endpoints in dem Prozess'.",
        ],
    },

    # 12. Function Trigger & Bindings (Glossar-Block)
    {
        "title": "Function Trigger & Bindings — Programmier-Modell",
        "bullets": [
            "Jede Function = Trigger (genau 1) + 0..n Bindings (In/Out)",
            "Trigger = was startet die Function?",
            "   → HTTP, Timer, Queue, Blob, Service Bus, Event Grid, ...",
            "Binding = was wird automatisch ein-/ausgespielt? (kein eigener Client-Code nötig)",
            "Definiert in function.json (oder Decorator) — Host kümmert sich um die Plumbing",
            "Unser Workshop: 3 HTTP-Trigger, 1 Queue-Trigger, 1 Timer-Trigger",
            "Beispiel: Queue-Trigger 'upload-events' → ProcessUpload startet pro Nachricht",
        ],
        "notes": [
            "Trigger vs Binding: Trigger MACHT die Function laufen, Binding bringt nur Daten rein/raus.",
            "Vorteil: weniger Boilerplate — kein eigener QueueClient(), kein Receive-Loop. Der Host macht das.",
            "function.json ist die Konfiguration pro Function — definiert Trigger-Typ, Binding-Richtung (in/out), Connection-String-Namen.",
            "Demo-Tipp: function.json von ProcessUpload zeigen — bindingType: queueTrigger, queueName: upload-events, connection: AzureWebJobsStorage.",
            "On-Prem-Brücke (Reach): wie ASP.NET-Action-Method-Attributes, nur dass das Framework auch noch Storage/Queue-Clients injiziert.",
        ],
    },

    # 13. Cold-Start & Always-Ready (Glossar-Block)
    {
        "title": "Cold-Start & Always-Ready — Hosting-Phänomene",
        "bullets": [
            "Scale-to-zero: 'wenn nichts los ist, läuft auch nichts' — kein Kosten-Verbrauch",
            "Cold-Start: erste Anfrage nach scale-to-zero muss Container booten",
            "   → typisch 0.5 - 5 Sekunden (je nach Runtime + Code-Größe)",
            "Always-Ready: 'halte mir N Instanzen warm, koste was es wolle'",
            "   → Flex Consumption: 1 Always-Ready-Instanz für ~5 €/Monat pro vCPU",
            "Warum wichtig: SP-Webhook-Limit ist 5 Sekunden — Cold-Start kann das reißen",
            "Unsere Wahl: Flex Consumption + Always-Ready=1 für HTTP-Trigger",
        ],
        "notes": [
            "Cold-Start ist der häufigste 'die Function ist mal kaputt'-Trugschluss. Es ist nicht kaputt, es war nur gerade kalt.",
            "PowerShell-Runtime bootet langsamer als .NET — Cold-Start eher 3-5s.",
            "Always-Ready ist KEIN Cluster mit N Instanzen — es ist 'mindestens N warm halten, mehr bei Bedarf'.",
            "Cost-Tradeoff: Always-Ready=1 kostet ~5 €/Monat, schützt aber gegen SP-Webhook-Deaktivierung.",
            "Alternative: Queue-Pattern (Receiver quittiert sofort, Worker arbeitet asynchron) — das bauen wir auch, doppelter Boden.",
        ],
    },

    # 14. Microsoft Graph & Change Notifications (Glossar-Block)
    {
        "title": "Microsoft Graph & Change Notifications",
        "bullets": [
            "Microsoft Graph = unified REST-API über M365 (SP, Exchange, Teams, Entra, OneDrive)",
            "Eine API, ein Token, viele Workloads — ersetzt alte SP-/Exchange-/Lync-APIs",
            "Change Notification = 'Webhook für Graph-Ressourcen'",
            "   → POST /subscriptions mit resource + notificationUrl + expirationDateTime",
            "   → Microsoft sendet POST an unsere Function bei Änderungen",
            "   → max ~3 Tage Lifetime → muss verlängert werden (siehe RenewSubscriptions)",
            "On-Prem-Brücke: wie SharePoint Event Receivers, aber cross-workload + cloud-managed",
            "CLI: nur über REST + Token, z.B. Invoke-MgRestMethod / Invoke-RestMethod",
        ],
        "notes": [
            "Microsoft Graph ist DAS API-Frontend von M365 — wer ab ~2018 entwickelt, kommt nicht drum rum.",
            "Token-Beschaffung pflegt nicht der Function-Code selbst — das macht Connect-PnPOnline / Connect-MgGraph mit MI.",
            "Subscriptions sind KEINE SP-Webhooks! Unterschiede: Lifetime (3 Tage vs 6 Monate), Resource-Format, ClientState.",
            "Notification-Body ist DÜNN — keine Datei selbst, nur 'auf Ressource X ist etwas passiert'. App muss Delta-Query oder ChangeLog selbst lesen.",
            "Validierungs-Handshake bei Subscription-Erstellung: GET mit validationToken-Parameter → unsere Function muss innerhalb 10s plain den Token zurückgeben.",
        ],
    },

    # 15. Azure Key Vault — warum NICHT (Glossar-Block)
    {
        "title": "Azure Key Vault — warum wir es NICHT brauchen",
        "bullets": [
            "Key Vault = der zentrale Secrets-Speicher in Azure (Secrets, Keys, Certificates)",
            "Klassisches Pattern: ClientSecret/Cert dort ablegen, App holt es per MI",
            "Unsere Function braucht ihn NICHT — weil MI bereits Secret-frei ist",
            "Wenn doch nötig: für 3rd-Party-API-Keys, DB-Passwords, ...",
            "Zugriff per MI: RBAC 'Key Vault Secrets User' + GetSecret-Call",
            "On-Prem-Brücke: wie Windows Credential Manager + ACLs, nur zentral + auditierbar",
            "Demo-Wert: 'Schaut, unsere App-Setting-Liste — kein einziges Secret'",
        ],
        "notes": [
            "Bewusste Folie als Negativbeispiel — der MI-Wert wird erst sichtbar, wenn man weiß, was man ERSPART.",
            "Wer SP-Add-Ins / Provider Hosted Apps gebaut hat, kennt das Secret-Rotation-Drama — Key Vault war on-prem die Standard-Lösung dafür.",
            "Im Workshop NICHT deployen — sondern in der Diskussion fragen: 'Wozu bräuchten wir Key Vault?' (Antwort: aktuell nichts, weil keine 3rd-Party-Secrets).",
            "Wenn die Function später External-API anbindet (Slack, Teams Bot, ...): dann ist Key Vault der saubere Ort für API-Keys.",
            "Anti-Pattern: Secrets in App Settings. App Settings sind plaintext im Portal lesbar für RBAC-Reader.",
        ],
    },

    # 16. Application Insights & Log Analytics (Glossar-Block)
    {
        "title": "Application Insights & Log Analytics — wo schau ich Probleme an?",
        "bullets": [
            "Application Insights = Telemetrie für deine App (Logs, Metriken, Traces, Exceptions)",
            "Log Analytics Workspace = der zentrale Daten-Pool (Storage + Query-Engine)",
            "App Insights schreibt rein → du fragst per KQL (Kusto Query Language) heraus",
            "Automatisch erfasst: Function-Executions, HTTP-Requests, Exceptions, Performance",
            "Manuell ergänzbar: Write-Host, Write-Information, Write-Error in PS-Functions",
            "On-Prem-Brücke: wie SP ULS-Logs + Performance Monitor, aber tenant-zentral + abfragbar",
            "Portal: Function App → Application Insights → Live Metrics / Logs",
        ],
        "notes": [
            "Erste Anlaufstelle bei Problemen im Workshop: 'Schaut in App Insights → Live Metrics' — Echtzeit.",
            "Logs-Tab = KQL-Editor. Beispiel-Query: traces | where timestamp > ago(5m) | order by timestamp desc",
            "PowerShell-Functions loggen via Write-Host AUTOMATISCH nach App Insights — kein extra Setup.",
            "Kostenmodell: pro GB ingestiertes Log. Für Workshop irrelevant, in Production: Sampling konfigurieren.",
            "Bei Demo-Problemen: Live Metrics zeigt direkt, ob die Function aufgerufen wird ODER ob der Trigger gar nicht feuert.",
        ],
    },

    # 17. Infrastructure-as-Code (Glossar-Block)
    {
        "title": "Infrastructure-as-Code — Bicep / ARM / deploy.ps1",
        "bullets": [
            "Statt im Portal klicken: Ressourcen deklarativ in Code beschreiben",
            "ARM Template = JSON (das alte Format, sehr verbose)",
            "Bicep = DSL, kompiliert zu ARM (lesbar, kommentierbar, modular)",
            "Idempotent: gleiche Datei zweimal anwenden = gleicher Endzustand",
            "In diesem Workshop: infra/deploy.ps1 (Mix aus az-CLI + Bicep, pragmatisch)",
            "On-Prem-Brücke: wie PnP-Provisioning-Templates, nur für Azure-Ressourcen",
            "CLI: az deployment group create -g rg-uc --template-file main.bicep",
        ],
        "notes": [
            "Wichtigste Botschaft: 'Portal-Klicken zum Lernen okay — für Reproduzierbarkeit gehört das in Code.'",
            "deploy.ps1 ist bewusst KEIN reines Bicep — wir mischen az-CLI-Calls + Bicep, weil manche Ops (Site-Permissions) per REST einfacher sind.",
            "Reproduzierbarkeit-Demo: RG löschen, deploy.ps1 erneut laufen lassen → exakt gleicher Stand.",
            "On-Prem-Brücke: wer PnP-Provisioning-Templates kennt, kennt das Prinzip schon. Bicep = PnP-Templates für Azure.",
            "Alternativen: Terraform (multi-cloud), Pulumi (in 'echtem' Code). Bicep = Microsoft-native für Azure-only.",
        ],
    },

    # 18. Architektur (High-Level)
    {
        "title": "Architektur (High-Level)",
        "bullets": [
            "Bibliothek 'WorkshopUploads' → Trigger",
            "Function App (PowerShell 7.4, Flex Consumption, Linux)",
            "Storage Queue 'upload-events' (Entkopplung)",
            "Storage Table 'WebhookState' (ChangeToken)",
            "Liste 'UploadCounters' (UPN, DisplayName, Count, LastUpload)",
        ],
        "notes": [
            "Erst Komponenten benennen, dann Datenfluss durchzeichnen (am besten am Whiteboard nachmalen).",
            "Storage Queue als Entkopplungspunkt — vertieft im Queue-Pattern-Block (5-Sekunden-Regel).",
            "Storage Table für ChangeToken: Statefulness ist Storage-Problem, nicht App-Problem.",
            "'UploadCounters' ist eine ganz normale SP-Liste — kein Hexenwerk, PnP-Standard.",
        ],
    },

    # 19. Brückenschlag von on-prem nach cloud
    {
        "title": "Brückenschlag von on-prem nach cloud",
        "bullets": [
            "Event Receiver (on-prem) → Webhook / Graph Notification (cloud)",
            "System User (RunWithElevatedPrivileges) → MI als Service-Identität",
            "Provider Hosted App + ClientId/Secret via ACS (EOL April 2026) → MI ohne Secret",
            "Server-Object-Model → REST + PnP.PowerShell",
            "PowerShell bleibt das gemeinsame Werkzeug",
        ],
        "notes": [
            "SPRACHREGELUNG: 'Was ihr früher mit Event Receivers im SP-Prozess gemacht habt, machen wir jetzt extern.'",
            "System User: 'Wer RunWithElevatedPrivileges im Code hatte — MI ist das Cloud-Äquivalent: prozess-lokale Identität mit hohen Rechten, ohne Passwort.'",
            "Provider Hosted Apps: 'Wer eine PHA mit ClientId+Secret über AppRegNew/AppInv und ACS gebaut hat — kennt das App-Permission-Konzept schon. ACS ist seit April 2026 abgeschaltet, MI ist der saubere Nachfolger ohne Secret-Rotation.'",
            "Server-Object-Model ist tot — REST + PnP.PowerShell sind das neue Werkzeug. Aber PowerShell bleibt PowerShell.",
            "Kein Tech-Bashing! Die alte Welt war nicht falsch — sie hat 10 Jahre funktioniert.",
        ],
    },

    # 20. 3 Trigger-Varianten
    {
        "title": "3 Trigger-Varianten",
        "bullets": [
            "A) SharePoint-Webhook  → klassisch, nächste am on-prem-Modell",
            "B) Graph Change Notification → modern, multi-workload",
            "C) Power Automate Cloud Flow → low-code-Bridge",
            "Alle drei deployen wir und vergleichen sie",
        ],
        "notes": [
            "Roadmap: Function einmal bauen, dann nacheinander alle drei Trigger registrieren.",
            "A) Webhook — on-prem-Devs am vertrautesten (haben sie evtl. schon in SP 2016/2019 gebaut).",
            "B) Graph Notification — die 'moderne' Variante, multi-workload, sub-cross-service.",
            "C) Power Automate — low-code-Variante, oft von Power Users gebaut.",
            "Plan B: Auf C verzichten, falls Premium-Connector im Tenant fehlt (siehe trainer-notes).",
        ],
    },

    # 21. Warum Queue zwischen Receiver und Verarbeitung?
    {
        "title": "Warum Queue zwischen Receiver und Verarbeitung?",
        "bullets": [
            "SP-Webhook-Limit: Antwort innerhalb 5 Sekunden",
            "Flex Consumption + Always-Ready entschärft Cold-Start",
            "Queue bleibt: Retry, Lastpufferung, sauberes Pattern",
            "Receiver quittiert sofort, Worker macht die Arbeit",
        ],
        "notes": [
            "KERN-ARGUMENT: 5-Sekunden-Antwortlimit von SP-Webhook. Receiver MUSS 200 OK in 5s liefern, sonst Deaktivierung.",
            "Flex Consumption + Always-Ready=1 minimiert Cold-Start auf ~100ms — aber PnP-Erstaufruf + transiente SP-Latenz kann reissen.",
            "Queue löst zusätzlich: Retry bei Crash, Lastpuffer.",
            "Pattern ist Cloud-Native-Standard, nicht nur Workaround.",
        ],
    },

    # 22. App-Authentifizierung — historische Entwicklung
    {
        "title": "App-Authentifizierung — wie wir zu Managed Identity kamen",
        "bullets": [
            "~2008 SharePoint-on-prem: System User + RunWithElevatedPrivileges (prozess-lokal)",
            "~2012 SharePoint Add-In Model + ACS: AppRegNew + AppInv, ACS als Token-Aussteller",
            "~2014 Azure AD App-Registration: ClientId + ClientSecret, OAuth2 Client Credentials",
            "~2016 Certificate-based Auth: Secret durch Cert ersetzt — sicherer, aber Cert-Rotation",
            "~2017 Managed Service Identity (MSI): Azure verwaltet Credential — anfangs nur Azure-Resources",
            "~2019 Managed Identity (MI): MSI umbenannt, User-Assigned Variante neu",
            "~2021 MI auf Microsoft Graph / SharePoint nutzbar (per App-Role-Assignment)",
            "~2021 Sites.Selected: granulare SP-Permissions statt Sites.FullControl.All",
            "~2022 Workload Identity Federation: föderiert (z.B. GitHub Actions → Azure ohne Secret)",
            "April 2026: ACS abgeschaltet → SharePoint Add-Ins / PHA müssen migriert werden",
        ],
        "notes": [
            "Warum diese Folie? Wer aus on-prem kommt, hat oft ein verzerrtes Bild: 'früher gab es nur Secrets, heute MI'. In Wahrheit gab es vier Generationen zwischen System User und MI — und jede hat ein konkretes Problem gelöst (oder verlagert). Diese Reihenfolge zu verstehen, macht die Migration-Entscheidungen viel klarer.",
            "Stufe 1 — On-Prem System User (vor 2008): Im SP-Prozess konnte Code per RunWithElevatedPrivileges in einen System-Account schlüpfen (NT AUTHORITY\\SYSTEM bzw. den Application-Pool-Account mit hohen Rechten). Vorteil: kein Credential im Code, alles prozess-lokal. Nachteil: alles oder nichts (kein Least-Privilege), und nur INNERHALB des SP-Prozesses nutzbar.",
            "Stufe 2 — SharePoint Add-In Model + ACS (~2012): Mit SP 2013 kam das Add-In Model. Apps wurden über AppRegNew.aspx als 'SP-App' registriert und bekamen ClientId + ClientSecret. Token-Aussteller war NICHT Azure AD, sondern ein vereinfachter Service namens ACS (Azure Access Control Service). Provider Hosted Apps nutzten das — auch wenn die App selbst auf einem fremden Server lief. Schwächen: Token-Lifecycle wackelig, Secret-Rotation per Hand, ACS war ein 'Dialekt' neben Azure AD. WICHTIG: ACS wird Apr 2026 abgeschaltet — alle PHA-/Add-In-Apps brauchen Migration auf modern Auth.",
            "Stufe 3 — Azure AD App-Registration + ClientSecret (~2014): Mit Azure AD und OAuth2 wurde die App-Registration der neue Standard. App hat ClientId + ClientSecret, ruft den Token-Endpoint (https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token) per Client-Credentials-Flow auf, bekommt ein JWT. Standard-Pattern bis heute, wenn man KEINE MI nutzen kann (z.B. on-prem-Workloads, andere Clouds). Schwäche: Wo lagert das Secret? In Konfig-Datei? Falsch. In Key Vault? Besser, aber dann braucht IRGENDETWAS Zugriff auf Key Vault — und dort wieder die Frage 'mit welchem Credential?'.",
            "Stufe 4 — Certificate-based Auth (~2016): Statt Client-Secret konnte man ein Zertifikat hinterlegen (Public Key in Azure AD, Private Key bei der App). Vorteil: kein langes Geheimnis im Klartext, sondern Signatur-basierter Auth. Nachteil: Cert-Rotation ist immer noch Handarbeit, und der Private Key muss sicher gelagert werden. Bis heute Best Practice für non-MI-Szenarien (z.B. on-prem-Apps mit Graph-Zugriff).",
            "Stufe 5 — Managed Service Identity (2017): Microsoft brachte für Azure-gehostete Workloads (VMs, Function Apps, App Service) eine Auto-Identity: 'Wir verwalten das Credential, ihr fragt einfach lokal ein Token an.' Anfangs hieß das MSI, anfangs ging es NUR gegen Azure-Ressourcen (Storage, Key Vault, SQL). Microsoft Graph / SharePoint kamen erst später dazu.",
            "Stufe 6 — Managed Identity (~2019): MSI wurde in 'Managed Identity' umbenannt. Wichtig dazu: User-Assigned Variante kam dazu (eigene Resource, mehreren Workloads zuweisbar). Ab jetzt: gleiche Konzepte, klarere Namen.",
            "Stufe 7 — MI auf Graph / SharePoint (~2021): Die wesentliche Erweiterung für UNS. Vorher konnte MI nur Storage / Key Vault / Azure SQL ansprechen. Ab ~2021 kann eine MI auch Graph-Tokens holen — über App-Role-Assignments auf den MI-Service-Principal. Erst DAMIT wird MI für SharePoint-Szenarien interessant.",
            "Sites.Selected (~2021): Parallel kam für SharePoint ein granulares Permission-Modell. Vorher: Sites.FullControl.All (alles oder nichts) oder Sites.ReadWrite.All. Jetzt: pro Site explizit. Erst Sites.Selected + MI zusammen = 'kein Secret + Least-Privilege' möglich. Das ist die Konstellation, die wir im Workshop nutzen.",
            "Workload Identity Federation (~2022): Brücke nach AUSSEN. Workloads außerhalb von Azure (z.B. GitHub Actions, AWS Lambdas, on-prem CI-Server) können sich gegen Azure AD föderieren — kein Secret nötig, der externe Identity-Provider (z.B. GitHub OIDC) signiert ein Token, Azure AD akzeptiert es. Für den Workshop nicht relevant, aber als Begriff einmal gehört zu haben hilft beim Lesen moderner CI-Doku.",
            "Heute: MI ist Default für Azure-gehostete Workloads. Client-Secret ist Anti-Pattern. Certificate ist Backup, wenn MI technisch nicht geht. Federation ist die Cross-System-Variante. ACS ist tot.",
            "Migrations-Kontext: Wenn der Kunde noch SharePoint Add-Ins / PHAs hat — das MUSS bis Apr 2026 weg. Ziel-Pattern ist genau das, was wir hier bauen: MI + Sites.Selected. Diese Folie ist die historische Rechtfertigung dafür, dass wir kein Provider-Hosted-App-Refresh, sondern einen sauberen Neubau zeigen.",
            "Didaktischer Tipp: Pro Stufe EINEN Satz und das Problem benennen, das sie löste — sonst Time-Sink. Wer es zu schnell findet: 'Stellt euch eine Achse vor: links viel Secret-Aufwand, rechts kein Secret. Wir bewegen uns seit 15 Jahren nach rechts.'",
        ],
    },

    # 23. Delegated vs. Application Permissions
    {
        "title": "Delegated vs. Application — die zwei Auth-Modi",
        "bullets": [
            "JEDE Permission gibt es oft in zwei Varianten — gleicher Name, andere Bedeutung",
            "Delegated: App handelt im Namen eines EINGELOGGTEN Users",
            "   → Token enthält User-Claims (oid, upn) + App-Claims",
            "   → API filtert serverseitig nach RECHTEN des Users",
            "   → Sites.Read.All → User sieht NUR seine Sites (auch wenn Permission '.All' heißt)",
            "Application (app-only): App handelt als sie selbst, KEIN User im Spiel",
            "   → Token enthält nur App-Identity (appid)",
            "   → API filtert NICHT nach User-Rechten — App sieht alles, wofür berechtigt",
            "   → Sites.Read.All → wirklich ALLE Sitecollections des Tenants",
            "Consent: Delegated oft user-consent · Application IMMER admin-consent",
            "Faustregel: Sitzt ein User vor dem Bildschirm? → delegated. Hintergrund-Job? → app-only",
        ],
        "notes": [
            "Warum diese Folie? Das ist die wichtigste Auth-Unterscheidung in M365/Entra ID überhaupt. Wer die zwei Modi verwechselt, baut entweder unsichere oder unbenutzbare Apps. Bitte langsam und mit Tafelbild durchgehen.",
            "Delegated im Detail: Eine SPA, eine Mobile App, ein Teams-Client — überall sitzt ein User davor, der sich einloggt. Der Token enthält den User-Claim (oid, upn) UND den App-Claim. Wenn die App jetzt Graph aufruft mit diesem Token, schaut Graph zuerst nach 'darf der USER das?' UND erst dann nach 'darf die APP das?'. Beides muss ja sein. Die Liste der Sites, die der User zurückbekommt, ist immer schon serverseitig auf seine SP-Rechte gefiltert.",
            "Application im Detail: Eine Function App, ein Worker-Service, ein Webhook-Receiver — kein User-Kontext. Der Token enthält nur die App-Identity (appid claim, KEIN upn). Graph akzeptiert das Token und liefert ALLE Daten, für die die App App-Permissions hat — ungefiltert. Daher: viel mächtiger, viel gefährlicher. Genau hier ist Sites.Selected (Least-Privilege) so wichtig.",
            "Die selbe Permission existiert oft in BEIDEN Varianten: Im Entra-Portal bei einer App-Reg → API permissions → Microsoft Graph siehst du zwei Tabs: 'Delegated permissions' und 'Application permissions'. Sites.Read.All steht in BEIDEN. Der Permission-NAME ist identisch, die SEMANTIK völlig anders. Das ist der häufigste Verwechslungs-Stolperstein.",
            "Consent-Unterschied: Delegated-Permissions sind oft user-consentable — jeder User kann für sich selbst zustimmen (z.B. User.Read, Files.Read). Manche delegated sind admin-consent-pflichtig (z.B. Sites.Read.All — weil tenant-weit potenziell sensibel). Application-Permissions sind IMMER admin-consent-pflichtig, ohne Ausnahme — weil die App ohne User-Filter agiert und ein normaler User das nicht entscheiden darf.",
            "Faustregel zur Wahl: 'Sitzt ein User vor dem Bildschirm und triggert die Aktion direkt?' → delegated. 'Läuft das im Hintergrund ohne User-Interaktion (Cron, Webhook, Event, Worker)?' → application. SPAs, mobile Apps, Outlook-Add-Ins → delegated. Functions, Logic Apps, Workers, Webhook-Receiver → application.",
            "Mischformen: On-Behalf-Of Flow (OBO) — eine Middle-Tier-API empfängt ein User-Token, holt damit ein neues Token für eine Backend-API und ruft die für den User auf. Für API-Gateways. Im Workshop kein Thema, nur Begriff fallenlassen.",
            "Brücke zum Workshop: Unser Sample (Function App + Upload-Counter) ist GANZ KLAR application-only — kein User, der bei einem Upload-Event 'klickt'. Die Demo auf der nächsten Folie ist GANZ KLAR delegated — ein User loggt sich aktiv ein. Beide Welten nebeneinander geben das vollständige Bild.",
            "Auditor-Falle: In der App-Reg API-permissions-Liste UNTERSCHEIDEN ob delegated oder application — sonst Fehleinschätzung. 'Sites.Read.All' ist ein Permission-Name, nicht ein Berechtigungs-Profil. Immer den 'Type'-Spalte (Delegated/Application) lesen.",
            "DEMO-EINLADUNG: 'Auf der nächsten Folie haben wir genau diese delegated-Variante live im Browser — ihr könnt selbst mitmachen, ich nehme euch mit.'",
        ],
    },

    # 24. Live-Demo: Sites-Browser auf glubrecht.net
    {
        "title": "Live-Demo: Sites-Browser (delegated, im Browser)",
        "bullets": [
            "URL: https://glubrecht.net/Demo-SPA/",
            "Eine HTML-Datei + MSAL.js + Graph-Call — kein Hosting auf Azure, kein Backend",
            "Schritt 1: Sign in mit eurem Work-/School-Account (Scope User.Read)",
            "Schritt 2: Sitecollections laden (Scope Sites.Read.All)",
            "Was passiert ohne Admin-Consent? → App generiert Admin-Consent-URL in-app",
            "Beobachtet: Sites-Liste filtert sich nach EUREN tatsächlichen Rechten",
            "Source-Code: c:\\source\\BG-Phoenics\\Workshop\\demo-spa\\ (Trainer-lokal)",
        ],
        "notes": [
            "MODUS-WECHSEL: Vom Vortrag in die Demo. Kurze Ansage: 'Alle Laptops auf, URL eintippen, ich nehme euch in 6 Schritten mit.' 5-10 Minuten einplanen.",
            "Schritt 1 — URL aufrufen: https://glubrecht.net/Demo-SPA/ — statische SPA lädt aus dem Webserver, im Browser-Devtools sieht man: keine API, kein Backend, nur HTML+JS+MSAL-CDN.",
            "Schritt 2 — Sign in: 'Sign in mit Work/School-Account' klicken. Popup öffnet sich von login.microsoftonline.com (NICHT von glubrecht.net — das ist das Kern-Konzept von OAuth2). Der eigene Tenant-Login erscheint.",
            "Schritt 3 — User-Consent: Bei der ersten Anmeldung erscheint der Consent-Dialog 'Glubrecht Sites Demo möchte auf eure Profil-Daten zugreifen'. ZEIGEN: hier vergibt der User selbst Permissions an die App. Genau das ist 'user consent' für delegated Permissions.",
            "Schritt 4 — User-Info erscheint: Name, UPN, Tenant-Id direkt aus dem ID-Token (kein zusätzlicher Graph-Call). HINWEIS: Diese drei Werte stehen als Claims im JWT-Token — auf jwt.ms reinpasten und zeigen, wenn Lust drauf.",
            "Schritt 5 — 'Sitecollections laden' klicken: ERWARTBAR in den meisten Tenants kommt jetzt ein Fehler, weil Sites.Read.All admin-consent-pflichtig ist und der Tenant-Admin noch nicht konsentiert hat. App fängt das ab und zeigt die Admin-Consent-URL UNTER dem Sites-Bereich.",
            "Schritt 6 — Wer Tenant-Admin ist: Admin-Consent-URL klicken, einmalig konsentieren, zurück zur Demo, nochmal 'Sitecollections laden' → Liste erscheint. Wer nicht Admin ist: Link kopieren, an den eigenen Admin schicken (nicht workshop-blocker).",
            "DIDAKTISCHER SCHLÜSSELMOMENT 1 — Was zeigen: Die Liste zeigt NUR die Sites, die DIESER User wirklich sehen darf, obwohl die Permission 'Sites.Read.All' heißt. Das ist delegated-Filtering. Im Workshop-Sample mit application-permissions würde die Function ALLE Tenant-Sites sehen.",
            "DIDAKTISCHER SCHLÜSSELMOMENT 2 — Warum dann der ganze Function-App-Komplex? Antwort: Bei einem Datei-Upload sitzt KEIN User vor dem Bildschirm, der einen Knopf drückt. Es gibt keinen User-Login-Flow für 'auf jeden Upload reagieren'. Daher brauchen wir application-mode + MI. Diese Demo erklärt, warum das Workshop-Sample anders aussieht — nicht weil es komplizierter sein muss, sondern weil der Use-Case ein anderer ist.",
            "Trainer-Fallback: Im glubrecht.net-Tenant (notforsale.onmicrosoft.com) hat der Trainer-Account bereits Admin-Consent für die App. Wenn fremde Tenants nicht funktionieren, mit dem Trainer-Account einloggen und Sites-Liste vorzeigen.",
            "Falls Admin-Consent gar nicht möglich (Tenant-Politik, strenger Compliance-Modus): TROTZDEM Lerneffekt. Zeige nur den Fehler-Pfad und die generierte Admin-Consent-URL. Pointe: 'Genau diese Hürde ist Teil des Sicherheitsmodells — kein Bug, sondern Feature.'",
            "Code zeigen (optional): Devtools öffnen → Sources → app.js — ~150 Zeilen, drei Hauptfunktionen (initialize, signIn, loadSites). Vergleich: Unser Workshop-Sample hat 6 Functions + Module — größer, weil app-only-Lifecycle + Event-Handling + Permission-Setup-Scripts.",
            "Übergangs-Satz zur nächsten Folie: 'Bevor wir zu Managed Identity kommen — ein kurzer Blick auf SPFx. Auch dort geht es um Berechtigungen, aber an einer ganz anderen Stelle deklariert.'",
        ],
    },

    # 24b. SPFx-Web-Parts — Permissions im Manifest
    {
        "title": "SPFx-Web-Parts — Berechtigungen im Manifest deklarieren",
        "bullets": [
            "SPFx-Web-Parts laufen im BROWSER des Users → immer delegated",
            "API-Berechtigungen werden im Paket DEKLARIERT, nicht im Code geholt",
            "   → package-solution.json: webApiPermissionRequests (resource + scope)",
            "Tenant-Admin gibt zentral frei: SP-Admin-Center → 'API access'",
            "Token-Bezug zur Laufzeit: AadHttpClient / MSGraphClient (MSAL im Hintergrund)",
            "Geteilte Identität: 'SharePoint Online Client Extensibility Web Application Principal'",
            "   → EINE App-Reg für ALLE SPFx-Lösungen im Tenant, tenant-weit",
            "Kontrast zum Sample: dedizierte App-Reg/MI + Sites.Selected, app-only, pro Site",
        ],
        "notes": [
            "Warum diese Folie? Die Frage 'und wo geben SPFx-Web-Parts ihre Berechtigungen an?' kommt fast immer — und sie ist berechtigt, weil SPFx der vertraute Boden für genau diese Zielgruppe ist. Diese Folie verankert das neue Wissen (delegated vs. app-only, Permission-Deklaration) im bekannten SPFx-Kontext.",
            "SPFx = delegated, immer: Ein Web-Part rendert im Browser des angemeldeten Users. Es gibt also IMMER einen User-Kontext — damit ist SPFx per Definition delegated. Das ist das client-seitige Gegenstück zur Browser-Demo, die ihr gerade gesehen habt.",
            "Der Kern-Unterschied zum Function-Code: Bei der Function holt euer CODE das Token (per MI / Client-Credentials). Bei SPFx holt nicht euer Code das Token — ihr DEKLARIERT nur, welche API-Permissions ihr braucht, und die SPFx-Runtime (AadHttpClient/MSGraphClient) besorgt das delegated Token zur Laufzeit über MSAL. Ihr seht das Token meist gar nicht.",
            "Wo deklariert man das? In config/package-solution.json, im Abschnitt 'webApiPermissionRequests' — eine Liste aus { resource, scope }, z.B. resource 'Microsoft Graph' + scope 'User.Read.All', oder resource 'SharePoint' + scope 'Sites.Read.All'. Beim Build landet das im .sppkg-Paket. WICHTIG: Das ist eine ANFRAGE, keine Gewährung.",
            "Zentrale Admin-Freigabe: Nach dem Upload des .sppkg in den App-Katalog muss ein Tenant-Admin die angefragten Permissions GENEHMIGEN — im SharePoint-Admin-Center unter 'Advanced → API access' (früher: 'API management'). Erst danach funktioniert der API-Call. Das ist bewusst zentralisiert: ein Admin entscheidet tenant-weit, nicht jeder Entwickler.",
            "Die geteilte Identität — wichtiger Stolperstein: Alle SPFx-Lösungen im Tenant teilen sich EINE einzige App-Registration, den 'SharePoint Online Client Extensibility Web Application Principal'. Die genehmigten Permissions hängen also an dieser EINEN geteilten Identität, nicht pro Web-Part. Konsequenz: Genehmigt der Admin 'Sites.Read.All' für Web-Part A, kann theoretisch auch Web-Part B dieses Token bekommen. Das ist ein bewusster Trade-off von SPFx (Einfachheit vs. Granularität) — und ein guter Kontrast zu unserem Sample.",
            "On-prem-Brücke (Kernpunkt): SPFx gab es on-premises auch (SP 2016/2019), ABER dieses Deklarieren von API-Permissions gegen AAD-gesicherte APIs im Manifest plus zentrale Admin-Freigabe gab es so NICHT — on-prem gab es kein Entra ID, keine webApiPermissionRequests, kein API-access-Center. Wer von on-prem-SPFx kommt, trifft hier auf etwas echt Neues. Genau dieser Schritt ist Cloud-only.",
            "Kontrast zum Workshop-Sample sauber ziehen: SPFx = delegated, geteilte tenant-weite App-Reg, Permission im Manifest deklariert, Token von der Runtime besorgt, läuft im Browser. Unser Sample = app-only, dedizierte eigene Identität (Managed Identity), Sites.Selected pro Site, Token vom eigenen Code geholt, läuft im Hintergrund ohne User. Beide Lösungen 'greifen auf SPO zu' — aber an völlig verschiedenen Stellen im Auth-Modell.",
            "Roter Faden bis hierher: delegated im Browser (SPA-Demo) → delegated mit Permission-Deklaration (SPFx-Manifest) → gleich app-only mit eigener Identität (Managed Identity). Drei Stufen, steigende Autonomie des Codes.",
            "Übergang zur nächsten Folie: 'Bei SPFx besorgt die Runtime das Token. Bei unserer Function gibt es keine Runtime und keinen User, der das für uns tut — unser Code muss sich selbst ausweisen. Genau dafür ist Managed Identity da.'",
        ],
    },

    # 25. Managed Identity — was ist das?
    {
        "title": "Managed Identity — was ist das?",
        "bullets": [
            "Service-Konto, das Azure für dich verwaltet",
            "Keine Secrets, keine Certs, keine Rotation",
            "Eigene Identität pro Azure-Resource — KEINE App-Registrierung nötig",
            "Connect-PnPOnline -ManagedIdentity → fertig",
            "EINE MI kann auf VIELE Ziel-Resourcen zugreifen (Graph, SP, eigene API, ...)",
        ],
        "notes": [
            "SPRACHREGELUNG — zwei Brücken zur on-prem-Welt: 1) 'Wie der System User per RunWithElevatedPrivileges, nur Azure-managed.' 2) 'Wie die App-Identität eurer alten Provider Hosted App, nur ohne Secret und ohne Cert-Rotation.'",
            "Was ist eine MI technisch? Wenn ihr in der Function App 'Identity → System assigned → On' klickt, legt Azure im Hintergrund einen Service Principal in eurem Entra-Tenant an. Dieser SP IST die MI. Er hat eine ObjectId, einen Anzeigenamen (= Name der Function App), und Azure verwaltet sein Credential intern (alle ~24h Auto-Rotation, ihr seht das Credential nirgendwo).",
            "WICHTIG — Abgrenzung zu App-Registration (häufige Stolperfalle): Eine MI ist KEINE App-Registration. App-Registration ist die 'Vorlage' für eine Anwendung, die ihr selbst gebaut habt (mit Redirect-URIs, Secrets, Auth-Flows). MI ist nur die Identität, ohne diese App-Definition. Im Entra-Portal seht ihr MIs deshalb NICHT unter 'App registrations', sondern unter 'Enterprise applications' (Filter: 'Application type = Managed Identities').",
            "Permissions vergeben: Anders als bei einer App-Reg könnt ihr Permissions im Entra-Portal nicht per Klick auf die MI vergeben (Portal-UI ist eingeschränkt). Stattdessen: per PowerShell/CLI auf den SP der MI direkt zuweisen — z.B. App-Role-Assignment für Graph-Sites.Selected, oder Azure-RBAC-Role-Assignment für Storage Blob Reader. Im Script zeigen wir das mit Microsoft.Graph PowerShell.",
            "EINE MI für viele Resourcen: Das ist die Antwort auf die typische Frage 'brauche ich mehrere MIs, wenn meine Function auf Graph UND auf mein eigenes API zugreift?' Nein — die selbe MI bekommt ein eigenes Token pro Ziel-Resource (siehe nächste Folie, aud-Claim). Auf der SELBEN MI können beliebig viele Permissions liegen: Graph-Sites.Selected, Storage-Blob-Contributor, custom-api-App-Role, Key-Vault-Secret-Reader, etc.",
            "Wann mehrere MIs? Nur wenn ihr Lifecycle/Least-Privilege ZWISCHEN Funktions-Bereichen trennen wollt — dann user-assigned MIs (eigenständige Resource, mehreren Function Apps zuweisbar). Für den Workshop reicht 1 system-assigned MI.",
            "Demo-Wert: 'Schaut in den Code — nirgendwo ein Secret. Kein Key Vault, kein Connection-String, kein Client-Secret. Genau DAS ist der Vorteil gegenüber der alten Provider Hosted App.'",
            "Connect-PnPOnline -ManagedIdentity ist die Magie — dahinter steckt der IMDS-Call der nächsten Folie.",
            "HÄUFIGE FRAGE — 'Kann ich MI auch lokal nutzen, in einer .exe auf meinem Laptop?' NEIN. Eine MI gibt es nur für Code, der auf einer Azure-Ressource läuft (Function, Web App, VM, AKS-Pod, Container App, ...). Der MI-Endpoint ist ein lokaler HTTP-Endpoint INNERHALB des Azure-Containers/der VM und von außen nicht erreichbar. Lokale .exe, on-prem-Server, andere Cloud → keine MI möglich.",
            "ABER der eleganter Local-Dev-Trick: DefaultAzureCredential aus dem Azure.Identity-SDK (gibt's für .NET, Python, JS, Java). Das ist eine Credential-Klasse mit einer Fallback-Kette: 1) Environment-Variablen, 2) Managed Identity (wenn auf Azure), 3) Visual Studio sign-in, 4) VS Code sign-in, 5) Azure CLI (az login), 6) Azure PowerShell, 7) Interactive Browser. Code-Pfad bleibt IDENTISCH — lokal nimmt das SDK eure 'az login'-Session, auf Azure deployed nimmt es automatisch die MI. KEIN if/else im Code, KEIN Konfigurations-Switch zwischen lokal und prod. Genau dieses Pattern macht den 'Inner Loop' für Devs schmerzfrei. PnP.PowerShell hat ein analoges Konzept (Connect-PnPOnline -Interactive für lokal, -ManagedIdentity für Azure) — leider noch kein Auto-Switch wie in Azure.Identity.",
            "HÄUFIGE FRAGE — 'Warum braucht Connect-PnPOnline -ManagedIdentity KEINE ClientId, der Interactive-Connect aber schon?' Antwort: Komplett verschiedene Auth-Flows. Bei -Interactive macht PnP einen OAuth2 Auth-Code-Flow mit Browser-Popup; die ClientId sagt 'als WELCHE App-Reg melde ich mich an' (landet als appid-Claim im Token). Bei -ManagedIdentity macht PnP einen IMDS-Call an http://127.0.0.1:<port>/msi/token im Container — die MI IST die App-Identität, hat schon eine eigene AppId/ObjectId, die Azure automatisch verwaltet. Kein Login-Flow, keine 'als welche App?'-Frage, also keine ClientId nötig. Ausnahme: Hat die Function App mehrere MIs (z.B. zusätzlich user-assigned), muss -UserAssignedManagedIdentityClientId/-ObjectId angegeben werden, um zu disambiguieren WELCHE der MIs man meint — das ist aber nicht die App-Reg-ClientId, sondern die AppId der MI selbst.",
            "Permission-Modell zweistufig (App-Permission + Site-Permission) — wichtig, kommt im Permission-Block nochmal.",
        ],
    },

    # 26. Token-Bezug — wie kommt es in die Function?
    {
        "title": "Token-Bezug — wie kommt es in die Function?",
        "bullets": [
            "Function-Host injiziert 2 Env-Vars: IDENTITY_ENDPOINT + IDENTITY_HEADER",
            "Function-Code macht HTTP GET auf $env:IDENTITY_ENDPOINT",
            "Pflicht-Header X-IDENTITY-HEADER = $env:IDENTITY_HEADER",
            "Antwort: JWT-Bearer-Token für die angeforderte Ziel-Resource",
            "Connect-PnPOnline -ManagedIdentity ruft das intern auf",
            "Wir zeigen den Raw-Call 1x in der Enrichment-Übung",
        ],
        "notes": [
            "Was ist der 'Host' hier? Begriffsklärung — die Function App ist die Azure-Resource, die ihr im Portal seht (Deploy-Unit, Skalierungs-Unit, Identitäts-Träger). INNERHALB dieser Function App läuft der 'Azure Functions Runtime Host' — ein Prozess von Microsoft, der eure Function-Files (run.ps1, function.json, host.json) lädt, Trigger überwacht, Bindings auflöst, eure PowerShell-Worker startet. Der Function-Host ist NICHT euer Code, sondern der Runtime, der euren Code ausführt.",
            "Wo läuft das physisch? Eure Function App ist KEINE eigene VM. In Flex Consumption laufen mehrere Function Apps verschiedener Kunden auf gemeinsamen Linux-Servern, jede in einem isolierten Container (Mount-Isolation, Netzwerk-Namespace, cgroup-Limits). Ihr seht den Container nie direkt — Azure managed Patching, OS-Updates, Scaling.",
            "Wie kommen die Env-Vars rein? Wenn der Container für eure Function App startet, schreibt der Azure-Control-Plane (außerhalb des Containers) die zwei Env-Vars in den Container-Prozess REIN — IDENTITY_ENDPOINT und IDENTITY_HEADER. Eurer Code sieht sie einfach in $env:IDENTITY_ENDPOINT, ohne dass ihr sie irgendwo definiert hättet. Ihr könnt sie auch nicht 'falsch konfigurieren' — sie sind nicht in den Application Settings, sie werden zur Laufzeit injiziert.",
            "Was steht in den Vars? IDENTITY_ENDPOINT ist eine lokale URL, typischerweise http://127.0.0.1:<port>/msi/token (im Container erreichbar, von außen nicht). IDENTITY_HEADER ist ein zufälliger Secret-String, der bei jedem Container-Start neu generiert wird. Beide zusammen = Token-Bezugs-Berechtigung.",
            "Der HTTP-Call selbst (was Connect-PnPOnline intern macht): GET http://127.0.0.1:<port>/msi/token?resource=https://graph.microsoft.com&api-version=2019-08-01 mit Header X-IDENTITY-HEADER: <secret>. Antwort ist ein JSON mit access_token (JWT), expires_on, token_type=Bearer, resource. Das Token gilt dann typischerweise ~1h, ab da neuer Call.",
            "IMDS-Begriff: 'Instance Metadata Service' — historisch der Endpoint auf Azure-VMs unter 169.254.169.254. Bei Function Apps läuft eine eigene Variante (manchmal 'AppService MSI Endpoint' genannt), die NICHT auf der Link-Local-Adresse hört, sondern nur auf 127.0.0.1 im Container. Konzept gleich, Endpoint anders — Detail-Vergleich auf der nächsten Folie.",
            "Wo IST der Code in diesem Flow? Connect-PnPOnline -ManagedIdentity macht den HTTP-Call intern für euch. Ihr seht in run.ps1 nur EINEN Aufruf, kein Token-Handling. Im Enrichment-Lab zeigen wir den Raw-Call EINMAL mit Invoke-RestMethod, damit klar ist: keine Magie, kein verstecktes SDK.",
            "Tiefe-Empfehlung für den Vortrag: Nicht jede Zeile durchgehen, lieber den Ablauf zeichnen (Function App → Function-Host → Container → IMDS-Endpoint → Token). Auf der folgenden Folie geht es dann um die Sicherheits-Frage 'warum kann das niemand von außen abgreifen'.",
        ],
    },

    # 27. Schutz gegen missbräuchlichen Token-Bezug
    {
        "title": "Schutz gegen missbräuchlichen Token-Bezug",
        "bullets": [
            "IMDS-Endpoint nur vom Container/VM selbst erreichbar — vom Internet nicht:",
            "   IaaS-VM:        169.254.169.254 (Link-Local, nicht routbar)",
            "   Function App:   127.0.0.1:<port> (Loopback im Container)",
            "Pflicht-Header gegen SSRF (Server-Side Request Forgery):",
            "   IaaS-VM:        Metadata: true",
            "   Function App:   X-IDENTITY-HEADER (pro Container-Start rotiert)",
            "Token bindet via aud-Claim an EINE Ziel-Resource — kein Universalschlüssel",
            "Kein Secret im Code, im Repo, in Key Vault — die Abwesenheit ist der Clou",
        ],
        "notes": [
            "Was bedeutet 'lokal erreichbar' technisch? Der IMDS-Endpoint lauscht nur auf einem Netzwerk-Interface, das von außen nicht erreichbar ist. Bei einer VM ist das die Link-Local-Adresse 169.254.169.254 (RFC 3927) — diese IP wird in keinem Router der Welt geroutet, sie ist per Definition nur innerhalb desselben Netzwerk-Segments erreichbar. Bei einer Function App ist es noch enger: 127.0.0.1 (Loopback), erreichbar AUSSCHLIESSLICH von Prozessen innerhalb desselben Containers.",
            "Was bedeutet 'von außen'? Ein Angreifer aus dem Internet kann den Endpoint nicht aufrufen — kein DNS-Eintrag, keine routbare IP, kein Public Endpoint. Selbst wenn er die IP kennt: das Paket erreicht den Server nie. Das ist Netzwerk-Isolation auf Layer 3.",
            "Was ist eine VM in diesem Kontext? IaaS = Infrastructure as a Service. Ihr bucht eine virtuelle Maschine in Azure (z.B. ein Linux-VM oder Windows-Server), ihr habt root/Admin, ihr installiert OS-Patches selbst, ihr verwaltet Skalierung manuell. Ist das traditionelle Hosting-Modell — und auch IaaS-VMs können eine Managed Identity haben (sie holen Tokens dann von 169.254.169.254). Auf der nächsten Stufe steht PaaS (Platform as a Service): Function App, App Service, Container Apps — hier verwaltet Microsoft das OS, ihr deployt nur Code. Function Apps sind PaaS, deshalb 127.0.0.1 im Container statt 169.254.169.254 auf der VM.",
            "SSRF-Schutz im Detail: SSRF = ein Angreifer bringt eurer Function-Code dazu, eine URL aufzurufen, die er kontrolliert (z.B. über ein eingeschleustes User-Input-Feld). Wenn er es schafft, dass eure Function http://127.0.0.1/msi/token aufruft und das Token zurück an ihn liefert → katastrophal. GEGENMASSNAHME: Der Pflicht-Header X-IDENTITY-HEADER. Der enthält einen Secret-String, den NUR der Function-Host kennt (via Env-Var). Wenn ein SSRF-Angreifer den Call triggert, kennt er den Header-Wert nicht → IMDS-Endpoint antwortet mit 401. Bei VMs übernimmt der Header 'Metadata: true' diese Rolle (rudimentärer, aber gleicher Zweck: Browser können den Header nicht setzen, also keine reflektierten Browser-Attacks).",
            "aud-Claim — warum nur EINE Ziel-Resource pro Token? Wenn die Function ein Token holt, gibt sie im Request die Ziel-Resource an: ?resource=https://graph.microsoft.com. Das ausgestellte JWT enthält dann den Claim aud (Audience) = https://graph.microsoft.com. SharePoint, Storage, eure eigene API würden ein Token mit DIESEM aud-Claim ablehnen — es ist nicht für sie ausgestellt. Will die Function auf Graph UND SharePoint zugreifen, holt sie ZWEI Tokens (jedes mit eigenem aud).",
            "Konsequenz für die MI-Architektur: EINE MI ≠ EIN Token. Eine MI ist eine IDENTITÄT, sie kann beliebig viele Tokens für verschiedene Ressourcen holen. Permissions liegen auf der MI (z.B. Sites.Selected auf Graph + Read auf eurer Custom-API). Wenn ihr also fragt 'brauche ich mehrere MIs für Function App, die Graph + Custom-API anspricht?' — Antwort: NEIN, eine reicht. Holt euch pro Resource ein eigenes Token, die MI ist dieselbe.",
            "App-Registration vs MI noch einmal: Bei einer klassischen App-Registration hättet ihr ein Client-Secret, müsstet es rotieren, in Key Vault legen, im Code aus Key Vault laden — und genau da entstehen 90% der Sicherheits-Vorfälle. Bei MI fällt das alles weg, weil Azure das Credential für euch verwaltet UND der Token-Endpoint ohnehin nur lokal erreichbar ist.",
            "Clou der ganzen Architektur: 'Die Abwesenheit eines Secrets IST das Sicherheitsmerkmal.' Es gibt nichts zu klauen, nichts zu rotieren, nichts zu vergessen. Kein Code-Diff zwischen DEV und PROD nötig (selbe MI-Logik, andere MI-Instanz). Das ist die didaktische Pointe dieser Folie — wenn die Teilnehmer das verinnerlichen, ist der MI-Block gewonnen.",
            "Optionaler Tafel-Moment: Drei Kreise zeichnen — Container (eure Function-Code), Sidecar (IMDS-Endpoint), Entra ID (Token-Aussteller). Pfeil 1: Function ruft IMDS lokal auf. Pfeil 2: IMDS sprich mit Entra ID (mit dem von Azure verwalteten Credential). Pfeil 3: Token zurück zur Function. Internet hat KEINEN Pfeil rein.",
        ],
    },

    # 28. Permission-Modell: zwei Stufen
    {
        "title": "Permission-Modell: zwei Stufen",
        "bullets": [
            "1) App-Permission auf Microsoft Graph",
            "   → Sites.Selected (Best Practice)",
            "   → Sites.FullControl.All (Anti-Pattern)",
            "2) Site-spezifische Permission",
            "   → POST /sites/{id}/permissions mit roles:[write]",
        ],
        "notes": [
            "Zweistufigkeit ist der Kern: 1) App darf grundsätzlich, 2) App darf an DIESEM Ort.",
            "Stufe 1 ist einmaliger Tenant-Admin-Consent.",
            "Stufe 2 ist site-spezifisch, automatisierbar per Script.",
            "Hier kommen grant-sites-selected.ps1 / grant-sites-fullcontrol.ps1 ins Spiel.",
        ],
    },

    # 29. Sites.Selected — Best Practice
    {
        "title": "Sites.Selected — Best Practice",
        "bullets": [
            "Tenant-Admin Consent einmalig",
            "Pro Site explizit: 'darf nur DIESE Site beschreiben'",
            "Andere Sites bleiben unzugänglich",
            "Verifikation: GET /sites/{id}/permissions zeigt deine MI",
        ],
        "notes": [
            "Best Practice — auch wenn es mehr Setup ist als FullControl.",
            "Pro Site explizit: POST /sites/{id}/permissions in der Demo zeigen.",
            "Verifikation per GET /sites/{id}/permissions — Teilnehmer sieht: NUR seine MI steht drin.",
            "Argument-Rückkehr beim Anti-Pattern-Block: 'Wer besteht das Audit — Sites.Selected oder FullControl?'",
        ],
    },

    # 30. Sites.FullControl.All — Anti-Pattern
    {
        "title": "Sites.FullControl.All — Anti-Pattern",
        "bullets": [
            "Tenant-weiter Schreibzugriff für eine einzige Function",
            "Sample 'funktioniert' weiter — und genau das ist gefährlich",
            "Lab: GET-AppRoleAssignments macht das Problem sichtbar",
            "Diskussion: Welcher Schaden ist denkbar?",
        ],
        "notes": [
            "DISKUSSION forcieren — nicht doktrinieren. Lasse Teilnehmer selbst sagen, was problematisch ist.",
            "'Funktioniert' weiter — und genau das ist die Falle. Keine sofortige Fehlermeldung.",
            "Lab-Skript GET-AppRoleAssignments macht es sichtbar: 'Schaut, was eure Function alles dürfte.'",
            "Schaden-Brainstorming: 'Wenn diese Function kompromittiert wird — was passiert?' -> tenant-weiter Datenabfluss möglich.",
        ],
    },

    # 31. Trigger-Vergleich
    {
        "title": "Trigger-Vergleich",
        "bullets": [
            "SP-Webhook:           6 Mon. Lifetime, ChangeLog-Lookup nötig",
            "Graph Notification:   ~3 Tage Lifetime, ChangeLog-Lookup nötig",
            "Power Automate:       kein Renewal, Trigger liefert User direkt",
            "Komplexität: Flow < Webhook ≈ Graph",
        ],
        "notes": [
            "Tabellarisch durchgehen — pro Achse einen Punkt machen.",
            "Lifetime ist die wichtigste Achse für Operations: Wer kümmert sich um Renewal?",
            "Komplexität: Flow < Webhook ~ Graph. Aber Flow hat Connector-Kosten.",
            "Kein 'Sieger' — Empfehlung hängt von Tenant-Umgebung ab. Brücke zu den Diskussionsfragen am Schluss.",
        ],
    },

    # 32. Renewals nicht vergessen
    {
        "title": "Renewals nicht vergessen",
        "bullets": [
            "SP-Webhooks: max 6 Monate",
            "Graph-Subscriptions: max ~3 Tage",
            "Timer-Trigger läuft täglich um 02:00 UTC",
            "Verlängert alle Subs automatisch",
        ],
        "notes": [
            "Wichtigkeit: Ohne Renewal-Logik hört die App nach 3 Tagen / 6 Monaten still auf zu funktionieren.",
            "Timer-Trigger ist die Pflicht-Komponente — wird oft vergessen.",
            "02:00 UTC ist Konvention — wenig Nutzeraktivität, geringe Last.",
            "Hausaufgabe 7 in trainer-notes vertieft das (Multi-Tenant-tauglich, eigene Subs tracken).",
        ],
    },

    # 33. Hands-On Roadmap
    {
        "title": "Hands-On Roadmap",
        "bullets": [
            "1. Site provisionieren (PnP-Template)",
            "2. Azure-Infra deployen (deploy.ps1)",
            "3. MI berechtigen (grant-sites-selected.ps1)",
            "4. Function-Code deployen (func publish)",
            "5. Eine der 3 Subscriptions registrieren + testen",
            "6. Anti-Pattern ausprobieren + diskutieren",
        ],
        "notes": [
            "MODUS-WECHSEL: von Vortrag zu Übung. Kurze Pause empfehlen.",
            "Pro Schritt eine Lab-Anleitung in docs/lab-anleitung.md.",
            "Schritt 5 ist der Knackpunkt — eine der 3 Trigger-Varianten auswählen lassen.",
            "Schritt 6 (Anti-Pattern) bewusst am Schluss — Lerneffekt nach erfolgreicher Implementierung.",
        ],
    },

    # 34. Diskussionsfragen
    {
        "title": "Diskussionsfragen",
        "bullets": [
            "Welche Variante in einem Tenant mit 100 Bibliotheken?",
            "Welche ist am robustesten gegen Function-App-Ausfall?",
            "Wie auditierst du, dass die MI nicht zu viel darf?",
            "Welcher On-Prem-Reflex ist hier eine Falle?",
        ],
        "notes": [
            "Reflexionsphase — kein 'richtige Antwort'-Druck.",
            "Frage 1 (100 Bibliotheken) zielt auf Skalierbarkeit — Power Automate wird hier teuer.",
            "Frage 2 (Function-Ausfall) zielt auf Resilience — Queue + Retry sind Standard.",
            "Frage 3 (Audit) zielt auf Governance — GET-AppRoleAssignments + Site-Permission-Audit.",
            "Frage 4 (On-Prem-Reflex) ist die Meta-Frage — sammeln, nicht bewerten.",
        ],
    },

    # 35. Take-aways
    {
        "title": "Take-aways",
        "bullets": [
            "Managed Identity > Secrets",
            "Sites.Selected > Sites.FullControl.All",
            "Receiver schnell, Worker entkoppelt",
            "Drei Trigger-Welten, eine Anwendungsdomäne",
            "PowerShell bleibt produktiv — auch in der Cloud",
        ],
        "notes": [
            "5 Kernbotschaften — langsam, eine pro Atemzug.",
            "MI > Secrets: das Sicherheits-Pattern der Cloud.",
            "Sites.Selected > FullControl: Least-Privilege gilt auch in der Cloud.",
            "Receiver schnell, Worker entkoppelt: Cloud-Native-Architektur.",
            "Drei Trigger-Welten, eine Domäne: Werkzeugwahl ist Kontext-Frage.",
            "PowerShell bleibt produktiv: Investment ins Werkzeug bleibt erhalten.",
        ],
    },

    # 36. Vielen Dank!
    {
        "title": "Vielen Dank!",
        "bullets": [
            "Repo: BG-Phoenics/Workshop/upload-counter-function/",
            "Lab: docs/lab-anleitung.md",
            "Architektur: docs/architektur.md",
            "Fragen?",
        ],
        "notes": [
            "Repo-Link für Selbststudium teilen.",
            "lab-anleitung.md ist self-contained — Teilnehmer können zuhause weitermachen.",
            "architektur.md hat die Deep-Dive-Inhalte für die, die mehr wollen.",
            "Hausaufgaben 1-7 in trainer-notes — auf Wunsch teilen.",
            "Fragen sammeln, dann Pause / Verabschiedung.",
        ],
    },
]

# ---------------------------------------------------------------------------
# Theme: Azure-blau, klare Hierarchie, kein Branding/Logo (s. Docstring).
# ---------------------------------------------------------------------------
COLOR_PRIMARY = RGBColor(0x00, 0x78, 0xD4)  # Azure Blue
COLOR_DARK    = RGBColor(0x1F, 0x2D, 0x54)  # Deep Navy (Header-/Title-Block)
COLOR_ACCENT  = RGBColor(0x50, 0xE6, 0xFF)  # Cyan (Workshop-Label)
COLOR_TEXT    = RGBColor(0x24, 0x24, 0x24)
COLOR_MUTED   = RGBColor(0x59, 0x59, 0x59)
COLOR_RULE    = RGBColor(0xD0, 0xD7, 0xDE)
COLOR_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)

# 16:9-Layout. Wir bauen alle Folien aus dem Blank-Layout selbst auf, damit die
# 4:3-Default-Placeholder von python-pptx uns nicht in die Quere kommen.
SLIDE_WIDTH       = Inches(13.333)
SLIDE_HEIGHT      = Inches(7.5)
MARGIN_X          = Inches(0.7)
CONTENT_WIDTH     = SLIDE_WIDTH - 2 * MARGIN_X
HEADER_HEIGHT     = Inches(1.1)
ACCENT_HEIGHT     = Inches(0.08)
BODY_TOP          = HEADER_HEIGHT + Inches(0.4)
FOOTER_Y          = Inches(7.0)
BODY_BOTTOM       = FOOTER_Y - Inches(0.15)

TITLE_FONT_SIZE   = Pt(34)
BULLET_FONT_SIZE  = Pt(22)
SUB_BULLET_SIZE   = Pt(19)
INTRO_TITLE_SIZE  = Pt(54)
INTRO_LABEL_SIZE  = Pt(14)
INTRO_BULLET_SIZE = Pt(24)
FOOTER_FONT_SIZE  = Pt(10)

FONT_TITLE        = "Segoe UI Semibold"
FONT_BODY         = "Segoe UI"
WORKSHOP_LABEL    = "Developer Workshop: Azure & M365 · 2026"

BULLET_GLYPH      = "▸"
SUB_PREFIX_HINTS  = ("→", " ", "\t")


def _blank_slide(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])  # Blank


def _add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except AttributeError:
        pass
    return shape


def _new_textbox(slide, left, top, width, height, *, vertical=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    tf.word_wrap = True
    tf.vertical_anchor = vertical
    return box


def _set_run(run, text, *, font, size, color, bold=False):
    run.text = text
    run.font.name = font
    run.font.size = size
    run.font.color.rgb = color
    run.font.bold = bold


def _add_header(slide, title: str) -> None:
    _add_rect(slide, Emu(0), Emu(0), SLIDE_WIDTH, HEADER_HEIGHT, COLOR_DARK)
    _add_rect(slide, Emu(0), HEADER_HEIGHT, SLIDE_WIDTH, ACCENT_HEIGHT, COLOR_PRIMARY)
    box = _new_textbox(
        slide, MARGIN_X, Emu(0),
        CONTENT_WIDTH, HEADER_HEIGHT,
        vertical=MSO_ANCHOR.MIDDLE,
    )
    p = box.text_frame.paragraphs[0]
    _set_run(p.add_run(), title, font=FONT_TITLE, size=TITLE_FONT_SIZE,
             color=COLOR_WHITE, bold=True)


def _add_footer(slide, page: int, total: int) -> None:
    _add_rect(slide, MARGIN_X, FOOTER_Y, CONTENT_WIDTH, Emu(9525), COLOR_RULE)
    label_box = _new_textbox(slide, MARGIN_X, FOOTER_Y + Inches(0.08),
                             Inches(9), Inches(0.3))
    _set_run(label_box.text_frame.paragraphs[0].add_run(),
             WORKSHOP_LABEL, font=FONT_BODY, size=FOOTER_FONT_SIZE, color=COLOR_MUTED)
    page_box = _new_textbox(slide, SLIDE_WIDTH - MARGIN_X - Inches(2),
                            FOOTER_Y + Inches(0.08), Inches(2), Inches(0.3))
    p = page_box.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    _set_run(p.add_run(), f"{page} / {total}", font=FONT_BODY,
             size=FOOTER_FONT_SIZE, color=COLOR_MUTED)


def _is_sub_bullet(line: str) -> bool:
    return line.startswith("   ") or line.lstrip().startswith(SUB_PREFIX_HINTS[0])


def _add_body(slide, bullets: list) -> None:
    body_height = BODY_BOTTOM - BODY_TOP
    box = _new_textbox(slide, MARGIN_X, BODY_TOP, CONTENT_WIDTH, body_height)
    tf = box.text_frame
    for i, line in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if i > 0:
            p.space_before = Pt(8)
        if _is_sub_bullet(line):
            _set_run(p.add_run(), "     ", font=FONT_BODY, size=SUB_BULLET_SIZE,
                     color=COLOR_MUTED)
            _set_run(p.add_run(), line.lstrip(), font=FONT_BODY,
                     size=SUB_BULLET_SIZE, color=COLOR_MUTED)
        else:
            _set_run(p.add_run(), f"{BULLET_GLYPH}  ", font=FONT_BODY,
                     size=BULLET_FONT_SIZE, color=COLOR_PRIMARY, bold=True)
            _set_run(p.add_run(), line, font=FONT_BODY,
                     size=BULLET_FONT_SIZE, color=COLOR_TEXT)


def _set_speaker_notes(slide, notes: list) -> None:
    if not notes:
        return
    # Inline-Aufzählungen (" 1)", " 2)", ...) auf eigene Zeile umbrechen,
    # damit sie in den Speaker Notes optisch hervorstechen.
    rendered = [re.sub(r" (\d+\)) ", r"\n\1 ", line) for line in notes]
    slide.notes_slide.notes_text_frame.text = "\n".join(rendered)


def add_title_slide(prs: Presentation, title: str, subtitle_lines: list,
                    notes: list | None = None) -> None:
    slide = _blank_slide(prs)
    block_width = Inches(5.8)
    _add_rect(slide, Emu(0), Emu(0), block_width, SLIDE_HEIGHT, COLOR_DARK)
    _add_rect(slide, block_width, Emu(0), Inches(0.15), SLIDE_HEIGHT, COLOR_PRIMARY)

    label_box = _new_textbox(slide, Inches(0.7), Inches(0.8),
                             block_width - Inches(1.4), Inches(0.4))
    _set_run(label_box.text_frame.paragraphs[0].add_run(),
             "WORKSHOP", font=FONT_TITLE, size=INTRO_LABEL_SIZE,
             color=COLOR_ACCENT, bold=True)

    title_box = _new_textbox(slide, Inches(0.7), Inches(2.6),
                             block_width - Inches(1.4), Inches(3.5))
    p = title_box.text_frame.paragraphs[0]
    _set_run(p.add_run(), title, font=FONT_TITLE,
             size=INTRO_TITLE_SIZE, color=COLOR_WHITE, bold=True)

    sub_left = block_width + Inches(0.6)
    sub_box = _new_textbox(slide, sub_left, Inches(2.6),
                           SLIDE_WIDTH - sub_left - Inches(0.7), Inches(4))
    for i, line in enumerate(subtitle_lines):
        p = sub_box.text_frame.paragraphs[0] if i == 0 else sub_box.text_frame.add_paragraph()
        if i > 0:
            p.space_before = Pt(14)
        _set_run(p.add_run(), line, font=FONT_BODY,
                 size=INTRO_BULLET_SIZE, color=COLOR_TEXT)

    foot_box = _new_textbox(slide, sub_left, Inches(6.8),
                            SLIDE_WIDTH - sub_left - Inches(0.7), Inches(0.3))
    _set_run(foot_box.text_frame.paragraphs[0].add_run(),
             WORKSHOP_LABEL, font=FONT_BODY, size=FOOTER_FONT_SIZE, color=COLOR_MUTED)
    _set_speaker_notes(slide, notes)


def add_content_slide(prs: Presentation, title: str, bullets: list,
                     page: int, total: int, notes: list | None = None) -> None:
    slide = _blank_slide(prs)
    _add_header(slide, title)
    _add_body(slide, bullets)
    _add_footer(slide, page, total)
    _set_speaker_notes(slide, notes)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the workshop slide deck.")
    parser.add_argument(
        "--output", "-o",
        default="slides.pptx",
        help="Output filename (default: slides.pptx). Use a different name if the file is locked.",
    )
    args = parser.parse_args()

    out_path = Path(__file__).parent / args.output
    prs = Presentation()
    prs.slide_width  = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    total = len(SLIDES)
    first = SLIDES[0]
    add_title_slide(prs, first["title"], first["bullets"], first.get("notes"))

    for idx, slide in enumerate(SLIDES[1:], start=2):
        add_content_slide(prs, slide["title"], slide["bullets"],
                          idx, total, slide.get("notes"))

    prs.save(out_path)
    print(f"Slides geschrieben: {out_path}  ({len(SLIDES)} Folien)")


if __name__ == "__main__":
    main()
