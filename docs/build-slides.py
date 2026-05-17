"""
build-slides.py
===============
Reproduzierbarer Generator fuer docs/slides.pptx.

Erzeugt aus dem hier eingebetteten Slide-Skript ein Workshop-Deck.
Das Deck ist bewusst sparsam (kein Branding, keine Bilder) — die
Trainer:innen sollen darueber schreiben koennen.

Voraussetzungen:
    pip install python-pptx

Aufruf:
    python build-slides.py
        -> erzeugt docs/slides.pptx im selben Verzeichnis
    python build-slides.py --output slides.new.pptx
        -> erzeugt eine alternative Datei (nuetzlich, wenn slides.pptx in
           PowerPoint geoeffnet und damit gesperrt ist)
"""

import argparse
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------------------
# Slide-Definitionen
# ---------------------------------------------------------------------------
# Format: (title, [bullet_lines]) oder (title, body_text) fuer Section-Header
SLIDES = [
    ("Upload Counter Function",
     ["Workshop-Sample fuer SharePoint-on-prem Devs",
      "Brueckenschlag in die M365-/Azure-Welt",
      "PowerShell + PnP.PowerShell + Managed Identity"]),

    ("Was wir bauen",
     ["Datei-Upload in einer SP-Bibliothek",
      "→ Azure Function reagiert (3 Trigger-Varianten)",
      "→ Counter pro Uploader in einer SP-Liste",
      "Alles konfigurierbar (Library, Liste, Site via App Settings)"]),

    ("Architektur (High-Level)",
     ["Bibliothek 'WorkshopUploads' → Trigger",
      "Function App (PowerShell 7.4, Flex Consumption, Linux)",
      "Storage Queue 'upload-events' (Entkopplung)",
      "Storage Table 'WebhookState' (ChangeToken)",
      "Liste 'UploadCounters' (UPN, DisplayName, Count, LastUpload)"]),

    ("Brueckenschlag von on-prem nach cloud",
     ["Event Receiver (on-prem) → Webhook / Graph Notification (cloud)",
      "Hochberechtigt-User → Managed Identity",
      "Server-Object-Model → REST + PnP.PowerShell",
      "PowerShell bleibt das gemeinsame Werkzeug"]),

    ("3 Trigger-Varianten",
     ["A) SharePoint-Webhook  → klassisch, naechste am on-prem-Modell",
      "B) Graph Change Notification → modern, multi-workload",
      "C) Power Automate Cloud Flow → low-code-Bridge",
      "Alle drei deployen wir und vergleichen sie"]),

    ("Warum Queue zwischen Receiver und Verarbeitung?",
     ["SP-Webhook-Limit: Antwort innerhalb 5 Sekunden",
      "Flex Consumption + Always-Ready entschaerft Cold-Start",
      "Queue bleibt: Retry, Lastpufferung, sauberes Pattern",
      "Receiver quittiert sofort, Worker macht die Arbeit"]),

    ("Managed Identity — was ist das?",
     ["Service-Konto, das Azure fuer dich verwaltet",
      "Keine Secrets, keine Certs, keine Rotation",
      "Mit Connect-PnPOnline -ManagedIdentity einsatzbereit",
      "Permissions zweistufig: App-Role + Site-Permission"]),

    ("Token-Bezug — wie kommt es in die Function?",
     ["Host injiziert 2 Env-Vars: IDENTITY_ENDPOINT + IDENTITY_HEADER",
      "Function macht HTTP GET auf $env:IDENTITY_ENDPOINT",
      "Pflicht-Header X-IDENTITY-HEADER = $env:IDENTITY_HEADER",
      "Antwort: JWT-Bearer-Token fuer die Ziel-Resource (Graph, SP, ...)",
      "Connect-PnPOnline -ManagedIdentity ruft das intern auf",
      "Wir zeigen den Raw-Call 1x in der Enrichment-Uebung"]),

    ("Schutz gegen missbraeuchlichen Token-Bezug",
     ["Endpoint nur lokal erreichbar — von aussen nicht routbar:",
      "   VM:       169.254.169.254 (Link-Local)",
      "   Function: 127.0.0.1:<port> (Loopback im Container)",
      "Pflicht-Header gegen SSRF-Trickreien:",
      "   VM:       Metadata: true",
      "   Function: X-IDENTITY-HEADER (per Instanz rotierter Secret)",
      "Token bindet via aud-Claim an EINE Ziel-Resource",
      "Kein Secret im Code / KeyVault — die Abwesenheit IST der Witz"]),

    ("Permission-Modell: zwei Stufen",
     ["1) App-Permission auf Microsoft Graph",
      "   → Sites.Selected (Best Practice)",
      "   → Sites.FullControl.All (Anti-Pattern)",
      "2) Site-spezifische Permission",
      "   → POST /sites/{id}/permissions mit roles:[write]"]),

    ("Sites.Selected — Best Practice",
     ["Tenant-Admin Consent einmalig",
      "Pro Site explizit: 'darf nur DIESE Site beschreiben'",
      "Andere Sites bleiben unzugaenglich",
      "Verifikation: GET /sites/{id}/permissions zeigt deine MI"]),

    ("Sites.FullControl.All — Anti-Pattern",
     ["Tenant-weiter Schreibzugriff fuer eine einzige Function",
      "Sample 'funktioniert' weiter — und genau das ist gefaehrlich",
      "Lab: GET-AppRoleAssignments macht das Problem sichtbar",
      "Diskussion: Welcher Schaden ist denkbar?"]),

    ("Trigger-Vergleich",
     ["SP-Webhook:           6 Mon. Lifetime, ChangeLog-Lookup noetig",
      "Graph Notification:   ~3 Tage Lifetime, ChangeLog-Lookup noetig",
      "Power Automate:       kein Renewal, Trigger liefert User direkt",
      "Komplexitaet: Flow < Webhook ≈ Graph"]),

    ("Renewals nicht vergessen",
     ["SP-Webhooks: max 6 Monate",
      "Graph-Subscriptions: max ~3 Tage",
      "Timer-Trigger laeuft taeglich um 02:00 UTC",
      "Verlaengert alle Subs automatisch"]),

    ("Hands-On Roadmap",
     ["1. Site provisionieren (PnP-Template)",
      "2. Azure-Infra deployen (deploy.ps1)",
      "3. MI berechtigen (grant-sites-selected.ps1)",
      "4. Function-Code deployen (func publish)",
      "5. Eine der 3 Subscriptions registrieren + testen",
      "6. Anti-Pattern ausprobieren + diskutieren"]),

    ("Diskussionsfragen",
     ["Welche Variante in einem Tenant mit 100 Bibliotheken?",
      "Welche ist am robustesten gegen Function-App-Ausfall?",
      "Wie auditierst du, dass die MI nicht zu viel darf?",
      "Welcher On-Prem-Reflex ist hier eine Falle?"]),

    ("Take-aways",
     ["Managed Identity > Secrets",
      "Sites.Selected > Sites.FullControl.All",
      "Receiver schnell, Worker entkoppelt",
      "Drei Trigger-Welten, eine Anwendungsdomaene",
      "PowerShell bleibt produktiv — auch in der Cloud"]),

    ("Vielen Dank!",
     ["Repo: BG-Phoenics/upload-counter-function/",
      "Lab: docs/lab-anleitung.md",
      "Architektur: docs/architektur.md",
      "Fragen?"]),
]

TITLE_FONT_SIZE   = Pt(36)
BULLET_FONT_SIZE  = Pt(20)
INTRO_FONT_SIZE   = Pt(28)


def add_title_slide(prs: Presentation, title: str, subtitle_lines: list) -> None:
    layout = prs.slide_layouts[0]   # Title slide
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title
    subtitle = slide.placeholders[1]
    subtitle.text = "\n".join(subtitle_lines)
    for para in subtitle.text_frame.paragraphs:
        for run in para.runs:
            run.font.size = INTRO_FONT_SIZE


def add_bullet_slide(prs: Presentation, title: str, bullets: list) -> None:
    layout = prs.slide_layouts[1]   # Title and content
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title

    body = slide.placeholders[1]
    tf = body.text_frame
    tf.word_wrap = True

    for i, line in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.level = 0
        for run in p.runs:
            run.font.size = BULLET_FONT_SIZE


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
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    title, body = SLIDES[0]
    add_title_slide(prs, title, body)

    for title, bullets in SLIDES[1:]:
        add_bullet_slide(prs, title, bullets)

    prs.save(out_path)
    print(f"Slides geschrieben: {out_path}  ({len(SLIDES)} Folien)")


if __name__ == "__main__":
    main()
