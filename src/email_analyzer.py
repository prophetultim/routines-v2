#!/usr/bin/env python3
"""
Email Priority Analyzer - Daily morning email triage.
Fetches last 24h of emails, classifies them, and generates an executive briefing.
"""

import os
import sys
import json
import base64
import re
import logging
from datetime import datetime, timedelta, timezone
from email import message_from_bytes
from email.header import decode_header
from typing import Optional

from anthropic import Anthropic
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.compose",
]

ANALYSIS_PROMPT = """\
Tu es un assistant exécutif de haut niveau chargé d'analyser des e-mails professionnels. \
Aujourd'hui nous sommes le {today}.

Voici les e-mails reçus depuis hier {since} :

{emails_json}

---

## Mission

### 1. Classification par priorité
Classe chaque e-mail dans l'une de ces catégories :
- **URGENT** : Nécessite une action immédiate aujourd'hui
- **IMPORTANT** : À traiter dans la journée
- **A_TRAITER_PLUS_TARD** : Peut attendre 2-3 jours
- **INFORMATION** : FYI, pas d'action requise
- **SPAM** : Indésirable, sans valeur

### 2. Pour chaque e-mail URGENT ou IMPORTANT, fournis :
- Résumé (2-3 phrases max)
- Actions concrètes à réaliser
- Deadlines ou dates clés
- Réponse attendue : OUI / NON
- Brouillon de réponse courte et professionnelle (si réponse attendue)
- Signalement spécial si : contrat, facture, RH, client, projet critique, conflit, sensibilité juridique

### 3. Génère ensuite :
- To-do list priorisée (numérotée)
- Les 3 sujets les plus critiques de la journée
- Risques ou blocages potentiels
- Recommandations d'action les plus efficaces

---

## Format de réponse exigé (JSON strict)

Retourne UNIQUEMENT du JSON valide, sans markdown, sans backticks, sans commentaires.

{{
  "resume_executif": {{
    "date": "YYYY-MM-DD",
    "nombre_total": 0,
    "urgent": 0,
    "important": 0,
    "a_traiter_plus_tard": 0,
    "information": 0,
    "spam": 0,
    "sujets_critiques": ["sujet1", "sujet2", "sujet3"],
    "risques": ["risque1"],
    "recommandations": ["recommandation1"]
  }},
  "emails_prioritaires": [
    {{
      "id": "email_id",
      "de": "expediteur@exemple.com",
      "sujet": "Objet de l'email",
      "priorite": "URGENT",
      "resume": "Résumé en 2-3 phrases.",
      "actions": ["Action 1", "Action 2"],
      "deadline": "2024-01-15 ou null",
      "reponse_attendue": true,
      "brouillon_reponse": "Bonjour, ...",
      "signalement": null,
      "tags": ["contrat", "client"]
    }}
  ],
  "todo_list": [
    {{"priorite": 1, "action": "Description", "contexte": "Email sujet X"}}
  ],
  "points_en_attente": [
    {{"sujet": "Description", "depuis": "2024-01-14", "contact": "nom@exemple.com"}}
  ]
}}
"""


def decode_mime_str(value: str) -> str:
    parts = decode_header(value)
    decoded = []
    for part, enc in parts:
        if isinstance(part, bytes):
            decoded.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            decoded.append(part)
    return " ".join(decoded)


def extract_body(payload: dict) -> str:
    """Recursively extract plain-text body from Gmail payload."""
    mime_type = payload.get("mimeType", "")
    if mime_type == "text/plain":
        data = payload.get("body", {}).get("data", "")
        if data:
            return base64.urlsafe_b64decode(data).decode("utf-8", errors="replace")
    if mime_type.startswith("multipart/"):
        for part in payload.get("parts", []):
            result = extract_body(part)
            if result:
                return result
    return ""


def get_gmail_service():
    token_json = os.environ.get("GMAIL_TOKEN_JSON")
    if not token_json:
        log.error("GMAIL_TOKEN_JSON environment variable not set.")
        sys.exit(1)

    creds_data = json.loads(token_json)
    creds = Credentials(
        token=creds_data.get("token"),
        refresh_token=creds_data.get("refresh_token"),
        token_uri=creds_data.get("token_uri", "https://oauth2.googleapis.com/token"),
        client_id=creds_data.get("client_id"),
        client_secret=creds_data.get("client_secret"),
        scopes=SCOPES,
    )

    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
        log.info("Gmail token refreshed.")

    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def fetch_emails_since_yesterday(service) -> list[dict]:
    since = datetime.now(timezone.utc) - timedelta(hours=24)
    query = f"after:{int(since.timestamp())} in:inbox"
    log.info("Fetching emails with query: %s", query)

    result = service.users().messages().list(userId="me", q=query, maxResults=50).execute()
    messages = result.get("messages", [])
    log.info("Found %d messages.", len(messages))

    emails = []
    for msg_ref in messages:
        msg = service.users().messages().get(
            userId="me", id=msg_ref["id"], format="full"
        ).execute()

        headers = {h["name"]: h["value"] for h in msg["payload"]["headers"]}
        subject = decode_mime_str(headers.get("Subject", "(sans objet)"))
        sender = decode_mime_str(headers.get("From", "inconnu"))
        date_str = headers.get("Date", "")
        body = extract_body(msg["payload"])

        # Truncate long bodies to keep prompt manageable
        if len(body) > 2000:
            body = body[:2000] + "\n[... message tronqué ...]"

        emails.append({
            "id": msg_ref["id"],
            "de": sender,
            "sujet": subject,
            "date": date_str,
            "corps": body.strip(),
        })

    return emails


def analyze_with_claude(emails: list[dict]) -> dict:
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        log.error("ANTHROPIC_API_KEY environment variable not set.")
        sys.exit(1)

    client = Anthropic(api_key=api_key)

    now = datetime.now(timezone.utc)
    since = (now - timedelta(hours=24)).strftime("%d/%m/%Y %H:%M")

    prompt = ANALYSIS_PROMPT.format(
        today=now.strftime("%d/%m/%Y"),
        since=since,
        emails_json=json.dumps(emails, ensure_ascii=False, indent=2),
    )

    log.info("Sending %d emails to Claude for analysis...", len(emails))

    response = client.messages.create(
        model="claude-opus-4-7",
        max_tokens=4096,
        messages=[{"role": "user", "content": prompt}],
    )

    raw = response.content[0].text.strip()

    # Strip markdown code fences if Claude wraps anyway
    raw = re.sub(r"^```(?:json)?\n?", "", raw)
    raw = re.sub(r"\n?```$", "", raw)

    return json.loads(raw)


def format_report(analysis: dict) -> str:
    now = datetime.now(timezone.utc).strftime("%d/%m/%Y %H:%M")
    r = analysis.get("resume_executif", {})
    lines = []

    lines.append(f"# BRIEFING MATINAL — {now} UTC")
    lines.append("")

    # Executive summary
    lines.append("## RÉSUMÉ EXÉCUTIF")
    lines.append(f"**Emails analysés :** {r.get('nombre_total', 0)}  |  "
                 f"🔴 Urgent: {r.get('urgent', 0)}  |  "
                 f"🟠 Important: {r.get('important', 0)}  |  "
                 f"🟡 À traiter: {r.get('a_traiter_plus_tard', 0)}  |  "
                 f"🔵 Info: {r.get('information', 0)}  |  "
                 f"⚫ Spam: {r.get('spam', 0)}")
    lines.append("")

    lines.append("### 3 SUJETS CRITIQUES DU JOUR")
    for i, s in enumerate(r.get("sujets_critiques", []), 1):
        lines.append(f"{i}. {s}")
    lines.append("")

    if r.get("risques"):
        lines.append("### ⚠️ RISQUES / BLOCAGES")
        for risk in r["risques"]:
            lines.append(f"- {risk}")
        lines.append("")

    if r.get("recommandations"):
        lines.append("### RECOMMANDATIONS")
        for rec in r["recommandations"]:
            lines.append(f"- {rec}")
        lines.append("")

    # Priority table
    emails_p = analysis.get("emails_prioritaires", [])
    if emails_p:
        lines.append("---")
        lines.append("## TABLEAU DES E-MAILS PRIORITAIRES")
        lines.append("")
        priority_icon = {
            "URGENT": "🔴", "IMPORTANT": "🟠",
            "A_TRAITER_PLUS_TARD": "🟡", "INFORMATION": "🔵", "SPAM": "⚫"
        }

        for e in emails_p:
            icon = priority_icon.get(e.get("priorite", ""), "")
            lines.append(f"### {icon} [{e.get('priorite')}] {e.get('sujet', '')}")
            lines.append(f"**De :** {e.get('de', '')}  |  **Deadline :** {e.get('deadline') or 'aucune'}")
            if e.get("signalement"):
                lines.append(f"**⚠️ SIGNALEMENT :** {e['signalement']}")
            lines.append("")
            lines.append(f"**Résumé :** {e.get('resume', '')}")
            if e.get("actions"):
                lines.append("**Actions :**")
                for a in e["actions"]:
                    lines.append(f"  - {a}")
            if e.get("reponse_attendue") and e.get("brouillon_reponse"):
                lines.append("")
                lines.append("**Brouillon de réponse :**")
                lines.append(f"> {e['brouillon_reponse']}")
            lines.append("")

    # To-do list
    todo = analysis.get("todo_list", [])
    if todo:
        lines.append("---")
        lines.append("## TO-DO LIST PRIORISÉE")
        for t in todo:
            lines.append(f"{t.get('priorite', '-')}. **{t.get('action', '')}**  ← {t.get('contexte', '')}")
        lines.append("")

    # Pending
    pending = analysis.get("points_en_attente", [])
    if pending:
        lines.append("---")
        lines.append("## POINTS EN ATTENTE")
        for p in pending:
            lines.append(f"- **{p.get('sujet', '')}** (depuis {p.get('depuis', '?')}) — {p.get('contact', '')}")
        lines.append("")

    return "\n".join(lines)


def save_report(report: str):
    output_dir = os.environ.get("REPORT_OUTPUT_DIR", "reports")
    os.makedirs(output_dir, exist_ok=True)
    filename = f"{output_dir}/briefing_{datetime.now(timezone.utc).strftime('%Y-%m-%d')}.md"
    with open(filename, "w", encoding="utf-8") as f:
        f.write(report)
    log.info("Report saved: %s", filename)
    return filename


def create_summary_draft(service, report: str):
    """Creates a Gmail draft with the daily briefing (optional)."""
    user_email = os.environ.get("SUMMARY_RECIPIENT_EMAIL")
    if not user_email:
        return

    import email.mime.text
    msg = email.mime.text.MIMEText(report, "plain", "utf-8")
    msg["To"] = user_email
    msg["Subject"] = f"Briefing matinal — {datetime.now(timezone.utc).strftime('%d/%m/%Y')}"

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode()
    service.users().drafts().create(
        userId="me", body={"message": {"raw": raw}}
    ).execute()
    log.info("Draft summary created for %s", user_email)


def main():
    log.info("=== Email Priority Analyzer starting ===")

    service = get_gmail_service()
    emails = fetch_emails_since_yesterday(service)

    if not emails:
        log.info("No new emails in the last 24h. Exiting.")
        print("## BRIEFING MATINAL\n\nAucun e-mail reçu depuis hier. Boîte vide. ✅")
        return

    analysis = analyze_with_claude(emails)
    report = format_report(analysis)

    print(report)
    save_report(report)

    if os.environ.get("CREATE_GMAIL_DRAFT", "false").lower() == "true":
        create_summary_draft(service, report)

    log.info("=== Analysis complete ===")


if __name__ == "__main__":
    main()
