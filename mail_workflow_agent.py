#!/usr/bin/env python3
"""
mail_workflow_agent.py
======================
Campaign email workflow: send, collect replies, remind, and export to Excel.

Usage:
  python mail_workflow_agent.py --config campaign.yaml send
  python mail_workflow_agent.py --config campaign.yaml collect --output output/replies.xlsx
  python mail_workflow_agent.py --config campaign.yaml remind
  python mail_workflow_agent.py --config campaign.yaml cycle  --output output/replies.xlsx
"""

import argparse
import csv
import imaplib
import json
import os
import re
import smtplib
import sys
from datetime import datetime, timezone
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import yaml

try:
    import openpyxl
    from openpyxl import Workbook, load_workbook
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
CONSOLIDATION_FILE = Path("output/pkid_reply_consolidation.xlsx")
CONSOLIDATION_COLS = [
    "ReceivedTime", "Sender", "Subject",
    "Delivered by When", "Delivered to Whom",
    "Delivery Method", "Customer Feedback",
    "CampaignID", "RawSnippet",
]
DEDUP_KEY = ("ReceivedTime", "Sender", "Subject")


# ---------------------------------------------------------------------------
# Config helpers
# ---------------------------------------------------------------------------
def load_config(path: str) -> dict:
    with open(path) as f:
        cfg = yaml.safe_load(f)
    return cfg


def load_contacts(path: str) -> list[dict]:
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def load_template(path: str, name: str = "") -> str:
    with open(path) as f:
        return f.read().replace("{name}", name)


# ---------------------------------------------------------------------------
# State helpers
# ---------------------------------------------------------------------------
def state_path(campaign_id: str) -> Path:
    return Path(f"data/state_{campaign_id}.json")


def load_state(campaign_id: str) -> dict:
    sp = state_path(campaign_id)
    if sp.exists():
        with open(sp) as f:
            return json.load(f)
    return {"sent": [], "replied": []}


def save_state(campaign_id: str, state: dict):
    sp = state_path(campaign_id)
    sp.parent.mkdir(parents=True, exist_ok=True)
    with open(sp, "w") as f:
        json.dump(state, f, indent=2)


# ---------------------------------------------------------------------------
# Field extraction
# ---------------------------------------------------------------------------
BUILTIN_FACR_PATTERNS = {
    "Delivered by When":  r"Delivered by When[?：:]\s*(.+)",
    "Delivered to Whom":  r"Delivered to [Ww]hom[?：:]\s*(.+)",
    "Delivery Method":    r"Delivery [Mm]ethod[：:]\s*(.+)",
    "Customer Feedback":  r"Customer Feedback[：:]\s*(.+)",
}


def extract_fields(body: str, patterns: dict) -> dict:
    """Extract named fields from email body using regex patterns."""
    result = {}
    for field, pattern in patterns.items():
        m = re.search(pattern, body, re.IGNORECASE)
        result[field] = m.group(1).strip() if m else ""
    return result


def extract_facr_fields(body: str, extra_patterns: dict | None = None) -> dict:
    patterns = dict(BUILTIN_FACR_PATTERNS)
    if extra_patterns:
        patterns.update(extra_patterns)
    return extract_fields(body, patterns)


# ---------------------------------------------------------------------------
# Excel / consolidation helpers
# ---------------------------------------------------------------------------
def ensure_consolidation_file() -> Path:
    CONSOLIDATION_FILE.parent.mkdir(parents=True, exist_ok=True)
    if not CONSOLIDATION_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Replies"
        ws.append(CONSOLIDATION_COLS)
        wb.save(CONSOLIDATION_FILE)
    return CONSOLIDATION_FILE


def load_existing_keys(ws) -> set:
    """Return set of (ReceivedTime, Sender, Subject) tuples already in sheet."""
    headers = [c.value for c in ws[1]]
    idx = {h: i for i, h in enumerate(headers)}
    keys = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        key = tuple(str(row[idx[k]]) if row[idx[k]] is not None else "" for k in DEDUP_KEY)
        keys.add(key)
    return keys


def append_rows_to_consolidation(rows: list[dict]) -> tuple[int, Path]:
    """Append rows (dicts) to consolidation file. Returns (appended_count, path)."""
    if not EXCEL_OK:
        raise RuntimeError("openpyxl not installed – run: pip install openpyxl")
    cf = ensure_consolidation_file()
    wb = load_workbook(cf)
    ws = wb["Replies"]
    existing = load_existing_keys(ws)
    appended = 0
    for row in rows:
        key = tuple(str(row.get(k, "")) for k in DEDUP_KEY)
        if key in existing:
            continue
        ws.append([row.get(col, "") for col in CONSOLIDATION_COLS])
        existing.add(key)
        appended += 1
    wb.save(cf)
    return appended, cf


def export_to_excel(rows: list[dict], output_path: str) -> Path:
    """Write rows to a dedicated output Excel file (non-consolidation)."""
    if not EXCEL_OK:
        raise RuntimeError("openpyxl not installed")
    p = Path(output_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Replies"
    ws.append(CONSOLIDATION_COLS)
    for row in rows:
        ws.append([row.get(col, "") for col in CONSOLIDATION_COLS])
    wb.save(p)
    return p


# ---------------------------------------------------------------------------
# Outlook Desktop backend (Windows only)
# ---------------------------------------------------------------------------
def _outlook_send(cfg: dict, contacts: list[dict], state: dict):
    try:
        import win32com.client
    except ImportError:
        print("[ERROR] pywin32 not available. Outlook Desktop backend requires Windows + pywin32.")
        sys.exit(1)
    outlook = win32com.client.Dispatch("Outlook.Application")
    sent_emails = state.get("sent", [])
    for contact in contacts:
        email = contact["email"]
        name = contact.get("name", email)
        subject = cfg["subject"]
        body = load_template(cfg["body_file"], name=name)
        mail = outlook.CreateItem(0)
        mail.To = email
        mail.Subject = subject
        mail.Body = body
        for att in cfg.get("attachments", []):
            if Path(att).exists():
                mail.Attachments.Add(str(Path(att).resolve()))
        mail.Send()
        if email not in sent_emails:
            sent_emails.append(email)
        print(f"  [SENT] {email}")
    state["sent"] = sent_emails


def _outlook_collect(cfg: dict, state: dict) -> list[dict]:
    try:
        import win32com.client
    except ImportError:
        print("[ERROR] pywin32 not available.")
        sys.exit(1)
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)
    cid_tag = f"[CID:{cfg['campaign_id']}]"
    rows = []
    replied_emails = state.get("replied", [])
    for msg in inbox.Items:
        subj = getattr(msg, "Subject", "") or ""
        if cid_tag.lower() not in subj.lower():
            continue
        sender = getattr(msg, "SenderEmailAddress", "") or ""
        received = getattr(msg, "ReceivedTime", None)
        received_str = str(received) if received else ""
        body = getattr(msg, "Body", "") or ""
        fields = extract_facr_fields(body, cfg.get("extract_fields"))
        row = {
            "ReceivedTime": received_str,
            "Sender": sender,
            "Subject": subj,
            "CampaignID": cfg["campaign_id"],
            "RawSnippet": body[:300],
            **fields,
        }
        rows.append(row)
        if sender not in replied_emails:
            replied_emails.append(sender)
    state["replied"] = replied_emails
    return rows


# ---------------------------------------------------------------------------
# SMTP / IMAP backend
# ---------------------------------------------------------------------------
def _smtp_send(cfg: dict, contacts: list[dict], state: dict):
    host = os.environ["SMTP_HOST"]
    port = int(os.environ.get("SMTP_PORT", 587))
    user = os.environ["SMTP_USER"]
    pwd = os.environ["SMTP_PASSWORD"]
    sent_emails = state.get("sent", [])
    with smtplib.SMTP(host, port) as server:
        server.starttls()
        server.login(user, pwd)
        for contact in contacts:
            email = contact["email"]
            name = contact.get("name", email)
            subject = cfg["subject"]
            body = load_template(cfg["body_file"], name=name)
            msg = MIMEMultipart()
            msg["From"] = user
            msg["To"] = email
            msg["Subject"] = subject
            msg.attach(MIMEText(body, "plain"))
            for att_path in cfg.get("attachments", []):
                p = Path(att_path)
                if p.exists():
                    with open(p, "rb") as f:
                        part = MIMEApplication(f.read(), Name=p.name)
                    part["Content-Disposition"] = f'attachment; filename="{p.name}"'
                    msg.attach(part)
            server.sendmail(user, email, msg.as_string())
            if email not in sent_emails:
                sent_emails.append(email)
            print(f"  [SENT] {email}")
    state["sent"] = sent_emails


def _imap_collect(cfg: dict, state: dict) -> list[dict]:
    host = os.environ["IMAP_HOST"]
    port = int(os.environ.get("IMAP_PORT", 993))
    user = os.environ["IMAP_USER"]
    pwd = os.environ["IMAP_PASSWORD"]
    cid_tag = f"[CID:{cfg['campaign_id']}]"
    folder = cfg.get("imap_folder", "INBOX")
    rows = []
    replied_emails = state.get("replied", [])
    with imaplib.IMAP4_SSL(host, port) as imap:
        imap.login(user, pwd)
        imap.select(folder)
        _, data = imap.search(None, f'SUBJECT "{cid_tag}"')
        for num in data[0].split():
            _, msg_data = imap.fetch(num, "(RFC822)")
            import email as emaillib
            msg = emaillib.message_from_bytes(msg_data[0][1])
            sender = msg.get("From", "")
            received_str = msg.get("Date", "")
            subject = msg.get("Subject", "")
            body = ""
            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == "text/plain":
                        body = part.get_payload(decode=True).decode(errors="replace")
                        break
            else:
                body = msg.get_payload(decode=True).decode(errors="replace")
            fields = extract_facr_fields(body, cfg.get("extract_fields"))
            row = {
                "ReceivedTime": received_str,
                "Sender": sender,
                "Subject": subject,
                "CampaignID": cfg["campaign_id"],
                "RawSnippet": body[:300],
                **fields,
            }
            rows.append(row)
            if sender not in replied_emails:
                replied_emails.append(sender)
    state["replied"] = replied_emails
    return rows


# ---------------------------------------------------------------------------
# Public workflow commands
# ---------------------------------------------------------------------------
def cmd_send(cfg: dict):
    contacts = load_contacts(cfg["contact_file"])
    state = load_state(cfg["campaign_id"])
    backend = cfg.get("mail_backend", "outlook_desktop")
    print(f"[SEND] Campaign '{cfg['campaign_id']}' via {backend} → {len(contacts)} contacts")
    if backend == "outlook_desktop":
        _outlook_send(cfg, contacts, state)
    elif backend == "smtp_imap":
        _smtp_send(cfg, contacts, state)
    else:
        raise ValueError(f"Unknown backend: {backend}")
    save_state(cfg["campaign_id"], state)
    print(f"[DONE] State saved to {state_path(cfg['campaign_id'])}")


def cmd_collect(cfg: dict, output_path: str | None = None) -> list[dict]:
    state = load_state(cfg["campaign_id"])
    backend = cfg.get("mail_backend", "outlook_desktop")
    print(f"[COLLECT] Scanning replies for campaign '{cfg['campaign_id']}' via {backend}")
    if backend == "outlook_desktop":
        rows = _outlook_collect(cfg, state)
    elif backend == "smtp_imap":
        rows = _imap_collect(cfg, state)
    else:
        raise ValueError(f"Unknown backend: {backend}")
    save_state(cfg["campaign_id"], state)
    print(f"  Matched replies: {len(rows)}")
    if output_path and EXCEL_OK:
        p = export_to_excel(rows, output_path)
        print(f"  Exported → {p}")
    appended, cf = append_rows_to_consolidation(rows)
    print(f"  Appended {appended} new row(s) to consolidation file → {cf}")
    return rows


def cmd_remind(cfg: dict):
    contacts = load_contacts(cfg["contact_file"])
    state = load_state(cfg["campaign_id"])
    replied = set(state.get("replied", []))
    pending = [c for c in contacts if c["email"] not in replied]
    backend = cfg.get("mail_backend", "outlook_desktop")
    print(f"[REMIND] {len(pending)} non-responders via {backend}")
    if not pending:
        print("  No reminders needed.")
        return
    remind_cfg = dict(cfg)
    remind_cfg["subject"] = cfg.get("reminder_subject", "Reminder - " + cfg["subject"])
    remind_cfg["body_file"] = cfg.get("reminder_body_file", cfg["body_file"])
    if backend == "outlook_desktop":
        _outlook_send(remind_cfg, pending, state)
    elif backend == "smtp_imap":
        _smtp_send(remind_cfg, pending, state)
    save_state(cfg["campaign_id"], state)


def cmd_cycle(cfg: dict, output_path: str | None = None):
    cmd_collect(cfg, output_path)
    cmd_remind(cfg)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="Mail Workflow Agent")
    parser.add_argument("--config", required=True, help="Path to campaign YAML config")
    parser.add_argument("command", choices=["send", "collect", "remind", "cycle"])
    parser.add_argument("--output", default=None, help="Output Excel path (collect/cycle)")
    args = parser.parse_args()

    cfg = load_config(args.config)
    if args.command == "send":
        cmd_send(cfg)
    elif args.command == "collect":
        cmd_collect(cfg, args.output)
    elif args.command == "remind":
        cmd_remind(cfg)
    elif args.command == "cycle":
        cmd_cycle(cfg, args.output)


if __name__ == "__main__":
    main()
