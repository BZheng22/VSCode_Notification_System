import argparse
import csv
import datetime as dt
import email
import imaplib
import json
import re
import smtplib
from dataclasses import dataclass
from email.message import EmailMessage
from email.policy import default
from email.utils import formataddr, make_msgid, parseaddr
from pathlib import Path
from typing import Dict, List, Optional

import yaml
from dotenv import load_dotenv
from openpyxl import Workbook

try:
    import win32com.client  # type: ignore
except ImportError:
    win32com = None


DATA_DIR = Path("data")


@dataclass
class Contact:
    name: str
    email: str


class MailWorkflowAgent:
    def __init__(self, config_path: Path) -> None:
        load_dotenv()
        self.config_path = config_path
        self.config = self._load_yaml(config_path)

        self.campaign_id = self.config["campaign_id"]
        self.mail_backend = self.config.get("mail_backend", "smtp_imap").lower()
        self.subject = self.config["subject"]
        self.contact_file = Path(self.config["contact_file"])
        self.body_file = Path(self.config["body_file"])
        self.reminder_subject = self.config.get("reminder_subject", f"Reminder: {self.subject}")
        self.reminder_body_file = Path(self.config.get("reminder_body_file", self.body_file))
        self.auto_remind_after_hours = int(self.config.get("auto_remind_after_hours", 0))
        self.attachments = [Path(p) for p in self.config.get("attachments", [])]
        self.extract_fields = self.config.get("extract_fields", {})

        self.smtp_host = ""
        self.smtp_port = 0
        self.smtp_user = ""
        self.smtp_pass = ""
        self.smtp_use_ssl = True

        self.imap_host = ""
        self.imap_port = 0
        self.imap_user = ""
        self.imap_pass = ""
        self.imap_use_ssl = True
        self.imap_folder = self.config.get("imap_folder", "INBOX")
        self.from_name = self._env("FROM_NAME", "Mail Workflow Agent")
        self.from_email = self._env("FROM_EMAIL", "")

        if self.mail_backend == "smtp_imap":
            self.smtp_host = self._env("SMTP_HOST")
            self.smtp_port = int(self._env("SMTP_PORT"))
            self.smtp_user = self._env("SMTP_USER")
            self.smtp_pass = self._env("SMTP_PASS")
            self.smtp_use_ssl = self._env("SMTP_USE_SSL", "true").lower() == "true"

            self.imap_host = self._env("IMAP_HOST")
            self.imap_port = int(self._env("IMAP_PORT"))
            self.imap_user = self._env("IMAP_USER")
            self.imap_pass = self._env("IMAP_PASS")
            self.imap_use_ssl = self._env("IMAP_USE_SSL", "true").lower() == "true"
            if not self.from_email:
                self.from_email = self.smtp_user
        elif self.mail_backend == "outlook_desktop":
            if win32com is None:
                raise ImportError(
                    "pywin32 is required for outlook_desktop backend. "
                    "Install dependencies from requirements.txt first."
                )
        else:
            raise ValueError(
                "mail_backend must be either 'smtp_imap' or 'outlook_desktop'"
            )

        DATA_DIR.mkdir(parents=True, exist_ok=True)
        self.state_path = DATA_DIR / f"state_{self.campaign_id}.json"

    @staticmethod
    def _load_yaml(path: Path) -> Dict:
        with path.open("r", encoding="utf-8") as f:
            data = yaml.safe_load(f)
        if not isinstance(data, dict):
            raise ValueError("Config file must be a YAML object")
        return data

    @staticmethod
    def _env(key: str, default_value: Optional[str] = None) -> str:
        import os

        value = os.getenv(key, default_value)
        if value is None:
            raise ValueError(f"Missing environment variable: {key}")
        return value

    def _load_contacts(self) -> List[Contact]:
        contacts: List[Contact] = []
        with self.contact_file.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            required = {"name", "email"}
            missing = required - set(reader.fieldnames or [])
            if missing:
                raise ValueError(f"contact_file missing columns: {sorted(missing)}")

            for row in reader:
                email_value = (row.get("email") or "").strip().lower()
                name_value = (row.get("name") or "").strip()
                if email_value:
                    contacts.append(Contact(name=name_value, email=email_value))

        if not contacts:
            raise ValueError("No contacts loaded from contact_file")
        return contacts

    def _read_text(self, file_path: Path) -> str:
        return file_path.read_text(encoding="utf-8")

    def _subject_with_tag(self, subject: str) -> str:
        tag = f"[CID:{self.campaign_id}]"
        return subject if tag in subject else f"{subject} {tag}"

    @staticmethod
    def _render_template(content: str, contact: Contact) -> str:
        return content.replace("{name}", contact.name).replace("{email}", contact.email)

    def _load_state(self) -> Dict:
        if not self.state_path.exists():
            return {
                "campaign_id": self.campaign_id,
                "subject": self.subject,
                "sent_at": None,
                "sent": {},
                "replies": {},
            }
        with self.state_path.open("r", encoding="utf-8") as f:
            return json.load(f)

    def _save_state(self, state: Dict) -> None:
        with self.state_path.open("w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)

    def _build_message(
        self,
        to_contact: Contact,
        subject: str,
        body: str,
        attachments: Optional[List[Path]] = None,
        reply_to_message_id: Optional[str] = None,
    ) -> EmailMessage:
        msg = EmailMessage()
        msg["From"] = formataddr((self.from_name, self.from_email))
        msg["To"] = formataddr((to_contact.name, to_contact.email))
        msg["Subject"] = self._subject_with_tag(subject)
        msg["Message-ID"] = make_msgid()
        msg["X-Campaign-ID"] = self.campaign_id
        if reply_to_message_id:
            msg["In-Reply-To"] = reply_to_message_id
            msg["References"] = reply_to_message_id

        msg.set_content(body)

        for path in attachments or []:
            if not path.exists():
                raise FileNotFoundError(f"Attachment not found: {path}")
            mime_maintype, mime_subtype = "application", "octet-stream"
            content = path.read_bytes()
            msg.add_attachment(
                content,
                maintype=mime_maintype,
                subtype=mime_subtype,
                filename=path.name,
            )

        return msg

    def _smtp_client(self):
        if self.smtp_use_ssl:
            client = smtplib.SMTP_SSL(self.smtp_host, self.smtp_port)
        else:
            client = smtplib.SMTP(self.smtp_host, self.smtp_port)
            client.starttls()
        client.login(self.smtp_user, self.smtp_pass)
        return client

    def _imap_client(self):
        if self.imap_use_ssl:
            client = imaplib.IMAP4_SSL(self.imap_host, self.imap_port)
        else:
            client = imaplib.IMAP4(self.imap_host, self.imap_port)
        client.login(self.imap_user, self.imap_pass)
        return client

    def _outlook_namespace(self):
        if win32com is None:
            raise RuntimeError("pywin32 is not installed")
        app = win32com.client.Dispatch("Outlook.Application")
        return app.GetNamespace("MAPI"), app

    def _send_via_outlook(
        self,
        to_contact: Contact,
        subject: str,
        body: str,
        attachments: Optional[List[Path]] = None,
    ) -> str:
        _, app = self._outlook_namespace()
        mail = app.CreateItem(0)
        mail.To = to_contact.email
        mail.Subject = self._subject_with_tag(subject)
        mail.Body = body
        for path in attachments or []:
            if not path.exists():
                raise FileNotFoundError(f"Attachment not found: {path}")
            mail.Attachments.Add(str(path.resolve()))
        mail.Send()

        # Outlook COM does not provide internet Message-ID before send.
        return f"outlook:{to_contact.email}:{dt.datetime.now(dt.timezone.utc).isoformat()}"

    @staticmethod
    def _extract_sender_email_outlook(mail_item) -> str:
        sender = (getattr(mail_item, "SenderEmailAddress", "") or "").strip().lower()
        if sender and not sender.upper().startswith("/O="):
            return sender

        try:
            pa = mail_item.PropertyAccessor
            # PR_SMTP_ADDRESS
            smtp_addr = pa.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001E")
            return (smtp_addr or "").strip().lower()
        except Exception:
            return sender

    def send_initial_emails(self) -> None:
        contacts = self._load_contacts()
        body_template = self._read_text(self.body_file)
        state = self._load_state()

        sent_count = 0
        if self.mail_backend == "smtp_imap":
            with self._smtp_client() as smtp:
                for contact in contacts:
                    if contact.email in state["sent"]:
                        continue
                    body = self._render_template(body_template, contact)
                    msg = self._build_message(contact, self.subject, body, self.attachments)
                    smtp.send_message(msg)
                    state["sent"][contact.email] = {
                        "name": contact.name,
                        "message_id": msg["Message-ID"],
                        "sent_at": dt.datetime.now(dt.timezone.utc).isoformat(),
                    }
                    sent_count += 1
        else:
            for contact in contacts:
                if contact.email in state["sent"]:
                    continue
                body = self._render_template(body_template, contact)
                outlook_id = self._send_via_outlook(contact, self.subject, body, self.attachments)
                state["sent"][contact.email] = {
                    "name": contact.name,
                    "message_id": outlook_id,
                    "sent_at": dt.datetime.now(dt.timezone.utc).isoformat(),
                }
                sent_count += 1

        if state.get("sent_at") is None and state["sent"]:
            state["sent_at"] = dt.datetime.now(dt.timezone.utc).isoformat()

        self._save_state(state)
        print(f"Sent {sent_count} new email(s).")

    @staticmethod
    def _decode_payload(msg: email.message.Message) -> str:
        if msg.is_multipart():
            for part in msg.walk():
                if part.get_content_type() == "text/plain":
                    payload = part.get_payload(decode=True)
                    charset = part.get_content_charset() or "utf-8"
                    if payload:
                        return payload.decode(charset, errors="replace")
            return ""

        payload = msg.get_payload(decode=True)
        if payload is None:
            return ""
        charset = msg.get_content_charset() or "utf-8"
        return payload.decode(charset, errors="replace")

    def _match_campaign_reply(self, msg: email.message.Message, sent_message_ids: set) -> bool:
        x_campaign_id = (msg.get("X-Campaign-ID") or "").strip()
        if x_campaign_id == self.campaign_id:
            return True

        subject = msg.get("Subject", "")
        if f"[CID:{self.campaign_id}]" in subject:
            return True

        references = (msg.get("References") or "") + " " + (msg.get("In-Reply-To") or "")
        for mid in sent_message_ids:
            if mid and mid in references:
                return True

        return False

    def _extract_fields(self, body_text: str) -> Dict[str, str]:
        extracted: Dict[str, str] = {}
        for field_name, pattern in self.extract_fields.items():
            try:
                match = re.search(pattern, body_text, flags=re.IGNORECASE | re.MULTILINE)
            except re.error as e:
                raise ValueError(f"Invalid regex for field '{field_name}': {e}") from e
            extracted[field_name] = match.group(1).strip() if match else ""
        return extracted

    def collect_replies_and_export_excel(self, excel_output: Path) -> None:
        state = self._load_state()
        sent = state.get("sent", {})
        if not sent:
            print("No sent emails found in state. Run send first.")
            return

        if self.mail_backend == "outlook_desktop":
            new_replies = self._collect_replies_from_outlook(state)
            self._save_state(state)
            self._write_excel(excel_output, state)
            print(f"Collected {new_replies} new repl(y/ies). Excel saved to: {excel_output}")
            return

        sent_message_ids = {item.get("message_id", "") for item in sent.values()}
        since_date = dt.datetime.fromisoformat(state["sent_at"]).strftime("%d-%b-%Y")

        new_replies = 0
        with self._imap_client() as imap:
            status, _ = imap.select(self.imap_folder)
            if status != "OK":
                raise RuntimeError(f"Unable to open mailbox folder: {self.imap_folder}")

            status, data = imap.search(None, f'(SINCE "{since_date}")')
            if status != "OK":
                raise RuntimeError("IMAP search failed")

            for msg_id in data[0].split():
                status, msg_data = imap.fetch(msg_id, "(RFC822)")
                if status != "OK" or not msg_data or not msg_data[0]:
                    continue

                raw_bytes = msg_data[0][1]
                if not isinstance(raw_bytes, (bytes, bytearray)):
                    continue

                msg = email.message_from_bytes(raw_bytes, policy=default)
                sender = parseaddr(msg.get("From", ""))[1].strip().lower()
                if sender not in sent:
                    continue
                if not self._match_campaign_reply(msg, sent_message_ids):
                    continue
                if sender in state.get("replies", {}):
                    continue

                body_text = self._decode_payload(msg)
                extracted = self._extract_fields(body_text)
                state.setdefault("replies", {})[sender] = {
                    "reply_at": dt.datetime.now(dt.timezone.utc).isoformat(),
                    "subject": msg.get("Subject", ""),
                    "snippet": body_text[:4000],
                    "extracted": extracted,
                }
                new_replies += 1

        self._save_state(state)
        self._write_excel(excel_output, state)
        print(f"Collected {new_replies} new repl(y/ies). Excel saved to: {excel_output}")

    def _collect_replies_from_outlook(self, state: Dict) -> int:
        sent = state.get("sent", {})
        replies = state.setdefault("replies", {})
        cutoff = dt.datetime.fromisoformat(state["sent_at"]).astimezone().replace(tzinfo=None)

        ns, _ = self._outlook_namespace()
        inbox = ns.GetDefaultFolder(6)
        items = inbox.Items
        items.Sort("[ReceivedTime]", True)

        sent_message_ids = {item.get("message_id", "") for item in sent.values()}
        collected = 0
        for item in items:
            try:
                if getattr(item, "Class", None) != 43:
                    continue

                received_time = getattr(item, "ReceivedTime", None)
                if received_time is None:
                    continue
                if received_time < cutoff:
                    break

                sender = self._extract_sender_email_outlook(item)
                if sender not in sent:
                    continue
                if sender in replies:
                    continue

                subject = getattr(item, "Subject", "") or ""
                body_text = getattr(item, "Body", "") or ""

                # In Outlook mode, we rely on campaign subject tag and sender.
                match = f"[CID:{self.campaign_id}]" in subject
                if not match:
                    for mid in sent_message_ids:
                        if mid and mid in subject:
                            match = True
                            break
                if not match:
                    continue

                extracted = self._extract_fields(body_text)
                replies[sender] = {
                    "reply_at": dt.datetime.now(dt.timezone.utc).isoformat(),
                    "subject": subject,
                    "snippet": body_text[:4000],
                    "extracted": extracted,
                }
                collected += 1
            except Exception:
                continue

        return collected

    def _write_excel(self, excel_output: Path, state: Dict) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "campaign_status"

        sent = state.get("sent", {})
        replies = state.get("replies", {})

        all_extract_fields = list(self.extract_fields.keys())
        header = ["name", "email", "status", "sent_at", "reply_at", "reply_subject"] + all_extract_fields
        ws.append(header)

        for email_addr, sent_meta in sent.items():
            reply_meta = replies.get(email_addr, {})
            row = [
                sent_meta.get("name", ""),
                email_addr,
                "replied" if reply_meta else "no_reply",
                sent_meta.get("sent_at", ""),
                reply_meta.get("reply_at", ""),
                reply_meta.get("subject", ""),
            ]
            extracted = reply_meta.get("extracted", {})
            for key in all_extract_fields:
                row.append(extracted.get(key, ""))
            ws.append(row)

        excel_output.parent.mkdir(parents=True, exist_ok=True)
        wb.save(excel_output)

    def send_reminders_to_non_responders(self) -> None:
        state = self._load_state()
        sent = state.get("sent", {})
        replies = state.get("replies", {})
        if not sent:
            print("No sent emails found in state. Run send first.")
            return

        reminder_body_template = self._read_text(self.reminder_body_file)

        if self.auto_remind_after_hours > 0 and state.get("sent_at"):
            sent_at = dt.datetime.fromisoformat(state["sent_at"])
            elapsed = dt.datetime.now(dt.timezone.utc) - sent_at
            wait_hours = self.auto_remind_after_hours - (elapsed.total_seconds() / 3600)
            if wait_hours > 0:
                print(
                    "Skipping reminders because waiting period is not reached yet "
                    f"(remaining ~{wait_hours:.1f}h)."
                )
                return

        reminder_count = 0
        if self.mail_backend == "smtp_imap":
            with self._smtp_client() as smtp:
                for email_addr, sent_meta in sent.items():
                    if email_addr in replies:
                        continue
                    contact = Contact(name=sent_meta.get("name", ""), email=email_addr)
                    reminder_body = self._render_template(reminder_body_template, contact)
                    msg = self._build_message(
                        contact,
                        self.reminder_subject,
                        reminder_body,
                        attachments=None,
                        reply_to_message_id=sent_meta.get("message_id"),
                    )
                    smtp.send_message(msg)
                    reminder_count += 1
        else:
            for email_addr, sent_meta in sent.items():
                if email_addr in replies:
                    continue
                contact = Contact(name=sent_meta.get("name", ""), email=email_addr)
                reminder_body = self._render_template(reminder_body_template, contact)
                self._send_via_outlook(contact, self.reminder_subject, reminder_body, attachments=None)
                reminder_count += 1

        print(f"Sent {reminder_count} reminder email(s).")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Mail workflow agent")
    parser.add_argument("--config", required=True, help="Path to campaign YAML config")

    subparsers = parser.add_subparsers(dest="command", required=True)

    subparsers.add_parser("send", help="Send initial emails")

    collect = subparsers.add_parser("collect", help="Collect replies and export Excel")
    collect.add_argument("--output", default="output/replies.xlsx", help="Excel output path")

    subparsers.add_parser("remind", help="Send reminders to non-responders")

    cycle = subparsers.add_parser("cycle", help="Collect replies then send reminders")
    cycle.add_argument("--output", default="output/replies.xlsx", help="Excel output path")

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.exists():
        raise FileNotFoundError(f"Config file not found: {config_path}")

    agent = MailWorkflowAgent(config_path)

    if args.command == "send":
        agent.send_initial_emails()
    elif args.command == "collect":
        agent.collect_replies_and_export_excel(Path(args.output))
    elif args.command == "remind":
        agent.send_reminders_to_non_responders()
    elif args.command == "cycle":
        out_path = Path(args.output)
        agent.collect_replies_and_export_excel(out_path)
        agent.send_reminders_to_non_responders()
    else:
        raise ValueError(f"Unknown command: {args.command}")


if __name__ == "__main__":
    main()
