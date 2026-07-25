#!/usr/bin/env python3
"""
query_facrs.py
==============
Query FACRs (Field Action Confirmation Replies) opened within a date range.

Sources queried (in order):
  1. output/pkid_reply_consolidation.xlsx  – local consolidation Excel file
  2. Outlook Desktop inbox               – if running on Windows with pywin32
  3. IMAP inbox                          – if IMAP_HOST / IMAP_USER env vars set

Usage:
  python query_facrs.py --from 2026-07-18 --to 2026-07-25
  python query_facrs.py --from 2026-07-18 --to 2026-07-25 --sender alice@example.com
  python query_facrs.py --from 2026-07-18 --to 2026-07-25 --subject "FACR"
  python query_facrs.py --from 2026-07-18 --to 2026-07-25 --output output/facr_report.xlsx
  python query_facrs.py --from 2026-07-18 --to 2026-07-25 --campaign facr-q3-2026

Exit codes:
  0 = success (0 or more rows found)
  1 = configuration / runtime error
"""

from __future__ import annotations

import argparse
import imaplib
import os
import re
import sys
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Optional

# ---------------------------------------------------------------------------
# Optional deps
# ---------------------------------------------------------------------------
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
REPORT_COLS = [
    "ReceivedTime", "Sender", "Subject",
    "Delivered by When", "Delivered to Whom",
    "Delivery Method", "Customer Feedback",
    "CampaignID", "Source",
]

FACR_SUBJECT_KEYWORDS = ["FACR", "Field Action", "Delivery Confirmation", "CID:"]

FACR_FIELD_PATTERNS = {
    "Delivered by When":  r"Delivered by When[?：:]\s*(.+)",
    "Delivered to Whom":  r"Delivered to [Ww]hom[?：:]\s*(.+)",
    "Delivery Method":    r"Delivery [Mm]ethod[：:]\s*(.+)",
    "Customer Feedback":  r"Customer Feedback[：:]\s*(.+)",
}


# ---------------------------------------------------------------------------
# Date helpers
# ---------------------------------------------------------------------------
def parse_date(s: str) -> datetime:
    """Parse YYYY-MM-DD into a timezone-aware UTC datetime (start of day)."""
    return datetime.strptime(s, "%Y-%m-%d").replace(tzinfo=timezone.utc)


def to_utc(dt) -> Optional[datetime]:
    """Coerce various date representations to UTC datetime."""
    if dt is None:
        return None
    if isinstance(dt, str):
        dt = dt.strip()
        if not dt:
            return None
        # Try common formats
        for fmt in (
            "%Y-%m-%d %H:%M:%S%z",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M:%S%z",
            "%Y-%m-%dT%H:%M:%S",
            "%a, %d %b %Y %H:%M:%S %z",
            "%a, %d %b %Y %H:%M:%S %Z",
            "%Y-%m-%d",
        ):
            try:
                parsed = datetime.strptime(dt, fmt)
                if parsed.tzinfo is None:
                    parsed = parsed.replace(tzinfo=timezone.utc)
                return parsed.astimezone(timezone.utc)
            except ValueError:
                continue
        return None
    if isinstance(dt, datetime):
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    # win32com pywintypes.datetime
    try:
        ts = dt.timestamp()
        return datetime.fromtimestamp(ts, tz=timezone.utc)
    except Exception:
        return None


def in_range(dt, date_from: datetime, date_to: datetime) -> bool:
    """Return True if dt falls within [date_from, date_to] inclusive (end-of-day)."""
    if dt is None:
        return False
    end_of_to = date_to.replace(hour=23, minute=59, second=59)
    return date_from <= dt <= end_of_to


# ---------------------------------------------------------------------------
# Field extraction
# ---------------------------------------------------------------------------
def extract_facr_fields(body: str) -> dict:
    result = {}
    for field, pattern in FACR_FIELD_PATTERNS.items():
        m = re.search(pattern, body, re.IGNORECASE)
        result[field] = m.group(1).strip() if m else ""
    return result


# ---------------------------------------------------------------------------
# Source 1: Consolidation Excel file
# ---------------------------------------------------------------------------
def query_consolidation_file(
    date_from: datetime,
    date_to: datetime,
    sender_filter: Optional[str] = None,
    subject_filter: Optional[str] = None,
    campaign_filter: Optional[str] = None,
) -> tuple[list[dict], int]:
    """
    Read output/pkid_reply_consolidation.xlsx and return rows within date range.
    Returns (matched_rows, total_scanned).
    """
    if not EXCEL_OK:
        print("  [WARN] openpyxl not installed – skipping Excel source.")
        return [], 0
    if not CONSOLIDATION_FILE.exists():
        print(f"  [INFO] Consolidation file not found: {CONSOLIDATION_FILE}")
        return [], 0

    wb = load_workbook(CONSOLIDATION_FILE, read_only=True, data_only=True)
    ws = wb.active
    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]
    idx = {h: i for i, h in enumerate(headers)}

    def get(row, col):
        i = idx.get(col)
        if i is None:
            return ""
        v = row[i]
        return str(v).strip() if v is not None else ""

    scanned = 0
    matched = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if all(v is None for v in row):
            continue
        scanned += 1
        received_raw = get(row, "ReceivedTime")
        dt = to_utc(received_raw)
        if not in_range(dt, date_from, date_to):
            continue
        sender = get(row, "Sender")
        subject = get(row, "Subject")
        if sender_filter and sender_filter.lower() not in sender.lower():
            continue
        if subject_filter and subject_filter.lower() not in subject.lower():
            continue
        campaign = get(row, "CampaignID")
        if campaign_filter and campaign_filter.lower() not in campaign.lower():
            continue
        matched.append({
            "ReceivedTime": received_raw,
            "Sender": sender,
            "Subject": subject,
            "Delivered by When": get(row, "Delivered by When"),
            "Delivered to Whom": get(row, "Delivered to Whom"),
            "Delivery Method":   get(row, "Delivery Method"),
            "Customer Feedback": get(row, "Customer Feedback"),
            "CampaignID":        campaign,
            "Source":            "ConsolidationFile",
        })
    wb.close()
    return matched, scanned


# ---------------------------------------------------------------------------
# Source 2: Outlook Desktop (Windows only)
# ---------------------------------------------------------------------------
def query_outlook_desktop(
    date_from: datetime,
    date_to: datetime,
    sender_filter: Optional[str] = None,
    subject_filter: Optional[str] = None,
    campaign_filter: Optional[str] = None,
) -> tuple[list[dict], int]:
    try:
        import win32com.client
    except ImportError:
        print("  [INFO] pywin32 not available – skipping Outlook Desktop source.")
        return [], 0

    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6)  # olFolderInbox
    except Exception as e:
        print(f"  [WARN] Could not connect to Outlook Desktop: {e}")
        return [], 0

    scanned = 0
    matched = []
    for msg in inbox.Items:
        subject = getattr(msg, "Subject", "") or ""
        received = getattr(msg, "ReceivedTime", None)
        dt = to_utc(received)
        scanned += 1

        # Quick pre-filter: must be within date range
        if not in_range(dt, date_from, date_to):
            continue

        # FACR keyword filter
        is_facr = any(kw.lower() in subject.lower() for kw in FACR_SUBJECT_KEYWORDS)
        if not is_facr:
            body = getattr(msg, "Body", "") or ""
            is_facr = any(kw.lower() in body.lower() for kw in ["Delivered by When", "Delivery Method"])
        if not is_facr:
            continue

        sender = getattr(msg, "SenderEmailAddress", "") or ""
        body = getattr(msg, "Body", "") or ""

        if sender_filter and sender_filter.lower() not in sender.lower():
            continue
        if subject_filter and subject_filter.lower() not in subject.lower():
            continue
        if campaign_filter:
            cid_tag = f"[CID:{campaign_filter}]"
            if cid_tag.lower() not in subject.lower():
                continue

        fields = extract_facr_fields(body)
        campaign_id = ""
        m = re.search(r"\[CID:([^\]]+)\]", subject, re.IGNORECASE)
        if m:
            campaign_id = m.group(1)

        matched.append({
            "ReceivedTime": str(received) if received else "",
            "Sender": sender,
            "Subject": subject,
            **fields,
            "CampaignID": campaign_id,
            "Source": "OutlookDesktop",
        })

    return matched, scanned


# ---------------------------------------------------------------------------
# Source 3: IMAP
# ---------------------------------------------------------------------------
def query_imap(
    date_from: datetime,
    date_to: datetime,
    sender_filter: Optional[str] = None,
    subject_filter: Optional[str] = None,
    campaign_filter: Optional[str] = None,
    folder: str = "INBOX",
) -> tuple[list[dict], int]:
    host = os.environ.get("IMAP_HOST", "")
    user = os.environ.get("IMAP_USER", "")
    pwd  = os.environ.get("IMAP_PASSWORD", "")
    port = int(os.environ.get("IMAP_PORT", 993))

    if not host or not user:
        print("  [INFO] IMAP_HOST / IMAP_USER not configured – skipping IMAP source.")
        return [], 0

    import email as emaillib
    from email.header import decode_header

    def decode_str(s):
        if s is None:
            return ""
        parts = decode_header(s)
        result = []
        for part, enc in parts:
            if isinstance(part, bytes):
                result.append(part.decode(enc or "utf-8", errors="replace"))
            else:
                result.append(str(part))
        return " ".join(result)

    try:
        imap = imaplib.IMAP4_SSL(host, port)
        imap.login(user, pwd)
        imap.select(folder)
    except Exception as e:
        print(f"  [WARN] IMAP connection failed: {e}")
        return [], 0

    # Build IMAP SINCE / BEFORE search criteria
    since_str = date_from.strftime("%d-%b-%Y")
    # Add one day for BEFORE (IMAP BEFORE is exclusive)
    before_str = (date_to + timedelta(days=1)).strftime("%d-%b-%Y")

    search_criteria = f'(SINCE "{since_str}" BEFORE "{before_str}")'
    if campaign_filter:
        search_criteria = f'(SINCE "{since_str}" BEFORE "{before_str}" SUBJECT "[CID:{campaign_filter}]")'
    elif subject_filter:
        search_criteria = f'(SINCE "{since_str}" BEFORE "{before_str}" SUBJECT "{subject_filter}")'

    _, data = imap.search(None, search_criteria)
    msg_ids = data[0].split()
    scanned = len(msg_ids)
    matched = []

    for num in msg_ids:
        _, msg_data = imap.fetch(num, "(RFC822)")
        if not msg_data or not msg_data[0]:
            continue
        raw = msg_data[0][1]
        msg = emaillib.message_from_bytes(raw)

        subject = decode_str(msg.get("Subject", ""))
        sender  = decode_str(msg.get("From", ""))
        date_str = msg.get("Date", "")
        dt = to_utc(date_str)

        if not in_range(dt, date_from, date_to):
            continue
        if sender_filter and sender_filter.lower() not in sender.lower():
            continue

        # Check FACR relevance
        is_facr = any(kw.lower() in subject.lower() for kw in FACR_SUBJECT_KEYWORDS)
        body = ""
        if msg.is_multipart():
            for part in msg.walk():
                if part.get_content_type() == "text/plain":
                    body = part.get_payload(decode=True).decode(errors="replace")
                    break
        else:
            body = msg.get_payload(decode=True).decode(errors="replace")

        if not is_facr:
            is_facr = any(kw.lower() in body.lower() for kw in ["Delivered by When", "Delivery Method"])
        if not is_facr:
            continue

        fields = extract_facr_fields(body)
        campaign_id = ""
        m = re.search(r"\[CID:([^\]]+)\]", subject, re.IGNORECASE)
        if m:
            campaign_id = m.group(1)

        matched.append({
            "ReceivedTime": date_str,
            "Sender": sender,
            "Subject": subject,
            **fields,
            "CampaignID": campaign_id,
            "Source": "IMAP",
        })

    imap.logout()
    return matched, scanned


# ---------------------------------------------------------------------------
# De-duplication
# ---------------------------------------------------------------------------
def dedup(rows: list[dict]) -> list[dict]:
    seen = set()
    result = []
    for r in rows:
        key = (
            str(r.get("ReceivedTime", "")).strip(),
            str(r.get("Sender", "")).strip().lower(),
            str(r.get("Subject", "")).strip().lower(),
        )
        if key not in seen:
            seen.add(key)
            result.append(r)
    return result


# ---------------------------------------------------------------------------
# Output helpers
# ---------------------------------------------------------------------------
def print_table(rows: list[dict], date_from: datetime, date_to: datetime):
    """Pretty-print FACR results to stdout."""
    sep = "─" * 110
    print()
    print(f"  ┌{'─'*108}┐")
    print(f"  │{'FACR QUERY RESULTS':^108}│")
    print(f"  │  Date range : {date_from.date()} → {date_to.date():<87}│")
    print(f"  │  Total rows : {len(rows):<91}│")
    print(f"  └{'─'*108}┘")
    print()
    if not rows:
        print("  ⚠  No FACRs found for the specified date range and filters.")
        print()
        return

    # Column widths
    col_w = {
        "ReceivedTime":      22,
        "Sender":            28,
        "Subject":           30,
        "Delivered by When": 18,
        "Delivered to Whom": 18,
        "Delivery Method":   18,
        "Customer Feedback": 20,
        "CampaignID":        16,
        "Source":            18,
    }

    def trunc(s, w):
        s = str(s) if s else ""
        return s[:w - 1] + "…" if len(s) >= w else s.ljust(w)

    header = "  ".join(trunc(c, col_w[c]) for c in REPORT_COLS)
    print(f"  {header}")
    print(f"  {sep}")
    for row in rows:
        line = "  ".join(trunc(row.get(c, ""), col_w[c]) for c in REPORT_COLS)
        print(f"  {line}")
    print()


def write_report_excel(rows: list[dict], output_path: str, date_from: datetime, date_to: datetime) -> Path:
    if not EXCEL_OK:
        raise RuntimeError("openpyxl not installed – run: pip install openpyxl")
    p = Path(output_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "FACR Report"

    # Meta header
    ws.append([f"FACR Report — {date_from.date()} to {date_to.date()}"])
    ws.append([f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}"])
    ws.append([f"Total rows: {len(rows)}"])
    ws.append([])
    ws.append(REPORT_COLS)

    # Style header row (row 5)
    from openpyxl.styles import Font, PatternFill, Alignment
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    for cell in ws[5]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append([row.get(col, "") for col in REPORT_COLS])

    # Auto-width columns
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)

    wb.save(p)
    return p


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Query FACRs (Field Action Confirmation Replies) by date range.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--from", dest="date_from", required=True, metavar="YYYY-MM-DD",
                        help="Start date (inclusive)")
    parser.add_argument("--to",   dest="date_to",   required=True, metavar="YYYY-MM-DD",
                        help="End date (inclusive)")
    parser.add_argument("--sender",   default=None, help="Filter by sender email (substring)")
    parser.add_argument("--subject",  default=None, help="Filter by subject keyword (substring)")
    parser.add_argument("--campaign", default=None, help="Filter by CampaignID")
    parser.add_argument("--output",   default=None, metavar="PATH",
                        help="Write results to Excel file (optional)")
    parser.add_argument("--folder",   default="INBOX", help="IMAP folder to search (default: INBOX)")
    parser.add_argument("--sources",  default="excel,outlook,imap",
                        help="Comma-separated list of sources to query: excel,outlook,imap")
    args = parser.parse_args()

    try:
        date_from = parse_date(args.date_from)
        date_to   = parse_date(args.date_to)
    except ValueError as e:
        print(f"[ERROR] Invalid date: {e}")
        sys.exit(1)

    if date_from > date_to:
        print("[ERROR] --from date must be <= --to date")
        sys.exit(1)

    sources = [s.strip().lower() for s in args.sources.split(",")]

    print("=" * 70)
    print(f"  FACR QUERY")
    print(f"  Date range  : {date_from.date()} → {date_to.date()}")
    print(f"  Sender      : {args.sender or '(any)'}")
    print(f"  Subject     : {args.subject or '(any)'}")
    print(f"  Campaign    : {args.campaign or '(any)'}")
    print(f"  Sources     : {', '.join(sources)}")
    print("=" * 70)
    print()

    total_scanned = 0
    all_rows: list[dict] = []

    # --- Source 1: Consolidation Excel ---
    if "excel" in sources:
        print(f"[1/3] Querying consolidation file: {CONSOLIDATION_FILE}")
        rows_xl, n_xl = query_consolidation_file(
            date_from, date_to,
            sender_filter=args.sender,
            subject_filter=args.subject,
            campaign_filter=args.campaign,
        )
        print(f"      Scanned: {n_xl} rows  |  Matched: {len(rows_xl)}")
        total_scanned += n_xl
        all_rows.extend(rows_xl)

    # --- Source 2: Outlook Desktop ---
    if "outlook" in sources:
        print("[2/3] Querying Outlook Desktop inbox ...")
        rows_ol, n_ol = query_outlook_desktop(
            date_from, date_to,
            sender_filter=args.sender,
            subject_filter=args.subject,
            campaign_filter=args.campaign,
        )
        print(f"      Scanned: {n_ol} messages  |  Matched: {len(rows_ol)}")
        total_scanned += n_ol
        all_rows.extend(rows_ol)

    # --- Source 3: IMAP ---
    if "imap" in sources:
        print("[3/3] Querying IMAP inbox ...")
        rows_im, n_im = query_imap(
            date_from, date_to,
            sender_filter=args.sender,
            subject_filter=args.subject,
            campaign_filter=args.campaign,
            folder=args.folder,
        )
        print(f"      Scanned: {n_im} messages  |  Matched: {len(rows_im)}")
        total_scanned += n_im
        all_rows.extend(rows_im)

    # De-duplicate
    before_dedup = len(all_rows)
    all_rows = dedup(all_rows)
    dupes_removed = before_dedup - len(all_rows)

    print()
    print("─" * 70)
    print(f"  SUMMARY")
    print(f"  Total messages/rows scanned : {total_scanned}")
    print(f"  Total matched               : {before_dedup}")
    print(f"  Duplicates removed          : {dupes_removed}")
    print(f"  Final FACR count            : {len(all_rows)}")
    print("─" * 70)

    # Display table
    print_table(all_rows, date_from, date_to)

    # Optional Excel export
    if args.output:
        p = write_report_excel(all_rows, args.output, date_from, date_to)
        import time
        mtime = datetime.fromtimestamp(p.stat().st_mtime, tz=timezone.utc)
        print(f"  ✔  Report saved → {p}")
        print(f"     Last updated : {mtime.strftime('%Y-%m-%d %H:%M:%S UTC')}")
        print()

    return 0


if __name__ == "__main__":
    sys.exit(main())
