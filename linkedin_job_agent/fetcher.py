"""IMAP: fetch candidate messages and parse into job rows."""

from __future__ import annotations

import email
import imaplib
from dataclasses import dataclass
from datetime import date, timedelta
from email.message import Message

from .config import Settings
from .parse_linkedin import extract_all_jobs_from_message, message_date_iso


@dataclass(frozen=True)
class JobRow:
    """One extracted job line for CSV."""

    email_date: str  # YYYY-MM-DD (from email Date header)
    email_subject: str
    email_from: str
    message_id: str
    job_title: str  # role / position (link text or URL fallback)
    company_name: str  # from email HTML when detectable; else ""
    job_url: str


def _since_imap_date(since_days: int) -> str:
    d = date.today() - timedelta(days=since_days)
    return _date_to_imap(d)


def _date_to_imap(d: date) -> str:
    """IMAP SEARCH date (English month abbrev; matches prior SINCE_DAYS behavior)."""
    return d.strftime("%d-%b-%Y")


def describe_imap_date_filter(settings: Settings) -> str:
    """Human-readable summary of which mail dates are searched (IMAP internal date)."""
    fd, fu = settings.fetch_from_date, settings.fetch_until_date
    if fd and fu:
        return f"Mail date filter: {fd.isoformat()} → {fu.isoformat()} (inclusive; IMAP SINCE/BEFORE)."
    if fd:
        return f"Mail date filter: from {fd.isoformat()} through today (IMAP SINCE)."
    if fu:
        return (
            f"Mail date filter: last {settings.since_days} days up to {fu.isoformat()} "
            f"(inclusive; IMAP SINCE + BEFORE)."
        )
    return f"Mail date filter: last {settings.since_days} days (SINCE_DAYS; IMAP SINCE)."


def _imap_mail_date_criteria(settings: Settings) -> str:
    """
    IMAP filter on message internal date (not the email Date header).
    BEFORE is exclusive; we use until+1 day so --to-date is inclusive.
    """
    fd, fu = settings.fetch_from_date, settings.fetch_until_date
    if fd and fu:
        if fd > fu:
            raise ValueError("fetch_from_date must be on or before fetch_until_date.")
        before = fu + timedelta(days=1)
        return f"SINCE {_date_to_imap(fd)} BEFORE {_date_to_imap(before)}"
    if fd:
        return f"SINCE {_date_to_imap(fd)}"
    if fu:
        start = date.today() - timedelta(days=settings.since_days)
        before = fu + timedelta(days=1)
        return f"SINCE {_date_to_imap(start)} BEFORE {_date_to_imap(before)}"
    return f"SINCE {_since_imap_date(settings.since_days)}"


def _decode_header(value: str | None) -> str:
    if not value:
        return ""
    from email.header import decode_header

    parts = decode_header(value)
    chunks: list[str] = []
    for text, enc in parts:
        if isinstance(text, bytes):
            chunks.append(text.decode(enc or "utf-8", errors="replace"))
        else:
            chunks.append(str(text))
    return "".join(chunks).strip()


def fetch_job_rows(settings: Settings) -> list[JobRow]:
    rows: list[JobRow] = []

    with imaplib.IMAP4_SSL(settings.imap_host, settings.imap_port) as M:
        M.login(settings.imap_user, settings.imap_password)
        M.select(settings.imap_mailbox)

        date_part = _imap_mail_date_criteria(settings)
        criteria = f"{settings.imap_search} {date_part}"
        typ, data = M.search(None, criteria)
        if typ != "OK" or not data or not data[0]:
            return rows

        ids = data[0].split()
        for msg_id in ids:
            typ, msg_data = M.fetch(msg_id, "(RFC822)")
            if typ != "OK" or not msg_data or not msg_data[0]:
                continue
            raw = msg_data[0]
            if not isinstance(raw, tuple) or len(raw) < 2:
                continue
            body = raw[1]
            if not isinstance(body, (bytes, bytearray)):
                continue
            msg: Message = email.message_from_bytes(bytes(body))
            subj = _decode_header(msg.get("Subject"))
            frm = _decode_header(msg.get("From"))
            mid = (msg.get("Message-ID") or "").strip() or f"no-id-{msg_id.decode()}"

            email_day = message_date_iso(msg)
            jobs = extract_all_jobs_from_message(msg)
            for title, company, url in jobs:
                rows.append(
                    JobRow(
                        email_date=email_day,
                        email_subject=subj,
                        email_from=frm,
                        message_id=mid,
                        job_title=title,
                        company_name=company,
                        job_url=url,
                    )
                )

    return rows
