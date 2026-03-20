"""Load settings from environment / .env file."""

from __future__ import annotations

import os
from dataclasses import dataclass
from datetime import date

from dotenv import load_dotenv


def _parse_env_optional_date(key: str) -> date | None:
    v = os.getenv(key, "").strip()
    if not v:
        return None
    try:
        return date.fromisoformat(v)
    except ValueError as e:
        raise ValueError(f"{key} must be YYYY-MM-DD (e.g. 2026-03-20), got {v!r}") from e


def _env_bool(key: str, default: bool) -> bool:
    v = os.getenv(key)
    if v is None or not str(v).strip():
        return default
    s = str(v).strip().lower()
    if s in ("1", "true", "yes", "on"):
        return True
    if s in ("0", "false", "no", "off"):
        return False
    return default


@dataclass(frozen=True)
class Settings:
    imap_host: str
    imap_port: int
    imap_user: str
    imap_password: str
    imap_mailbox: str
    since_days: int
    # Optional IMAP date window (message internal date). If both unset, only SINCE_DAYS is used.
    fetch_from_date: date | None
    fetch_until_date: date | None
    imap_search: str
    output_dir: str
    # xlsx = Excel only (yellow header). csv = CSV only. both = write each twice.
    output_format: str
    # If True, each run writes under output/YYYY-MM-DD_HHMMSS/
    output_per_run_folder: bool

    @staticmethod
    def load() -> "Settings":
        load_dotenv()
        host = os.getenv("IMAP_HOST", "imap.gmail.com").strip()
        port = int(os.getenv("IMAP_PORT", "993"))
        user = os.getenv("IMAP_USER", "").strip()
        password = os.getenv("IMAP_PASSWORD", "").strip()
        mailbox = os.getenv("IMAP_MAILBOX", "INBOX").strip()
        since_days = int(os.getenv("SINCE_DAYS", "14"))
        search = os.getenv("IMAP_SEARCH", '(FROM "linkedin")').strip()
        out = os.getenv("OUTPUT_DIR", "output").strip()
        fmt = os.getenv("OUTPUT_FORMAT", "xlsx").strip().lower()
        if fmt not in ("xlsx", "csv", "both"):
            fmt = "xlsx"
        per_run = _env_bool("OUTPUT_PER_RUN_FOLDER", True)
        fetch_from = _parse_env_optional_date("FETCH_FROM_DATE")
        fetch_until = _parse_env_optional_date("FETCH_UNTIL_DATE")
        if fetch_from and fetch_until and fetch_from > fetch_until:
            raise ValueError("FETCH_FROM_DATE must be on or before FETCH_UNTIL_DATE.")
        if not user or not password:
            raise ValueError(
                "Set IMAP_USER and IMAP_PASSWORD in .env (copy from .env.example)."
            )
        if user.lower() == "you@gmail.com" or password.lower() == "your_app_password_here":
            raise ValueError(
                "Replace the .env.example placeholders: IMAP_USER must be your real Gmail "
                "address and IMAP_PASSWORD must be a Gmail App Password (16 characters), "
                "not your normal sign-in password. Enable 2-Step Verification first, then "
                "create an app password under Google Account → Security."
            )
        # Gmail app passwords are 16 letters; Google shows them with spaces — strip all
        # whitespace so copy/paste from "xxxx xxxx xxxx xxxx" still works.
        if "gmail" in host.lower():
            password = "".join(password.split())
        return Settings(
            imap_host=host,
            imap_port=port,
            imap_user=user,
            imap_password=password,
            imap_mailbox=mailbox,
            since_days=max(1, since_days),
            fetch_from_date=fetch_from,
            fetch_until_date=fetch_until,
            imap_search=search,
            output_dir=out,
            output_format=fmt,
            output_per_run_folder=per_run,
        )
