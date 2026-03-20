"""
CLI: read LinkedIn-related mail → extract jobs → write Excel/CSV (master + by_date).

Run from project root:
  python -m linkedin_job_agent
"""

from __future__ import annotations

import argparse
import imaplib
import sys
import webbrowser
from dataclasses import replace
from datetime import date

from .config import Settings
from .fetcher import describe_imap_date_filter, fetch_job_rows
from .storage import write_outputs


def _cli_date(value: str) -> date:
    try:
        return date.fromisoformat(value)
    except ValueError as e:
        raise argparse.ArgumentTypeError(
            f"expected YYYY-MM-DD (e.g. 2026-03-20), got {value!r}"
        ) from e


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract LinkedIn job links from IMAP mailbox into Excel/CSV files."
    )
    parser.add_argument(
        "--open-links",
        type=int,
        metavar="N",
        default=0,
        help="Open first N unique job URLs in the default browser (manual apply).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Connect and parse but do not write output files.",
    )
    parser.add_argument(
        "--from-date",
        type=_cli_date,
        default=None,
        metavar="YYYY-MM-DD",
        help="Only messages on or after this date (IMAP internal date). Overrides FETCH_FROM_DATE.",
    )
    parser.add_argument(
        "--to-date",
        type=_cli_date,
        default=None,
        metavar="YYYY-MM-DD",
        help="Only messages on or before this date (inclusive). Overrides FETCH_UNTIL_DATE.",
    )
    args = parser.parse_args()

    settings = Settings.load()
    if args.from_date is not None:
        settings = replace(settings, fetch_from_date=args.from_date)
    if args.to_date is not None:
        settings = replace(settings, fetch_until_date=args.to_date)
    if (
        settings.fetch_from_date
        and settings.fetch_until_date
        and settings.fetch_from_date > settings.fetch_until_date
    ):
        print(
            "--from-date / FETCH_FROM_DATE must be on or before --to-date / FETCH_UNTIL_DATE.",
            file=sys.stderr,
        )
        raise SystemExit(2)

    print(f"Connecting to {settings.imap_host} as {settings.imap_user} …")
    print(describe_imap_date_filter(settings))
    try:
        rows = fetch_job_rows(settings)
    except imaplib.IMAP4.error as e:
        first = e.args[0] if e.args else b""
        blob = first if isinstance(first, bytes) else str(first).encode()
        if b"AUTHENTICATIONFAILED" in blob:
            print(
                "Gmail rejected the login (invalid credentials).\n"
                "Checklist:\n"
                "  • IMAP_PASSWORD must be a 16-character App Password from\n"
                "    https://myaccount.google.com/apppasswords — not your normal Gmail password.\n"
                "  • IMAP_USER must be the full address (e.g. you@gmail.com).\n"
                "  • In Gmail: Settings → See all settings → Forwarding and POP/IMAP → IMAP enabled.\n"
                "  • No quotes around the password in .env; one line only, no spaces before/after =.\n"
                "  • Workspace/school accounts may block app passwords — ask admin or use personal Gmail.\n",
                file=sys.stderr,
            )
            raise SystemExit(1) from e
        raise
    print(f"Found {len(rows)} job link(s) in matching messages (before dedupe).")

    if args.dry_run:
        for r in rows[:20]:
            print(f"  [{r.email_date}] {r.job_title[:60]}… → {r.job_url[:80]}…")
        if len(rows) > 20:
            print(f"  … and {len(rows) - 20} more (use without --dry-run to export).")
        return

    out = write_outputs(
        rows,
        settings.output_dir,
        settings.output_format,
        settings.output_per_run_folder,
    )
    print(f"Export folder: {out.run_root}")
    if out.master_xlsx:
        print(f"Wrote master: {out.master_xlsx}")
    if out.master_csv:
        print(f"Wrote master (CSV): {out.master_csv}")
    daily_preview = sorted(out.daily_xlsx.items() or out.daily_csv.items(), reverse=True)
    for day, _p in daily_preview[:7]:
        parts = []
        if day in out.daily_xlsx:
            parts.append(out.daily_xlsx[day])
        if day in out.daily_csv:
            parts.append(out.daily_csv[day])
        print(f"  {day}: {' + '.join(parts)}")
    n_days = max(len(out.daily_xlsx), len(out.daily_csv))
    if n_days > 7:
        print(f"  … and {n_days - 7} more day files in by_date/")

    if args.open_links > 0:
        seen_urls: list[str] = []
        u: set[str] = set()
        for r in rows:
            if r.job_url not in u:
                u.add(r.job_url)
                seen_urls.append(r.job_url)
        for url in seen_urls[: args.open_links]:
            print(f"Opening: {url}")
            webbrowser.open(url)


if __name__ == "__main__":
    main()
