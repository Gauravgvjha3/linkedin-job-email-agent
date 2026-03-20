"""Write jobs_master.csv and per-date CSVs; dedupe by (message_id, job_url)."""

from __future__ import annotations

import csv
import os
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .fetcher import JobRow

_HEADER_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
_HEADER_FONT = Font(bold=True)
_LINK_FONT = Font(color="0563C1", underline="single")
_COMPANY_FONT = Font(bold=True, color="FF0000")


@dataclass(frozen=True)
class WrittenOutputs:
    """Paths actually written (None / empty dict if that format was skipped)."""

    run_root: str
    master_csv: str | None
    master_xlsx: str | None
    daily_csv: dict[str, str]
    daily_xlsx: dict[str, str]


CSV_COLUMNS = [
    "email_date",
    "email_subject",
    "email_from",
    "message_id",
    "company_name",
    "job_title",
    "job_url",
    "job_link",
]


def _link_label(company: str, title: str) -> str:
    c, t = company.strip(), title.strip()
    if c and t:
        return f"{c} — {t}"
    return t or c


def _excel_hyperlink_formula(url: str, friendly: str) -> str:
    """Excel formula so opening the CSV in Excel yields a clickable cell."""
    safe_url = url.replace('"', '""')
    label = (friendly or url).replace("\r", " ").replace("\n", " ")
    label = " ".join(label.split())
    if len(label) > 250:
        label = label[:247] + "..."
    safe_label = label.replace('"', '""')
    return f'=HYPERLINK("{safe_url}","{safe_label}")'


def write_outputs(
    rows: list[JobRow],
    output_dir: str,
    output_format: str = "xlsx",
    per_run_folder: bool = True,
) -> WrittenOutputs:
    """
    Deduplicate rows; write according to output_format:
      - xlsx: jobs_master.xlsx + by_date/YYYY-MM-DD.xlsx (yellow header, links)
      - csv: jobs_master.csv + by_date/*.csv
      - both: all of the above

    If per_run_folder, writes under output_dir/YYYY-MM-DD_HHMMSS/ (local time).
    """
    fmt = output_format.strip().lower()
    if fmt not in ("xlsx", "csv", "both"):
        fmt = "xlsx"
    want_csv = fmt in ("csv", "both")
    want_xlsx = fmt in ("xlsx", "both")

    os.makedirs(output_dir, exist_ok=True)
    if per_run_folder:
        run_id = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        dest_root = os.path.join(output_dir, run_id)
        os.makedirs(dest_root, exist_ok=True)
    else:
        dest_root = output_dir

    by_date_dir = os.path.join(dest_root, "by_date")
    os.makedirs(by_date_dir, exist_ok=True)

    seen: set[tuple[str, str]] = set()
    unique: list[JobRow] = []
    for r in rows:
        key = (r.message_id, r.job_url)
        if key in seen:
            continue
        seen.add(key)
        unique.append(r)

    unique.sort(key=lambda r: (r.email_date, r.job_url), reverse=True)

    master_csv_path = os.path.join(dest_root, "jobs_master.csv")
    master_xlsx_path = os.path.join(dest_root, "jobs_master.xlsx")
    if want_csv:
        _write_csv(master_csv_path, unique)
    if want_xlsx:
        _write_xlsx(master_xlsx_path, unique)

    by_day: dict[str, list[JobRow]] = defaultdict(list)
    for r in unique:
        by_day[r.email_date].append(r)

    daily_csv: dict[str, str] = {}
    daily_xlsx: dict[str, str] = {}
    for day, day_rows in sorted(by_day.items(), reverse=True):
        day_sorted = sorted(day_rows, key=lambda r: r.job_url)
        d_csv = os.path.join(by_date_dir, f"{day}.csv")
        d_xlsx = os.path.join(by_date_dir, f"{day}.xlsx")
        if want_csv:
            _write_csv(d_csv, day_sorted)
            daily_csv[day] = d_csv
        if want_xlsx:
            _write_xlsx(d_xlsx, day_sorted)
            daily_xlsx[day] = d_xlsx

    return WrittenOutputs(
        run_root=dest_root,
        master_csv=master_csv_path if want_csv else None,
        master_xlsx=master_xlsx_path if want_xlsx else None,
        daily_csv=daily_csv,
        daily_xlsx=daily_xlsx,
    )


def _write_csv(path: str, rows: list[JobRow]) -> None:
    # utf-8-sig: BOM helps Excel on Windows open the file as UTF-8 (fixes “smart quote” mojibake).
    try:
        stream = open(path, "w", newline="", encoding="utf-8-sig")
    except PermissionError as e:
        raise PermissionError(
            f"Cannot write {path!r} — it is probably open in Excel or another app. "
            "Close that file (and jobs_master.csv if open), then run again."
        ) from e
    with stream:
        w = csv.DictWriter(stream, fieldnames=CSV_COLUMNS)
        w.writeheader()
        for r in rows:
            w.writerow(
                {
                    "email_date": r.email_date,
                    "email_subject": r.email_subject,
                    "email_from": r.email_from,
                    "message_id": r.message_id,
                    "company_name": r.company_name,
                    "job_title": r.job_title,
                    "job_url": r.job_url,
                    "job_link": _excel_hyperlink_formula(
                        r.job_url, _link_label(r.company_name, r.job_title)
                    ),
                }
            )


def _write_xlsx(path: str, rows: list[JobRow]) -> None:
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "jobs"
        for col, name in enumerate(CSV_COLUMNS, start=1):
            c = ws.cell(row=1, column=col, value=name)
            c.fill = _HEADER_FILL
            c.font = _HEADER_FONT

        wrap = Alignment(wrap_text=True, vertical="top")
        for row_idx, r in enumerate(rows, start=2):
            row_vals = [
                r.email_date,
                r.email_subject,
                r.email_from,
                r.message_id,
                r.company_name,
                r.job_title,
                r.job_url,
            ]
            for col, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=row_idx, column=col, value=val)
                if col in (2, 6):  # subject, job_title — often long
                    cell.alignment = wrap
                if col == 5 and val is not None and str(val).strip():  # company_name
                    cell.font = _COMPANY_FONT
            lbl = _link_label(r.company_name, r.job_title)
            if len(lbl) > 255:
                lbl = lbl[:252] + "..."
            hcell = ws.cell(row=row_idx, column=8, value=lbl)
            hcell.hyperlink = r.job_url
            hcell.font = _LINK_FONT
            hcell.alignment = wrap

        # Widen columns from content (Excel has no true AutoFit from openpyxl; this is close).
        max_col = len(CSV_COLUMNS)
        width_cap = (14, 48, 28, 36, 22, 36, 56, 40)
        for col_idx in range(1, max_col + 1):
            letter = get_column_letter(col_idx)
            maxlen = len(CSV_COLUMNS[col_idx - 1])
            for row in range(1, ws.max_row + 1):
                v = ws.cell(row=row, column=col_idx).value
                if v is None:
                    continue
                maxlen = max(maxlen, min(len(str(v)), 120))
            ws.column_dimensions[letter].width = min(
                max(maxlen + 2, 10),
                width_cap[col_idx - 1],
            )

        wb.save(path)
    except PermissionError as e:
        raise PermissionError(
            f"Cannot write {path!r} — close it in Excel if open, then run again."
        ) from e
