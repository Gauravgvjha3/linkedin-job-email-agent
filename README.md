# LinkedIn job email agent

**Read email → parse LinkedIn job links → save Excel (by date + master), optional CSV.**

This project connects to your mailbox over **IMAP**, finds messages that match your search (default: from LinkedIn), extracts `/jobs/` URLs from HTML or plain text, and writes:

Each run creates a **timestamped folder** under `OUTPUT_DIR` (local date + time, safe for Windows paths):

```text
output/
  2026-03-20_143052/
    jobs_master.xlsx
    by_date/
      2026-03-10.xlsx
      2026-03-11.xlsx
      …
```

| File | Purpose |
|------|---------|
| `…/jobs_master.xlsx` | **Default.** All unique jobs in that run; **yellow header**, links, column widths; **company** cells are **bold red** when the name is present. |
| `…/by_date/YYYY-MM-DD.xlsx` | Jobs whose **email** was dated that calendar day (same styling). |

The folder name `YYYY-MM-DD_HHMMSS` is the **export run time**, so repeated runs never overwrite each other. CSV is **off by default**; use `OUTPUT_FORMAT` below if you need `.csv` too.

| If `OUTPUT_FORMAT=…` | Files written |
|---------------------|----------------|
| `xlsx` *(default)* | `.xlsx` only |
| `csv` | `.csv` only |
| `both` | `.csv` and `.xlsx` for each output |

No LinkedIn login or scraping — only mail you already receive.

---

## Setup (Windows, D: drive)

```powershell
cd D:\linkedin-job-email-agent
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
copy .env.example .env
# Edit .env: set IMAP_USER, IMAP_PASSWORD, and optionally IMAP_HOST for Outlook
```

Use `.\.venv\Scripts\python.exe` for install and run (below) so you never rely on global `pip` or `Activate.ps1`.

If you prefer activation: `.\.venv\Scripts\activate` — if PowerShell says scripts are disabled, either run `Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned` once, or use **Command Prompt** and `.\.venv\Scripts\activate.bat`.

**Paste / PSReadLine error on Ctrl+V:** That comes from the console (buffer size), not this repo — try **right‑click** to paste, enlarge the terminal window, or paste one line at a time.

### Gmail

1. Enable 2-Step Verification.
2. Create an **App password**: Google Account → Security → App passwords.
3. In `.env`: `IMAP_HOST=imap.gmail.com`, `IMAP_USER=you@gmail.com`, `IMAP_PASSWORD=<app password>`.

### Outlook / Microsoft 365

- `IMAP_HOST=outlook.office365.com`
- Use your email and password; with MFA you may need an **app password** from Microsoft account security.

---

## LinkedIn: turn on job emails

In LinkedIn: **Settings → Notifications → Email** — enable job alerts / recommended jobs so messages hit your inbox (and match `FROM "linkedin"` or adjust `IMAP_SEARCH` in `.env`).

If alerts come from `jobalerts-noreply@linkedin.com`, `(FROM "linkedin")` still matches. For a stricter filter you can use:

```env
IMAP_SEARCH=(FROM "jobalerts" OR SUBJECT "job")
```

(Tweak based on subjects you actually see.)

---

## Run

```powershell
cd D:\linkedin-job-email-agent
.\.venv\Scripts\python.exe -m linkedin_job_agent
```

- **Dry run** (print sample, no files):

  ```powershell
  .\.venv\Scripts\python.exe -m linkedin_job_agent --dry-run
  ```

- **Open first 3 job pages in browser** (you apply manually):

  ```powershell
  .\.venv\Scripts\python.exe -m linkedin_job_agent --open-links 3
  ```

### Which dates are fetched?

The server uses **IMAP internal message dates** (when Gmail/your host received the message), which can differ slightly from the email’s `Date` header.

| You set | Effect |
|--------|--------|
| *(nothing)* | `SINCE_DAYS` — messages from **today minus N days** through now. |
| `FETCH_FROM_DATE` / `--from-date` | Messages **on or after** that day (through today if no end). |
| `FETCH_UNTIL_DATE` / `--to-date` | Messages from **the last `SINCE_DAYS`** through that day (**inclusive**). |
| **Both** from and until | **Inclusive** range between those calendar days. |

Examples:

```powershell
.\.venv\Scripts\python.exe -m linkedin_job_agent --from-date 2026-03-01 --to-date 2026-03-20
.\.venv\Scripts\python.exe -m linkedin_job_agent --from-date 2026-03-15
```

Equivalent in `.env`:

```env
FETCH_FROM_DATE=2026-03-01
FETCH_UNTIL_DATE=2026-03-20
```

Optional in `.env`:

```env
OUTPUT_DIR=output
SINCE_DAYS=14
OUTPUT_FORMAT=xlsx
OUTPUT_PER_RUN_FOLDER=1
```

- `OUTPUT_FORMAT`: `xlsx` (default, yellow Excel only), `csv`, or `both`.
- `OUTPUT_PER_RUN_FOLDER`: `1` *(default)* = nested folder per run as above; `0` = write straight into `OUTPUT_DIR` (overwrites previous `jobs_master` / `by_date` on each run).
- `FETCH_FROM_DATE` / `FETCH_UNTIL_DATE`: optional `YYYY-MM-DD` bounds (see **Which dates are fetched?** above). CLI `--from-date` / `--to-date` override these when passed.

---

## CSV columns

| Column | Meaning |
|--------|---------|
| `email_date` | Message date (`YYYY-MM-DD`) |
| `email_subject` | Full subject |
| `email_from` | From header |
| `message_id` | Dedup key with URL |
| `company_name` | Employer when we can infer it from the **email HTML** (table cells, `img alt`, nearby text). Often blank if the template hides it or you only have a plain-text part. |
| `job_title` | Role / position — usually the **link text** in the email. |
| `job_url` | Normalized LinkedIn job URL (plain text) |
| `job_link` | In **.xlsx**: real hyperlink (blue, clickable). In **.csv**: `HYPERLINK` formula text. Label is `Company — Title` when both exist. |

There are **no extra requests to LinkedIn**; company and title come only from what’s in the message. Layout changes in LinkedIn’s templates can make `company_name` incomplete or wrong for some mails.

Files are written as **UTF-8 with BOM** so Excel on Windows opens subjects with curly quotes correctly (no `â€œ` / `â€` garbling). Re-run the agent to regenerate CSVs after this change.

**Yellow column headings:** plain **.csv** files cannot store fill colors. Open the matching **.xlsx** file (`jobs_master.xlsx` or `by_date/YYYY-MM-DD.xlsx`) for the yellow header row.

### Seeing full text in Excel

**If you open `.xlsx` from this tool:** columns are pre-sized and long subjects use **wrap text** so more fits without manual steps.

**If you use `.csv` or want wider columns anyway:**

1. **AutoFit one column:** Double‑click the **line between two column letters** in the header row (e.g. between **B** and **C**) — Excel widens the left column to fit the longest cell in that column.
2. **AutoFit many columns:** Click the **triangle** above row `1` (top‑left) to select the whole sheet, then double‑click **any** column boundary between two letters — every column AutoFits.
3. **Drag:** Drag the column border to any width you want.
4. **Wrap long text:** Select cells → **Home → Wrap Text** so tall rows show several lines instead of `###` truncation.
5. **Zoom:** **View → Zoom** to see more on screen (does not change column width).

---

## Privacy & safety

- Keep `.env` secret; it is gitignored.
- This tool only reads mail over IMAP; it does not post applications or automate LinkedIn’s website.

---

## Troubleshooting

- **No rows:** widen `SINCE_DAYS`, loosen `IMAP_SEARCH`, or check that job mails are in `INBOX` (not another folder — or set `IMAP_MAILBOX` to that folder’s IMAP name).
- **Login failed / `[AUTHENTICATIONFAILED]`:** If the log still shows `you@gmail.com`, edit `.env` and set `IMAP_USER` to your real address. For Gmail, `IMAP_PASSWORD` must be an **App password** from [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords), not your usual password. Paste the 16 characters with or without spaces. Do not wrap the value in quotes in `.env`. In Gmail **Settings → See all settings → Forwarding and POP/IMAP**, ensure **IMAP access** is enabled.
- **Outlook:** use app password if MFA is on; confirm IMAP is enabled for the mailbox.
- **Permission denied** when writing `output\…\.csv`: Windows locks files that are open. Close **`jobs_master.csv`** and any **`output\by_date\*.csv`** tabs in Excel (or copy them elsewhere before opening), then run the agent again.
- **Excel:** Use the `job_link` column for clickable job URLs. If Excel shows the formula as text, pick the column → **Home → Number → General**, then **Data → Refresh** if imported from query; or double‑click a cell and press Enter. If subjects still look wrong, use **Data → From Text/CSV** and set **File origin** to **65001: Unicode (UTF-8)**.
