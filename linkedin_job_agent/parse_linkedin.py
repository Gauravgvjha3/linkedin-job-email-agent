"""Extract LinkedIn job URLs and titles from email bodies."""

from __future__ import annotations

import re
from datetime import date, timezone
from email.message import Message
from email.utils import parsedate_to_datetime
from html import unescape
from urllib.parse import urlparse, urlunparse

from bs4 import BeautifulSoup

# Typical job view / collections URLs
_JOB_PATH_HINTS = ("/jobs/view/", "/jobs/collections/", "/communities/jobs/")

_BOILERPLATE_LINE = re.compile(
    r"^(apply|view job|view\s+job|see more|unsubscribe|manage|privacy|"
    r"email preferences|notification settings|jobs you might|recommended for you)\b",
    re.IGNORECASE,
)


def _clean_visible_text(s: str) -> str:
    s = unescape(s) if s else ""
    s = re.sub(r"\s+", " ", s).strip()
    return s[:200] if len(s) > 200 else s


def _is_noise_line(line: str, position_lower: str) -> bool:
    if not line:
        return True
    low = line.lower()
    if "linkedin.com" in low or "http://" in low or "https://" in low:
        return True
    if line.lower() == position_lower:
        return True
    if _BOILERPLATE_LINE.match(line):
        return True
    if len(line) > 120:
        return True
    return False


def _infer_company_from_anchor(a, position: str) -> str:
    """Best-effort company from HTML around the job link (no network)."""
    position_lower = position.lower()

    tr = a.find_parent("tr")
    if tr:
        for img in tr.find_all("img", alt=True):
            alt = _clean_visible_text(str(img.get("alt") or ""))
            if alt and not _is_noise_line(alt, position_lower):
                return alt[:120]

        cells = tr.find_all(["td", "th"], recursive=False)
        if len(cells) >= 2:
            for i, td in enumerate(cells):
                if a not in td.descendants:
                    continue
                for j in (i - 1, i + 1):
                    if 0 <= j < len(cells) and j != i:
                        t = _clean_visible_text(cells[j].get_text(separator=" ", strip=True))
                        if t and not _is_noise_line(t, position_lower):
                            return t[:120]

    for tag_name in ("td", "th", "div", "p", "li"):
        cell = a.find_parent(tag_name)
        if not cell:
            continue
        raw_lines = cell.get_text(separator="\n", strip=True).split("\n")
        lines = [_clean_visible_text(x) for x in raw_lines]
        for line in lines:
            if line and line != position and not _is_noise_line(line, position_lower):
                return line[:120]

    prev = a.find_previous_sibling()
    if prev and getattr(prev, "name", None):
        t = _clean_visible_text(prev.get_text(separator=" ", strip=True))
        if t and not _is_noise_line(t, position_lower):
            return t[:120]

    return ""


def _normalize_job_url(href: str) -> str | None:
    if not href or not href.startswith("http"):
        return None
    href = href.split("#", 1)[0].strip()
    low = href.lower()
    if "linkedin.com" not in low:
        return None
    if not any(h in low for h in _JOB_PATH_HINTS):
        return None
    try:
        p = urlparse(href)
        # Drop tracking query params for dedup (keep path)
        clean = urlunparse((p.scheme, p.netloc, p.path, "", "", ""))
        return clean
    except Exception:
        return None


def extract_jobs_from_html(html: str) -> list[tuple[str, str, str]]:
    """Return list of (position/job title, company, url). Company may be empty."""
    if not html:
        return []
    soup = BeautifulSoup(html, "lxml")
    seen: set[str] = set()
    out: list[tuple[str, str, str]] = []
    for a in soup.find_all("a", href=True):
        url = _normalize_job_url(a["href"].strip())
        if not url or url in seen:
            continue
        seen.add(url)
        text = a.get_text(separator=" ", strip=True)
        text = unescape(text) if text else ""
        text = re.sub(r"\s+", " ", text).strip()
        if len(text) > 200:
            text = text[:197] + "..."
        position = text or url
        company = _infer_company_from_anchor(a, position)
        out.append((position, company, url))
    return out


def extract_jobs_from_plain(text: str) -> list[tuple[str, str, str]]:
    """Fallback: regex URLs in plain-text part (no company/position from layout)."""
    if not text:
        return []
    pattern = re.compile(
        r"https?://(?:www\.)?linkedin\.com/jobs/[^\s\"'<>]+",
        re.IGNORECASE,
    )
    seen: set[str] = set()
    out: list[tuple[str, str, str]] = []
    for m in pattern.finditer(text):
        url = _normalize_job_url(m.group(0))
        if not url or url in seen:
            continue
        seen.add(url)
        out.append((url, "", url))
    return out


def walk_parts(msg: Message) -> tuple[str | None, str | None]:
    """Return (best html body, best plain body) from a message."""
    html_chunks: list[str] = []
    plain_chunks: list[str] = []

    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            if ctype == "text/html":
                payload = part.get_payload(decode=True)
                if isinstance(payload, bytes):
                    charset = part.get_content_charset() or "utf-8"
                    try:
                        html_chunks.append(payload.decode(charset, errors="replace"))
                    except Exception:
                        html_chunks.append(payload.decode("utf-8", errors="replace"))
            elif ctype == "text/plain":
                payload = part.get_payload(decode=True)
                if isinstance(payload, bytes):
                    charset = part.get_content_charset() or "utf-8"
                    try:
                        plain_chunks.append(payload.decode(charset, errors="replace"))
                    except Exception:
                        plain_chunks.append(payload.decode("utf-8", errors="replace"))
    else:
        ctype = msg.get_content_type()
        payload = msg.get_payload(decode=True)
        if isinstance(payload, bytes):
            charset = msg.get_content_charset() or "utf-8"
            body = payload.decode(charset, errors="replace")
        else:
            body = str(payload or "")
        if ctype == "text/html":
            html_chunks.append(body)
        else:
            plain_chunks.append(body)

    html = "\n".join(html_chunks) if html_chunks else None
    plain = "\n".join(plain_chunks) if plain_chunks else None
    return html, plain


def message_date_iso(msg: Message) -> str:
    """Best-effort received/sent date as YYYY-MM-DD (UTC where possible)."""
    raw = msg.get("Date")
    if raw:
        try:
            dt = parsedate_to_datetime(raw)
            if dt.tzinfo is not None:
                dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
            return dt.date().isoformat()
        except Exception:
            pass
    return date.today().isoformat()


def extract_all_jobs_from_message(msg: Message) -> list[tuple[str, str, str]]:
    html, plain = walk_parts(msg)
    jobs = extract_jobs_from_html(html or "")
    if not jobs and plain:
        jobs = extract_jobs_from_plain(plain)
    return jobs
