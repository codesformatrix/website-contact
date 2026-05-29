#!/usr/bin/env python3
"""Excel website contact scraper.

Reads website URLs from column C of an Excel workbook, crawls each site lightly, and
writes found emails, phone numbers, and social profile URLs back to the same row in
new columns. By default, it creates a separate output workbook and a backup so the
original file is not modified.
"""
from __future__ import annotations

import argparse
import concurrent.futures as futures
import contextlib
import dataclasses
import html
import logging
import os
import posixpath
import random
import re
import shutil
import tempfile
import threading
import time
from collections import deque
from email.utils import parseaddr
from pathlib import Path
from typing import Optional
from urllib.parse import unquote, urljoin, urlparse, urlunparse

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

LOGGER = logging.getLogger("contact_scraper")

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_6) AppleWebKit/605.1.15 "
    "(KHTML, like Gecko) Version/17.0 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
]

SOCIAL_DOMAINS = {
    "facebook.com",
    "fb.com",
    "instagram.com",
    "linkedin.com",
    "twitter.com",
    "x.com",
    "youtube.com",
    "youtu.be",
    "tiktok.com",
    "pinterest.com",
    "threads.net",
    "snapchat.com",
    "reddit.com",
    "telegram.me",
    "t.me",
    "wa.me",
    "whatsapp.com",
    "medium.com",
    "github.com",
    "dribbble.com",
    "behance.net",
    "vimeo.com",
}

CONTACT_KEYWORDS = (
    "contact",
    "about",
    "team",
    "support",
    "customer",
    "service",
    "help",
    "location",
    "locations",
    "store",
    "stores",
    "visit",
    "privacy",
    "terms",
    "legal",
    "impressum",
)

BAD_ASSET_EXTENSIONS = (
    ".jpg", ".jpeg", ".png", ".gif", ".webp", ".svg", ".pdf", ".zip",
    ".rar", ".7z", ".mp4", ".mp3", ".avi", ".mov", ".css", ".js",
    ".ico", ".woff", ".woff2", ".ttf", ".eot",
)

EMAIL_RE = re.compile(
    r"(?<![\w.+-])([A-Z0-9._%+\-]+\s*(?:@|\[at\]|\(at\)|\sat\s)\s*"
    r"[A-Z0-9.\-]+\s*(?:\.|\[dot\]|\(dot\)|\sdot\s)\s*[A-Z]{2,24})(?![\w.+-])",
    re.IGNORECASE,
)
PHONE_RE = re.compile(
    r"(?<!\w)(?:\+?\d{1,3}[\s.()\-]*)?(?:\(?\d{2,4}\)?[\s.\-]*)?"
    r"\d{3,4}[\s.\-]*\d{3,4}(?:\s*(?:x|ext\.?|extension)\s*\d{1,6})?(?!\w)",
    re.IGNORECASE,
)
BLOCKER_RE = re.compile(
    r"captcha|cloudflare|access denied|forbidden|verify you are human|unusual traffic|security check",
    re.IGNORECASE,
)

_thread_local = threading.local()


@dataclasses.dataclass
class SiteResult:
    row: int
    url: str
    emails: list[str]
    phones: list[str]
    socials: list[str]
    pages_scanned: list[str]
    status: str


def get_session(timeout: int) -> requests.Session:
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = requests.Session()
        session.headers.update(
            {
                "User-Agent": random.choice(USER_AGENTS),
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Connection": "close",
            }
        )
        adapter = requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8, max_retries=0)
        session.mount("http://", adapter)
        session.mount("https://", adapter)
        session.request_timeout = timeout  # type: ignore[attr-defined]
        _thread_local.session = session
    return session


def normalize_website(value: object) -> Optional[str]:
    if value is None:
        return None
    raw = str(value).strip()
    if not raw:
        return None
    raw = raw.replace(" ", "")
    if "@" in raw and not raw.lower().startswith(("http://", "https://")):
        return None
    if not raw.lower().startswith(("http://", "https://")):
        raw = "https://" + raw
    parsed = urlparse(raw)
    if not parsed.netloc or "." not in parsed.netloc:
        return None
    return urlunparse((parsed.scheme, parsed.netloc.lower(), parsed.path or "/", "", parsed.query, ""))


def site_root(url: str) -> str:
    parsed = urlparse(url)
    return f"{parsed.scheme}://{parsed.netloc}/"


def base_domain(netloc: str) -> str:
    host = netloc.lower().split(":", 1)[0].lstrip("www.")
    parts = host.split(".")
    if len(parts) <= 2:
        return host
    # Good-enough handling for common 2-part public suffixes.
    if parts[-2] in {"co", "com", "net", "org", "gov", "ac"} and len(parts[-1]) == 2:
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def same_site(url: str, root_url: str) -> bool:
    return base_domain(urlparse(url).netloc) == base_domain(urlparse(root_url).netloc)


def clean_visible_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript", "svg"]):
        tag.decompose()
    return soup.get_text(" ", strip=True)


def normalize_email(candidate: str) -> Optional[str]:
    candidate = html.unescape(unquote(candidate))
    candidate = re.sub(r"\s*(?:\[at\]|\(at\)|\sat\s)\s*", "@", candidate, flags=re.I)
    candidate = re.sub(r"\s*(?:\[dot\]|\(dot\)|\sdot\s)\s*", ".", candidate, flags=re.I)
    candidate = re.sub(r"\s+", "", candidate).strip(" .,:;<>[](){}'\"")
    _, addr = parseaddr(candidate)
    if not addr or "@" not in addr:
        return None
    local, domain = addr.rsplit("@", 1)
    if not local or not domain or "." not in domain:
        return None
    if any(addr.lower().endswith(ext) for ext in (".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg")):
        return None
    if len(addr) > 254:
        return None
    return addr.lower()


def extract_emails(text: str, soup: BeautifulSoup) -> set[str]:
    found: set[str] = set()
    for match in EMAIL_RE.findall(text):
        email = normalize_email(match)
        if email:
            found.add(email)
    for tag in soup.select("a[href]"):
        href = str(tag.get("href", ""))
        if href.lower().startswith("mailto:"):
            email_part = href.split(":", 1)[1].split("?", 1)[0]
            email = normalize_email(email_part)
            if email:
                found.add(email)
    return found


def normalize_phone(candidate: str) -> Optional[str]:
    candidate = html.unescape(candidate).strip()
    candidate = re.sub(r"[^0-9+xXextEXT().\-\s]", "", candidate)
    digits = re.sub(r"\D", "", candidate)
    # Avoid years, postal codes, SKU numbers and very long tracking-like numbers.
    if len(digits) < 7 or len(digits) > 18:
        return None
    if len(set(digits)) == 1:
        return None
    normalized = re.sub(r"\s+", " ", candidate).strip(" .,-")
    return normalized


def extract_phones(text: str, soup: BeautifulSoup) -> set[str]:
    found: set[str] = set()
    for tag in soup.select("a[href]"):
        href = str(tag.get("href", ""))
        if href.lower().startswith("tel:"):
            phone = normalize_phone(unquote(href.split(":", 1)[1]))
            if phone:
                found.add(phone)
    for match in PHONE_RE.findall(text):
        phone = normalize_phone(match)
        if phone:
            found.add(phone)
    return found


def is_social_url(url: str) -> bool:
    parsed = urlparse(url)
    host = parsed.netloc.lower().split(":", 1)[0].lstrip("www.")
    return any(host == domain or host.endswith("." + domain) for domain in SOCIAL_DOMAINS)


def normalize_social(url: str) -> Optional[str]:
    parsed = urlparse(url)
    if not parsed.scheme.startswith("http") or not parsed.netloc:
        return None
    if not is_social_url(url):
        return None
    path = posixpath.normpath(parsed.path or "/")
    if path == ".":
        path = "/"
    # Drop tracking queries/fragments but keep meaningful WhatsApp/Twitter intent paths.
    return urlunparse((parsed.scheme, parsed.netloc.lower(), path, "", "", ""))


def extract_socials(soup: BeautifulSoup, page_url: str) -> set[str]:
    found: set[str] = set()
    for tag in soup.select("a[href]"):
        href = str(tag.get("href", "")).strip()
        if not href or href.startswith(("#", "javascript:")):
            continue
        social = normalize_social(urljoin(page_url, href))
        if social:
            found.add(social)
    return found


def extract_candidate_links(soup: BeautifulSoup, page_url: str, root_url: str, limit: int) -> list[str]:
    links: list[tuple[int, str]] = []
    seen: set[str] = set()
    for tag in soup.select("a[href]"):
        href = str(tag.get("href", "")).strip()
        if not href or href.startswith(("#", "mailto:", "tel:", "javascript:")):
            continue
        absolute = urljoin(page_url, href)
        parsed = urlparse(absolute)
        if parsed.scheme not in {"http", "https"} or not parsed.netloc:
            continue
        cleaned = urlunparse((parsed.scheme, parsed.netloc.lower(), parsed.path or "/", "", parsed.query, ""))
        if cleaned in seen or not same_site(cleaned, root_url):
            continue
        if parsed.path.lower().endswith(BAD_ASSET_EXTENSIONS):
            continue
        seen.add(cleaned)
        anchor_text = (tag.get_text(" ", strip=True) or "").lower()
        haystack = (anchor_text + " " + unquote(parsed.path).lower()).replace("-", "_")
        score = 0
        for i, keyword in enumerate(CONTACT_KEYWORDS):
            if keyword in haystack:
                score += 100 - i
        if cleaned.rstrip("/") == root_url.rstrip("/"):
            score += 5
        if score > 0:
            links.append((score, cleaned))
    links.sort(key=lambda item: item[0], reverse=True)
    return [link for _, link in links[:limit]]


def fetch(url: str, timeout: int) -> tuple[Optional[str], str, int]:
    session = get_session(timeout)
    last_error = ""
    for attempt_url in ([url] if url.startswith("http://") else [url, url.replace("https://", "http://", 1)]):
        try:
            response = session.get(attempt_url, timeout=timeout, allow_redirects=True)
            ctype = response.headers.get("content-type", "").lower()
            status = response.status_code
            text = response.text if "text" in ctype or "html" in ctype or not ctype else ""
            if status >= 400:
                last_error = f"HTTP {status}"
                if status in {401, 403, 429}:
                    return text, last_error, status
                continue
            if not text:
                return None, "not HTML", status
            return text, "ok", status
        except requests.RequestException as exc:
            last_error = exc.__class__.__name__
            continue
    return None, last_error or "failed", 0


def scan_site(row: int, raw_url: str, *, timeout: int, max_pages: int, link_limit: int, delay: float) -> SiteResult:
    url = normalize_website(raw_url)
    if not url:
        return SiteResult(row, str(raw_url), [], [], [], [], "invalid website")

    root = site_root(url)
    queue: deque[str] = deque([url])
    if root.rstrip("/") != url.rstrip("/"):
        queue.append(root)
    visited: set[str] = set()
    emails: set[str] = set()
    phones: set[str] = set()
    socials: set[str] = set()
    statuses: list[str] = []

    while queue and len(visited) < max_pages:
        page_url = queue.popleft()
        if page_url in visited:
            continue
        visited.add(page_url)
        if delay:
            time.sleep(delay)
        text, status, http_status = fetch(page_url, timeout)
        if status != "ok":
            statuses.append(f"{page_url}: {status}")
            if http_status in {401, 403, 429} and text and BLOCKER_RE.search(text):
                statuses.append("blocked/security challenge detected")
            continue
        if text and BLOCKER_RE.search(text[:5000]) and http_status in {401, 403, 429, 503}:
            statuses.append("blocked/security challenge detected")
            continue
        soup = BeautifulSoup(text or "", "html.parser")
        visible = clean_visible_text(BeautifulSoup(text or "", "html.parser"))
        combined = " ".join([text or "", visible])
        emails.update(extract_emails(combined, soup))
        phones.update(extract_phones(visible, soup))
        socials.update(extract_socials(soup, page_url))

        for link in extract_candidate_links(soup, page_url, root, link_limit):
            if link not in visited and link not in queue and len(visited) + len(queue) < max_pages + link_limit:
                queue.append(link)

    final_status = "ok"
    if not visited:
        final_status = "not scanned"
    elif statuses and not (emails or phones or socials):
        final_status = "; ".join(statuses[:3])
    elif statuses:
        final_status = "partial: " + "; ".join(statuses[:2])
    return SiteResult(
        row=row,
        url=url,
        emails=sorted(emails),
        phones=sorted(phones),
        socials=sorted(socials),
        pages_scanned=sorted(visited),
        status=final_status,
    )


def auto_find_workbook() -> Optional[Path]:
    candidates = sorted(
        [p for p in Path.cwd().iterdir() if p.suffix.lower() in {".xlsx", ".xlsm"} and not p.name.startswith("~$")],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return candidates[0] if candidates else None


def safe_output_path(input_path: Path, requested: Optional[str], in_place: bool) -> Path:
    if in_place:
        return input_path
    if requested:
        return Path(requested).resolve()
    return input_path.with_name(f"{input_path.stem}_scraped{input_path.suffix}").resolve()


def prepare_headers(ws, start_col: int) -> dict[str, int]:
    headers = {
        "Scraped Emails": start_col,
        "Scraped Phones": start_col + 1,
        "Scraped Social Accounts": start_col + 2,
        "Scrape Status": start_col + 3,
        "Pages Scanned": start_col + 4,
    }
    header_row = 1
    for label, col in headers.items():
        ws.cell(header_row, col).value = label
    return headers


def write_results(input_file: Path, output_file: Path, results: list[SiteResult], *, sheet: Optional[str], start_col: int, in_place: bool) -> None:
    keep_vba = input_file.suffix.lower() == ".xlsm"
    wb = load_workbook(input_file, keep_vba=keep_vba)
    ws = wb[sheet] if sheet else wb.active
    headers = prepare_headers(ws, start_col)
    for result in results:
        ws.cell(result.row, headers["Scraped Emails"]).value = "; ".join(result.emails)
        ws.cell(result.row, headers["Scraped Phones"]).value = "; ".join(result.phones)
        ws.cell(result.row, headers["Scraped Social Accounts"]).value = "; ".join(result.socials)
        ws.cell(result.row, headers["Scrape Status"]).value = result.status
        ws.cell(result.row, headers["Pages Scanned"]).value = "; ".join(result.pages_scanned)
    for col in headers.values():
        ws.column_dimensions[get_column_letter(col)].width = 35

    backup = input_file.with_name(f"{input_file.stem}.backup{input_file.suffix}")
    if not backup.exists():
        shutil.copy2(input_file, backup)
        LOGGER.info("Created backup: %s", backup)

    output_file.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix="scraper_", suffix=input_file.suffix, dir=str(output_file.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        # Re-open the temp workbook to verify it is readable before replacing/writing final file.
        with contextlib.closing(load_workbook(tmp_path, read_only=True, keep_vba=keep_vba)) as check_wb:
            check_wb.sheetnames
        if in_place:
            os.replace(tmp_path, input_file)
        else:
            os.replace(tmp_path, output_file)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def parse_args(argv: Optional[list[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape email addresses, phone numbers, and social account URLs from websites listed in Excel column C.",
    )
    parser.add_argument("workbook", nargs="?", help="Input .xlsx/.xlsm file. If omitted, newest workbook in current folder is used.")
    parser.add_argument("-o", "--output", help="Output workbook path. Default: <input>_scraped.xlsx")
    parser.add_argument("--in-place", action="store_true", help="Update the input workbook after creating and verifying a backup.")
    parser.add_argument("--sheet", help="Worksheet name. Default: active sheet.")
    parser.add_argument("--website-column", default="C", help="Column containing website URLs. Default: C")
    parser.add_argument("--start-row", type=int, default=2, help="First data row. Default: 2")
    parser.add_argument("--output-start-column", default="D", help="First output column for results. Default: D")
    parser.add_argument("--max-pages", type=int, default=6, help="Maximum pages to scan per website. Default: 6")
    parser.add_argument("--link-limit", type=int, default=12, help="Maximum contact-like links to enqueue per page. Default: 12")
    parser.add_argument("--workers", type=int, default=8, help="Number of concurrent websites to process. Default: 8")
    parser.add_argument("--timeout", type=int, default=15, help="HTTP timeout in seconds. Default: 15")
    parser.add_argument("--delay", type=float, default=0.0, help="Optional delay between page requests per worker. Default: 0")
    parser.add_argument("--log-level", default="INFO", choices=["DEBUG", "INFO", "WARNING", "ERROR"], help="Logging level.")
    return parser.parse_args(argv)


def column_to_index(column: str) -> int:
    column = column.strip().upper()
    if not re.fullmatch(r"[A-Z]+", column):
        raise ValueError(f"Invalid Excel column: {column}")
    index = 0
    for char in column:
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def collect_jobs(workbook: Path, *, sheet: Optional[str], website_col: int, start_row: int) -> list[tuple[int, str]]:
    wb = load_workbook(workbook, read_only=True, data_only=True, keep_vba=workbook.suffix.lower() == ".xlsm")
    try:
        ws = wb[sheet] if sheet else wb.active
        jobs: list[tuple[int, str]] = []
        for row in range(start_row, ws.max_row + 1):
            value = ws.cell(row, website_col).value
            if value and str(value).strip():
                jobs.append((row, str(value).strip()))
        return jobs
    finally:
        wb.close()


def main(argv: Optional[list[str]] = None) -> int:
    args = parse_args(argv)
    logging.basicConfig(level=getattr(logging, args.log_level), format="%(asctime)s %(levelname)s %(message)s")

    workbook = Path(args.workbook).resolve() if args.workbook else auto_find_workbook()
    if not workbook:
        LOGGER.error("No .xlsx/.xlsm workbook found in %s. Put your healthy-snacks Excel file here or pass its path.", Path.cwd())
        return 2
    if not workbook.exists():
        LOGGER.error("Workbook not found: %s", workbook)
        return 2
    if workbook.suffix.lower() not in {".xlsx", ".xlsm"}:
        LOGGER.error("Unsupported workbook type %s. Please save the sheet as .xlsx or .xlsm.", workbook.suffix)
        return 2

    try:
        website_col = column_to_index(args.website_column)
        output_start_col = column_to_index(args.output_start_column)
    except ValueError as exc:
        LOGGER.error("%s", exc)
        return 2

    output_file = safe_output_path(workbook, args.output, args.in_place)
    jobs = collect_jobs(workbook, sheet=args.sheet, website_col=website_col, start_row=args.start_row)
    if not jobs:
        LOGGER.warning("No websites found in column %s starting at row %s.", args.website_column, args.start_row)
        return 0

    LOGGER.info("Scanning %s websites from %s", len(jobs), workbook.name)
    results: list[SiteResult] = []
    with futures.ThreadPoolExecutor(max_workers=max(1, args.workers)) as executor:
        future_map = {
            executor.submit(
                scan_site,
                row,
                raw_url,
                timeout=args.timeout,
                max_pages=max(1, args.max_pages),
                link_limit=max(1, args.link_limit),
                delay=max(0.0, args.delay),
            ): (row, raw_url)
            for row, raw_url in jobs
        }
        for future in futures.as_completed(future_map):
            row, raw_url = future_map[future]
            try:
                result = future.result()
            except Exception as exc:  # Keep workbook row aligned even on unexpected errors.
                LOGGER.exception("Row %s failed for %s", row, raw_url)
                result = SiteResult(row, raw_url, [], [], [], [], f"error: {exc.__class__.__name__}")
            results.append(result)
            LOGGER.info(
                "Row %s done: %s email(s), %s phone(s), %s social(s) [%s]",
                result.row,
                len(result.emails),
                len(result.phones),
                len(result.socials),
                result.status,
            )

    results.sort(key=lambda r: r.row)
    write_results(workbook, output_file, results, sheet=args.sheet, start_col=output_start_col, in_place=args.in_place)
    LOGGER.info("Saved results to: %s", output_file)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
