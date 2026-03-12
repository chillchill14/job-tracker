#!/usr/bin/env python3
"""
track.py — Job application tracker CLI
Usage:
  python track.py <url>              Add a new job application
  python track.py --list             List all tracked applications
  python track.py --status <row> <status>  Update status of a row
  python track.py --export csv       Export to CSV
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
from datetime import date
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SPREADSHEET = "job_tracker.xlsx"
HEADERS = ["Company", "Role", "Date Applied", "URL", "Status", "Notes"]

USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/122.0.0.0 Safari/537.36"
)

STATUS_OPTIONS = ["Applied", "Phone Screen", "Interview", "Take-Home", "Offer", "Rejected", "Withdrawn"]


# ---------------------------------------------------------------------------
# Spreadsheet helpers
# ---------------------------------------------------------------------------

def _apply_header_style(ws):
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _apply_row_shading(ws):
    even_fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if row_idx % 2 == 0:
            for cell in row:
                cell.fill = even_fill


def _set_column_widths(ws):
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in col_cells:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        adjusted = min(max_len + 4, 60)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted


def _reformat_sheet(ws):
    _apply_header_style(ws)
    _apply_row_shading(ws)
    _set_column_widths(ws)


def load_or_create_workbook():
    if Path(SPREADSHEET).exists():
        wb = load_workbook(SPREADSHEET)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Applications"
        ws.append(HEADERS)
        _apply_header_style(ws)
        _set_column_widths(ws)
        wb.save(SPREADSHEET)
    return wb, ws


def save_workbook(wb, ws):
    _reformat_sheet(ws)
    wb.save(SPREADSHEET)


def get_all_rows(ws):
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    return [r for r in rows if any(r)]


# ---------------------------------------------------------------------------
# Fetch + parse
# ---------------------------------------------------------------------------

def fetch_page(url: str) -> tuple[str, str]:
    """Return (html_text, final_url). Raises on failure."""
    headers = {"User-Agent": USER_AGENT, "Accept-Language": "en-US,en;q=0.9"}
    try:
        resp = requests.get(url, headers=headers, timeout=15, allow_redirects=True)
        resp.raise_for_status()
        return resp.text, resp.url
    except requests.exceptions.HTTPError as e:
        status = e.response.status_code if e.response else "?"
        if status == 429:
            raise RuntimeError(f"Rate-limited by server (429). Try again later.")
        raise RuntimeError(f"HTTP {status} fetching {url}: {e}")
    except requests.exceptions.ConnectionError:
        raise RuntimeError(f"Could not connect to {url}. Check the URL and your network.")
    except requests.exceptions.Timeout:
        raise RuntimeError(f"Request timed out for {url}.")


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def _extract_json_ld(soup: BeautifulSoup) -> dict | None:
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or "")
            if isinstance(data, list):
                data = data[0]
            job_type = data.get("@type", "")
            if "JobPosting" in job_type or isinstance(job_type, list) and "JobPosting" in job_type:
                company = None
                org = data.get("hiringOrganization", {})
                if isinstance(org, dict):
                    company = org.get("name")
                elif isinstance(org, str):
                    company = org
                return {
                    "role": data.get("title"),
                    "company": company,
                }
        except (json.JSONDecodeError, AttributeError):
            continue
    return None


def _extract_meta_og(soup: BeautifulSoup) -> str | None:
    tag = soup.find("meta", property="og:title") or soup.find("meta", attrs={"name": "og:title"})
    if tag:
        return _clean(tag.get("content", ""))
    return None


def _extract_greenhouse(soup: BeautifulSoup) -> dict | None:
    # Greenhouse: role in <h1 class="app-title">, company in <span class="company-name">
    role = soup.find(class_=re.compile(r"app[-_]?title", re.I))
    company = soup.find(class_=re.compile(r"company[-_]?name", re.I))
    if role:
        return {"role": _clean(role.get_text()), "company": _clean(company.get_text()) if company else None}
    return None


def _extract_lever(soup: BeautifulSoup) -> dict | None:
    # Lever: <div class="posting-headline"> contains h2 (role) and company in title
    headline = soup.find(class_="posting-headline")
    if headline:
        h2 = headline.find("h2")
        role = _clean(h2.get_text()) if h2 else None
        title_tag = soup.find("title")
        company = None
        if title_tag:
            # Pattern: "Role at Company"
            m = re.search(r" at (.+?)(?:\s*[|\-–]|$)", title_tag.get_text())
            if m:
                company = _clean(m.group(1))
        return {"role": role, "company": company}
    return None


def _extract_ashby(soup: BeautifulSoup) -> dict | None:
    # Ashby: job title in <h1>, company often in og:site_name or title
    h1 = soup.find("h1")
    site_name = soup.find("meta", property="og:site_name")
    company = _clean(site_name.get("content", "")) if site_name else None
    if h1:
        return {"role": _clean(h1.get_text()), "company": company}
    return None


def _extract_linkedin(soup: BeautifulSoup) -> dict | None:
    role = soup.find(class_=re.compile(r"top-card-layout__title|job-details-jobs-unified-top-card__job-title", re.I))
    company = soup.find(class_=re.compile(r"topcard__org-name-link|job-details-jobs-unified-top-card__company-name", re.I))
    if role:
        return {"role": _clean(role.get_text()), "company": _clean(company.get_text()) if company else None}
    return None


def _extract_indeed(soup: BeautifulSoup) -> dict | None:
    role = soup.find(attrs={"data-jk": True}) or soup.find(class_=re.compile(r"jobsearch-JobInfoHeader-title", re.I))
    company = soup.find(class_=re.compile(r"jobsearch-CompanyInfoContainer|jobsearch-InlineCompanyRating", re.I))
    if role:
        return {"role": _clean(role.get_text()), "company": _clean(company.get_text()) if company else None}
    return None


def _extract_workday(soup: BeautifulSoup) -> dict | None:
    # Workday often uses React; best we can do is title parsing
    title = soup.find("title")
    if title:
        text = _clean(title.get_text())
        # Pattern: "Role - Company - Workday" or "Apply for Role | Company"
        m = re.match(r"^(.+?)\s*[-|–]\s*(.+?)\s*[-|–]", text)
        if m:
            return {"role": m.group(1), "company": m.group(2)}
    return None


def _parse_title_heuristic(soup: BeautifulSoup) -> dict:
    """Best-effort extraction from <title> and <h1>."""
    result = {"role": None, "company": None}

    title_tag = soup.find("title")
    if title_tag:
        title_text = _clean(title_tag.get_text())
        # "Role at Company" pattern
        m = re.match(r"^(.+?)\s+at\s+(.+?)(?:\s*[|\-–].*)?$", title_text, re.I)
        if m:
            result["role"] = _clean(m.group(1))
            result["company"] = _clean(m.group(2))
        else:
            # "Role - Company" pattern
            parts = re.split(r"\s*[|\-–]\s*", title_text)
            if len(parts) >= 2:
                result["role"] = parts[0]
                result["company"] = parts[1]
            else:
                result["role"] = title_text

    if not result["role"]:
        h1 = soup.find("h1")
        if h1:
            result["role"] = _clean(h1.get_text())

    return result


def extract_job_info_from_html(html: str, url: str) -> dict:
    """
    Try structured and board-specific extractors in order.
    Returns {"company": ..., "role": ...} — values may be None.
    """
    soup = BeautifulSoup(html, "html.parser")

    # 1. JSON-LD structured data (most reliable)
    info = _extract_json_ld(soup)
    if info and info.get("role") and info.get("company"):
        return info

    # 2. Board-specific extractors
    domain = url.lower()
    board_extractors = [
        ("greenhouse.io", _extract_greenhouse),
        ("lever.co", _extract_lever),
        ("ashbyhq.com", _extract_ashby),
        ("linkedin.com", _extract_linkedin),
        ("indeed.com", _extract_indeed),
        ("myworkdayjobs.com", _extract_workday),
        ("workday.com", _extract_workday),
    ]
    for pattern, fn in board_extractors:
        if pattern in domain:
            result = fn(soup)
            if result and result.get("role"):
                # Merge with JSON-LD partial data
                if info:
                    result["company"] = result.get("company") or info.get("company")
                    result["role"] = result.get("role") or info.get("role")
                return result

    # 3. og:title
    og_title = _extract_meta_og(soup)
    if og_title:
        m = re.match(r"^(.+?)\s+at\s+(.+?)(?:\s*[|\-–].*)?$", og_title, re.I)
        if m:
            candidate = {"role": _clean(m.group(1)), "company": _clean(m.group(2))}
            if info:
                candidate["company"] = candidate["company"] or info.get("company")
            return candidate

    # 4. Title heuristic + h1
    candidate = _parse_title_heuristic(soup)
    if info:
        candidate["company"] = candidate.get("company") or info.get("company")
        candidate["role"] = candidate.get("role") or info.get("role")

    return candidate


# ---------------------------------------------------------------------------
# Anthropic fallback
# ---------------------------------------------------------------------------

def extract_with_claude(html: str) -> dict:
    """Use Claude to extract company/role from page text."""
    try:
        import anthropic
    except ImportError:
        raise RuntimeError("anthropic package not installed. Run: pip install anthropic")

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise RuntimeError("ANTHROPIC_API_KEY environment variable not set.")

    soup = BeautifulSoup(html, "html.parser")
    # Strip scripts, styles, nav clutter for a cleaner prompt
    for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
        tag.decompose()
    page_text = _clean(soup.get_text(separator="\n"))[:8000]

    client = anthropic.Anthropic(api_key=api_key)
    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=256,
        messages=[
            {
                "role": "user",
                "content": (
                    "Extract the job posting details from the following web page text. "
                    "Return ONLY a JSON object with keys 'company' and 'role'. "
                    "If you cannot determine one of them, use null.\n\n"
                    f"Page text:\n{page_text}"
                ),
            }
        ],
    )

    raw = message.content[0].text.strip()
    # Strip markdown code fences if present
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    data = json.loads(raw)
    return {"company": data.get("company"), "role": data.get("role")}


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def cmd_add(url: str):
    print(f"Fetching {url} ...")
    try:
        html, final_url = fetch_page(url)
    except RuntimeError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    info = extract_job_info_from_html(html, final_url)

    # Fill in missing fields with Claude fallback
    if not info.get("company") or not info.get("role"):
        print("Could not fully extract job info from HTML. Trying Claude fallback...")
        try:
            claude_info = extract_with_claude(html)
            info["company"] = info.get("company") or claude_info.get("company") or "Unknown"
            info["role"] = info.get("role") or claude_info.get("role") or "Unknown"
        except Exception as e:
            print(f"Claude fallback failed: {e}", file=sys.stderr)
            info["company"] = info.get("company") or "Unknown"
            info["role"] = info.get("role") or "Unknown"

    company = info["company"] or "Unknown"
    role = info["role"] or "Unknown"
    today = date.today().isoformat()

    print(f"  Extracted → Company: {company!r}  |  Role: {role!r}")

    wb, ws = load_or_create_workbook()
    rows = get_all_rows(ws)

    # Duplicate URL check
    for row in rows:
        if row[3] == url or row[3] == final_url:
            print(f"Warning: URL already tracked (row {rows.index(row) + 2}). Adding anyway.")
            break

    ws.append([company, role, today, url, "Applied", ""])
    save_workbook(wb, ws)

    print(f"\n✓ Added: {company} — {role} (Applied: {today})")


def cmd_list():
    if not Path(SPREADSHEET).exists():
        print("No tracker found. Add a job first.")
        return

    wb, ws = load_or_create_workbook()
    rows = get_all_rows(ws)

    if not rows:
        print("No applications tracked yet.")
        return

    # Column widths for terminal display
    col_widths = [max(len(str(r[i] or "")) for r in rows + [tuple(HEADERS)]) for i in range(len(HEADERS))]
    col_widths = [min(w, 40) for w in col_widths]

    def fmt_row(row, widths):
        cells = []
        for i, val in enumerate(row):
            s = str(val or "")
            if len(s) > widths[i]:
                s = s[: widths[i] - 1] + "…"
            cells.append(s.ljust(widths[i]))
        return "  ".join(cells)

    separator = "  ".join("-" * w for w in col_widths)
    print(fmt_row(HEADERS, col_widths))
    print(separator)
    for idx, row in enumerate(rows, start=1):
        display = [str(idx)] + [str(v or "") for v in row]
        # Re-compute for row number prefix
        print(f"{idx:>3}.  " + fmt_row(row, col_widths))


def cmd_status(row_number: int, new_status: str):
    if not Path(SPREADSHEET).exists():
        print("No tracker found.", file=sys.stderr)
        sys.exit(1)

    wb, ws = load_or_create_workbook()
    # row_number is 1-based (first data row = row 1 → xlsx row 2)
    xlsx_row = row_number + 1
    max_row = ws.max_row

    if xlsx_row < 2 or xlsx_row > max_row:
        print(f"Error: Row {row_number} out of range (1–{max_row - 1}).", file=sys.stderr)
        sys.exit(1)

    cell = ws.cell(row=xlsx_row, column=5)  # Status column
    old = cell.value
    cell.value = new_status
    save_workbook(wb, ws)

    company = ws.cell(row=xlsx_row, column=1).value
    role = ws.cell(row=xlsx_row, column=2).value
    print(f"✓ Updated row {row_number} ({company} — {role}): {old!r} → {new_status!r}")


def cmd_export_csv():
    if not Path(SPREADSHEET).exists():
        print("No tracker found.", file=sys.stderr)
        sys.exit(1)

    wb, ws = load_or_create_workbook()
    csv_path = "job_tracker.csv"
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(row)

    count = ws.max_row - 1
    print(f"✓ Exported {count} application(s) to {csv_path}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Track job applications in a local Excel spreadsheet.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("url", nargs="?", help="Job posting URL to add")
    parser.add_argument("--list", action="store_true", help="List all tracked applications")
    parser.add_argument("--status", nargs=2, metavar=("ROW", "STATUS"), help="Update status of a row")
    parser.add_argument(
        "--export", choices=["csv"], metavar="FORMAT", help="Export spreadsheet (csv)"
    )

    args = parser.parse_args()

    if args.list:
        cmd_list()
    elif args.status:
        row_str, new_status = args.status
        try:
            row_num = int(row_str)
        except ValueError:
            print(f"Error: ROW must be an integer, got {row_str!r}", file=sys.stderr)
            sys.exit(1)
        cmd_status(row_num, new_status)
    elif args.export:
        cmd_export_csv()
    elif args.url:
        cmd_add(args.url)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
