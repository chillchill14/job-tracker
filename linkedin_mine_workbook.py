#!/usr/bin/env python3
"""
linkedin_mine_workbook.py — Excel workbook manager for LinkedIn network mining results.

Usage:
  python linkedin_mine_workbook.py add-row --contact "YB Choi" --name "Jane Smith" \
      --match-type "Role - Tier 1" --company "Ramp" --title "VP Finance" \
      --url "https://linkedin.com/in/janesmith" --notes "Former Stripe SF"

  python linkedin_mine_workbook.py update-summary --contact "YB Choi" \
      --linkedin-url "https://linkedin.com/in/ybchoi" --verified true \
      --total-matches 5 --tier1-matches 2 --company-matches 3 \
      --top-lead "Jane Smith at Ramp" \
      --suggested-ask "Ask for intro to Jane Smith at Ramp — VP Finance"

  python linkedin_mine_workbook.py finalize
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

WORKBOOK_PATH = "network_mining_results.xlsx"

CONTACT_COLUMNS = ["Connection Name", "Match Type", "Current Company", "Job Title", "LinkedIn URL", "Notes"]
SUMMARY_COLUMNS = ["Contact Name", "Contact LinkedIn URL", "Verified?", "Total Matches",
                   "Tier 1 Matches", "Company Matches", "Top Lead", "Suggested Ask"]

# Colors
HEADER_BG   = "1F4E79"   # dark blue
HEADER_FG   = "FFFFFF"
ALT_ROW_BG  = "DCE6F1"   # light blue
TIER1_BG    = "FFF2CC"   # gold — Tier 1 rows
COMPANY_BG  = "E2EFDA"   # green — company match rows
BOTH_BG     = "FCE4D6"   # orange — both


def _tab_name(contact: str) -> str:
    """'YB Choi' → 'YB C', 'Stuart Nagae' → 'Stuart N'"""
    parts = contact.strip().split()
    if len(parts) >= 2:
        return f"{' '.join(parts[:-1])} {parts[-1][0]}"
    return contact[:10]


def _header_style(cell):
    cell.fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
    cell.font = Font(bold=True, color=HEADER_FG, size=11)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _thin_border():
    thin = Side(style="thin", color="AAAAAA")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _row_fill(match_type: str, row_idx: int):
    mt = (match_type or "").lower()
    if mt == "both":
        return PatternFill(start_color=BOTH_BG, end_color=BOTH_BG, fill_type="solid")
    if mt == "role - tier 1":
        return PatternFill(start_color=TIER1_BG, end_color=TIER1_BG, fill_type="solid")
    if mt == "company match":
        return PatternFill(start_color=COMPANY_BG, end_color=COMPANY_BG, fill_type="solid")
    if row_idx % 2 == 0:
        return PatternFill(start_color=ALT_ROW_BG, end_color=ALT_ROW_BG, fill_type="solid")
    return None


def _set_col_widths(ws, min_widths: list[int]):
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = min_widths[col_idx - 1] if col_idx - 1 < len(min_widths) else 10
        for cell in col_cells:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 3, 60)


def _load_or_create() -> Workbook:
    if Path(WORKBOOK_PATH).exists():
        return load_workbook(WORKBOOK_PATH)
    wb = Workbook()
    # Summary tab
    ws = wb.active
    ws.title = "Summary"
    ws.row_dimensions[1].height = 30
    for col_idx, header in enumerate(SUMMARY_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        _header_style(cell)
    _set_col_widths(ws, [20, 35, 12, 14, 13, 16, 30, 50])
    wb.save(WORKBOOK_PATH)
    return wb


def _get_or_create_contact_sheet(wb: Workbook, contact: str):
    name = _tab_name(contact)
    if name in wb.sheetnames:
        return wb[name]
    ws = wb.create_sheet(title=name)
    ws.row_dimensions[1].height = 30
    for col_idx, header in enumerate(CONTACT_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        _header_style(cell)
    _set_col_widths(ws, [25, 16, 22, 30, 40, 45])
    return ws


def cmd_add_row(args):
    wb = _load_or_create()
    ws = _get_or_create_contact_sheet(wb, args.contact)

    next_row = ws.max_row + 1
    values = [args.name, args.match_type, args.company, args.title, args.url, args.notes or ""]
    fill = _row_fill(args.match_type, next_row)

    for col_idx, value in enumerate(values, start=1):
        cell = ws.cell(row=next_row, column=col_idx, value=value)
        cell.alignment = Alignment(vertical="top", wrap_text=(col_idx == 6))
        cell.border = _thin_border()
        if fill:
            cell.fill = fill

    _set_col_widths(ws, [25, 16, 22, 30, 40, 45])
    wb.save(WORKBOOK_PATH)
    print(f"Added row to '{_tab_name(args.contact)}': {args.name} | {args.match_type} | {args.company}")


def cmd_update_summary(args):
    wb = _load_or_create()
    ws = wb["Summary"]

    # Find existing row for this contact or create new one
    target_row = None
    for row_idx in range(2, ws.max_row + 1):
        if ws.cell(row=row_idx, column=1).value == args.contact:
            target_row = row_idx
            break
    if target_row is None:
        target_row = ws.max_row + 1

    verified_str = "Yes" if str(args.verified).lower() in ("true", "yes", "1") else "No"
    values = [
        args.contact,
        args.linkedin_url or "",
        verified_str,
        args.total_matches or 0,
        args.tier1_matches or 0,
        args.company_matches or 0,
        args.top_lead or "",
        args.suggested_ask or "",
    ]

    fill = _row_fill("", target_row)
    for col_idx, value in enumerate(values, start=1):
        cell = ws.cell(row=target_row, column=col_idx, value=value)
        cell.alignment = Alignment(vertical="top", wrap_text=(col_idx == 8))
        cell.border = _thin_border()
        if fill:
            cell.fill = fill

    _set_col_widths(ws, [20, 35, 12, 14, 13, 16, 30, 50])
    wb.save(WORKBOOK_PATH)
    print(f"Updated Summary for: {args.contact}")


def cmd_finalize(_args):
    """Sort Summary tab by Total Matches descending."""
    wb = _load_or_create()
    ws = wb["Summary"]

    if ws.max_row <= 2:
        print("Nothing to sort.")
        wb.save(WORKBOOK_PATH)
        return

    # Collect data rows
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if any(row):
            rows.append(list(row))

    # Sort by Total Matches (col index 3, 0-based) descending
    rows.sort(key=lambda r: r[3] if isinstance(r[3], (int, float)) else 0, reverse=True)

    # Rewrite
    for row_idx, row_data in enumerate(rows, start=2):
        fill = _row_fill("", row_idx)
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=(col_idx == 8))
            cell.border = _thin_border()
            if fill:
                cell.fill = fill
            else:
                cell.fill = PatternFill(fill_type=None)

    wb.save(WORKBOOK_PATH)
    print(f"Finalized: Summary sorted by Total Matches descending. Saved to {WORKBOOK_PATH}")


def main():
    parser = argparse.ArgumentParser(description="Manage network_mining_results.xlsx")
    sub = parser.add_subparsers(dest="command")

    # add-row
    p_add = sub.add_parser("add-row", help="Add a result row to a contact's tab")
    p_add.add_argument("--contact", required=True)
    p_add.add_argument("--name", required=True)
    p_add.add_argument("--match-type", required=True,
                       choices=["Role - Tier 1", "Role - Tier 2", "Role - Tier 3", "Company Match", "Both"])
    p_add.add_argument("--company", required=True)
    p_add.add_argument("--title", required=True)
    p_add.add_argument("--url", required=True)
    p_add.add_argument("--notes", default="")

    # update-summary
    p_sum = sub.add_parser("update-summary", help="Update a row in the Summary tab")
    p_sum.add_argument("--contact", required=True)
    p_sum.add_argument("--linkedin-url", default="")
    p_sum.add_argument("--verified", default="false")
    p_sum.add_argument("--total-matches", type=int, default=0)
    p_sum.add_argument("--tier1-matches", type=int, default=0)
    p_sum.add_argument("--company-matches", type=int, default=0)
    p_sum.add_argument("--top-lead", default="")
    p_sum.add_argument("--suggested-ask", default="")

    # finalize
    sub.add_parser("finalize", help="Sort Summary tab by Total Matches descending")

    args = parser.parse_args()

    if args.command == "add-row":
        cmd_add_row(args)
    elif args.command == "update-summary":
        cmd_update_summary(args)
    elif args.command == "finalize":
        cmd_finalize(args)
    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
