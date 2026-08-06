"""
JSON to Excel — Product Sales Report
=====================================
Reads Segregated_Data.json and creates an Excel file with separate sheets
per team member. Only products with quantity > 0 are included.
"""

import json
import openpyxl
import pandas as pd
from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def parse_report_date(date_str):
    if not date_str:
        return None
    try:
        dt = pd.to_datetime(date_str, dayfirst=True)
        return (dt.year, dt.month)
    except Exception:
        return None


# ── Styling ──
HEADER_FONT = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
DATA_FONT = Font(name="Calibri", size=10)
DATA_ALIGN = Alignment(vertical="center", wrap_text=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)
ALT_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")

COLUMNS = [
    "Report Date",
    "Name",
    "HQ",
    "Total Calls",
    "Productive Calls",
    "Today's Sales Value",
    "Category",
    "Product Name",
    "Quantity",
]

COL_WIDTHS = [14, 22, 14, 13, 16, 20, 26, 32, 10]


def make_safe_sheet_name(name):
    """Excel sheet names: max 31 chars, no special chars."""
    name = name.replace("Fredun - ", "").replace("Fredun-", "")
    # Remove invalid chars
    for ch in ["\\", "/", "*", "?", ":", "[", "]"]:
        name = name.replace(ch, "")
    return name[:31]


def style_header(ws):
    """Apply header styles to first row."""
    for col_idx, (title, width) in enumerate(zip(COLUMNS, COL_WIDTHS), 1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}1"


def write_data_rows(ws, rows_data):
    """Write data rows with alternating colors."""
    for row_idx, row in enumerate(rows_data, 2):
        fill = ALT_FILL if row_idx % 2 == 0 else PatternFill()
        for col_idx, val in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGN
            cell.border = THIN_BORDER
            cell.fill = fill
            # Right-align numbers
            if isinstance(val, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")


def main():
    input_file = "Segregated_Data.json"
    output_file = "Product_Sales_Reports.xlsx"

    print(f"Reading: {input_file}")
    with open(input_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    # ── Determine the latest 2 months in the data ──
    all_year_months = set()
    for date_entry in data.get("date_with_username", {}).get("data", []):
        ym = parse_report_date(date_entry.get("date"))
        if ym:
            all_year_months.add(ym)
    
    sorted_year_months = sorted(list(all_year_months))
    latest_2_months = set(sorted_year_months[-2:] if len(sorted_year_months) > 2 else sorted_year_months)
    print(f"    Filtering for latest months: {latest_2_months}")

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # ── Collect data per team member from date_with_username ──
    member_rows = {}  # member_name → list of row tuples
    all_rows = []     # for the "All Reports" sheet

    date_entries = data.get("date_with_username", {}).get("data", [])
    for date_entry in date_entries:
        for user in date_entry.get("users", []):
            if not user.get("has_sales_report"):
                continue
            username = user.get("username", "Unknown")

            for report in user.get("sales_reports", []):
                report_date = report.get("report_date") or date_entry["date"]
                ym = parse_report_date(report_date)
                
                if ym not in latest_2_months:
                    continue

                name = username
                hq = report.get("hq") or ""
                total_calls = report.get("total_calls") or 0
                productive_calls = report.get("productive_calls") or 0
                sales_value = report.get("todays_sales_value") or 0

                for cat in report.get("product_categories", []):
                    category = cat.get("category", "")
                    for prod in cat.get("products", []):
                        qty = prod.get("quantity", 0)
                        if qty > 0:
                            row = (
                                report_date,
                                name,
                                hq,
                                total_calls,
                                productive_calls,
                                sales_value,
                                category,
                                prod.get("product_name", ""),
                                qty,
                            )
                            # Add to member-specific list
                            if username not in member_rows:
                                member_rows[username] = []
                            member_rows[username].append(row)
                            all_rows.append(row)

    # ── Sheet 1: All Reports ──
    ws_all = wb.create_sheet(title="All Reports")
    style_header(ws_all)
    write_data_rows(ws_all, all_rows)
    print(f"    All Reports: {len(all_rows)} rows")

    # ── Per-member sheets ──
    for member_name in sorted(member_rows.keys()):
        rows = member_rows[member_name]
        sheet_name = make_safe_sheet_name(member_name)
        ws = wb.create_sheet(title=sheet_name)
        style_header(ws)
        write_data_rows(ws, rows)
        print(f"    {sheet_name}: {len(rows)} rows")

    # ── Save ──
    wb.save(output_file)
    import os
    size_kb = os.path.getsize(output_file) / 1024
    print(f"\nExcel created: {output_file} ({size_kb:.1f} KB)")
    print(f"    Sheets: {len(wb.sheetnames)}")


if __name__ == "__main__":
    main()
