"""
Final Sales Report Generator — BEAUTYFRED
==========================================
Generates FinalSales_Report.xlsx, FinalSales_Sheet.xlsx, FinalSales.xlsx matching the user's template.
Columns:
  Col A: Sr #
  Col B: Name
  Col C: Position
  Col D: Primary Target
  Col E: Secondary Target
  Col F: Region
  Col G: Manager
  Cols H..AL (Days 1..31): Daily Sales Value
  Col AM: Cumulative Value (Total sum of daily sales)
"""

import os
import glob
import re
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from chat_parser_engine import parse_whatsapp_chat

# ── Styling Definitions ──
HEADER_PINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
SUBHEADER_GREEN_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
TOTAL_PINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

HEADER_FONT = Font(name="Calibri", bold=True, size=10, color="000000")
SUBHEADER_FONT = Font(name="Calibri", bold=True, size=9, color="000000")
DATA_FONT = Font(name="Calibri", size=9, color="000000")
DATA_BOLD_FONT = Font(name="Calibri", bold=True, size=9, color="000000")
NAME_FONT = Font(name="Calibri", bold=True, size=9, color="1F4E79")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

def clean_employee_name(name):
    if not name:
        return ""
    name = re.sub(r'[\+\d\-\(\)\s]{10,}', '', str(name)).strip()
    name = re.sub(r'^(?:Fredun\s*[\-\:]?\s*|Mr\.?\s*|Mrs\.?\s*)', '', name, flags=re.IGNORECASE).strip()
    name = re.sub(r'\s*\([^)]*\)', '', name).strip()
    return name

def is_name_match(name1, name2):
    if not name1 or not name2:
        return False
    n1 = clean_employee_name(name1).lower()
    n2 = clean_employee_name(name2).lower()
    if n1 == n2 or n1 in n2 or n2 in n1:
        return True
    parts1 = set(n1.split())
    parts2 = set(n2.split())
    return len(parts1.intersection(parts2)) >= 2

def load_master_roster():
    master_file = "ATTENDANCE REPORTS DATA.xlsx"
    if not os.path.exists(master_file):
        return []
    
    try:
        wb = openpyxl.load_workbook(master_file, data_only=True)
        ws = wb.active
        roster = []
        current_region = "General"
        
        for row in range(1, ws.max_row + 1):
            val_a = ws.cell(row=row, column=1).value
            val_b = ws.cell(row=row, column=2).value
            
            if val_a and "Notes" in str(val_a):
                break
                
            str_b = str(val_b).strip() if val_b else ""
            if str_b.isupper() and ":" in str_b and len(str_b) < 30:
                current_region = str_b.replace(":", "").strip()
                continue
                
            if val_b and str_b != "Employee Name" and str_b != "OFFICE":
                emp_name = clean_employee_name(str_b)
                if emp_name and len(emp_name) > 2:
                    pos = ws.cell(row=row, column=9).value or "Sales Executive"
                    mgr = ws.cell(row=row, column=4).value or ws.cell(row=row, column=5).value or "Self"
                    salary = ws.cell(row=row, column=6).value
                    target_sec = salary * 5 if isinstance(salary, (int, float)) and salary > 0 else 150000
                    target_pri = int(target_sec * 0.6)
                    
                    roster.append({
                        'name': emp_name,
                        'position': str(pos).strip(),
                        'region': current_region,
                        'manager': clean_employee_name(str(mgr)) or "Self",
                        'primary_target': target_pri,
                        'secondary_target': target_sec
                    })
        return roster
    except Exception as e:
        print(f"Notice: Master roster load error ({e})")
        return []

def extract_daily_sales_value(msg):
    """Extracts Today's Sales Value from message text."""
    if not msg:
        return 0
        
    for line in msg.split('\n'):
        line_clean = line.strip()
        if not line_clean:
            continue
        line_lower = line_clean.lower()
        if 'sales' in line_lower or 'value' in line_lower:
            m = re.search(r'(?:Today\'?s\s*Sales\s*Value|Sales\s*Value|Today\'?s\s*Sales|Sales)\s*[:\-]?\s*(\d[\d,.]*)', line_clean, re.IGNORECASE)
            if m:
                raw_num = m.group(1).replace(',', '').replace('.', '').strip()
                if raw_num.isdigit():
                    val = int(raw_num)
                    if val < 5000000:
                        return val
    return 0

def parse_chat_finalsales():
    """Extracts daily sales values grouped by month, candidate, and date."""
    master_roster = load_master_roster()
    txt_files = [f for f in glob.glob("*.txt") if f.lower() != 'requirements.txt']
    if not txt_files:
        return {}, master_roster
        
    txt_files.sort(key=os.path.getmtime, reverse=True)
    chat_file = txt_files[0]
    
    _, df_chat = parse_whatsapp_chat(chat_file)
    if df_chat.empty:
        return {}, master_roster

    data_by_month = {}

    for idx, row in df_chat.iterrows():
        msg = str(row.get('Message', ''))
        d_raw = row.get('Date')
        sender = str(row.get('Username', ''))

        if not msg or sender == 'System' or msg.strip() == 'This message was deleted':
            continue

        dt_obj = None
        if d_raw:
            for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%d %b %y', '%d/%m/%y', '%d-%m-%y', '%Y-%m-%d'):
                try:
                    dt_obj = datetime.datetime.strptime(str(d_raw).strip(), fmt)
                    break
                except ValueError:
                    pass

        if not dt_obj:
            continue

        month_key = dt_obj.strftime('%B %Y')
        day_num = dt_obj.day

        name_m = re.search(r'Name\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
        hq_m = re.search(r'HQ\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
        route_m = re.search(r"(?:Today'?s\s*Route|Route)\s*[:\-]\s*([^\n\r]+)", msg, re.IGNORECASE)
        ww_m = re.search(r'Working\s*With\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
        target_m = re.search(r'Target\s*[:\-]?\s*(\d[\d,.]*)', msg, re.IGNORECASE)

        raw_name = name_m.group(1).strip() if name_m else sender
        c_name = clean_employee_name(raw_name)
        if not c_name or len(c_name) < 2:
            continue

        hq = hq_m.group(1).strip() if hq_m else ""
        route = route_m.group(1).strip() if route_m else ""
        ww = ww_m.group(1).strip() if ww_m else ""

        sales_val = extract_daily_sales_value(msg)
        target_val = 0
        if target_m:
            raw_t = target_m.group(1).replace(',', '').replace('.', '').strip()
            if raw_t.isdigit():
                target_val = int(raw_t)

        matched_emp = None
        for emp in master_roster:
            if is_name_match(c_name, emp['name']) or is_name_match(sender, emp['name']):
                matched_emp = emp
                break

        if matched_emp:
            final_name = matched_emp['name']
            position = matched_emp['position']
            region = matched_emp['region']
            manager = matched_emp['manager']
            pri_target = matched_emp['primary_target']
            sec_target = target_val if target_val > 0 else matched_emp['secondary_target']
        else:
            final_name = c_name
            position = hq or "Sales Executive"
            region = route or hq or "General"
            manager = ww.title() if ww else "Self"
            pri_target = int(target_val * 0.6) if target_val > 0 else 0
            sec_target = target_val

        if month_key not in data_by_month:
            data_by_month[month_key] = {}

        if final_name not in data_by_month[month_key]:
            data_by_month[month_key][final_name] = {
                'meta': {
                    'position': position,
                    'region': region,
                    'manager': manager,
                    'primary_target': pri_target,
                    'secondary_target': sec_target
                },
                'days': {}
            }

        # Update sales value for date (keep max valid reported sales value)
        curr_sales = data_by_month[month_key][final_name]['days'].get(day_num, 0)
        data_by_month[month_key][final_name]['days'][day_num] = max(curr_sales, sales_val)

    return data_by_month, master_roster

def create_finalsales_workbook(data_by_month, master_roster):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    if not data_by_month and not master_roster:
        ws = wb.create_sheet(title="FinalSales Summary")
        ws.cell(row=1, column=1, value="Sr #")
        ws.cell(row=1, column=2, value="Name")
        return wb

    months = sorted(data_by_month.keys()) if data_by_month else ["FinalSales Summary"]

    for month_title in months:
        candidates_data = data_by_month.get(month_title, {})
        ws = wb.create_sheet(title=month_title[:31])

        # Determine year and month from month_title (e.g. "July 2026")
        try:
            dt_month = datetime.datetime.strptime(month_title, "%B %Y")
            year_val = dt_month.year
            month_val = dt_month.month
        except Exception:
            year_val = 2026
            month_val = 7

        # Determine max reported day in chat data
        all_days = set()
        for c_info in candidates_data.values():
            all_days.update(c_info.get('days', {}).keys())
        max_reported_day = max(all_days) if all_days else 0

        # ── Headers Layout (Col A..G, H..AL Days 1..31, Col AM Cumulative Value) ──
        headers_left = [
            ("Sr #", "A"),
            ("Name", "B"),
            ("Position", "C"),
            ("Primary", "D"),
            ("Secondary", "E"),
            ("Region", "F"),
            ("Manager", "G"),
        ]

        # Row 1 & Row 2 for Cols A..G
        for title, col_let in headers_left:
            if title in ["Primary", "Secondary"]:
                c1 = ws[f"{col_let}1"]
                c1.value = title
                c1.fill = HEADER_PINK_FILL
                c1.font = HEADER_FONT
                c1.alignment = ALIGN_CENTER
                c1.border = THIN_BORDER

                c2 = ws[f"{col_let}2"]
                c2.value = "Target"
                c2.fill = HEADER_PINK_FILL
                c2.font = HEADER_FONT
                c2.alignment = ALIGN_CENTER
                c2.border = THIN_BORDER
            else:
                c1 = ws[f"{col_let}1"]
                c1.value = title
                c1.fill = HEADER_PINK_FILL
                c1.font = HEADER_FONT
                c1.alignment = ALIGN_LEFT if title in ["Name", "Position", "Region", "Manager"] else ALIGN_CENTER
                c1.border = THIN_BORDER

                c2 = ws[f"{col_let}2"]
                c2.fill = HEADER_PINK_FILL
                c2.border = THIN_BORDER
                ws.merge_cells(f"{col_let}1:{col_let}2")

        # Cols H..AL (Days 1 to 31)
        curr_col = 8
        for day in range(1, 32):
            col_let = get_column_letter(curr_col)
            try:
                d_obj = datetime.date(year_val, month_val, day)
                is_sun = (d_obj.weekday() == 6)
                top_val = "Sun" if is_sun else ""
            except ValueError:
                top_val = ""

            c1 = ws.cell(row=1, column=curr_col, value=top_val)
            c1.fill = SUBHEADER_GREEN_FILL
            c1.font = SUBHEADER_FONT
            c1.alignment = ALIGN_CENTER
            c1.border = THIN_BORDER

            c2 = ws.cell(row=2, column=curr_col, value=day)
            c2.fill = SUBHEADER_GREEN_FILL
            c2.font = HEADER_FONT
            c2.alignment = ALIGN_CENTER
            c2.border = THIN_BORDER

            ws.column_dimensions[col_let].width = 6.5
            curr_col += 1

        # Col AM (Cumulative Value)
        cum_col_let = get_column_letter(curr_col)
        c1_cum = ws.cell(row=1, column=curr_col, value="Cumulative Value")
        c1_cum.fill = TOTAL_PINK_FILL
        c1_cum.font = HEADER_FONT
        c1_cum.alignment = ALIGN_CENTER
        c1_cum.border = THIN_BORDER

        c2_cum = ws.cell(row=2, column=curr_col)
        c2_cum.fill = TOTAL_PINK_FILL
        c2_cum.border = THIN_BORDER
        ws.merge_cells(f"{cum_col_let}1:{cum_col_let}2")
        ws.column_dimensions[cum_col_let].width = 16

        # Column widths A..G
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 22
        ws.column_dimensions['C'].width = 16
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 16
        ws.column_dimensions['G'].width = 14

        # ── Populate Candidate Rows ──
        final_candidate_rows = []
        for c_name, c_info in candidates_data.items():
            matched_emp = None
            if master_roster:
                for emp in master_roster:
                    if is_name_match(c_name, emp['name']):
                        matched_emp = emp
                        break

            if matched_emp:
                display_name = matched_emp['name']
                meta = {
                    'position': matched_emp['position'],
                    'region': matched_emp['region'],
                    'manager': matched_emp['manager'],
                    'primary_target': matched_emp['primary_target'],
                    'secondary_target': c_info['meta'].get('secondary_target') or matched_emp['secondary_target']
                }
            else:
                display_name = c_name
                meta = c_info['meta']

            final_candidate_rows.append({
                'name': display_name,
                'meta': meta,
                'days': c_info['days']
            })

        row_idx = 3
        for sr_no, candidate in enumerate(final_candidate_rows, start=1):
            c_name = candidate['name']
            meta = candidate['meta']
            days_dict = candidate['days']

            ws.cell(row=row_idx, column=1, value=sr_no).alignment = ALIGN_CENTER
            ws.cell(row=row_idx, column=2, value=c_name).alignment = ALIGN_LEFT
            ws.cell(row=row_idx, column=3, value=meta.get('position', '')).alignment = ALIGN_LEFT
            
            p_target = meta.get('primary_target', 0)
            ws.cell(row=row_idx, column=4, value=p_target if p_target > 0 else 0).alignment = ALIGN_RIGHT
            
            s_target = meta.get('secondary_target', 0)
            ws.cell(row=row_idx, column=5, value=s_target if s_target > 0 else 0).alignment = ALIGN_RIGHT
            
            ws.cell(row=row_idx, column=6, value=meta.get('region', '')).alignment = ALIGN_LEFT
            ws.cell(row=row_idx, column=7, value=meta.get('manager', '')).alignment = ALIGN_LEFT

            ws.cell(row=row_idx, column=1).font = DATA_BOLD_FONT
            ws.cell(row=row_idx, column=2).font = NAME_FONT
            for col in range(3, 8):
                ws.cell(row=row_idx, column=col).font = DATA_FONT

            for col in range(1, 8):
                ws.cell(row=row_idx, column=col).border = THIN_BORDER

            # Days 1..31 values (Cols H to AL)
            curr_col = 8
            row_sales_total = 0

            for day in range(1, 32):
                if day <= max_reported_day:
                    sales_val = days_dict.get(day, 0)
                    row_sales_total += sales_val
                    cell_val = sales_val
                else:
                    cell_val = ""

                cell = ws.cell(row=row_idx, column=curr_col, value=cell_val)
                cell.font = DATA_FONT
                cell.alignment = ALIGN_RIGHT if cell_val != "" else ALIGN_CENTER
                cell.border = THIN_BORDER
                curr_col += 1

            # Cumulative Value (Col AM)
            c_cum = ws.cell(row=row_idx, column=curr_col, value=row_sales_total)
            c_cum.font = DATA_BOLD_FONT
            c_cum.alignment = ALIGN_RIGHT
            c_cum.border = THIN_BORDER
            c_cum.fill = TOTAL_PINK_FILL

            row_idx += 1

        last_data_row = row_idx - 1
        if last_data_row >= 3:
            footer_row = last_data_row + 1
            ws.cell(row=footer_row, column=1, value="").border = THIN_BORDER
            c_lbl = ws.cell(row=footer_row, column=2, value="TOTAL")
            c_lbl.font = DATA_BOLD_FONT
            c_lbl.alignment = ALIGN_CENTER
            c_lbl.border = THIN_BORDER
            c_lbl.fill = TOTAL_PINK_FILL

            for c in range(3, 8):
                if c in [4, 5]: # Primary and Secondary Target sums
                    col_sum = sum(ws.cell(row=r, column=c).value or 0 for r in range(3, last_data_row + 1) if isinstance(ws.cell(row=r, column=c).value, (int, float)))
                    cell_s = ws.cell(row=footer_row, column=c, value=col_sum)
                    cell_s.font = DATA_BOLD_FONT
                    cell_s.alignment = ALIGN_RIGHT
                    cell_s.border = THIN_BORDER
                    cell_s.fill = TOTAL_PINK_FILL
                else:
                    cell_e = ws.cell(row=footer_row, column=c, value="")
                    cell_e.border = THIN_BORDER
                    cell_e.fill = TOTAL_PINK_FILL

            # Days 1..31 + Cumulative Value (Cols H to AM, 8 to 39)
            for c in range(8, 40):
                col_sum = sum(ws.cell(row=r, column=c).value or 0 for r in range(3, last_data_row + 1) if isinstance(ws.cell(row=r, column=c).value, (int, float)))
                cell_d = ws.cell(row=footer_row, column=c, value=col_sum)
                cell_d.font = DATA_BOLD_FONT
                cell_d.alignment = ALIGN_RIGHT
                cell_d.border = THIN_BORDER
                cell_d.fill = TOTAL_PINK_FILL

    return wb

def main():
    print("Generating FinalSales Report Excel...")
    data_by_month, master_roster = parse_chat_finalsales()
    wb = create_finalsales_workbook(data_by_month, master_roster)

    wb.save("FinalSales_Report.xlsx")
    wb.save("FinalSales_Sheet.xlsx")
    wb.save("FinalSales.xlsx")

    print("  Created: FinalSales_Report.xlsx")
    print("  Created: FinalSales_Sheet.xlsx")
    print("  Created: FinalSales.xlsx")

if __name__ == "__main__":
    main()
