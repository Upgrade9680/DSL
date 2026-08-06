"""
JSON / Chat to Excel — TCNCP (Total Calls, New Calls, Productive Calls) Report
================================================================================
Reads WhatsApp chat data / Segregated_Data.json and master template roster to generate TCNCP_Report.xlsx
matching the candidate daily performance sheet format:
  - Header Row 1: Sr #, Name, Position, Region, Manager (Pink fill) | Days 1..31 (Gray fill) | Total (Pink fill)
  - Header Row 2: TC | NC | PC sub-headers under each day (Sage green fill) and total (Pink fill)
  - Candidate Rows: Sr #, Name, Position, Region, Manager with TC, NC, PC metrics recorded for each day of the month
"""

import os
import glob
import re
import gc
import json
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from chat_parser_engine import parse_whatsapp_chat

# ── Styling Definitions matching uploaded image ──
HEADER_PINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # Soft pink/rose for main headers
HEADER_GRAY_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") # Soft gray for day numbers
SUBHEADER_GREEN_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid") # Light sage green for TC/NC/PC
TOTAL_SUBHEADER_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # Pink for total TC/NC/PC

HEADER_FONT = Font(name="Calibri", bold=True, size=10, color="000000")
SUBHEADER_GREEN_FONT = Font(name="Calibri", bold=True, size=9, color="375623") # Dark green text
SUBHEADER_PINK_FONT = Font(name="Calibri", bold=True, size=9, color="C00000") # Dark red text

DATA_FONT = Font(name="Calibri", size=10)
DATA_BOLD_FONT = Font(name="Calibri", bold=True, size=10)
NAME_FONT = Font(name="Calibri", bold=True, size=10, color="000000")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

def clean_employee_name(val):
    if not val:
        return ""
    s = str(val).strip()
    s = re.sub(r'\s*\([^)]*\)', '', s)
    s = re.sub(r'^(Fredun|Ramkrishna|BeautyFred)\s*[\-:]?\s*', '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s*-\s*(ASM|PSM|RSM|TL|BA|FPL_Threton|Aasaan)\b', '', s, flags=re.IGNORECASE)
    s = re.sub(r'[:\-]', ' ', s).strip()
    s = re.sub(r'\s+', ' ', s)
    return s.title()

def format_position(raw_pos, region, location=""):
    pos = str(raw_pos or '').strip()
    role_abbr = ""
    if re.search(r'\b(Area Sales Manager|ASM)\b', pos, re.IGNORECASE):
        role_abbr = "ASM"
    elif re.search(r'\b(Product Sales Manager|PSM)\b', pos, re.IGNORECASE):
        role_abbr = "PSM"
    elif re.search(r'\b(Regional Sales Manager|RSM)\b', pos, re.IGNORECASE):
        role_abbr = "RSM"
    elif re.search(r'\b(Team Leader|TL)\b', pos, re.IGNORECASE):
        role_abbr = "TL"
    elif re.search(r'\b(Beauty Advisor|BA)\b', pos, re.IGNORECASE):
        role_abbr = "BA"

    loc = location or region
    loc = re.sub(r'\(|\)', '', loc).strip()
    if not loc or loc.lower() in ['office', 'h.o.', 'general']:
        loc = region

    if role_abbr and loc:
        return f"{loc} - {role_abbr}"
    elif role_abbr:
        return f"{region} - {role_abbr}"
    elif loc:
        return f"{loc} - Field"
    return pos or f"{region} - Executive"

def is_name_match(sender_clean, emp_clean):
    if not sender_clean or not emp_clean:
        return False
    s = sender_clean.lower().strip()
    e = emp_clean.lower().strip()
    if s == e or s in e or e in s:
        return True
    
    s_tokens = set(re.sub(r'[^a-z0-9\s]', '', s).split())
    e_tokens = set(re.sub(r'[^a-z0-9\s]', '', e).split())
    s_tokens.discard('fredun')
    s_tokens.discard('ramkrishna')
    
    if s_tokens and s_tokens.issubset(e_tokens):
        return True
    if len(s_tokens & e_tokens) >= 2:
        return True
    return False

def load_master_roster():
    """Load candidates from ATTENDANCE REPORTS DATA.xlsx or master template."""
    excel_candidates = ['ATTENDANCE REPORT DATA.xlsx', 'ATTENDANCE REPORTS DATA.xlsx', 'ATTENDANCE REPORT.xlsx', 'Attendance_Report.xlsx']
    master_file = None
    for candidate_path in excel_candidates:
        if os.path.exists(candidate_path):
            master_file = candidate_path
            break

    if not master_file:
        return []

    try:
        wb = openpyxl.load_workbook(master_file, data_only=True)
        sheet_name = 'Sheet1' if 'Sheet1' in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        
        roster = []
        current_region = 'Mumbai'
        
        for r in range(1, ws.max_row + 1):
            val_col1 = ws.cell(r, 1).value
            val_col2 = ws.cell(r, 2).value
            val_col5 = ws.cell(r, 5).value
            val_col9 = ws.cell(r, 9).value
            
            str_col2 = str(val_col2).strip() if val_col2 else ""
            
            # Region section header check
            if str_col2.endswith(':') or str_col2 in ['OFFICE', 'MUMBAI :', 'REST OF MAHARASHTRA :', 'GUJARAT :', 'MADHYA PRADESH :', 'TAMIL NADU :', 'RAJASTHAN :', 'DELHI :']:
                reg_clean = str_col2.replace(':', '').strip().title()
                if reg_clean == 'Office': reg_clean = 'Mumbai'
                current_region = reg_clean
                continue
                
            if str_col2.lower().startswith('notes') or re.match(r'^\d+\.\s*\d{2}-', str_col2):
                break
                
            if val_col1 and isinstance(val_col1, (int, float)) and val_col1 > 0 and str_col2:
                raw_name = str_col2
                pos_raw = str(val_col9 or '').strip()
                
                location_tag = ""
                loc_match = re.search(r'\(([^)]+)\)', raw_name)
                if loc_match:
                    location_tag = loc_match.group(1).strip()
                    
                name_clean = clean_employee_name(raw_name)
                pos_clean = format_position(pos_raw, current_region, location_tag)
                
                # Manager determination
                manager = "Self"
                if "Mumbai" in current_region:
                    if "ASM" in pos_clean or "Manoj" in name_clean:
                        manager = "Noor"
                    elif "Shabina" in name_clean or "Shalaka" in name_clean:
                        manager = "Noor"
                    else:
                        manager = "Manoj"
                elif "Maharashtra" in current_region or "Mah" in current_region:
                    if "ASM" in pos_clean or "Gajanan" in name_clean:
                        manager = "Self"
                    else:
                        manager = "Gajanan"
                elif "Rajasthan" in current_region:
                    if "Navneet" in name_clean:
                        manager = "Self"
                    else:
                        manager = "Navneet"
                else:
                    manager = "Self"
                    
                roster.append({
                    'sr_no': int(val_col1),
                    'name': name_clean,
                    'position': pos_clean,
                    'region': current_region,
                    'manager': manager
                })
        return roster
    except Exception as e:
        print(f"Notice: Master roster load ({e}), proceeding with chat extraction...")
        return []

def extract_metric_number(msg, field_type):
    """
    Extracts metric number from message text for field_type ('TC', 'PC', 'NC').
    Handles 'Customers Attended:' -> TC (e.g. 3), 'Customers Converted:' -> PC (e.g. 1), 'New Customers:' -> NC
    Handles 'TC-10', 'PC-1', 'NC-0', 'tc1', 'pc2', 'Tc1', 'Pc2',
    'Total Calls: 7', 'Productive Calls:1', 'New Calls: 2', ASCII/Unicode characters, etc.
    Returns 0 if NC is missing/not present or metric is blank/nil.
    """
    if not msg:
        return 0

    cleaned_msg = str(msg).replace('\xa0', ' ').replace('\u202f', ' ')

    if field_type == 'TC':
        patterns = [
            r'(?:Total\s*Calls?|Total\s*Customer\s*Attended|Customers?\s*Attended|Attended\s*Customers?)\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bTC\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bTC(\d+)\b'
        ]
    elif field_type == 'PC':
        patterns = [
            r'(?:Productive\s*Calls?|Total\s*Customer\s*Converted|Customers?\s*Converted|Converted\s*Customers?)\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bPC\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bPC(\d+)\b'
        ]
    elif field_type == 'NC':
        patterns = [
            r'(?:New\s*Calls?|New\s*Customers?\s*(?:Attended|Converted)?|New\s*Customers?)\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bNC\s*[\*\s:\-=\u2000-\u206F\u2E00-\u2E7F\xa0\u202f\u2010-\u2015\u2212]*(\d+)',
            r'\bNC(\d+)\b'
        ]
    else:
        return 0

    for pat in patterns:
        m = re.search(pat, cleaned_msg, re.IGNORECASE)
        if m:
            try:
                val = int(m.group(1))
                if val < 5000:
                    return val
            except (ValueError, IndexError):
                pass
    return 0

def parse_chat_tcncp():
    """Extract candidate-wise TC, NC, PC data grouped by month and date."""
    master_roster = load_master_roster()
    txt_files = [f for f in glob.glob("*.txt") if f.lower() != 'requirements.txt']
    if not txt_files:
        return {}, master_roster
        
    txt_files.sort(key=os.path.getmtime, reverse=True)
    chat_file = txt_files[0]
    
    _, df_chat = parse_whatsapp_chat(chat_file)
    if df_chat.empty:
        return {}, master_roster

    # Structure: month_key -> candidate_name -> { 'meta': {...}, 'days': { day_num: {tc, nc, pc} } }
    data_by_month = {}

    for idx, row in df_chat.iterrows():
        msg = str(row.get('Message', ''))
        d_raw = row.get('Date')
        sender = str(row.get('Username', ''))

        if not msg or sender == 'System' or msg.strip() == 'This message was deleted':
            continue

        line_lower = msg.lower()
        if "total calls" not in line_lower and "productive calls" not in line_lower and "new calls" not in line_lower and "customers attended" not in line_lower and "customers converted" not in line_lower and "new customers" not in line_lower and "name:" not in line_lower and "tc" not in line_lower and "pc" not in line_lower and "nc" not in line_lower:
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
            date_m = re.search(r'Date\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
            if date_m:
                d_str = date_m.group(1).strip()
                for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%d %b %y', '%d/%m/%y', '%d-%m-%y', '%Y-%m-%d'):
                    try:
                        dt_obj = datetime.datetime.strptime(d_str, fmt)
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

        raw_name = name_m.group(1).strip() if name_m else sender
        c_name = clean_employee_name(raw_name)
        if not c_name or len(c_name) < 2:
            continue

        hq = hq_m.group(1).strip() if hq_m else ""
        route = route_m.group(1).strip() if route_m else ""
        ww = ww_m.group(1).strip() if ww_m else ""

        tc = extract_metric_number(msg, 'TC')
        pc = extract_metric_number(msg, 'PC')
        nc = extract_metric_number(msg, 'NC')

        # Match against Master Roster for exact Name, Position, Region, Manager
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
        else:
            final_name = c_name
            position = format_position(hq, route or "General")
            region = route or hq or "General"
            manager = ww.title() if ww else "Self"

        if month_key not in data_by_month:
            data_by_month[month_key] = {}

        if final_name not in data_by_month[month_key]:
            data_by_month[month_key][final_name] = {
                'meta': {
                    'position': position,
                    'region': region,
                    'manager': manager
                },
                'days': {}
            }

        if day_num not in data_by_month[month_key][final_name]['days']:
            data_by_month[month_key][final_name]['days'][day_num] = {
                'tc': tc,
                'nc': nc,
                'pc': pc
            }
        else:
            existing = data_by_month[month_key][final_name]['days'][day_num]
            existing['tc'] = max(existing['tc'], tc)
            existing['nc'] = max(existing['nc'], nc)
            existing['pc'] = max(existing['pc'], pc)

    return data_by_month, master_roster

def create_tcncp_workbook(data_by_month, master_roster):
    wb = openpyxl.Workbook()
    wb.remove(wb.active) # Remove default sheet

    if not data_by_month and not master_roster:
        ws = wb.create_sheet(title="TCNCP Summary")
        ws.cell(row=1, column=1, value="Sr #")
        ws.cell(row=1, column=2, value="Name")
        ws.cell(row=1, column=3, value="Position")
        ws.cell(row=1, column=4, value="Region")
        ws.cell(row=1, column=5, value="Manager")
        return wb

    months = sorted(data_by_month.keys()) if data_by_month else ["TCNCP Summary"]

    for month_title in months:
        candidates_data = data_by_month.get(month_title, {})
        ws = wb.create_sheet(title=month_title[:31])

        # ── Setup Headers matching uploaded image ──
        # Row 1 Headers (Pink fill A1:E2, Gray fill Day numbers, Pink fill Total)
        ws.cell(row=1, column=1, value="Sr #").fill = HEADER_PINK_FILL
        ws.cell(row=1, column=2, value="Name").fill = HEADER_PINK_FILL
        ws.cell(row=1, column=3, value="Position").fill = HEADER_PINK_FILL
        ws.cell(row=1, column=4, value="Region").fill = HEADER_PINK_FILL
        ws.cell(row=1, column=5, value="Manager").fill = HEADER_PINK_FILL

        ws.cell(row=2, column=1, value="Sr #").fill = HEADER_PINK_FILL
        ws.cell(row=2, column=2, value="Name").fill = HEADER_PINK_FILL
        ws.cell(row=2, column=3, value="Position").fill = HEADER_PINK_FILL
        ws.cell(row=2, column=4, value="Region").fill = HEADER_PINK_FILL
        ws.cell(row=2, column=5, value="Manager").fill = HEADER_PINK_FILL

        for col_idx in range(1, 6):
            c1 = ws.cell(row=1, column=col_idx)
            c1.font = HEADER_FONT
            c1.alignment = ALIGN_CENTER
            c1.border = THIN_BORDER

            c2 = ws.cell(row=2, column=col_idx)
            c2.font = HEADER_FONT
            c2.alignment = ALIGN_LEFT if col_idx in [2, 3] else ALIGN_CENTER
            c2.border = THIN_BORDER

        ws.merge_cells("A1:A2")
        ws.merge_cells("B1:B2")
        ws.merge_cells("C1:C2")
        ws.merge_cells("D1:D2")
        ws.merge_cells("E1:E2")

        # Determine max reported day in chat data for this month
        all_days = set()
        for c_info in candidates_data.values():
            all_days.update(c_info.get('days', {}).keys())
        max_reported_day = max(all_days) if all_days else 0

        # Row 1: Day numbers 1..31 (Full month)
        curr_col = 6
        for day in range(1, 32):
            start_col = curr_col
            end_col = curr_col + 2
            
            ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
            header_cell = ws.cell(row=1, column=start_col, value=day)
            header_cell.fill = HEADER_GRAY_FILL
            header_cell.font = HEADER_FONT
            header_cell.alignment = ALIGN_CENTER
            
            for c in range(start_col, end_col + 1):
                ws.cell(row=1, column=c).border = THIN_BORDER
                ws.cell(row=2, column=c).border = THIN_BORDER
                
            # Row 2 Sub-headers: TC | NC | PC (Sage Green Fill)
            cell_tc = ws.cell(row=2, column=start_col, value="TC")
            cell_tc.fill = SUBHEADER_GREEN_FILL
            cell_tc.font = SUBHEADER_GREEN_FONT
            cell_tc.alignment = ALIGN_CENTER

            cell_nc = ws.cell(row=2, column=start_col + 1, value="NC")
            cell_nc.fill = SUBHEADER_GREEN_FILL
            cell_nc.font = SUBHEADER_GREEN_FONT
            cell_nc.alignment = ALIGN_CENTER

            cell_pc = ws.cell(row=2, column=start_col + 2, value="PC")
            cell_pc.fill = SUBHEADER_GREEN_FILL
            cell_pc.font = SUBHEADER_GREEN_FONT
            cell_pc.alignment = ALIGN_CENTER

            curr_col += 3

        # Total Header at Right
        tot_start_col = curr_col
        tot_end_col = curr_col + 2
        ws.merge_cells(start_row=1, start_column=tot_start_col, end_row=1, end_column=tot_end_col)
        tot_header_cell = ws.cell(row=1, column=tot_start_col, value="Total")
        tot_header_cell.fill = HEADER_PINK_FILL
        tot_header_cell.font = HEADER_FONT
        tot_header_cell.alignment = ALIGN_CENTER

        for c in range(tot_start_col, tot_end_col + 1):
            ws.cell(row=1, column=c).border = THIN_BORDER
            ws.cell(row=2, column=c).border = THIN_BORDER

        cell_tot_tc = ws.cell(row=2, column=tot_start_col, value="TC")
        cell_tot_tc.fill = TOTAL_SUBHEADER_FILL
        cell_tot_tc.font = SUBHEADER_PINK_FONT
        cell_tot_tc.alignment = ALIGN_CENTER

        cell_tot_nc = ws.cell(row=2, column=tot_start_col + 1, value="NC")
        cell_tot_nc.fill = TOTAL_SUBHEADER_FILL
        cell_tot_nc.font = SUBHEADER_PINK_FONT
        cell_tot_nc.alignment = ALIGN_CENTER

        cell_tot_pc = ws.cell(row=2, column=tot_start_col + 2, value="PC")
        cell_tot_pc.fill = TOTAL_SUBHEADER_FILL
        cell_tot_pc.font = SUBHEADER_PINK_FONT
        cell_tot_pc.alignment = ALIGN_CENTER

        # Column Widths
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 24
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 16
        ws.column_dimensions['E'].width = 14

        for c in range(6, tot_end_col + 1):
            col_letter = get_column_letter(c)
            ws.column_dimensions[col_letter].width = 4.8

        # ── Populate candidates STRICTLY present in current txt chat file ──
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
                    'manager': matched_emp['manager']
                }
            else:
                display_name = c_name
                meta = c_info['meta']

            final_candidate_rows.append({
                'name': display_name,
                'meta': meta,
                'days': c_info['days']
            })

        # ── Populate Rows in Sheet ──
        row_idx = 3
        for sr_no, candidate in enumerate(final_candidate_rows, start=1):
            c_name = candidate['name']
            meta = candidate['meta']
            days_dict = candidate['days']

            # Col A..E
            cell_sr = ws.cell(row=row_idx, column=1, value=sr_no)
            cell_sr.font = DATA_BOLD_FONT
            cell_sr.alignment = ALIGN_CENTER
            cell_sr.border = THIN_BORDER

            cell_name = ws.cell(row=row_idx, column=2, value=c_name)
            cell_name.font = NAME_FONT
            cell_name.alignment = ALIGN_LEFT
            cell_name.border = THIN_BORDER

            cell_pos = ws.cell(row=row_idx, column=3, value=meta.get('position', ''))
            cell_pos.font = DATA_FONT
            cell_pos.alignment = ALIGN_LEFT
            cell_pos.border = THIN_BORDER

            cell_reg = ws.cell(row=row_idx, column=4, value=meta.get('region', ''))
            cell_reg.font = DATA_FONT
            cell_reg.alignment = ALIGN_LEFT
            cell_reg.border = THIN_BORDER

            cell_mgr = ws.cell(row=row_idx, column=5, value=meta.get('manager', ''))
            cell_mgr.font = DATA_FONT
            cell_mgr.alignment = ALIGN_LEFT
            cell_mgr.border = THIN_BORDER

            # Days 1..31 values (only populate up to max_reported_day)
            curr_col = 6
            sum_tc = 0
            sum_nc = 0
            sum_pc = 0

            for day in range(1, 32):
                if day <= max_reported_day:
                    day_data = days_dict.get(day)
                    tc_val = day_data['tc'] if (day_data and day_data.get('tc') is not None) else 0
                    nc_val = day_data['nc'] if (day_data and day_data.get('nc') is not None) else 0
                    pc_val = day_data['pc'] if (day_data and day_data.get('pc') is not None) else 0

                    sum_tc += tc_val
                    sum_nc += nc_val
                    sum_pc += pc_val
                else:
                    tc_val = ""
                    nc_val = ""
                    pc_val = ""

                c_tc = ws.cell(row=row_idx, column=curr_col, value=tc_val)
                c_tc.font = DATA_FONT
                c_tc.alignment = ALIGN_RIGHT if tc_val != "" else ALIGN_CENTER
                c_tc.border = THIN_BORDER

                c_nc = ws.cell(row=row_idx, column=curr_col + 1, value=nc_val)
                c_nc.font = DATA_FONT
                c_nc.alignment = ALIGN_RIGHT if nc_val != "" else ALIGN_CENTER
                c_nc.border = THIN_BORDER

                c_pc = ws.cell(row=row_idx, column=curr_col + 2, value=pc_val)
                c_pc.font = DATA_FONT
                c_pc.alignment = ALIGN_RIGHT if pc_val != "" else ALIGN_CENTER
                c_pc.border = THIN_BORDER

                curr_col += 3

            # Total Columns (TC, NC, PC)
            c_tot_tc = ws.cell(row=row_idx, column=tot_start_col, value=sum_tc if sum_tc > 0 else 0)
            c_tot_tc.font = DATA_BOLD_FONT
            c_tot_tc.alignment = ALIGN_RIGHT
            c_tot_tc.border = THIN_BORDER
            c_tot_tc.fill = TOTAL_SUBHEADER_FILL

            c_tot_nc = ws.cell(row=row_idx, column=tot_start_col + 1, value=sum_nc if sum_nc > 0 else 0)
            c_tot_nc.font = DATA_BOLD_FONT
            c_tot_nc.alignment = ALIGN_RIGHT
            c_tot_nc.border = THIN_BORDER
            c_tot_nc.fill = TOTAL_SUBHEADER_FILL

            c_tot_pc = ws.cell(row=row_idx, column=tot_start_col + 2, value=sum_pc if sum_pc > 0 else 0)
            c_tot_pc.font = DATA_BOLD_FONT
            c_tot_pc.alignment = ALIGN_RIGHT
            c_tot_pc.border = THIN_BORDER
            c_tot_pc.fill = TOTAL_SUBHEADER_FILL

            row_idx += 1

        ws.freeze_panes = "F3"

    return wb

def main():
    print("Generating TCNCP (Total Calls, New Calls, Productive Calls) Report Excel...")
    data_by_month, master_roster = parse_chat_tcncp()
    wb = create_tcncp_workbook(data_by_month, master_roster)

    output_files = ["TCNCP_Report.xlsx", "TCNCP_Sheet.xlsx", "TCNCP.xlsx"]
    for out_f in output_files:
        wb.save(out_f)
        size_kb = os.path.getsize(out_f) / 1024
        print(f"  Created: {out_f} ({size_kb:.1f} KB)")

if __name__ == "__main__":
    main()
