"""
JSON to Excel — Attendance Sheet
================================
Reads Segregated_Data.json and WhatsApp chat files to create and update attendance sheets:
1. Updates 'ATTENDANCE REPORTS DATA.xlsx' by matching employee names, message times, and dates.
   - Marks 'P' for Present activity/reports sent on or before 3:00 PM.
   - Marks 'Late' for activity/reports first sent after 3:00 PM (15:00:00).
   - Marks 'Leave' for Leave requests.
   - Marks 'WO' for Weekly Off / Sundays.
   - Marks 'A' for Absent days.
   - Pre-computes total counts for Leave, WO, P, etc.
   - Adds detailed Late and Leave entries to 'Notes :' section down left side in Excel sheet.
2. Generates 'Attendance_Sheet.xlsx' for month-wise summary.
"""

import os
import glob
import re
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, time, timedelta
import calendar
from chat_parser_engine import parse_whatsapp_chat

# ── Styling ──
HEADER_FONT = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

NAME_FONT = Font(name="Calibri", bold=True, size=11)
DATA_FONT = Font(name="Calibri", bold=True, size=11)
DATA_ALIGN = Alignment(horizontal="center", vertical="center")

PRESENT_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid") # Light Green
PRESENT_FONT = Font(name="Calibri", bold=True, color="006100")

LATE_FILL = PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid") # Soft Amber/Gold
LATE_FONT = Font(name="Calibri", bold=True, color="B25900")

ABSENT_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid") # Light Red
ABSENT_FONT = Font(name="Calibri", bold=True, color="9C0006")

LEAVE_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid") # Light Yellow/Orange
LEAVE_FONT = Font(name="Calibri", bold=True, color="9C6500")

WEEKEND_FILL = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid") # Light Gray

THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)

def parse_date(date_str):
    """Parse date from formats like DD/MM/YYYY or DD-MM-YYYY."""
    if not date_str:
        return None
    date_str = str(date_str).strip()
    for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%d %b %y', '%d/%m/%y', '%d-%m-%y', '%Y-%m-%d'):
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            pass
    return None

def parse_time_obj(t_str):
    """Parse time string into datetime.time object."""
    if not t_str:
        return None
    t_str = str(t_str).strip()
    for fmt in ('%I:%M %p', '%H:%M:%S', '%H:%M', '%I:%M:%S %p', '%I:%M%p', '%I:%M %P', '%I:%M%P'):
        try:
            return datetime.strptime(t_str, fmt).time()
        except ValueError:
            pass
    return None

def clean_employee_name(name):
    if not name:
        return ""
    s = str(name).strip()
    s = re.sub(r'^(Fredun|Ramkrishna|BeautyFred)\s*[\-:]?\s*', '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s*-\s*\(.*?\)', '', s)
    s = re.sub(r'\s*-\s*(ASM|PSM|RSM|TL|BA|FPL_Threton|Aasaan)\b', '', s, flags=re.IGNORECASE)
    s = re.sub(r':$', '', s).strip()
    s = s.lower()
    s = re.sub(r'\bmohd\b|\bmd\b|\bmohammed\b', 'mohammad', s)
    s = re.sub(r'\bshk\b', 'shaikh', s)
    s = re.sub(r'[^a-z0-9\s]', '', s)
    return re.sub(r'\s+', ' ', s).strip()

def extract_name_from_message(msg):
    if not msg:
        return None
    m_str = str(msg)
    match = re.search(r'\bname\s*:\s*([^\n\r,]+)', m_str, re.IGNORECASE)
    if match:
        raw_name = match.group(1).strip()
        cleaned = clean_employee_name(raw_name)
        if cleaned and len(cleaned) > 2:
            return cleaned
    return None

def is_name_match(sender_clean, emp_clean):
    if not sender_clean or not emp_clean:
        return False
    if sender_clean == emp_clean or sender_clean in emp_clean or emp_clean in sender_clean:
        return True
    
    s_tokens = set(sender_clean.split())
    e_tokens = set(emp_clean.split())
    s_tokens.discard('fredun')
    s_tokens.discard('ramkrishna')
    
    if s_tokens and s_tokens.issubset(e_tokens):
        return True
    if len(s_tokens & e_tokens) >= 2:
        return True
    return False

LEAVE_REGEX = re.compile(r'\b(leave|sick\s+leave|casual\s+leave|today\s+leave|on\s+leave|absent|week\s+off|day\s+off|taking\s+leave|on\s+off|\bsl\b|\bcl\b|\bpl\b)\b', re.IGNORECASE)

def parse_chat_file_activity():
    """Parse the latest txt chat file for user activity, message times, and leave declarations."""
    txt_files = [f for f in glob.glob("*.txt") if f != 'requirements.txt']
    if not txt_files:
        return {}, None
        
    txt_files.sort(key=os.path.getmtime, reverse=True)
    chat_file = txt_files[0]
    
    activity = {}
    _, df_chat = parse_whatsapp_chat(chat_file)

    cutoff_3pm = time(15, 0) # 3:00 PM cut-off for late attendance

    for idx, row in df_chat.iterrows():
        sender = row.get('Username')
        msg = row.get('Message')
        d_raw = row.get('Date')
        t_raw = row.get('Time')

        if not sender or sender == 'System' or str(msg).strip() == 'This message was deleted':
            continue

        s_clean = clean_employee_name(sender)

        # If sender is phone number or generic, attempt name extraction from message body
        if re.search(r'\+?\d[\d\s\-]{8,}', str(sender)) or not s_clean:
            msg_name = extract_name_from_message(msg)
            if msg_name:
                s_clean = msg_name

        if not msg or not s_clean:
            continue

        dt = parse_date(d_raw)
        if not dt:
            continue
            
        d_formatted = dt.strftime('%Y-%m-%d')
        key = (s_clean, d_formatted)
        t_obj = parse_time_obj(t_raw)
        
        if key not in activity:
            activity[key] = {
                'present': False,
                'leave': False,
                'first_msg_time': t_obj,
                'first_msg_str': t_raw or '',
                'display_name': sender,
                'leave_reason': '',
                'is_late': False
            }
        else:
            if t_obj and (activity[key]['first_msg_time'] is None or t_obj < activity[key]['first_msg_time']):
                activity[key]['first_msg_time'] = t_obj
                activity[key]['first_msg_str'] = t_raw or ''
        
        msg_str = str(msg)
        if LEAVE_REGEX.search(msg_str):
            activity[key]['leave'] = True
            activity[key]['leave_reason'] = msg_str[:60].replace('\n', ' ')
        else:
            activity[key]['present'] = True

    # Evaluate 3:00 PM Late Attendance Rule
    for key, info in activity.items():
        if not info['leave'] and info['first_msg_time'] is not None:
            if info['first_msg_time'] > cutoff_3pm:
                info['is_late'] = True

    return activity, chat_file

def detect_target_sections(chat_file, activity, emp_rows):
    """Detect which section/region in Sheet1 corresponds to the chat file."""
    if not chat_file:
        return None
        
    fn_upper = chat_file.upper()
    if 'GUJARAT' in fn_upper or 'GUJRAT' in fn_upper:
        return {'GUJARAT :'}
    elif 'MUMBAI' in fn_upper:
        return {'MUMBAI :'}
    elif 'MAHARASHTRA' in fn_upper:
        return {'REST OF MAHARASHTRA :', 'MUMBAI :'}
    elif 'MP' in fn_upper or 'MADHYA' in fn_upper:
        return {'MADHYA PRADESH :'}
    elif 'TN' in fn_upper or 'TAMIL' in fn_upper:
        return {'TAMIL NADU :'}
    elif 'RAJASTHAN' in fn_upper or 'RAJ' in fn_upper:
        return {'RAJASTHAN :'}
    elif 'DELHI' in fn_upper:
        return {'DELHI :'}

    # If filename is generic, check senders in activity
    activity_users = set(u for (u, dt) in activity.keys())
    matched_sections = set()
    for r, raw_name, clean_name, section in emp_rows:
        for u in activity_users:
            if is_name_match(u, clean_name):
                matched_sections.add(section)
                break
                
    return matched_sections if matched_sections else None

def update_attendance_report_file():
    """Updates 'ATTENDANCE REPORTS DATA.xlsx' with match of name, date, and late logic."""
    target_files = ['ATTENDANCE REPORT DATA.xlsx', 'ATTENDANCE REPORTS DATA.xlsx', 'ATTENDANCE REPORT.xlsx', 'Attendance Report.xlsx', 'Attendance_Report.xlsx']
    excel_paths = [tf for tf in target_files if os.path.exists(tf)]
            
    if not excel_paths:
        print("Note: Master attendance report template not found in directory. Skipping master report update.")
        return

    activity, chat_file = parse_chat_file_activity()
    print(f"Parsed {len(activity)} user-date entries from chat file ({chat_file}).")

    for excel_path in excel_paths:
        print(f"Updating master report: {excel_path}")
        wb = openpyxl.load_workbook(excel_path)
        sheet_name = 'Sheet1' if 'Sheet1' in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]

        # Dynamic Header Row and Employee Name Column Search
        header_row = 5
        name_col = 2
        for r in range(1, 15):
            for c in range(1, 10):
                val_str = str(ws.cell(r, c).value or '').lower()
                if 'employee name' in val_str or 'employee' in val_str:
                    header_row = r
                    name_col = c
                    break

        # Step 1: Map date columns in header_row
        date_cols = {} # 'YYYY-MM-DD' -> col_idx
        for col in range(1, ws.max_column + 1):
            val = ws.cell(header_row, col).value
            dt_str = None
            if isinstance(val, datetime):
                dt_str = val.strftime('%Y-%m-%d')
            elif isinstance(val, str):
                val_clean = val.strip().split()[0]
                try:
                    dt = datetime.strptime(val_clean, '%Y-%m-%d')
                    dt_str = dt.strftime('%Y-%m-%d')
                except:
                    pass
            if dt_str:
                date_cols[dt_str] = col

        # Step 2: Map employee rows with Section tracking starting from header_row + 1
        emp_rows = [] # (row_idx, raw_name, clean_name, section_name)
        notes_start_row = ws.max_row + 1
        current_section = 'OFFICE'
        sr_no = 1

        for r in range(header_row + 1, ws.max_row + 1):
            raw_val = ws.cell(r, name_col).value
            if raw_val:
                raw_str = str(raw_val).strip()
                if raw_str.startswith('Notes'):
                    notes_start_row = r
                elif raw_str.endswith(':') or raw_str in ['OFFICE', 'MUMBAI :', 'REST OF MAHARASHTRA :', 'GUJARAT :', 'MADHYA PRADESH :', 'TAMIL NADU :', 'RAJASTHAN :', 'DELHI :']:
                    current_section = raw_str
                    ws.cell(r, 1).value = None
                elif not raw_str.startswith('Notes'):
                    c_name = clean_employee_name(raw_str)
                    if c_name:
                        ws.cell(r, 1).value = sr_no
                        sr_no += 1
                        emp_rows.append((r, raw_str, c_name, current_section))

        # Detect target region/sections for this chat file
        target_sections = detect_target_sections(chat_file, activity, emp_rows)
        if target_sections:
            print(f"Targeting specific region sections: {target_sections}")
            target_emp_rows = [e for e in emp_rows if e[3] in target_sections]
        else:
            print("No specific region filter matched, targeting all matched employees.")
            target_emp_rows = emp_rows

        # Step 3: Match activity and update cells for target rows only
        updated_cells = 0
        notes_list = []
        min_date_col = min(date_cols.values()) if date_cols else 10
        max_date_col = max(date_cols.values()) if date_cols else 40

        for r, raw_name, clean_name, section in target_emp_rows:
            display_emp_name = raw_name.split('-')[0].strip()
            for dt_str, col_idx in date_cols.items():
                dt_obj = datetime.strptime(dt_str, '%Y-%m-%d')
                is_sunday = dt_obj.weekday() == 6

                matched_act = None
                for (act_user, act_dt), act_val in activity.items():
                    if act_dt == dt_str and is_name_match(act_user, clean_name):
                        matched_act = act_val
                        break

                curr_val = ws.cell(r, col_idx).value

                if matched_act:
                    if matched_act['leave']:
                        ws.cell(r, col_idx).value = "Leave"
                        notes_list.append(f"{dt_obj.strftime('%d-%b-%Y')} - {display_emp_name}: On Leave ({matched_act['leave_reason'] or 'Leave requested'})")
                    elif matched_act['is_late']:
                        ws.cell(r, col_idx).value = "Late"
                        notes_list.append(f"{dt_obj.strftime('%d-%b-%Y')} - {display_emp_name}: Late attendance (First message sent at {matched_act['first_msg_str']}, after 3:00 PM cut-off)")
                    else:
                        ws.cell(r, col_idx).value = "P"
                    updated_cells += 1
                else:
                    if is_sunday and not curr_val:
                        ws.cell(r, col_idx).value = "WO"

            # Pre-calculate totals for summary columns if present
            row_vals = [ws.cell(r, c).value for c in range(min_date_col, max_date_col + 1)]
            if ws.max_column >= 49:
                ws.cell(r, 43).value = row_vals.count('Leave')     # AQ: Leave
                ws.cell(r, 44).value = row_vals.count('Half-Day')  # AR: Half-Day
                ws.cell(r, 45).value = row_vals.count('SAT-OFF')   # AS: Saturday Off
                ws.cell(r, 46).value = row_vals.count('WO')        # AT: Weekly Off
                ws.cell(r, 47).value = row_vals.count('PH')        # AU: Public Holiday
                ws.cell(r, 48).value = row_vals.count('COMP-OFF')  # AV: Compensatory Off
                ws.cell(r, 49).value = row_vals.count('P') + row_vals.count('Late') # AW: PRESENT (P + Late)

        # Step 4: Write Notes down left side in Excel sheet
        if notes_start_row and notes_list:
            ws.cell(row=notes_start_row, column=2, value="Notes :").font = Font(name="Calibri", bold=True, size=11, color="1F497D")
            n_row = notes_start_row + 1
            for note_idx, note_text in enumerate(notes_list, start=1):
                cell_note = ws.cell(row=n_row, column=2, value=f"{note_idx}. {note_text}")
                cell_note.font = Font(name="Calibri", size=10, italic=True)
                n_row += 1

        wb.save(excel_path)
        print(f"Successfully updated {updated_cells} date cells in '{excel_path}' with {len(notes_list)} attendance notes!")

def style_sheet(ws, year, month, days_in_month):
    """Apply styles to the attendance sheet."""
    ws.column_dimensions['A'].width = 30
    
    ws.cell(row=1, column=1, value="Team Member").font = HEADER_FONT
    ws.cell(row=1, column=1).fill = HEADER_FILL
    ws.cell(row=1, column=1).alignment = HEADER_ALIGN
    ws.cell(row=1, column=1).border = THIN_BORDER
    
    for day in range(1, days_in_month + 1):
        col_letter = get_column_letter(day + 1)
        ws.column_dimensions[col_letter].width = 4.5
        
        cell = ws.cell(row=1, column=day + 1, value=str(day))
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER

    total_col = days_in_month + 2
    ws.column_dimensions[get_column_letter(total_col)].width = 15
    cell = ws.cell(row=1, column=total_col, value="Total Present")
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = HEADER_ALIGN
    cell.border = THIN_BORDER

    absent_col = days_in_month + 3
    ws.column_dimensions[get_column_letter(absent_col)].width = 15
    cell = ws.cell(row=1, column=absent_col, value="Total Absent")
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = HEADER_ALIGN
    cell.border = THIN_BORDER

    ws.freeze_panes = "B2"

def main():
    try:
        update_attendance_report_file()
    except Exception as e:
        print(f"Error updating master report: {e}")

    activity, chat_file = parse_chat_file_activity()
    output_file = "Attendance_Sheet.xlsx"

    if not activity:
        print("No activity data found in chat file. Creating default Attendance_Sheet.xlsx.")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "26-Jul to 25-Aug 2026"
        ws.cell(row=1, column=1, value="Sr #")
        ws.cell(row=1, column=2, value="Candidate Name")
        wb.save(output_file)
        return

    # Extract all unique dates from activity
    dates = []
    for (uname, dt_str) in activity.keys():
        try:
            dates.append(datetime.strptime(dt_str, '%Y-%m-%d'))
        except:
            pass

    def get_cycle_range(dt):
        if dt.day >= 26:
            start = datetime(dt.year, dt.month, 26)
            next_m = dt.month % 12 + 1
            next_y = dt.year + (1 if next_m == 1 else 0)
            end = datetime(next_y, next_m, 25)
        else:
            prev_m = 12 if dt.month == 1 else dt.month - 1
            prev_y = dt.year - 1 if dt.month == 1 else dt.year
            start = datetime(prev_y, prev_m, 26)
            end = datetime(dt.year, dt.month, 25)
        return start, end

    cycles = set()
    for d in dates:
        cycles.add(get_cycle_range(d))

    if not cycles:
        today = datetime.now()
        prev_m = 12 if today.month == 1 else today.month - 1
        prev_y = today.year - 1 if today.month == 1 else today.year
        cycles.add((datetime(prev_y, prev_m, 26), datetime(today.year, today.month, 25)))

    sorted_cycles = sorted(list(cycles), key=lambda x: x[0])
    users = sorted(list(set(u for (u, dt_str) in activity.keys())))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for start_dt, end_dt in sorted_cycles:
        sheet_title = f"{start_dt.strftime('%d-%b')} to {end_dt.strftime('%d-%b %Y')}"
        ws = wb.create_sheet(title=sheet_title[:31])

        # Header titles
        ws.cell(row=1, column=1, value="Sr #").font = HEADER_FONT
        ws.cell(row=1, column=1).fill = HEADER_FILL
        ws.cell(row=1, column=1).alignment = HEADER_ALIGN
        
        ws.cell(row=1, column=2, value="Candidate Name").font = HEADER_FONT
        ws.cell(row=1, column=2).fill = HEADER_FILL
        ws.cell(row=1, column=2).alignment = HEADER_ALIGN
        ws.column_dimensions['B'].width = 25

        cycle_dates = []
        curr = start_dt
        while curr <= end_dt:
            cycle_dates.append(curr)
            curr += timedelta(days=1)

        for idx, c_dt in enumerate(cycle_dates):
            col_letter = get_column_letter(idx + 3)
            ws.column_dimensions[col_letter].width = 5
            cell = ws.cell(row=1, column=idx + 3, value=c_dt.strftime('%d-%b'))
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = HEADER_ALIGN

        total_p_col = len(cycle_dates) + 3
        total_l_col = len(cycle_dates) + 4
        total_a_col = len(cycle_dates) + 5

        ws.cell(row=1, column=total_p_col, value="Total Present").font = HEADER_FONT
        ws.cell(row=1, column=total_p_col).fill = HEADER_FILL
        ws.cell(row=1, column=total_p_col).alignment = HEADER_ALIGN
        ws.column_dimensions[get_column_letter(total_p_col)].width = 14

        ws.cell(row=1, column=total_l_col, value="Total Leave").font = HEADER_FONT
        ws.cell(row=1, column=total_l_col).fill = HEADER_FILL
        ws.cell(row=1, column=total_l_col).alignment = HEADER_ALIGN
        ws.column_dimensions[get_column_letter(total_l_col)].width = 14

        ws.cell(row=1, column=total_a_col, value="Total Absent").font = HEADER_FONT
        ws.cell(row=1, column=total_a_col).fill = HEADER_FILL
        ws.cell(row=1, column=total_a_col).alignment = HEADER_ALIGN
        ws.column_dimensions[get_column_letter(total_a_col)].width = 14

        row_idx = 2
        notes_list_monthly = []
        for u_idx, uname in enumerate(users, start=1):
            ws.cell(row=row_idx, column=1, value=u_idx).font = DATA_FONT
            ws.cell(row=row_idx, column=1).alignment = DATA_ALIGN
            
            ws.cell(row=row_idx, column=2, value=uname.title()).font = NAME_FONT
            ws.cell(row=row_idx, column=2).alignment = Alignment(vertical="center")

            tot_p = 0
            tot_l = 0
            tot_a = 0

            for idx, c_dt in enumerate(cycle_dates):
                dt_str = c_dt.strftime('%Y-%m-%d')
                is_sunday = c_dt.weekday() == 6
                cell_col = idx + 3
                cell = ws.cell(row=row_idx, column=cell_col)
                cell.alignment = DATA_ALIGN

                user_act = activity.get((uname, dt_str))
                if user_act:
                    if user_act['leave']:
                        cell.value = "Leave"
                        cell.fill = LEAVE_FILL
                        cell.font = LEAVE_FONT
                        tot_l += 1
                        notes_list_monthly.append(f"{c_dt.strftime('%d-%b-%Y')} - {uname.title()}: On Leave ({user_act['leave_reason'] or 'Leave requested'})")
                    elif user_act['is_late']:
                        cell.value = "Late"
                        cell.fill = LATE_FILL
                        cell.font = LATE_FONT
                        tot_p += 1
                        notes_list_monthly.append(f"{c_dt.strftime('%d-%b-%Y')} - {uname.title()}: Late attendance (First message sent at {user_act['first_msg_str']}, after 3:00 PM cut-off)")
                    else:
                        cell.value = "P"
                        cell.fill = PRESENT_FILL
                        cell.font = PRESENT_FONT
                        tot_p += 1
                else:
                    if is_sunday:
                        cell.value = "WO"
                        cell.fill = WEEKEND_FILL
                        cell.font = Font(color="595959")
                    else:
                        cell.value = "A"
                        cell.fill = ABSENT_FILL
                        cell.font = ABSENT_FONT
                        tot_a += 1

            ws.cell(row=row_idx, column=total_p_col, value=tot_p).font = DATA_FONT
            ws.cell(row=row_idx, column=total_p_col).alignment = DATA_ALIGN

            ws.cell(row=row_idx, column=total_l_col, value=tot_l).font = DATA_FONT
            ws.cell(row=row_idx, column=total_l_col).alignment = DATA_ALIGN

            ws.cell(row=row_idx, column=total_a_col, value=tot_a).font = DATA_FONT
            ws.cell(row=row_idx, column=total_a_col).alignment = DATA_ALIGN

            row_idx += 1

        # Add Notes down left side in Monthly Attendance Sheet
        if notes_list_monthly:
            row_idx += 1
            ws.cell(row=row_idx, column=2, value="Notes :").font = Font(name="Calibri", bold=True, size=11, color="1F497D")
            row_idx += 1
            for n_idx, n_text in enumerate(notes_list_monthly, start=1):
                cell_note = ws.cell(row=row_idx, column=2, value=f"{n_idx}. {n_text}")
                cell_note.font = Font(name="Calibri", size=10, italic=True)
                row_idx += 1

    wb.save(output_file)
    size_kb = os.path.getsize(output_file) / 1024
    print(f"Monthly Attendance Sheet created: {output_file} ({size_kb:.1f} KB)")

if __name__ == "__main__":
    main()
