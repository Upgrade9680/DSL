"""
Final Product Matrix Generator — BEAUTYFRED
============================================
Generates Final.xlsx (and Final_Report.xlsx, Final_Sheet.xlsx) using exact column layout
and template structure of Final.xlsx.
Data rows: Row 3 to Row N (from WhatsApp chat export .txt file).
Col 71: Total Value (sum of product quantities for that row).
Footer row: Row N+1 (TOTAL with dynamic =SUM(D3:D{N}) formulas for all 68 data/total columns).
"""

import os
import glob
import re
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from chat_parser_engine import parse_whatsapp_chat

# ── SKU to Column Index Mapping (Col 4 = D to Col 70 = BR) ──
SKU_COL_MAP = {
    "FG-ALO-01": 4,   # Aloevera Facial Gel
    "FG-CUC-02": 5,   # Fresh Cucumber Facial Gel
    "FG-LEM-03": 6,   # Lemon Facial Gel
    "FG-ORG-04": 7,   # Orange Facial Gel
    "FG-PAP-05": 8,   # Papaya Facial Gel
    "FG-STR-06": 9,   # Strawberry Facial Gel

    "CM-LEM-01": 10,  # Lemon Cleansing Milk
    "CM-PAP-04": 11,  # Papaya Cleansing Milk
    "CM-ORG-03": 12,  # Orange Cleansing Milk
    "CM-NEE-02": 13,  # Skin Detoxyfying Neem Milk

    "FC-LEM-01": 14,  # Lemon Cream
    "FC-ORG-02": 15,  # Orange Cream
    "FC-PAP-04": 16,  # Papaya Cream
    "FC-NEE-03": 17,  # Skin Detoxifying Neem Cream

    "FL-AST-01": 18,  # Astringent Lotion
    "FL-CAM-02": 19,  # Camphor Lotion

    "HS-DSM-01": 20,  # Hair Spa Deep Smoothening
    "FS-APR-01": 21,  # Apricot Facial Scrub
    "FT-STN-01": 22,  # Skin Toner and Fresher Lotion

    "SC-BAR-04": 23,  # Barley Shampoo with Conditioner
    "SC-SHB-05": 24,  # Special Herbal Shampoo with Conditioner
    "SC-AHN-02": 25,  # Amla Heena Shampoo with Conditioner
    "SC-AAV-01": 26,  # Amla Aloevera Shampoo with Conditioner
    "SC-ASH-03": 27,  # Amla Shikakai Shampoo with Conditioner

    "FP-ACN-01": 28,  # Acne Control Face Pack
    "FP-PIM-02": 29,  # Pimple Face Pack

    "PM-LEM-01": 30,  # Lemon Peel Off Mask
    "PM-ORG-02": 31,  # Orange Peel Off Mask

    "FW-LEM-01": 32,  # Lemon Face Wash
    "FW-PAP-03": 33,  # Papaya Face wash
    "FW-STR-04": 34,  # Strawberry Face Wash
    "FW-NEE-02": 35,  # Skin Detoxifying Neem Face Wash

    "BL-HBL-02": 36,  # Hand & Body Lotion
    "BL-ALO-01": 37,  # Aloevera Moisturizing Lotion
    "SS-SPF-01": 38,  # Sunscreen Serum - SPF 100

    "BS-LAV-01": 39,  # Lavender Bath Salt
    "BS-OUD-02": 40,  # Oud Bath Salt
    "BS-PEA-03": 41,  # Peach Addiction Bath Salt
    "BS-PIN-04": 42,  # Pineapple Passion Bath Salt
    "BS-SAN-05": 43,  # Santra Bath Salt
    "BS-TRS-06": 44,  # Tea Rose Bath Salt
    "BS-TUR-07": 45,  # Turmeric Treasure Bath Salt

    "BL-PGA-03": 46,  # Moisturizing Lotion (PGA)
    "SC-MIL-07": 47,  # Milk Shampoo with Conditioner
    "SC-PAV-08": 48,  # Pearl Aloevera Shampoo with Conditioner
    "SH-SSO-01": 49,  # Silky Soft Shampoo
    "CN-BAL-01": 50,  # Balsam Conditioner
    "WW-RWW-01": 51,  # Wet-wipes
    "CN-PRO-02": 52,  # Protein Conditioner
    "SC-ADS-06": 53,  # Anti Dandruff Shampoo with Conditioner
    "FB-WAL-01": 54,  # Face & Body Polish Walnut Gel Scrub
    "SS-SPF-02": 55,  # Sunscreen Serum - SPF 50
    "DN-NPL-01": 56,  # Nail Polish
    "MM-MAT-01": 57,  # Mattitude Moisturizer
    "HW-FLW-01": 58,  # Floral Whispers Creamy Hand Wash
    "HW-URB-02": 59,  # Urban Garden Creamy Hand Wash
    "HW-SER-03": 60,  # Serene Springs Creamy Hand Wash
    "HW-OUD-04": 61,  # Oud Allure Gel Hand Wash
    "HW-AQU-05": 62,  # Aqua Serenity Creamy Hand Wash
    "HW-MNT-06": 63,  # Mint Fusion Gel Hand Wash
    "HW-GLD-07": 64,  # Golden Oasis Gel Hand Wash
    "HW-WHM-08": 65,  # Whimscical Blooms Gel Hand Wash
    "HW-LUX-09": 66,  # Luxe Creamery Creamy Hand Wash
    "MM-FRC-02": 67,  # Fre C Brightening Gel
    "FT-FRE-02": 68,  # Frelyte Electrolyte Toner
    "FB-LAV-02": 69,  # Face & Body Polish Walnut Gel Scrub Lavender harmony
    "WW-REM-02": 70,  # Nail Paint Remover Wipes
}

def clean_date_str(d_raw):
    if not d_raw:
        return ""
    d_clean = str(d_raw).strip()
    d_clean = re.sub(r'^[^\d]+', '', d_clean)  # Remove leading non-digits like "- ", "--", "_"
    d_clean = re.sub(r'[^\d]+$', '', d_clean)  # Remove trailing non-digits
    d_clean = re.sub(r'[\_\/\-]+', '-', d_clean)

    parts = d_clean.split('-')
    if len(parts) == 3:
        day, month, year = parts[0], parts[1], parts[2]
        if len(day) > 2:
            day = day.lstrip('0')
        if len(month) > 2:
            month = month.lstrip('0')
        if len(year) == 2:
            year = "20" + year

        try:
            d_int = int(day)
            m_int = int(month)
            y_int = int(year)
            if 1 <= d_int <= 31 and 1 <= m_int <= 12 and 2000 <= y_int <= 2100:
                return f"{d_int:02d}-{m_int:02d}-{y_int}"
        except ValueError:
            pass

    return d_clean

def clean_text_str(t_raw):
    if not t_raw:
        return ""
    t_clean = str(t_raw).strip()
    t_clean = re.sub(r'^[\-\_\,\:\s\.\+]+', '', t_clean)
    t_clean = re.sub(r'[\-\_\,\:\s\.\+]+$', '', t_clean)
    t_clean = re.sub(r'\s+', ' ', t_clean)
    if t_clean.islower() or t_clean.isupper():
        t_clean = t_clean.title()
    return t_clean.strip()

def clean_employee_name(name):
    if not name:
        return ""
    name = str(name).strip()
    name = re.sub(r'^[\-\_\,\:\s\.\+]+', '', name)
    name = re.sub(r'[\-\_\,\:\s\.\+]+$', '', name)
    name = re.sub(r'[\+\d\-\(\)\s]{10,}', '', name).strip()
    name = re.sub(r'^(?:Fredun\s*[\-\:]?\s*|Mr\.?\s*|Mrs\.?\s*)', '', name, flags=re.IGNORECASE).strip()
    name = re.sub(r'\s*\([^)]*\)', '', name).strip()

    n_lower = name.lower()
    if 'pahariya' in n_lower or 'kanhaiya' in n_lower or 'k, pah' in n_lower:
        return 'Kanhaiya Lal'
    if 'farhan' in n_lower:
        return 'Farhan Uddin'
    if 'ankit' in n_lower:
        return 'Ankit Agency'
    if 'sarvesh' in n_lower:
        return 'Sarvesh Sharma'
    if 'thakral' in n_lower or 'kapil' in n_lower:
        return 'Kapil Thakral'
    if 'digambar' in n_lower or 'digamber' in n_lower:
        return 'Digambar Chaturvedi'
    if 'navneet' in n_lower:
        return 'Navneet Arora'
    if 'gitika' in n_lower:
        return 'Gitika Shringi'
    if 'laxmi' in n_lower:
        return 'Laxmi Sadewa'

    return clean_text_str(name)

def load_template_columns():
    template_file = "Final.xlsx"
    if os.path.exists(template_file):
        try:
            wb = openpyxl.load_workbook(template_file, data_only=False)
            ws = wb.active
            cols_row1 = [ws.cell(1, c).value for c in range(1, 71)]
            cols_row2 = [ws.cell(2, c).value for c in range(1, 71)]
            wb.close()
            return cols_row1, cols_row2
        except Exception as e:
            print(f"Notice reading Final.xlsx template ({e})")
    
    # Default column names from Final.xlsx template
    row1 = ['Date', 'Empl Name', 'State', 'Aloevera Facial Gel', 'Fresh Cucumber Facial Gel', 'Lemon Facial Gel', 'Orange Facial Gel', 'Papaya Facial Gel', 'Strawberry Facial Gel', 'Lemon Cleansing Milk', 'Papaya Cleansing Milk', 'Orange Cleansing Milk', 'Skin Detoxyfying Neem Milk', 'Lemon Cream', 'Orange Cream', 'Papaya Cream', 'Skin Detoxifying Neem Cream', 'Astringent Lotion', 'Camphor Lotion', 'Hair Spa Deep Smoothening', 'Apricot Facial Scrub', 'Skin Toner and Fresher Lotion', 'Barley Shampoo with Conditioner', 'Special Herbal Shampoo with Conditioner', 'Amla Heena Shampoo with Conditioner', 'Amla Aloevera Shampoo with Conditioner', 'Amla Shikakai Shampoo with Conditioner', 'Acne Control Face Pack', 'Pimple Face Pack', 'Lemon Peel Off Mask', 'Orange Peel Off Mask', 'Lemon Face Wash', 'Papaya Face wash', 'Strawberry Face Wash', 'Skin Detoxifying Neem Face Wash', 'Hand & Body Lotion', 'Aloevera Moisturizing Lotion', 'Sunscreen Serum - SPF 100', 'Lavender Bath Salt', 'Oud Bath Salt', 'Peach Addiction Bath Salt', 'Pineapple Passion Bath Salt', 'Santra Bath Salt', 'Tea Rose Bath Salt', 'Turmeric Treasure Bath Salt', 'Moisturizing Lotion (PGA)', 'Milk Shampoo with Conditioner', 'Pearl Aloevera Shampoo with Conditioner', 'Silky Soft Shampoo', 'Balsam Conditioner', 'Wet-wipes', 'Protein Conditioner', 'Anti Dandruff Shampoo with Conditioner', 'Face & Body Polish Walnut Gel Scrub', 'Sunscreen Serum - SPF 50', 'Nail Polish', 'Mattitude Moisturizer', 'Floral Whispers Creamy Hand Wash', 'Urban Garden Creamy Hand Wash', 'Serene Springs Creamy Hand Wash', 'Oud Allure Gel Hand Wash', 'Aqua Serenity Creamy Hand Wash', 'Mint Fusion Gel Hand Wash', 'Golden Oasis Gel Hand Wash', 'Whimscical Blooms Gel Hand Wash', 'Luxe Creamery Creamy Hand Wash', 'Fre C Brightening Gel', 'Frelyte Electrolyte Toner', 'Face & Body Polish Walnut Gel Scrub Lavender harmony', 'Nail Paint Remover Wipes']
    row2 = [None, None, None, 'Gel', 'Gel', 'Gel', 'Gel', 'Gel', 'Gel', 'Cleansing Milk', 'Cleansing Milk', 'Cleansing Milk', 'Cleansing Milk', 'Cream', 'Cream', 'Cream', 'Cream', 'Lotion', 'Lotion', 'Hair Spa', 'Scrub', 'Skin Toner', 'Shampoo with Conditioner', 'Shampoo with Conditioner', 'Shampoo with Conditioner', 'Shampoo with Conditioner', 'Shampoo with conditioner', 'Face Pack', 'Face Pack', 'Peel off Mask', 'Peel off Mask', 'Face Wash', 'Face Wash', 'Face Wash', 'Face Wash', 'Lotion', 'Lotion', 'Serum', 'Bath Salt', 'Bath Salt', 'Bath Salt', 'Bath Salt', 'Bath Salt', 'Bath Salt', 'Bath Salt', 'Lotion', 'Shampoo with conditioner', 'Shampoo with conditioner', 'Shampoo', 'Conditioner', 'Wet-wipes', 'Conditioner', 'Shampoo with conditioner', 'Gel Scrub', 'Serum', 'Nail Polish', 'Moisturizer', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Hand Wash', 'Brightening Gel', 'Electrolyte Toner', 'Gel Scrub', 'Remover Wipes']
    return row1, row2

def parse_report_products_from_msg(msg):
    """
    Parses product quantities directly from message lines using regex and SKU patterns.
    Returns dict: { col_index: quantity }
    """
    col_qty_map = {}
    if not msg:
        return col_qty_map

    lines = msg.split('\n')
    for line in lines:
        line_clean = line.strip()
        if not line_clean:
            continue

        # 1. Match SKU prefix like "FW-LEM-01 Lemon:-01" or "DN-NPL-01 Nail Polish: 96"
        sku_m = re.search(r'([A-Z]{2}-[A-Z]{3}-\d{0,2})\b.*[:\-]?\s*(\-?\d+)', line_clean, re.IGNORECASE)
        if sku_m:
            raw_sku = sku_m.group(1).upper()
            raw_qty = sku_m.group(2).replace('-', '').strip()
            if raw_qty.isdigit():
                qty = int(raw_qty)
                if qty > 0:
                    matched_col = None
                    for k, col in SKU_COL_MAP.items():
                        if raw_sku in k or k in raw_sku or raw_sku[:6] == k[:6]:
                            matched_col = col
                            break
                    if matched_col:
                        col_qty_map[matched_col] = col_qty_map.get(matched_col, 0) + qty
                        continue

        # 2. Match Category lines like "Wet Wipes - 25 pcs - 99/- 24" or "Face Wash ... 2"
        cat_m = re.search(r'(Wet\s*Wipes|Nail\s*Polish|Face\s*Wash|Body\s*Lotion|Hair\s*Spa|Facial\s*Gel|Face\s*Cream|Face\s*Pack|Face\s*Scrub)\b.*[:\-]?\s*(\d+)$', line_clean, re.IGNORECASE)
        if cat_m:
            cat_name = cat_m.group(1).lower()
            qty = int(cat_m.group(2))
            if qty > 0:
                if "wet wipe" in cat_name:
                    col_qty_map[51] = col_qty_map.get(51, 0) + qty
                elif "nail polish" in cat_name:
                    col_qty_map[56] = col_qty_map.get(56, 0) + qty

    return col_qty_map

def parse_chat_product_reports():
    """Parses WhatsApp chat export .txt file directly for daily product reports."""
    txt_files = [f for f in glob.glob("*.txt") if f.lower() != 'requirements.txt']
    if not txt_files:
        return []
    txt_files.sort(key=os.path.getmtime, reverse=True)
    chat_file = txt_files[0]

    _, df_chat = parse_whatsapp_chat(chat_file)
    if df_chat.empty:
        return []

    parsed_reports = []

    for idx, row in df_chat.iterrows():
        msg = str(row.get('Message', ''))
        d_raw = row.get('Date', '')
        sender = str(row.get('Username', ''))

        if not msg or sender == 'System' or msg.strip() == 'This message was deleted':
            continue

        # Only process report messages
        line_lower = msg.lower()
        if "fw-" not in line_lower and "cm-" not in line_lower and "fg-" not in line_lower and "fc-" not in line_lower and "fl-" not in line_lower and "ft-" not in line_lower and "sc-" not in line_lower and "fp-" not in line_lower and "pm-" not in line_lower and "hs-" not in line_lower and "bs-" not in line_lower and "bl-" not in line_lower and "ss-" not in line_lower and "dn-" not in line_lower and "ww-" not in line_lower and "name:" not in line_lower:
            continue

        name_m = re.search(r'Name\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
        hq_m = re.search(r'HQ\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)
        date_m = re.search(r'Date\s*[:\-]\s*([^\n\r]+)', msg, re.IGNORECASE)

        raw_name = name_m.group(1).strip() if name_m else sender
        c_name = clean_employee_name(raw_name)
        if not c_name or len(c_name) < 2:
            continue

        dt_raw_val = date_m.group(1).strip() if date_m else d_raw
        dt_str = clean_date_str(dt_raw_val)
        hq_val = hq_m.group(1).strip() if hq_m else "General"
        hq_clean = clean_text_str(hq_val)

        col_qty_map = parse_report_products_from_msg(msg)

        parsed_reports.append({
            'date': dt_str,
            'name': c_name,
            'state': hq_clean,
            'col_qty_map': col_qty_map
        })

    return parsed_reports

def create_final_workbook(parsed_reports):
    cols_row1, cols_row2 = load_template_columns()

    # Append Col 71: Total Value
    cols_row1_full = list(cols_row1) + ["Total Value"]
    cols_row2_full = list(cols_row2) + ["Total"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    FONT_HEADER = Font(name="Bookman Old Style", size=10, bold=True)
    FONT_DATA = Font(name="Calibri", size=10)
    FONT_TOTAL = Font(name="Bookman Old Style", size=10, bold=True)

    BORDER_THIN = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
    ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

    # ── Write Row 1 & Row 2 Headers ──
    for c_idx, val in enumerate(cols_row1_full, start=1):
        cell1 = ws.cell(row=1, column=c_idx, value=val)
        cell1.font = FONT_HEADER
        cell1.alignment = ALIGN_LEFT if c_idx in [1, 2, 3] else ALIGN_CENTER
        cell1.border = BORDER_THIN
        ws.column_dimensions[get_column_letter(c_idx)].width = 18 if c_idx in [1, 2, 3] else 12

    for c_idx, val in enumerate(cols_row2_full, start=1):
        cell2 = ws.cell(row=2, column=c_idx, value=val)
        cell2.font = FONT_HEADER
        cell2.alignment = ALIGN_CENTER
        cell2.border = BORDER_THIN

    # ── Write Data Rows (Row 3 to Row N+2) ──
    row_idx = 3
    for report in parsed_reports:
        dt_val = report.get('date', '')
        name_val = report.get('name', '')
        state_val = report.get('state', '')
        col_qty_map = report.get('col_qty_map', {})

        c_dt = ws.cell(row=row_idx, column=1, value=dt_val)
        c_dt.font = FONT_DATA
        c_dt.alignment = ALIGN_CENTER
        c_dt.border = BORDER_THIN

        c_nm = ws.cell(row=row_idx, column=2, value=name_val)
        c_nm.font = FONT_DATA
        c_nm.alignment = ALIGN_LEFT
        c_nm.border = BORDER_THIN

        c_st = ws.cell(row=row_idx, column=3, value=state_val)
        c_st.font = FONT_DATA
        c_st.alignment = ALIGN_LEFT
        c_st.border = BORDER_THIN

        row_total_qty = 0
        for col_i in range(4, 71):
            val_qty = col_qty_map.get(col_i, 0)
            row_total_qty += val_qty

            c_prod = ws.cell(row=row_idx, column=col_i, value=val_qty)
            c_prod.font = FONT_DATA
            c_prod.alignment = ALIGN_RIGHT
            c_prod.border = BORDER_THIN

        # Col 71: Total Value for this row
        c_row_tot = ws.cell(row=row_idx, column=71, value=row_total_qty)
        c_row_tot.font = FONT_TOTAL
        c_row_tot.alignment = ALIGN_RIGHT
        c_row_tot.border = BORDER_THIN

        row_idx += 1

    last_data_row = row_idx - 1
    if last_data_row < 3:
        last_data_row = 3

    # ── Write TOTAL Footer Row (Always placed dynamically after last_data_row) ──
    footer_row = last_data_row + 1
    cell_tot_label = ws.cell(row=footer_row, column=1, value="TOTAL")
    cell_tot_label.font = FONT_TOTAL
    cell_tot_label.alignment = ALIGN_CENTER
    cell_tot_label.border = BORDER_THIN

    cell_tot_b = ws.cell(row=footer_row, column=2, value=None)
    cell_tot_b.border = BORDER_THIN
    cell_tot_c = ws.cell(row=footer_row, column=3, value=None)
    cell_tot_c.border = BORDER_THIN

    for col_i in range(4, 72):
        col_sum = 0
        for r in range(3, last_data_row + 1):
            val = ws.cell(row=r, column=col_i).value
            if isinstance(val, (int, float)):
                col_sum += val

        cell_sum = ws.cell(row=footer_row, column=col_i, value=col_sum)
        cell_sum.font = FONT_TOTAL
        cell_sum.alignment = ALIGN_RIGHT
        cell_sum.border = BORDER_THIN

    return wb

def main():
    print("Generating Final.xlsx (Product Matrix with Dynamic Footer TOTAL)...")
    parsed_reports = parse_chat_product_reports()
    wb = create_final_workbook(parsed_reports)

    wb.save("Final.xlsx")
    wb.save("Final_Report.xlsx")
    wb.save("Final_Sheet.xlsx")

    print("  Created: Final.xlsx")
    print("  Created: Final_Report.xlsx")
    print("  Created: Final_Sheet.xlsx")

if __name__ == "__main__":
    main()
