import re
import json
import glob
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
                    # Find matching SKU in SKU_COL_MAP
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

print("Helper ready")
