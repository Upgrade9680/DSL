"""
Excel to JSON Converter — BEAUTYFRED RAJASTHAN
================================================
Converts Segregated_Data.xlsx into a beautifully structured JSON file.
Parses daily sales reports from chat messages, extracting:
  - Report header fields (Name, Date, HQ, etc.)
  - Product-wise sales with category, SKU, product name & quantity
"""

import json
import re
import openpyxl
from datetime import datetime, date


# ──────────────────────────────────────────────────────────
# Product Catalog — maps SKU prefix to (category, product_name)
# ──────────────────────────────────────────────────────────
PRODUCT_CATALOG = {
    # Face Wash
    "FW-LEM-01": ("Face Wash", "Lemon Face Wash"),
    "FW-NEE-02": ("Face Wash", "Detoxifying Neem Face Wash"),
    "FW-PAP-03": ("Face Wash", "Papaya Face Wash"),
    "FW-STR-04": ("Face Wash", "Strawberry Face Wash"),
    # Cleansing Milk
    "CM-LEM-01": ("Cleansing Milk", "Lemon Cleansing Milk"),
    "CM-NEE-02": ("Cleansing Milk", "Skin Detoxifying Neem Cleansing Milk"),
    "CM-ORG-03": ("Cleansing Milk", "Orange Cleansing Milk"),
    "CM-PAP-04": ("Cleansing Milk", "Papaya Cleansing Milk"),
    # Facial Gel
    "FG-ALO-01": ("Facial Gel", "Aloe Vera Facial Gel"),
    "FG-CUC-02": ("Facial Gel", "Fresh Cucumber Facial Gel"),
    "FG-LEM-03": ("Facial Gel", "Lemon Facial Gel"),
    "FG-ORG-04": ("Facial Gel", "Orange Facial Gel"),
    "FG-PAP-05": ("Facial Gel", "Papaya Facial Gel"),
    "FG-STR-06": ("Facial Gel", "Strawberry Facial Gel"),
    # Face Cream
    "FC-LEM-01": ("Face Cream", "Lemon Face Cream"),
    "FC-ORG-02": ("Face Cream", "Orange Face Cream"),
    "FC-NEE-03": ("Face Cream", "Skin Detoxifying Neem Face Cream"),
    "FC-PAP-04": ("Face Cream", "Papaya Face Cream"),
    # Face Pack
    "FP-ACN-01": ("Face Pack", "Acne Control Face Pack"),
    "FP-PIM-02": ("Face Pack", "Pimple Face Pack"),
    # Face Scrub
    "FS-APR-01": ("Face Scrub", "Apricot Face Scrub"),
    # Face & Body Polish Scrub
    "FB-WAL-01": ("Face & Body Polish Scrub", "Walnut Face & Body Polish Scrub"),
    # Face Lotion
    "FL-AST-01": ("Face Lotion", "Astringent Face Lotion"),
    "FL-CAM-02": ("Face Lotion", "Camphor Face Lotion"),
    # Face Toner
    "FT-STN-01": ("Face Toner", "Skin Toner"),
    "FT-FRE-02": ("Face Toner", "Freylyte Face Toner"),
    # Face Moisturizer
    "MM-MAT-01": ("Face Moisturizer", "Mattitude Face Moisturizer"),
    "MM-FRC-02": ("Face Moisturizer", "Fre C Face Moisturizer"),
    # Face Peel Off Mask
    "PM-LEM-01": ("Face Peel Off Mask", "Lemon Peel Off Mask"),
    "PM-ORG-02": ("Face Peel Off Mask", "Orange Peel Off Mask"),
    # Hair Spa
    "HS-DSM-01": ("Hair Spa", "Deep Smoothening Hair Spa"),
    # Bath Salts
    "BS-LAV-01": ("Bath Salts", "Lavender Bath Salts"),
    "BS-OUD-02": ("Bath Salts", "Oud Bath Salts"),
    "BS-PEA-03": ("Bath Salts", "Peach Bath Salts"),
    "BS-PIN-04": ("Bath Salts", "Pineapple Bath Salts"),
    "BS-SAN-05": ("Bath Salts", "Santra Bath Salts"),
    "BS-TRS-06": ("Bath Salts", "Tea Rose Bath Salts"),
    "BS-TUR-07": ("Bath Salts", "Turmeric Bath Salts"),
    # Shampoo
    "SH-SSO-01": ("Shampoo", "Silky Soft Shampoo"),
    # Conditioner
    "CN-BAL-01": ("Conditioner", "Balsam Conditioner"),
    "CN-PRO-02": ("Conditioner", "Protein Conditioner"),
    # Shampoo with Conditioner
    "SC-AAV-01": ("Shampoo with Conditioner", "Amla Aloe Vera Shampoo with Conditioner"),
    "SC-AHN-02": ("Shampoo with Conditioner", "Amla Henna Shampoo with Conditioner"),
    "SC-ASH-03": ("Shampoo with Conditioner", "Amla Shikakai Shampoo with Conditioner"),
    "SC-BAR-04": ("Shampoo with Conditioner", "Barley Shampoo with Conditioner"),
    "SC-SHB-05": ("Shampoo with Conditioner", "Special Herbal Shampoo with Conditioner"),
    "SC-ADS-06": ("Shampoo with Conditioner", "AD Shampoo with Conditioner"),
    "SC-MIL-07": ("Shampoo with Conditioner", "Milk Shampoo with Conditioner"),
    "SC-PAV-08": ("Shampoo with Conditioner", "Pearl Aloe Vera Shampoo with Conditioner"),
    # Body Lotion / Hand Lotion
    "BL-ALO-01": ("Body Lotion", "Aloe Vera Body Lotion"),
    "BL-HBL-02": ("Body Lotion", "Hand & Body Lotion"),
    "BL-PGA-03": ("Body Lotion", "Moisturizing Lotion (PGA)"),
    # Sunscreen
    "SS-SPF-01": ("Sunscreen", "SPF100 Hola Sunscreen"),
    "SS-SPF-02": ("Sunscreen", "SPF50 Hola Sunscreen"),
    # Nail Polish
    "DN-NPL-01": ("Nail Polish", "Dunelle Nail Polish"),
    # Wet Wipes
    "WW-RWW-01": ("Wet Wipes", "Wet Wipes"),
    # Handwash
    "HW-CHW-01": ("Handwash", "Creamy Handwash"),
}

# Category pricing info
CATEGORY_INFO = {
    "Face Wash":                  {"size": "100ml", "mrp": 249},
    "Cleansing Milk":             {"size": "100ml", "mrp": 249},
    "Facial Gel":                 {"size": "100ml", "mrp": 225},
    "Face Cream":                 {"size": "100gm", "mrp": 249},
    "Face Pack":                  {"size": "100gm", "mrp": 249},
    "Face Scrub":                 {"size": "100gm", "mrp": 249},
    "Face & Body Polish Scrub":   {"size": "450gm", "mrp": 599},
    "Face Lotion":                {"size": "100ml", "mrp": 249},
    "Face Toner":                 {"size": "500ml", "mrp": 499},
    "Face Moisturizer":            {"size": "30gm",  "mrp": 649},
    "Face Peel Off Mask":         {"size": "100ml", "mrp": 249},
    "Hair Spa":                   {"size": "100gm", "mrp": 299},
    "Bath Salts":                 {"size": "250gm", "mrp": 299},
    "Shampoo":                    {"size": "500ml", "mrp": 499},
    "Conditioner":                {"size": "475ml", "mrp": 449},
    "Shampoo with Conditioner":   {"size": "500ml", "mrp": 499},
    "Body Lotion":                {"size": "500ml", "mrp": 499},
    "Sunscreen":                  {"size": "50ml",  "mrp": 499},
    "Nail Polish":                {"size": "12ml",  "mrp": 120},
    "Wet Wipes":                  {"size": "25 pcs","mrp": 99},
    "Handwash":                   {"size": "200ml", "mrp": 299},
}


# ──────────────────────────────────────────────────────────
# Helpers
# ──────────────────────────────────────────────────────────

def clean_text(val):
    """Strip WhatsApp bold markers and extra whitespace."""
    if val is None:
        return None
    val = str(val).strip().strip("*").strip("-").strip(":").strip(",").strip()
    val = val.replace("\u2068", "").replace("\u2069", "")
    val = re.sub(r'[\/\*\-\s]+$', '', val).strip()
    return val if val else None


def parse_qty(raw):
    """Parse a quantity value from messy text like ':-01', ':01', ': 2', ':  '."""
    if raw is None:
        return 0
    raw = str(raw).strip().lstrip("-").lstrip(":").strip()
    raw = raw.replace(",", "")
    if not raw:
        return 0
    # Extract leading number from strings like '65000 landing value'
    m = re.match(r'^(\d+\.?\d*)', raw)
    if m:
        num_str = m.group(1)
        try:
            return int(num_str) if '.' not in num_str else int(float(num_str))
        except ValueError:
            return 0
    return 0


def parse_header_value(line, key):
    # This function is deprecated, we will parse inline below using regex.
    pass


def is_report_message(text):
    """Check if a message contains a daily sales report with product data."""
    if not text:
        return False
    has_name = bool(re.search(r'(?:^|\n)\s*Name\s*[:\-]', text, re.IGNORECASE))
    has_products = bool(re.search(r'FW-LEM-01|Face Wash - 100ml', text))
    return has_name and has_products


def parse_report(text):
    """Parse a single daily sales report message into structured data."""
    lines = text.split("\n")

    # ── Header fields ──
    header = {
        "name": None,
        "date": None,
        "hq": None,
        "todays_route": None,
        "distributor_name": None,
        "working_with": None,
        "target": None,
        "remark": None,
        "total_calls": None,
        "productive_calls": None,
        "todays_sales_value": None,
        "cumulative_value": None,
    }

    HEADER_PATTERNS = {
        r"Name": "name",
        r"Date": "date",
        r"HQ|H\.?Q\.?|Headquarter|Location": "hq",
        r"Today'?s\s*Route|Route": "todays_route",
        r"Distributor|Distributor\s*Name|Shop\s*Name": "distributor_name",
        r"Working\s*With": "working_with",
        r"Target|Targt|Targate|MTT|Daily\s*Target": "target",
        r"Remark|Remarks|Shortfall": "remark",
        r"Total\s*[a-zA-Z]*\s*c[ao]lls?|Customers\s*Attended": "total_calls",
        r"Productiv[e]?\s*[a-zA-Z]*\s*c[ao]lls?|Customers\s*Converted": "productive_calls",
        r"Today'?s\s*Sales\s*Value|Sales\s*Value": "todays_sales_value",
        r"Cumulative\s*Value": "cumulative_value",
    }

    # ── Products ──
    products_by_category = {}
    current_category = None

    for line in lines:
        line = line.replace('*', '').strip()
        if not line:
            continue

        # Try header fields first
        matched_header = False
        for pat, field in HEADER_PATTERNS.items():
            # Match pattern followed by optional colon/dash and spacing
            m = re.match(rf'^({pat})\s*[:\-_]*\s*(.*)', line, re.IGNORECASE)
            if m and m.group(2).strip():
                val = clean_text(m.group(2))
                if val is not None or header[field] is None:
                    header[field] = val
                matched_header = True
                break

        if matched_header:
            continue

        # Category line? e.g. "Face Wash - 100ml - 249/-"
        cat_match = re.match(r'^([A-Za-z\s&/]+)\s*-\s*\d+\s*(?:ml|gm|pcs)\b', line)
        if cat_match:
            current_category = cat_match.group(1).strip()
            continue

        # Product SKU line? e.g. "FW-LEM-01 Lemon:-01" or "FW-LEM-01 Lemon: 01"
        sku_match = re.match(r'^([A-Z]{2}-[A-Z]{3}-\d{2})\s+(.+?)[:]\s*(.*)', line)
        if sku_match:
            sku = sku_match.group(1)
            raw_name = sku_match.group(2).strip()
            raw_qty = sku_match.group(3)

            qty = parse_qty(raw_qty)

            if sku in PRODUCT_CATALOG:
                category, product_name = PRODUCT_CATALOG[sku]
            else:
                category = current_category or "Unknown"
                product_name = raw_name

            cat_info = CATEGORY_INFO.get(category, {})

            if category not in products_by_category:
                products_by_category[category] = {
                    "category": category,
                    "size": cat_info.get("size"),
                    "mrp": cat_info.get("mrp"),
                    "products": []
                }

            products_by_category[category]["products"].append({
                "sku_code": sku,
                "product_name": product_name,
                "quantity": qty
            })

    # Clean numeric header fields
    for num_field in ["total_calls", "productive_calls", "todays_sales_value", "cumulative_value"]:
        header[num_field] = parse_qty(header[num_field])

    # Build product list grouped by category
    product_categories = list(products_by_category.values())

    # If sales value is 0, set all product quantities to 0
    if header["todays_sales_value"] == 0:
        for cat in product_categories:
            for prod in cat["products"]:
                prod["quantity"] = 0

    # Calculate total products sold in this report
    total_qty = sum(
        p["quantity"]
        for cat in product_categories
        for p in cat["products"]
    )

    return {
        **header,
        "total_products_sold": total_qty,
        "product_categories": product_categories
    }


# ──────────────────────────────────────────────────────────
# Main
# ──────────────────────────────────────────────────────────

def main():
    input_file = "Segregated_Data.xlsx"
    output_file = "Segregated_Data.json"

    print(f"Reading: {input_file}")
    wb = openpyxl.load_workbook(input_file, read_only=True, data_only=True)

    # ── Read Raw Chat ──
    ws_chat = wb["Raw_Chat"]
    chat_rows = list(ws_chat.iter_rows(values_only=True))
    chat_headers = chat_rows[0]

    all_messages = []
    for row in chat_rows[1:]:
        rec = dict(zip(chat_headers, row))
        all_messages.append(rec)

    # ── Parse Daily Sales Reports from chat ──
    daily_reports = []
    report_count_by_user = {}

    for rec in all_messages:
        text = str(rec.get("Message", "") or "")
        username = str(rec.get("Username", "") or "")
        chat_date = str(rec.get("Date", "") or "")
        chat_time = str(rec.get("Time", "") or "")

        if is_report_message(text):
            report = parse_report(text)
            report["_source"] = {
                "chat_date": chat_date,
                "chat_time": chat_time,
                "sent_by": username
            }
            daily_reports.append(report)
            report_count_by_user[username] = report_count_by_user.get(username, 0) + 1

    # ── Group reports by person ──
    by_person = {}
    for report in daily_reports:
        name = report["_source"]["sent_by"]
        if name not in by_person:
            by_person[name] = []
        by_person[name].append(report)

    # ── Build team members summary ──
    team_members = []
    for name, reports in by_person.items():
        total_sales = sum(r.get("todays_sales_value", 0) or 0 for r in reports)
        total_products = sum(r.get("total_products_sold", 0) or 0 for r in reports)
        total_calls = sum(r.get("total_calls", 0) or 0 for r in reports)
        productive_calls = sum(r.get("productive_calls", 0) or 0 for r in reports)

        team_members.append({
            "name": name,
            "total_reports": len(reports),
            "statistics": {
                "total_sales_value": total_sales,
                "total_products_sold": total_products,
                "total_calls": total_calls,
                "productive_calls": productive_calls,
                "conversion_rate": f"{(productive_calls / total_calls * 100):.1f}%" if total_calls > 0 else "N/A"
            },
            "daily_reports": reports
        })

    # ── Build product-wise grand total ──
    product_grand_totals = {}
    for report in daily_reports:
        for cat in report.get("product_categories", []):
            cat_name = cat["category"]
            if cat_name not in product_grand_totals:
                product_grand_totals[cat_name] = {
                    "category": cat_name,
                    "size": cat.get("size"),
                    "mrp": cat.get("mrp"),
                    "products": {}
                }
            for prod in cat["products"]:
                sku = prod["sku_code"]
                if sku not in product_grand_totals[cat_name]["products"]:
                    product_grand_totals[cat_name]["products"][sku] = {
                        "sku_code": sku,
                        "product_name": prod["product_name"],
                        "total_quantity": 0
                    }
                product_grand_totals[cat_name]["products"][sku]["total_quantity"] += prod["quantity"]

    # Convert products dict to list
    product_summary = []
    for cat_name, cat_data in product_grand_totals.items():
        prods = sorted(cat_data["products"].values(), key=lambda x: x["sku_code"])
        total_cat_qty = sum(p["total_quantity"] for p in prods)
        product_summary.append({
            "category": cat_data["category"],
            "size": cat_data["size"],
            "mrp": cat_data["mrp"],
            "total_category_quantity": total_cat_qty,
            "products": prods
        })

    # ── Build Date with Username + Full Report Data ──
    # Group parsed reports by chat_date → username
    date_user_reports = {}
    for report in daily_reports:
        src = report.get("_source", {})
        chat_date = src.get("chat_date", "Unknown")
        sent_by = src.get("sent_by", "Unknown")

        if chat_date not in date_user_reports:
            date_user_reports[chat_date] = {}
        if sent_by not in date_user_reports[chat_date]:
            date_user_reports[chat_date][sent_by] = []
        date_user_reports[chat_date][sent_by].append(report)

    # Also track all messages per date-user (including non-report ones)
    date_username_msg_count = {}
    for rec in all_messages:
        dt = str(rec.get("Date", "") or "").strip()
        username = str(rec.get("Username", "") or "").strip()
        if not dt or not username or username == "System":
            continue
        if dt not in date_username_msg_count:
            date_username_msg_count[dt] = {}
        date_username_msg_count[dt][username] = date_username_msg_count[dt].get(username, 0) + 1

    # Merge: every date → every user → message_count + reports (if any)
    all_dates = sorted(set(list(date_username_msg_count.keys()) + list(date_user_reports.keys())))

    date_with_username = []
    for dt in all_dates:
        user_entries = []
        users_in_date = set()
        if dt in date_username_msg_count:
            users_in_date.update(date_username_msg_count[dt].keys())
        if dt in date_user_reports:
            users_in_date.update(date_user_reports[dt].keys())

        for uname in sorted(users_in_date):
            msg_count = date_username_msg_count.get(dt, {}).get(uname, 0)
            reports_for_user = date_user_reports.get(dt, {}).get(uname, [])

            # Build clean report entries with full product data
            clean_reports = []
            for r in reports_for_user:
                clean_report = {
                    "name": r.get("name"),
                    "report_date": r.get("date"),
                    "hq": r.get("hq"),
                    "todays_route": r.get("todays_route"),
                    "distributor_name": r.get("distributor_name"),
                    "working_with": r.get("working_with"),
                    "target": r.get("target"),
                    "remark": r.get("remark"),
                    "total_calls": r.get("total_calls"),
                    "productive_calls": r.get("productive_calls"),
                    "todays_sales_value": r.get("todays_sales_value"),
                    "cumulative_value": r.get("cumulative_value"),
                    "total_products_sold": r.get("total_products_sold"),
                    "product_categories": r.get("product_categories", [])
                }
                clean_reports.append(clean_report)

            entry = {
                "username": uname,
                "message_count": msg_count,
                "has_sales_report": len(clean_reports) > 0,
                "total_reports": len(clean_reports),
            }
            if clean_reports:
                entry["sales_reports"] = clean_reports

            user_entries.append(entry)

        total_msgs = sum(u["message_count"] for u in user_entries)
        total_reports_on_date = sum(u["total_reports"] for u in user_entries)

        date_with_username.append({
            "date": dt,
            "total_messages": total_msgs,
            "active_users": len(user_entries),
            "total_sales_reports": total_reports_on_date,
            "users": user_entries
        })

    # ── Final JSON ──
    final_json = {
        "_metadata": {
            "source_file": input_file,
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "description": "BEAUTYFRED RAJASTHAN — Daily Sales Reports with Product-wise Breakdown",
            "total_reports_parsed": len(daily_reports),
            "total_team_members": len(team_members),
            "total_dates": len(date_with_username),
            "reports_by_user": report_count_by_user
        },
        "date_with_username": {
            "description": "Date-wise activity with full sales reports — each date shows active users and their parsed daily reports including products",
            "total_dates": len(date_with_username),
            "data": date_with_username
        },
        "team_members": team_members,
        "product_summary": {
            "description": "Grand total of all products sold across all reports",
            "total_categories": len(product_summary),
            "categories": product_summary
        }
    }

    # ── Write JSON ──
    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(final_json, f, indent=4, ensure_ascii=False, default=str)

    # ── Print Summary ──
    print(f"JSON file created: {output_file}")
    print(f"    Total reports parsed: {len(daily_reports)}")
    print(f"    Team members: {len(team_members)}")
    print(f"    Product categories: {len(product_summary)}")
    print()
    print("    Reports per user:")
    for user, count in sorted(report_count_by_user.items()):
        print(f"      • {user}: {count} reports")
    print()
    total_products = sum(
        p["total_quantity"]
        for cat in product_summary
        for p in cat["products"]
    )
    print(f"    Total products sold (all reports): {total_products}")

    import os
    size_kb = os.path.getsize(output_file) / 1024
    print(f"    File size: {size_kb:.1f} KB")


if __name__ == "__main__":
    main()
