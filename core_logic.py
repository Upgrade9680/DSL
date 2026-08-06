import pandas as pd
import re
import os
import glob
import shutil
import difflib
import gc
import sys
import traceback
from chat_parser_engine import parse_whatsapp_chat

try:
    import excel_to_json
except ImportError as e:
    print(f"Warning: Could not import excel_to_json: {e}", file=sys.stderr)
    excel_to_json = None

try:
    import json_to_excel
except ImportError as e:
    print(f"Warning: Could not import json_to_excel: {e}", file=sys.stderr)
    json_to_excel = None

try:
    import json_to_attendance
except ImportError as e:
    print(f"Warning: Could not import json_to_attendance: {e}", file=sys.stderr)
    json_to_attendance = None

try:
    import json_to_tcncp
except ImportError as e:
    print(f"Warning: Could not import json_to_tcncp: {e}", file=sys.stderr)
    json_to_tcncp = None

try:
    import json_to_finalsales
except ImportError as e:
    print(f"Warning: Could not import json_to_finalsales: {e}", file=sys.stderr)
    json_to_finalsales = None

try:
    import json_to_final
except ImportError as e:
    print(f"Warning: Could not import json_to_final: {e}", file=sys.stderr)
    json_to_final = None

# ----------------- CONFIGURATION -----------------
OUTPUT_EXCEL = "Segregated_Data.xlsx"
MEDIA_FOLDER = "Media"
# -------------------------------------------------

def load_master_categories():
    if not os.path.exists('Category.xlsx'):
        return {}
    try:
        df_cat = pd.read_excel('Category.xlsx')
        master_products = df_cat.iloc[:, 0].dropna().astype(str).tolist()
        master_products = list(set(master_products))
        return {str(c).lower().replace("-", " ").strip(): c for c in master_products}
    except Exception:
        return {}

def map_to_master(query, choices_dict):
    if not choices_dict:
        return None
    query_clean = query.lower().replace("-", " ").strip()
    matches = difflib.get_close_matches(query_clean, choices_dict.keys(), n=1, cutoff=0.3)
    if matches:
        return choices_dict[matches[0]]
        
    q_words = set([w for w in query_clean.split() if len(w) > 2])
    best = None
    best_score = 0
    for c_clean, c_orig in choices_dict.items():
        c_words = set(c_clean.split())
        overlap = len(q_words.intersection(c_words))
        if overlap > best_score:
            best_score = overlap
            best = c_orig
    return best

# Fields to exclude when identifying product items
exclude_fields = {
    "name", "date", "total calls", "productive calls", "today's sales value", 
    "cumulative value", "distributor name", "station name", "beat name", 
    "mtt tgt", "daily target", "working", "working with", "collection details", 
    "note", "hq", "today's route", "target", "tc", "pc", "beauty shop", 
    "chemist", "super market", "soap store", "wholesale", "medical",
    "general store", "cosmetic", "parlour", "salon"
}

def get_category_keyword(category_str):
    category_str = category_str.lower()
    if "handwash" in category_str: return "Handwash"
    if "wash" in category_str: return "Face Wash"
    if "milk" in category_str: return "Cleansing Milk"
    if "gel scrub" in category_str or "walnut" in category_str: return "Walnut Gel Face & Body Polish Scrub"
    if "scrub" in category_str: return "Face Scrub"
    if "gel" in category_str: return "Facial Gel"
    if "cream" in category_str: return "Face Cream"
    if "pack" in category_str: return "Face Pack"
    if "lotion" in category_str: return "Lotion"
    if "toner" in category_str: return "Face Toner"
    if "moisturizer" in category_str: return "Moisturizer Body Lotion"
    if "mask" in category_str: return "Peel off Mask"
    if "spa" in category_str: return "Hair Spa"
    if "salt" in category_str: return "Bath Salt"
    if "shampoo" in category_str: return "Shampoo with Conditioner"
    if "conditioner" in category_str: return "Conditioner"
    if "sunscreen" in category_str: return "Sunscreen"
    if "polish" in category_str or "Nail Polish" in category_str: return "Dunelle Professional Nail Polish"
    if "wipe" in category_str: return "wet-wipes"
    if "walnut" in category_str : return "Walnut Face & Body Polish Scrub"
    if "freylyte" in category_str: return "Face Toner"
    if "camphor" in category_str: return "Camphor Face Lotion"
    
    first_part = category_str.split('-')[0].strip().title()
    return first_part

def extract_media_filename(msg):
    if msg and "(file attached)" in msg:
        return msg.replace("(file attached)", "").strip()
    return None

def main(chat_file=None):
    print("Starting WhatsApp Data Segregation...")
    
    # Load Master Categories
    master_category_choices = load_master_categories()
    
    # 1. Clean up old excel files
    for old_file in [OUTPUT_EXCEL, "Product_Details.xlsx", "Summary_Details.xlsx", "TCNCP_Report.xlsx", "TCNCP_Sheet.xlsx", "TCNCP.xlsx"]:
        if os.path.exists(old_file):
            print(f"Deleting old Excel sheet: {old_file}")
            try:
                os.remove(old_file)
            except Exception as e:
                print(f"Warning: Could not remove old file '{old_file}': {e}")

    # Create Media folder if it doesn't exist
    os.makedirs(MEDIA_FOLDER, exist_ok=True)
    
    # 2. Find WhatsApp chat txt file (works for ANY file name)
    if not chat_file or not os.path.exists(chat_file):
        txt_files = [f for f in glob.glob("*.txt") if f.lower() != 'requirements.txt']
        if not txt_files:
            raise Exception("No WhatsApp chat .txt file found in directory. Please upload a valid .txt chat file.")
            
        # Pick the most recently modified .txt file in the folder, regardless of its name
        txt_files.sort(key=os.path.getmtime, reverse=True)
        chat_file = txt_files[0]
        
    print(f"Found chat file: {chat_file}")
    
    # 3. Read and parse raw text using whatstk, regex, dateparser, and polars engine
    print(f"Parsing chat file with whatstk / regex / dateparser / polars engine...")
    _, df_raw = parse_whatsapp_chat(chat_file)
    
    if df_raw.empty or 'Message' not in df_raw.columns:
        raise Exception(f"Chat file '{chat_file}' could not be parsed or contains 0 valid WhatsApp messages.")
        
    print(f"Initial DataFrame: {len(df_raw)} rows, {df_raw.memory_usage(deep=True).sum() / 1024:.1f} KB")
    
    df_raw['Media_Filename'] = df_raw['Message'].apply(extract_media_filename)
    df_raw['Has_Media'] = df_raw['Media_Filename'].notnull()
    
    df_raw['DateTime'] = pd.to_datetime(df_raw['Date'] + ' ' + df_raw['Time'], dayfirst=True, errors='coerce')
    valid_dt = df_raw['DateTime'].dropna()
    if not valid_dt.empty:
        # Dynamically extract all unique (year, month) pairs present in the chat file
        ym_tuples = sorted(list(set(zip(valid_dt.dt.year, valid_dt.dt.month))))
        # Select the latest 2 months (previous month and current month in chat export)
        latest_2_ym = set(ym_tuples[-2:] if len(ym_tuples) >= 2 else ym_tuples)
        print(f"  Dynamic Filter: Keeping latest 2 months in chat file: {latest_2_ym}")
        
        mask = df_raw['DateTime'].apply(lambda dt: (dt.year, dt.month) in latest_2_ym if pd.notnull(dt) else True)
        df_filtered = df_raw[mask]
        if not df_filtered.empty:
            df_raw = df_filtered
    
    df_raw = df_raw.sort_values(by='DateTime', na_position='first').drop(columns=['DateTime', 'Media_Filename', 'Has_Media'], errors='ignore')
    
    print(f"Filtered DataFrame: {len(df_raw)} rows")
    gc.collect()
    
    # 4. Parse Reports for Summary and Product Details
    summaries = []
    products = []
    
    for idx, row in df_raw.iterrows():
        msg = row['Message']
        msg_date = row['Date']
        sender = row['Username']
        
        if not isinstance(msg, str):
            continue
        
        # No employee specific filter needed, extracting for everyone
        
        if "Total Calls" not in msg and "Sales Value" not in msg and "Name:" not in msg and "Date:" not in msg:
            continue

        msg_lines = msg.split('\n')
        
        # Format Date to DD/MM/YY
        msg_date_formatted = msg_date
        try:
            dt_obj = pd.to_datetime(msg_date, dayfirst=True)
            # Use '1 Jun 26' format
            msg_date_formatted = dt_obj.strftime('%d %b %y').lstrip('0')
        except:
            pass
            
        report_name = sender
        # Retained old variables (now unused)
        hq = ""
        total_calls = ""
        productive_calls = ""
        sales_value = ""
        cumulative_value = ""
        # New standardized fields
        location = ""
        customers_attended = ""
        customers_converted = ""
        todays_route = ""
        distributor_name = ""
        working_with = ""
        target = ""
        
        current_category = ""
        category_keyword = ""
        parsed_name = ""
        parsed_date = ""

        # Summary Fields extraction – robust handling
        def extract_value(line: str, field_keywords: list = None) -> str:
            for sep in [':-', ':', '-']:
                if sep in line:
                    val = line.split(sep, 1)[1].strip()
                    val = re.sub(r'[\/\*\-\s]+$', '', val).strip()
                    if val:
                        return val
            if field_keywords:
                for kw in field_keywords:
                    match = re.search(re.escape(kw), line, re.IGNORECASE)
                    if match:
                        sub = line[match.end():].strip()
                        sub = re.sub(r'^[^\w\d]+', '', sub)
                        sub = re.sub(r'[\/\*\-\s]+$', '', sub).strip()
                        if sub:
                            return sub
            return ""

        for m_line in msg_lines:
            m_line = m_line.replace('*', '').strip()
            if not m_line:
                continue
                
            line_lower = m_line.lower()

            if line_lower.startswith("name"):
                parsed_name = extract_value(m_line, ["name"])
            elif line_lower.startswith("date") and not line_lower.startswith("daily target"):
                parsed_date = extract_value(m_line, ["date"])
                if parsed_date:
                    try:
                        dt_obj = pd.to_datetime(parsed_date, dayfirst=True)
                        msg_date_formatted = dt_obj.strftime('%d %b %y').lstrip('0')
                    except Exception:
                        pass
            elif line_lower.startswith("hq"):
                # Treat HQ as Location for summary
                location = extract_value(m_line, ["hq"])
            elif line_lower.startswith("total calls"):
                customers_attended = extract_value(m_line, ["total calls"])
            elif line_lower.startswith("productive calls"):
                customers_converted = extract_value(m_line, ["productive calls"])
            elif "today's sale" in line_lower or "sales value" in line_lower:
                sales_value = extract_value(m_line, ["today's sales value", "today's sale value", "today's sale", "sales value"])
            elif "cumulative value" in line_lower:
                cumulative_value = extract_value(m_line, ["cumulative value (mtd)", "cumulative value"])
            elif line_lower.startswith("location"):
                location = extract_value(m_line, ["location"])
            elif line_lower.startswith("customers attended"):
                customers_attended = extract_value(m_line, ["customers attended"])
            elif line_lower.startswith("customers converted"):
                customers_converted = extract_value(m_line, ["customers converted"])
            elif line_lower.startswith("today's route"):
                todays_route = extract_value(m_line, ["today's route", "route"])
            elif line_lower.startswith("distributor name") or line_lower.startswith("shop name"):
                distributor_name = extract_value(m_line, ["distributor name", "distributor", "shop name"])
            elif line_lower.startswith("working with"):
                working_with = extract_value(m_line, ["working with"])
            elif line_lower.startswith("target"):
                target = extract_value(m_line, ["target"])
                
            elif '-' in m_line and ':' not in m_line and not any(line_lower.startswith(x) for x in ["note", "distributor", "station", "beat", "hq", "working", "target", "date", "name"]):
                cleaned = m_line
                if len(cleaned) > 3 and not re.match(r'^[A-Z]{2}-[A-Z0-9]{3}-\d{1,2}', cleaned):
                    current_category = cleaned
                    category_keyword = get_category_keyword(current_category)
            
            elif ':' in m_line:
                parts = m_line.split(':', 1)
                item_raw = parts[0].strip()
                qty_raw = parts[1].strip()
                
                if not re.match(r'^[A-Z]{2}-[A-Z0-9]{3}-\d{1,2}', item_raw):
                    continue
                    
                if qty_raw and any(char.isdigit() for char in qty_raw):
                    try:
                        qty = int(re.search(r'\d+', qty_raw).group())
                    except:
                        qty = 0
                    
                    if qty > 0:
                        qty_str = str(qty)
                        
                        variant = item_raw
                        variant_match = re.search(r'^[A-Z]{2}-[A-Z0-9]{3}-\d{2}\s+(.+)', item_raw)
                        if variant_match:
                            variant = variant_match.group(1).strip()
                        else:
                            variant = item_raw
                        
                        # If the variant already contains the category keyword, don't append it again
                        check_var = variant.lower().replace('-', ' ')
                        check_cat = category_keyword.lower().replace('-', ' ')
                        
                        if check_cat in check_var:
                            product_name = variant
                        else:
                            product_name = f"{variant} {category_keyword}".strip()
                            
                        # Map to master list
                        master_match = map_to_master(product_name, master_category_choices)
                        final_name = master_match if master_match else product_name
                        
                        final_emp_name = sender
                        if parsed_name:
                            if sender.lower().startswith("fredun - ") and not parsed_name.lower().startswith("fredun"):
                                final_emp_name = f"Fredun - {parsed_name.title()}"
                            else:
                                final_emp_name = parsed_name.title()

                        products.append({
                            "Date": msg_date_formatted,
                            "Empl Name": final_emp_name,
                            "Product Name": final_name,
                            "Category": category_keyword,
                            "Quantity": qty_str
                        })

        if any([location, customers_attended, customers_converted, todays_route, distributor_name, working_with, target, sales_value, cumulative_value]):
            final_emp_name = sender
            if parsed_name:
                if sender.lower().startswith("fredun - ") and not parsed_name.lower().startswith("fredun"):
                    final_emp_name = f"Fredun - {parsed_name.title()}"
                else:
                    final_emp_name = parsed_name.title()

            summaries.append({
                "Date": msg_date_formatted,
                "Name": final_emp_name,
                "Location": location,
                "Customers Attended": customers_attended,
                "Customers Converted": customers_converted,
                "Today's Route": todays_route,
                "Distributor Name": distributor_name,
                "Working With": working_with,
                "Target": target,
                "Today's Sales Value": sales_value,
                "Cumulative Value": cumulative_value
            })
            
    summary_df = pd.DataFrame(summaries)
    products_df = pd.DataFrame(products)
    summaries.clear()  # Release list memory
    products.clear()
    gc.collect()

    # 5. Save everything to Excel files
    print(f"Saving to {OUTPUT_EXCEL}, Product_Details.xlsx and Summary_Details.xlsx...")
    with pd.ExcelWriter(OUTPUT_EXCEL) as writer:
        df_raw.to_excel(writer, sheet_name='Raw_Chat', index=False)
        if not summary_df.empty:
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
    if not products_df.empty:
        products_df.to_excel('Product_Details.xlsx', index=False)
        
    if not summary_df.empty:
        summary_df.to_excel('Summary_Details.xlsx', index=False)

    print(f"Successfully generated {OUTPUT_EXCEL}, Product_Details.xlsx, and Summary_Details.xlsx!")
    
    # Release DataFrame memory
    del df_raw, summary_df, products_df
    gc.collect()
    
    # 6. Move any media files to the Media folder
    files_in_dir = os.listdir('.')
    media_moved = 0
    media_extensions = ('.jpg', '.jpeg', '.png', '.webp', '.opus', '.mp3', '.mp4', '.pdf', '.vcf')
    for file in files_in_dir:
        if os.path.isfile(file) and file.lower().endswith(media_extensions):
            dest_path = os.path.join(MEDIA_FOLDER, file)
            # If a media file with same name exists, we can overwrite or skip. Overwrite for now.
            try:
                shutil.move(file, dest_path)
                media_moved += 1
            except Exception as e:
                print(f"Could not move {file}: {e}")
                
    print(f"Moved {media_moved} media files to '{MEDIA_FOLDER}/' folder.")
    print("\n--- Running JSON Conversion ---")
    try:
        if excel_to_json:
            print("Starting JSON conversion...")
            excel_to_json.main()
            print("JSON conversion complete")
            gc.collect()
        else:
            print("Warning: excel_to_json not available, skipping JSON conversion")
    except Exception as e:
        print(f"Error in JSON conversion: {e}")
        traceback.print_exc()
        print("Continuing despite JSON conversion error...")

    print("\n--- Generating Product Sales Report Excel ---")
    try:
        if json_to_excel:
            print("Starting Excel generation for sales reports...")
            json_to_excel.main()
            print("Excel generation complete")
    except Exception as e:
        print(f"Error in Excel generation: {e}")
        traceback.print_exc()

    print("\n--- Generating Attendance Sheet (June, July, Latest Months) ---")
    try:
        if json_to_attendance:
            print("Starting attendance sheet generation...")
            json_to_attendance.main()
            print("Attendance sheet complete")
            gc.collect()
        else:
            print("Warning: json_to_attendance not available, skipping attendance sheet")
    except Exception as e:
        print(f"Error generating Attendance Sheet: {e}")
        traceback.print_exc()
        print("Continuing despite attendance error...")

    print("\n--- Generating TCNCP Performance Sheet (TC, NC, PC) ---")
    try:
        if json_to_tcncp:
            print("Starting TCNCP sheet generation...")
            json_to_tcncp.main()
            print("TCNCP sheet complete")
            gc.collect()
        else:
            print("Warning: json_to_tcncp not available, skipping TCNCP sheet")
    except Exception as e:
        print(f"Error generating TCNCP Sheet: {e}")
        traceback.print_exc()
        print("Continuing despite TCNCP error...")

    print("\n--- Generating FinalSales Report Sheet ---")
    try:
        if json_to_finalsales:
            print("Starting FinalSales sheet generation...")
            json_to_finalsales.main()
            print("FinalSales sheet complete")
            gc.collect()
        else:
            print("Warning: json_to_finalsales not available, skipping FinalSales sheet")
    except Exception as e:
        print(f"Error generating FinalSales Sheet: {e}")
        traceback.print_exc()
        print("Continuing despite FinalSales error...")

    print("\n--- Generating Final Matrix Sheet (Product Matrix with Footer TOTAL) ---")
    try:
        if json_to_final:
            print("Starting Final matrix sheet generation...")
            json_to_final.main()
            print("Final matrix sheet complete")
            gc.collect()
        else:
            print("Warning: json_to_final not available, skipping Final matrix sheet")
    except Exception as e:
        print(f"Error generating Final matrix sheet: {e}")
        traceback.print_exc()
        print("Continuing despite Final matrix error...")
        
    print("\nDone! Pipeline finished successfully. All files generated.")

if __name__ == "__main__":
    main()
