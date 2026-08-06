import json
import openpyxl

wb = openpyxl.load_workbook('Final.xlsx', data_only=False)
ws = wb.active
columns = [ws.cell(1, col).value for col in range(4, 71)]

with open('Segregated_Data.json', 'r') as f:
    data = json.load(f)

def match_product_column(p_name, category):
    p_clean = p_name.lower().replace('-', ' ').replace('&', 'and').strip()
    cat_clean = category.lower().strip()
    
    # Direct match
    for idx, col_name in enumerate(columns):
        c_clean = str(col_name).lower().replace('-', ' ').replace('&', 'and').strip()
        if p_clean == c_clean or p_clean in c_clean or c_clean in p_clean:
            return idx + 4
            
    # Key term match
    p_words = set(p_clean.split())
    best_col = None
    best_score = 0
    for idx, col_name in enumerate(columns):
        c_words = set(str(col_name).lower().replace('-', ' ').replace('&', 'and').split())
        common = p_words.intersection(c_words)
        if len(common) > best_score:
            best_score = len(common)
            best_col = idx + 4
    if best_score >= 2:
        return best_col
    return None

mapped_count = 0
for tm in data['team_members']:
    for r in tm.get('daily_reports', []):
        for cat in r.get('product_categories', []):
            category = cat.get('category', '')
            for p in cat.get('products', []):
                qty = p.get('quantity', 0)
                if qty > 0:
                    col = match_product_column(p.get('product_name', ''), category)
                    col_title = ws.cell(1, col).value if col else 'NONE'
                    print(f"{r.get('date')} | {tm.get('name')} | {p.get('product_name')} ({qty}) -> Col {col}: {col_title}")
                    mapped_count += 1

print('Total mapped products with qty > 0:', mapped_count)
