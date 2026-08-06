import os
import io
import glob
import json
import zipfile
import threading
import webbrowser
import gc
import sys
import shutil
import time
import traceback
import pandas as pd
from flask import Flask, render_template, request, redirect, url_for, send_file, flash, jsonify
from werkzeug.utils import secure_filename

# Fix UnicodeEncodeError for Windows console
if sys.stdout and hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if sys.stderr and hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

import core_logic

from werkzeug.serving import WSGIRequestHandler
WSGIRequestHandler.protocol_version = "HTTP/1.1"
WSGIRequestHandler.handle_expect_100 = lambda self: True

app = Flask(__name__)
app.secret_key = 'super_secret_beautyfred_key'

class ExceptionLoggingMiddleware:
    def __init__(self, wsgi_app):
        self.wsgi_app = wsgi_app

    def __call__(self, environ, start_response):
        try:
            return self.wsgi_app(environ, start_response)
        except Exception as e:
            err_text = f"CRITICAL WSGI EXCEPTION: {e}\n" + traceback.format_exc()
            print("\n" + "="*70, file=sys.stderr, flush=True)
            print(err_text, file=sys.stderr, flush=True)
            print("="*70 + "\n", file=sys.stderr, flush=True)
            try:
                with open("WSGI_ERROR.log", "w", encoding="utf-8") as f:
                    f.write(err_text)
            except:
                pass
            raise e

app.wsgi_app = ExceptionLoggingMiddleware(app.wsgi_app)

# Configuration
UPLOAD_FOLDER = '.'
MAX_FILE_SIZE = 100 * 1024 * 1024  # 100MB limit
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE
app.config['MAX_FORM_MEMORY_SIZE'] = MAX_FILE_SIZE

FILES_TO_DOWNLOAD = [
    "ATTENDANCE REPORT DATA.xlsx",
    "ATTENDANCE REPORTS DATA.xlsx",
    "ATTENDANCE REPORT.xlsx",
    "Attendance_Report.xlsx",
    "Segregated_Data.xlsx",
    "Segregated_Data.json",
    "Product_Details.xlsx",
    "Summary_Details.xlsx",
    "Product_Sales_Reports.xlsx",
    "Attendance_Sheet.xlsx",
    "TCNCP_Report.xlsx",
    "TCNCP_Sheet.xlsx",
    "TCNCP.xlsx",
    "FinalSales_Report.xlsx",
    "FinalSales_Sheet.xlsx",
    "FinalSales.xlsx",
    "Final.xlsx",
    "Final_Report.xlsx",
    "Final_Sheet.xlsx"
]

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/health')
def health():
    """Health check endpoint for Render"""
    return jsonify({"status": "ok", "message": "Flask app is running"})

@app.route('/process', methods=['POST'])
def process():
    if 'chat_file' not in request.files:
        flash('No file part in request', 'error')
        return redirect(url_for('index'))
    
    file = request.files['chat_file']
    if not file or file.filename == '':
        flash('No file selected for upload', 'error')
        return redirect(url_for('index'))
    
    if file and file.filename.lower().endswith('.txt'):
        safe_name = secure_filename(file.filename)
        ts = int(time.time())
        if safe_name and safe_name != '.txt' and safe_name.lower().endswith('.txt'):
            filename = f"{ts}_{safe_name}"
        else:
            filename = f"chat_{ts}.txt"
            
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        try:
            file.save(filepath)
            print(f"Uploaded file saved to: {filepath}", file=sys.stderr, flush=True)
        except Exception as e:
            error_msg = f'Error saving uploaded file: {str(e)}'
            print(f"{error_msg}", file=sys.stderr, flush=True)
            traceback.print_exc()
            flash(error_msg, 'error')
            return redirect(url_for('index'))
        
        try:
            print(f"Starting core_logic.main('{filepath}')...", file=sys.stderr, flush=True)
            core_logic.main(filepath)
            print("Processing completed successfully", file=sys.stderr, flush=True)
            flash('Files successfully processed!', 'success')
            return redirect(url_for('results'))
        except Exception as e:
            error_msg = f'Error during chat processing: {str(e)}'
            print(f"{error_msg}", file=sys.stderr, flush=True)
            traceback.print_exc()
            flash(error_msg, 'error')
            return redirect(url_for('index'))
    else:
        flash('Invalid file type. Please upload a valid .txt WhatsApp chat export file.', 'error')
        return redirect(url_for('index'))

@app.route('/results')
def results():
    return render_template('results.html')

@app.route('/download')
def download():
    memory_file = io.BytesIO()
    try:
        with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
            for file in FILES_TO_DOWNLOAD:
                if os.path.exists(file):
                    zf.write(file)
        memory_file.seek(0)
        return send_file(
            memory_file, 
            download_name='BeautyFred_Reports.zip', 
            as_attachment=True,
            mimetype='application/zip'
        )
    except Exception as e:
        flash(f'Error creating download: {e}', 'error')
        return redirect(url_for('results'))
    finally:
        gc.collect()

@app.route('/download_attendance_report')
def download_attendance_report():
    target_files = ['ATTENDANCE REPORT DATA.xlsx', 'ATTENDANCE REPORTS DATA.xlsx', 'ATTENDANCE REPORT.xlsx', 'Attendance_Report.xlsx', 'Attendance_Sheet.xlsx']
    for file in target_files:
        if os.path.exists(file):
            return send_file(
                file,
                as_attachment=True,
                download_name=file,
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
    flash('Attendance Report Excel file not found. Process a chat file first.', 'error')
    return redirect(url_for('index'))

@app.route('/view_json')
def view_json():
    json_path = 'Segregated_Data.json'
    if not os.path.exists(json_path):
        flash('JSON file not found. Process a chat file first.', 'error')
        return redirect(url_for('index'))
    
    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        json_str = json.dumps(data, indent=4)
        del data  # Release memory
        gc.collect()
    except Exception as e:
        flash(f'Error loading JSON: {e}', 'error')
        return redirect(url_for('index'))
        
    return render_template('view_json.html', json_data=json_str)

import datetime

def build_master_attendance_table(excel_file):
    if not os.path.exists(excel_file):
        return ""

    try:
        df_raw = pd.read_excel(excel_file, header=None)

        header_idx = 4
        for i in range(min(10, len(df_raw))):
            row_vals = [str(x).lower() for x in df_raw.iloc[i].values if pd.notna(x)]
            if any('employee name' in v or 'sr #' in v for v in row_vals):
                header_idx = i
                break

        dow_vals = df_raw.iloc[1].values if len(df_raw) > 1 else []
        headers = df_raw.iloc[header_idx].values
        clean_headers = []
        for idx, h in enumerate(headers):
            if pd.isna(h) or str(h).strip() == '' or 'unnamed' in str(h).lower():
                clean_headers.append(f"Col_{idx}")
            elif pd.notna(h) and isinstance(h, (pd.Timestamp, datetime.datetime)):
                clean_headers.append(h.strftime('%d-%b'))
            else:
                h_str = str(h).split(' ')[0]
                try:
                    dt = datetime.datetime.strptime(h_str, '%Y-%m-%d')
                    clean_headers.append(dt.strftime('%d-%b'))
                except:
                    clean_headers.append(str(h).replace('\n', ' ').strip())

        total_cols = len(clean_headers)
        html = ['<table class="master-attendance-table min-w-full divide-y divide-gray-200 border text-xs">']
        
        # Header Row 1: Columns
        html.append('<thead><tr class="bg-slate-800 text-white font-bold uppercase tracking-wider text-xs">')
        for idx, h in enumerate(clean_headers):
            if h.startswith('Col_'):
                html.append('<th class="py-2.5 px-3 border border-slate-700"></th>')
            else:
                html.append(f'<th class="py-2.5 px-3 border border-slate-700 whitespace-nowrap">{h}</th>')
        html.append('</tr>')

        # Sub-Header Row 2: Days of week (Sun, Mon, Tue...)
        html.append('<tr class="bg-slate-200 text-slate-700 font-semibold text-[11px] text-center">')
        for idx in range(total_cols):
            dow_str = ""
            if idx < len(dow_vals) and pd.notna(dow_vals[idx]) and str(dow_vals[idx]).strip() != 'nan':
                dow_str = str(dow_vals[idx]).strip()
            html.append(f'<th class="py-1 px-2 border border-gray-300 whitespace-nowrap">{dow_str}</th>')
        html.append('</tr></thead>')

        # Table Body
        html.append('<tbody class="divide-y divide-gray-200 bg-white font-medium text-gray-800">')

        data_rows = df_raw.iloc[header_idx+1:].copy()
        for row_i, row in data_rows.iterrows():
            vals = row.values
            non_empty = [str(x).strip() for x in vals if pd.notna(x) and str(x).strip() != '' and str(x) != 'nan']
            
            if not non_empty:
                continue
                
            first_text = non_empty[0]
            if len(non_empty) <= 4 and any(k in first_text.upper() for k in ['OFFICE', 'GUJARAT', 'MADHYA', 'MUMBAI', 'MAHARASHTRA', 'RAJASTHAN', 'CHHATTISGARH', 'TAMIL', 'DELHI', 'NOTES']) or (len(non_empty) == 1 and first_text.endswith(':')):
                cat_name = first_text
                html.append(f'<tr class="bg-gradient-to-r from-slate-900 via-indigo-950 to-blue-900 text-amber-300 font-extrabold text-sm text-left"><td colspan="{total_cols}" class="py-3.5 px-6 border border-indigo-900 uppercase tracking-widest shadow-md text-amber-300 font-bold">{cat_name}</td></tr>')
                continue
                
            html.append('<tr class="hover:bg-blue-50/60 transition-colors">')
            for c_i, val in enumerate(vals):
                if c_i >= total_cols:
                    break
                val_str = "" if pd.isna(val) else str(val).strip()
                
                if c_i == 0:
                    if val_str.replace('.0', '').isdigit():
                        val_str = str(int(float(val_str)))
                    elif val_str.lower() in ['nan', 'none']:
                        val_str = ''

                if pd.notna(val) and isinstance(val, (pd.Timestamp, datetime.datetime)):
                    val_str = val.strftime('%d-%b-%Y')

                cell_class = "py-2 px-2.5 border border-slate-200 text-center whitespace-nowrap"
                if c_i == 0:
                    cell_class += " font-bold text-slate-700 text-center bg-slate-50"
                elif c_i == 1:
                    cell_class += " font-bold text-slate-900 text-left bg-white shadow-sm"

                badge_html = val_str
                if val_str == 'P' or val_str.lower() == 'present':
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-emerald-800 bg-emerald-100 font-extrabold border border-emerald-300 shadow-2xs">P</span>'
                elif val_str.lower() == 'late':
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-amber-900 bg-amber-200 font-extrabold border border-amber-400 shadow-2xs">Late</span>'
                elif val_str.lower() in ['leave', 'l']:
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-orange-900 bg-orange-100 font-extrabold border border-orange-300 shadow-2xs">Leave</span>'
                elif val_str in ['WO', 'W', 'off']:
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-slate-600 bg-slate-100 font-bold border border-slate-300">WO</span>'
                elif val_str in ['PH', 'H']:
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-blue-800 bg-blue-100 font-extrabold border border-blue-300">PH</span>'
                elif val_str == 'A' or val_str.lower() == 'absent':
                    badge_html = '<span class="inline-block w-full py-1 px-2 rounded-lg text-rose-800 bg-rose-100 font-extrabold border border-rose-200">A</span>'
                    
                html.append(f'<td class="{cell_class}">{badge_html}</td>')
            html.append('</tr>')
            
        html.append('</tbody></table>')
        return "".join(html)
    except Exception as e:
        print(f"Error rendering master table: {e}")
        return ""

@app.route('/view_attendance')
def view_attendance():
    excel_path = None
    for candidate in ['ATTENDANCE REPORT DATA.xlsx', 'ATTENDANCE REPORTS DATA.xlsx', 'ATTENDANCE REPORT.xlsx', 'Attendance_Report.xlsx']:
        if os.path.exists(candidate):
            excel_path = candidate
            break
            
    if not excel_path:
        flash('Attendance file not found. Process a chat file first to view data.', 'info')
        return render_template('view_attendance.html', master_html="")
    
    master_html = build_master_attendance_table(excel_path)
    return render_template('view_attendance.html', master_html=master_html)

@app.route('/monthly_attendance')
def monthly_attendance():
    excel_path = 'Attendance_Sheet.xlsx'
    sheets_html = {}
    
    if not os.path.exists(excel_path):
        flash('Monthly Attendance file (Attendance_Sheet.xlsx) not found. Process a chat file first to generate data.', 'info')
        return render_template('monthly_attendance.html', sheets=sheets_html)
    
    try:
        xls = pd.ExcelFile(excel_path)
        try:
            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name)
                clean_cols = []
                for col in df.columns:
                    col_str = str(col)
                    if isinstance(col, pd.Timestamp):
                        clean_cols.append(col.strftime('%d-%b'))
                    elif 'Unnamed' in col_str:
                        clean_cols.append('')
                    elif 'sr' in col_str.lower():
                        clean_cols.append('Sr #')
                    else:
                        clean_cols.append(col_str.replace('\n', ' '))
                df.columns = clean_cols
                
                if 'Sr #' in df.columns:
                    df['Sr #'] = df['Sr #'].apply(lambda x: int(float(x)) if pd.notna(x) and str(x).strip() != '' and str(x).strip().replace('.0','').isdigit() and float(x) > 0 else '')
                
                df = df.dropna(how='all')
                df = df.fillna('')
                html = df.to_html(classes="min-w-full divide-y divide-gray-200 border", index=False)
                sheets_html[sheet_name] = html
                del df
        finally:
            xls.close()
            gc.collect()
    except Exception as e:
        flash(f'Error reading monthly attendance sheet: {e}', 'error')
        print(f"Monthly attendance error: {e}")
        
    return render_template('monthly_attendance.html', sheets=sheets_html)

@app.route('/download_monthly_sheet')
def download_monthly_sheet():
    excel_path = 'Attendance_Sheet.xlsx'
    if os.path.exists(excel_path):
        return send_file(
            excel_path,
            as_attachment=True,
            download_name='Attendance_Sheet.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    flash('Monthly Attendance Excel file not found. Process a chat file first.', 'error')
    return redirect(url_for('index'))

@app.route('/download_tcncp_report')
def download_tcncp_report():
    target_files = ['TCNCP_Report.xlsx', 'TCNCP_Sheet.xlsx', 'TCNCP.xlsx']
    for file in target_files:
        if os.path.exists(file):
            return send_file(
                file,
                as_attachment=True,
                download_name='TCNCP_Report.xlsx',
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
    flash('TCNCP Excel file not found. Process a chat file first.', 'error')
    return redirect(url_for('index'))

@app.route('/tcncp_sheet')
def tcncp_sheet():
    excel_path = 'TCNCP_Report.xlsx'
    sheets_html = {}
    if not os.path.exists(excel_path):
        for candidate in ['TCNCP_Sheet.xlsx', 'TCNCP.xlsx']:
            if os.path.exists(candidate):
                excel_path = candidate
                break
                
    if not os.path.exists(excel_path):
        flash('TCNCP Report file (TCNCP_Report.xlsx) not found. Process a chat file first to generate data.', 'info')
        return render_template('tcncp.html', sheets=sheets_html)
        
    try:
        xls = pd.ExcelFile(excel_path)
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=[0, 1])
            df = df.fillna('')
            html = df.to_html(classes="min-w-full divide-y divide-gray-200 border text-xs text-center")
            sheets_html[sheet_name] = html
        xls.close()
        gc.collect()
    except Exception as e:
        flash(f'Error reading TCNCP sheet: {e}', 'error')
    return render_template('tcncp.html', sheets=sheets_html)

@app.route('/download_finalsales_report')
def download_finalsales_report():
    for file in ['FinalSales_Report.xlsx', 'FinalSales_Sheet.xlsx', 'FinalSales.xlsx']:
        if os.path.exists(file):
            return send_file(
                file,
                as_attachment=True,
                download_name='FinalSales_Report.xlsx',
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
    flash('FinalSales Excel file not found. Process a chat file first.', 'error')
    return redirect(url_for('index'))

@app.route('/finalsales_sheet')
def finalsales_sheet():
    excel_path = 'FinalSales_Report.xlsx'
    sheets_html = {}
    if not os.path.exists(excel_path):
        for candidate in ['FinalSales_Sheet.xlsx', 'FinalSales.xlsx']:
            if os.path.exists(candidate):
                excel_path = candidate
                break
                
    if not os.path.exists(excel_path):
        flash('FinalSales Report file (FinalSales_Report.xlsx) not found. Process a chat file first to generate data.', 'info')
        return render_template('finalsales.html', sheets=sheets_html)
        
    try:
        xls = pd.ExcelFile(excel_path)
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=[0, 1])
            df = df.fillna('')
            html = df.to_html(classes="min-w-full divide-y divide-gray-200 border text-xs text-center")
            sheets_html[sheet_name] = html
        xls.close()
        gc.collect()
    except Exception as e:
        flash(f'Error reading FinalSales sheet: {e}', 'error')
    return render_template('finalsales.html', sheets=sheets_html)

@app.route('/download_final_report')
def download_final_report():
    for file in ['Final.xlsx', 'Final_Report.xlsx', 'Final_Sheet.xlsx']:
        if os.path.exists(file):
            return send_file(
                file,
                as_attachment=True,
                download_name='Final.xlsx',
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
    flash('Final Excel file not found. Process a chat file first.', 'error')
    return redirect(url_for('index'))

@app.route('/final_sheet')
def final_sheet():
    excel_path = 'Final.xlsx'
    sheets_html = {}
    if not os.path.exists(excel_path):
        for candidate in ['Final_Report.xlsx', 'Final_Sheet.xlsx']:
            if os.path.exists(candidate):
                excel_path = candidate
                break
                
    if not os.path.exists(excel_path):
        flash('Final Matrix Report file (Final.xlsx) not found. Process a chat file first to generate data.', 'info')
        return render_template('final.html', sheets=sheets_html)
        
    try:
        xls = pd.ExcelFile(excel_path)
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=[0, 1])
            df = df.fillna('')
            html = df.to_html(classes="min-w-full divide-y divide-gray-200 border text-xs text-center")
            sheets_html[sheet_name] = html
        xls.close()
        gc.collect()
    except Exception as e:
        flash(f'Error reading Final sheet: {e}', 'error')
    return render_template('final.html', sheets=sheets_html)

@app.route('/whatsapp_view')
def whatsapp_view():
    excel_path = 'Segregated_Data.xlsx'
    if not os.path.exists(excel_path):
        flash('Data file not found. Process a chat file first.', 'error')
        return redirect(url_for('index'))
    
    try:
        xls = pd.ExcelFile(excel_path)
        sheet_name = 'Raw_Chat' if 'Raw_Chat' in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet_name)
        df = df.fillna('')
        chat_data = df.to_dict(orient='records')
        chat_json = json.dumps(chat_data).replace('</script>', '<\\/script>')
        del df  # Release DataFrame memory
        xls.close()
        gc.collect()
    except Exception as e:
        flash(f'Error reading chat data: {e}', 'error')
        return redirect(url_for('index'))
        
    return render_template('whatsapp.html', chat_data=chat_json)

PROTECTED_FILES = {
    'Category.xlsx',
    'requirements.txt',
    'ATTENDANCE REPORTS DATA.xlsx'
}
PROTECTED_LOWER = {f.lower() for f in PROTECTED_FILES}

@app.route('/clear', methods=['POST'])
def clear():
    count = 0
    # 1. Delete all .txt files except requirements.txt
    all_txt = set(glob.glob("*.txt") + glob.glob("uploads/*.txt") + glob.glob("**/*.txt", recursive=True))
    for txt_file in all_txt:
        if os.path.basename(txt_file).lower() != 'requirements.txt':
            try:
                if os.path.isfile(txt_file):
                    os.remove(txt_file)
                    count += 1
                    print(f"Deleted txt file: {txt_file}")
            except Exception as e:
                print(f"Error deleting {txt_file}: {e}")

    # 2. Delete all .xlsx files except ATTENDANCE REPORTS DATA.xlsx and Category.xlsx
    all_xlsx = set(glob.glob("*.xlsx") + glob.glob("uploads/*.xlsx") + glob.glob("**/*.xlsx", recursive=True))
    for excel_file in all_xlsx:
        if os.path.basename(excel_file).lower() not in ['attendance reports data.xlsx', 'category.xlsx']:
            try:
                if os.path.isfile(excel_file):
                    os.remove(excel_file)
                    count += 1
                    print(f"Deleted excel file: {excel_file}")
            except Exception as e:
                print(f"Error deleting {excel_file}: {e}")

    # 3. Delete all .json files
    all_json = set(glob.glob("*.json") + glob.glob("uploads/*.json") + glob.glob("**/*.json", recursive=True))
    for json_file in all_json:
        try:
            if os.path.isfile(json_file):
                os.remove(json_file)
                count += 1
                print(f"Deleted json file: {json_file}")
        except Exception as e:
            print(f"Error deleting {json_file}: {e}")

    # 4. Remove directories (Media, uploads)
    for target_dir in ['Media', 'uploads']:
        if os.path.exists(target_dir):
            try:
                shutil.rmtree(target_dir)
                print(f"Deleted directory: {target_dir}")
            except Exception as e:
                print(f"Error deleting {target_dir}: {e}")

    flash('All uploaded TXT chat files and generated reports deleted! ONLY ATTENDANCE REPORTS DATA.xlsx preserved.', 'success')
    return redirect(url_for('index'))

@app.route('/api/stats')
def api_stats():
    json_path = 'Segregated_Data.json'
    stats = {
        "status": "active",
        "has_data": False,
        "total_reports": 0,
        "team_members": 0
    }
    
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            meta = data.get('_metadata', {})
            stats['has_data'] = True
            stats['total_reports'] = meta.get('total_reports_parsed', 0)
            stats['team_members'] = meta.get('total_team_members', 0)
            del data  # Release memory
        except:
            pass
    
    gc.collect()
    return jsonify(stats)

def open_browser():
    webbrowser.open_new("http://127.0.0.1:5000/")

from werkzeug.exceptions import HTTPException

@app.errorhandler(HTTPException)
def handle_http_exception(e):
    print(f"HTTPException Caught ({e.code}): {e.description}", file=sys.stderr, flush=True)
    traceback.print_exc()
    desc = e.description or 'A server notice occurred during request processing.'
    return f"""
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <title>Notice - BeautyFred</title>
        <script src="https://cdn.tailwindcss.com"></script>
    </head>
    <body class="bg-slate-50 min-h-screen flex items-center justify-center p-6 font-sans">
        <div class="max-w-lg w-full bg-white rounded-2xl shadow-xl border border-blue-200 p-8 text-center">
            <div class="w-16 h-16 bg-blue-100 rounded-2xl flex items-center justify-center mx-auto mb-5">
                <svg class="w-8 h-8 text-blue-600" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/>
                </svg>
            </div>
            <h2 class="text-2xl font-bold text-gray-900 mb-2">Upload Status</h2>
            <p class="text-gray-600 text-sm mb-6">{desc}</p>
            <a href="/" class="inline-flex items-center justify-center px-6 py-3 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-xl shadow-lg transition-all">
                Return to Home Dashboard
            </a>
        </div>
    </body>
    </html>
    """, 200

@app.errorhandler(500)
def internal_error(error):
    print(f"500 Error Caught: {error}", file=sys.stderr, flush=True)
    traceback.print_exc()
    return """
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <title>Processing Status - BeautyFred</title>
        <script src="https://cdn.tailwindcss.com"></script>
    </head>
    <body class="bg-slate-50 min-h-screen flex items-center justify-center p-6 font-sans">
        <div class="max-w-lg w-full bg-white rounded-2xl shadow-xl border border-red-200 p-8 text-center">
            <div class="w-16 h-16 bg-red-100 rounded-2xl flex items-center justify-center mx-auto mb-5">
                <svg class="w-8 h-8 text-red-600" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/>
                </svg>
            </div>
            <h2 class="text-2xl font-bold text-gray-900 mb-2">Processing Notice</h2>
            <p class="text-gray-600 text-sm mb-6">An issue occurred while processing the chat file. Please verify that your uploaded file is a valid WhatsApp chat export (.txt) file and try again.</p>
            <a href="/" class="inline-flex items-center justify-center px-6 py-3 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-xl shadow-lg transition-all">
                Return to Home Dashboard
            </a>
        </div>
    </body>
    </html>
    """, 200

@app.errorhandler(Exception)
def handle_exception(e):
    print(f"Unhandled Exception Caught: {e}", file=sys.stderr, flush=True)
    traceback.print_exc()
    err_str = str(e)
    return f"""
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <title>Processing Status - BeautyFred</title>
        <script src="https://cdn.tailwindcss.com"></script>
    </head>
    <body class="bg-slate-50 min-h-screen flex items-center justify-center p-6 font-sans">
        <div class="max-w-lg w-full bg-white rounded-2xl shadow-xl border border-amber-200 p-8 text-center">
            <div class="w-16 h-16 bg-amber-100 rounded-2xl flex items-center justify-center mx-auto mb-5">
                <svg class="w-8 h-8 text-amber-600" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                    <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/>
                </svg>
            </div>
            <h2 class="text-2xl font-bold text-gray-900 mb-2">Notice</h2>
            <p class="text-gray-600 text-sm mb-6">{err_str}</p>
            <a href="/" class="inline-flex items-center justify-center px-6 py-3 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-xl shadow-lg transition-all">
                Return to Home Dashboard
            </a>
        </div>
    </body>
    </html>
    """, 200

if __name__ == '__main__':
    from waitress import serve
    threading.Timer(1.0, open_browser).start()
    print("Serving BeautyFred Analytics Hub with Waitress WSGI Server on http://127.0.0.1:5000...", file=sys.stderr, flush=True)
    serve(app, host='127.0.0.1', port=5000, max_request_body_size=1073741824)
