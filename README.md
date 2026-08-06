# BeautyFred Automated Reporting System & DSL (Data Processing Suite)

A high-performance automated analytics, WhatsApp chat parser, candidate attendance, and daily performance matrix suite built with Python, Flask, openpyxl, Polars, and Tailwind CSS.

---

## 📋 Table of Contents

- [Overview](#overview)
- [Key Features](#key-features)
- [Project Architecture](#project-architecture)
- [Module & Documentation Guide](#module--documentation-guide)
- [Generated Excel Reports](#generated-excel-reports)
- [Installation & Setup](#installation--setup)
- [Running the Application](#running-the-application)
- [Deployment](#deployment)

---

## 🌟 Overview

The **BeautyFred Automated Reporting System** processes raw WhatsApp chat exports and candidate data feeds to generate structured Excel reports and interactive web dashboards. It parses daily sales reports, attendance records, product breakdowns, and candidate call metrics (TC / NC / PC).

---

## ✨ Key Features

- 💬 **High-Precision WhatsApp Chat Parser**: Retains 100% of multiline messages, custom timestamps, and unicode emojis using `whatstk`, `regex`, `dateparser`, and `polars`.
- 📊 **TCNCP Performance Engine**: Computes candidate-wise daily performance matrices for **Total Calls (TC)**, **New Calls (NC)**, and **Productive Calls (PC)** across all days of the month.
- 📅 **Automated Attendance Tracking**: Converts chat logs and master roster data into full-month attendance matrices tracking Present (`P`), Absent (`A`), Week Off (`WO`), Holiday (`HO`), and Leave (`L`).
- 🛒 **Product Sales Matrix**: Aggregates product-wise SKU sales volume, values, targets, and cumulative totals per sales representative.
- 🎨 **Modern Web Interface**: Responsive Flask dashboard styled with Tailwind CSS, custom color palettes, freeze-pane tables, and instant Excel export downloads.

---

## 📁 Project Architecture

```
Sheet-Data/
├── app.py                      # Core Flask web application & HTTP routes
├── chat_parser_engine.py       # WhatsApp chat parser (whatstk, polars, regex)
├── core_logic.py               # Central data segregation & report generation pipeline
├── json_to_tcncp.py            # TCNCP Report Excel generator (TC, NC, PC)
├── json_to_attendance.py       # Monthly Attendance Sheet Excel generator
├── json_to_final.py            # Consolidated Final Performance Report generator
├── json_to_finalsales.py       # Product Sales Reports Excel generator
├── json_to_excel.py            # Segregated JSON to Excel data exporter
├── excel_to_json.py            # Master Excel roster to Segregated JSON importer
├── ATTENDANCE REPORTS DATA.xlsx# Master Roster (Names, Positions, Regions, Managers)
├── Segregated_Data.json        # Structured JSON dataset generated from chat logs
├── Procfile                    # Web server process file for cloud deployment
├── requirements.txt            # Python dependency requirements
├── templates/                  # HTML5 UI templates with Tailwind CSS
│   ├── base.html               # Main layout navigation shell
│   ├── index.html              # Dashboard home page
│   ├── whatsapp.html           # WhatsApp chat upload interface
│   ├── tcncp.html              # TCNCP Daily Performance table view
│   ├── monthly_attendance.html # Interactive attendance table view
│   ├── view_attendance.html    # Attendance report detail view
│   ├── final.html              # Final consolidated report view
│   ├── finalsales.html         # Product sales report view
│   ├── view_json.html          # Segregated JSON data inspector
│   └── results.html            # Processing status feedback view
└── scratch/                    # Test utilities and verification scripts
```

---

## 📚 Module & Documentation Guide

### 1. `chat_parser_engine.py`
Parses raw `.txt` WhatsApp chat exports using `whatstk` and fallback high-precision regular expressions. It extracts:
- Message Timestamp (`Date`, `Time`)
- Sender Username & Employee Name
- Full Message Body (multiline, clean text)

### 2. `json_to_tcncp.py`
Generates the candidate-wise **TCNCP Performance Reports**:
- **TC (Total Calls)**: Extracted from `Total Calls:`, `Customers Attended:`, `TC-10`, `tc1`, etc.
- **PC (Productive Calls)**: Extracted from `Productive Calls:`, `Customers Converted:`, `PC-1`, `pc2`, etc.
- **NC (New Calls)**: Extracted from `New Calls:`, `New Customers:`, `NC-0`, `nc0`, etc. Defaults strictly to `0` if not present in the chat message.
- Generates `TCNCP_Report.xlsx`, `TCNCP_Sheet.xlsx`, and `TCNCP.xlsx`.

### 3. `json_to_attendance.py`
Maps chat timestamps and status indicators against the candidate master roster (`ATTENDANCE REPORTS DATA.xlsx`) to construct a month-by-month attendance matrix (`Attendance_Sheet.xlsx`).

### 4. `core_logic.py`
Orchestrates the execution pipeline when new WhatsApp chat files are uploaded:
1. Cleans existing generated output spreadsheets.
2. Invokes `chat_parser_engine.py` to parse messages.
3. Builds/updates `Segregated_Data.json`.
4. Executes `json_to_tcncp`, `json_to_attendance`, `json_to_final`, and `json_to_finalsales`.

### 5. `app.py`
Web server powering the user interface with the following endpoints:
- `/` — Main Dashboard
- `/upload_whatsapp` — Upload new WhatsApp chat export files (`.txt`)
- `/tcncp_sheet` — View TCNCP Daily Performance matrix in web browser
- `/download_tcncp_report` — Download `TCNCP_Report.xlsx`
- `/monthly_attendance` — View Monthly Candidate Attendance Sheet
- `/download_attendance_report` — Download `Attendance_Sheet.xlsx`
- `/final_report` & `/download_final_report` — View & download consolidated reports

---

## 📊 Generated Excel Reports

| Report Name | Output Files | Description |
| :--- | :--- | :--- |
| **TCNCP Sheet** | `TCNCP_Report.xlsx`, `TCNCP_Sheet.xlsx`, `TCNCP.xlsx` | 31-day daily grid of TC, NC, PC per sales executive with totals. |
| **Attendance Sheet** | `Attendance_Sheet.xlsx` | Monthly candidate attendance grid (P/A/WO/HO/L) with summary counts. |
| **Final Sales** | `FinalSales_Report.xlsx`, `FinalSales_Sheet.xlsx` | Product-wise sales breakdown per candidate. |
| **Consolidated Final** | `Final_Report.xlsx`, `Final_Sheet.xlsx`, `Final.xlsx` | All-in-one summary report combining sales, attendance, and metrics. |

---

## ⚙️ Installation & Setup

1. **Clone the Repository**:
   ```bash
   git clone https://github.com/Upgrade9680/DSL.git
   cd DSL
   ```

2. **Set Up a Virtual Environment** (Optional but recommended):
   ```bash
   python -m venv venv
   source venv/bin/activate  # On Linux/macOS
   venv\Scripts\activate     # On Windows
   ```

3. **Install Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

---

## 🚀 Running the Application

Start the Flask development web server:

```bash
python app.py
```

Then open your browser and navigate to:
`http://127.0.0.1:5000`

---

## ☁️ Deployment

The application includes a `Procfile` for Heroku or Gunicorn/Waitress deployment:

```procfile
web: gunicorn app:app
```

---

## 📄 License & Credits

Developed for **BeautyFred Automated Reporting System & Intelligent Analytics Suite**.
