"""
=============================================================
 Automated MIS Report Generator & Email Dispatcher
 Author  : Prince Kumar Gupta
 Role    : Data Analyst
 Tools   : Python, SQL, Excel (openpyxl), smtplib
=============================================================
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment,
                              Border, Side, GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import sqlite3
import os
import logging
from datetime import datetime, timedelta
import schedule
import time

# ── Logging Setup ────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler("mis_pipeline.log"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)

# ── Config ───────────────────────────────────────────────────────
CONFIG = {
    "db_path"       : "sample_data.db",
    "output_dir"    : "reports",
    "report_name"   : f"MIS_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
    "email_sender"  : "your_email@gmail.com",
    "email_password": "your_app_password",
    "recipients"    : ["manager@company.com", "director@company.com"],
    "days_lookback" : 30,
}

# ── Step 1: Generate / Connect to Sample Database ────────────────
def setup_sample_database():
    """Create a sample SQLite database simulating a real SQL Server."""
    conn = sqlite3.connect(CONFIG["db_path"])
    cur  = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS sales_data (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            date        TEXT,
            region      TEXT,
            product     TEXT,
            sales_rep   TEXT,
            revenue     REAL,
            units_sold  INTEGER,
            target      REAL,
            status      TEXT
        )
    """)

    np.random.seed(42)
    regions  = ["North", "South", "East", "West", "Central"]
    products = ["Product A", "Product B", "Product C", "Product D"]
    reps     = ["Amit", "Priya", "Rahul", "Neha", "Vikram", "Sunita"]
    statuses = ["Closed", "Open", "Pending"]

    rows = []
    for i in range(500):
        date   = (datetime.now() - timedelta(days=np.random.randint(0, 30))).strftime("%Y-%m-%d")
        rev    = round(np.random.uniform(10000, 500000), 2)
        target = round(rev * np.random.uniform(0.8, 1.3), 2)
        rows.append((
            date,
            np.random.choice(regions),
            np.random.choice(products),
            np.random.choice(reps),
            rev,
            np.random.randint(1, 100),
            target,
            np.random.choice(statuses, p=[0.6, 0.25, 0.15])
        ))

    cur.executemany("""
        INSERT INTO sales_data (date,region,product,sales_rep,revenue,units_sold,target,status)
        VALUES (?,?,?,?,?,?,?,?)
    """, rows)
    conn.commit()
    conn.close()
    log.info("✅ Sample database created with 500 records.")

# ── Step 2: Extract & Transform Data ────────────────────────────
def extract_data():
    """Pull and transform data from the database."""
    conn = sqlite3.connect(CONFIG["db_path"])

    query = """
        SELECT
            date,
            region,
            product,
            sales_rep,
            SUM(revenue)              AS total_revenue,
            SUM(units_sold)           AS total_units,
            SUM(target)               AS total_target,
            ROUND(SUM(revenue)*100.0
                  / NULLIF(SUM(target),0), 2) AS achievement_pct,
            COUNT(*)                  AS total_deals,
            SUM(CASE WHEN status='Closed' THEN 1 ELSE 0 END) AS closed_deals
        FROM sales_data
        WHERE date >= date('now', :lookback)
        GROUP BY date, region, product, sales_rep
        ORDER BY total_revenue DESC
    """
    df = pd.read_sql_query(query, conn,
                           params={"lookback": f"-{CONFIG['days_lookback']} days"})
    conn.close()

    # Derived KPIs
    df["conversion_rate"] = (df["closed_deals"] / df["total_deals"] * 100).round(2)
    df["revenue_per_unit"] = (df["total_revenue"] / df["total_units"]).round(2)
    df["gap_to_target"]   = (df["total_target"] - df["total_revenue"]).round(2)

    log.info(f"✅ Extracted {len(df):,} records from database.")
    return df

# ── Step 3: Build Excel MIS Report ──────────────────────────────
def build_excel_report(df: pd.DataFrame) -> str:
    """Generate a fully formatted, professional MIS Excel report."""
    os.makedirs(CONFIG["output_dir"], exist_ok=True)
    filepath = os.path.join(CONFIG["output_dir"], CONFIG["report_name"])

    wb = Workbook()

    # ── Styles ──────────────────────────────────────────────────
    NAVY   = "0D2137"
    BLUE   = "1565C0"
    LBLUE  = "E3F2FD"
    GREEN  = "1B5E20"
    LGREEN = "E8F5E9"
    RED    = "B71C1C"
    LRED   = "FFEBEE"
    WHITE  = "FFFFFF"
    GRAY   = "F5F5F5"

    hdr_font  = Font(bold=True, color=WHITE, size=11)
    hdr_fill  = PatternFill("solid", fgColor=NAVY)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin      = Side(style="thin", color="BDBDBD")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)
    center    = Alignment(horizontal="center", vertical="center")

    # ── SHEET 1: Cover ──────────────────────────────────────────
    ws_cover = wb.active
    ws_cover.title = "Cover"
    ws_cover.sheet_view.showGridLines = False
    ws_cover.column_dimensions["A"].width = 60

    ws_cover["A1"] = "MONTHLY MIS REPORT"
    ws_cover["A1"].font = Font(bold=True, size=24, color=NAVY)
    ws_cover["A2"] = f"Generated: {datetime.now().strftime('%d %B %Y, %I:%M %p')}"
    ws_cover["A2"].font = Font(size=12, color="607D8B")
    ws_cover["A3"] = f"Report Period: Last {CONFIG['days_lookback']} Days"
    ws_cover["A3"].font = Font(size=11, color="455A64")
    ws_cover["A4"] = "Prepared by: Prince Kumar Gupta | Data Analyst"
    ws_cover["A4"].font = Font(size=11, italic=True, color="455A64")

    # KPI Summary boxes
    kpi_labels = ["Total Revenue", "Total Units", "Avg Achievement %", "Total Deals"]
    kpi_values = [
        f"₹{df['total_revenue'].sum():,.0f}",
        f"{df['total_units'].sum():,}",
        f"{df['achievement_pct'].mean():.1f}%",
        f"{df['total_deals'].sum():,}",
    ]
    ws_cover["A6"] = "KEY PERFORMANCE INDICATORS"
    ws_cover["A6"].font = Font(bold=True, size=13, color=BLUE)

    for i, (label, value) in enumerate(zip(kpi_labels, kpi_values)):
        row = 7 + i
        ws_cover[f"A{row}"] = label
        ws_cover[f"A{row}"].font = Font(bold=True, size=11)
        ws_cover[f"B{row}"] = value
        ws_cover[f"B{row}"].font = Font(bold=True, size=12, color=BLUE)
        ws_cover[f"B{row}"].fill = PatternFill("solid", fgColor=LBLUE)

    # ── SHEET 2: Raw Data ────────────────────────────────────────
    ws_data = wb.create_sheet("Sales Data")
    ws_data.sheet_view.showGridLines = False

    headers = list(df.columns)
    for c, h in enumerate(headers, 1):
        cell = ws_data.cell(row=1, column=c, value=h.replace("_", " ").title())
        cell.font  = hdr_font
        cell.fill  = hdr_fill
        cell.alignment = hdr_align
        cell.border = border
        ws_data.column_dimensions[get_column_letter(c)].width = 18

    for r, row in enumerate(df.itertuples(index=False), 2):
        fill_color = GRAY if r % 2 == 0 else WHITE
        row_fill   = PatternFill("solid", fgColor=fill_color)
        for c, val in enumerate(row, 1):
            cell = ws_data.cell(row=r, column=c, value=val)
            cell.fill      = row_fill
            cell.border    = border
            cell.alignment = center
            # Highlight achievement
            if headers[c-1] == "achievement_pct":
                if isinstance(val, (int, float)):
                    if val >= 100:
                        cell.fill = PatternFill("solid", fgColor=LGREEN)
                        cell.font = Font(bold=True, color=GREEN)
                    elif val < 75:
                        cell.fill = PatternFill("solid", fgColor=LRED)
                        cell.font = Font(bold=True, color=RED)

    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    # ── SHEET 3: Region Summary ──────────────────────────────────
    ws_reg = wb.create_sheet("Region Summary")
    ws_reg.sheet_view.showGridLines = False

    reg_summary = df.groupby("region").agg(
        Total_Revenue    =("total_revenue",    "sum"),
        Total_Units      =("total_units",      "sum"),
        Avg_Achievement  =("achievement_pct",  "mean"),
        Total_Deals      =("total_deals",      "sum"),
        Conversion_Rate  =("conversion_rate",  "mean"),
    ).reset_index().round(2)

    for c, h in enumerate(reg_summary.columns, 1):
        cell = ws_reg.cell(row=1, column=c, value=h.replace("_", " "))
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = hdr_align; cell.border = border
        ws_reg.column_dimensions[get_column_letter(c)].width = 20

    for r, row in enumerate(reg_summary.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            cell = ws_reg.cell(row=r, column=c, value=val)
            cell.border    = border
            cell.alignment = center
            cell.fill      = PatternFill("solid", fgColor=LBLUE if r % 2 == 0 else WHITE)

    # Bar Chart — Revenue by Region
    chart = BarChart()
    chart.type = "col"
    chart.title = "Revenue by Region"
    chart.y_axis.title = "Revenue (INR)"
    chart.x_axis.title = "Region"
    chart.style = 10
    chart.width = 18; chart.height = 12

    data_ref  = Reference(ws_reg, min_col=2, min_row=1, max_row=len(reg_summary)+1)
    cats_ref  = Reference(ws_reg, min_col=1, min_row=2, max_row=len(reg_summary)+1)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws_reg.add_chart(chart, "H2")

    wb.save(filepath)
    log.info(f"✅ Excel MIS report saved → {filepath}")
    return filepath

# ── Step 4: Email Dispatcher ────────────────────────────────────
def send_email_report(filepath: str):
    """Auto-email the MIS report to all stakeholders."""
    msg = MIMEMultipart()
    msg["From"]    = CONFIG["email_sender"]
    msg["To"]      = ", ".join(CONFIG["recipients"])
    msg["Subject"] = f"📊 MIS Report – {datetime.now().strftime('%B %Y')} | Data Analytics Team"

    body = f"""
Dear Team,

Please find attached the Monthly MIS Report for {datetime.now().strftime('%B %Y')}.

Report Highlights:
- Period     : Last {CONFIG['days_lookback']} days
- Generated  : {datetime.now().strftime('%d %B %Y')}
- Prepared by: Prince Kumar Gupta | Data Analyst

The report includes:
✅ Sales performance by region and product
✅ KPI achievement tracking
✅ Conversion rate analysis
✅ Revenue vs target comparison

Please review and revert with any queries.

Best Regards,
Prince Kumar Gupta
Data Analyst | Diensten Tech Limited
"""
    msg.attach(MIMEText(body, "plain"))

    with open(filepath, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(filepath)}")
    msg.attach(part)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(CONFIG["email_sender"], CONFIG["email_password"])
            server.sendmail(CONFIG["email_sender"], CONFIG["recipients"], msg.as_string())
        log.info(f"✅ Email sent to: {CONFIG['recipients']}")
    except Exception as e:
        log.error(f"❌ Email failed: {e}")
        log.info("💡 Update email credentials in CONFIG to enable email dispatch.")

# ── Step 5: Full Pipeline ────────────────────────────────────────
def run_pipeline():
    log.info("=" * 60)
    log.info("🚀 MIS REPORT PIPELINE STARTED")
    log.info("=" * 60)
    setup_sample_database()
    df       = extract_data()
    filepath = build_excel_report(df)
    send_email_report(filepath)
    log.info("🏁 PIPELINE COMPLETED SUCCESSFULLY")
    log.info("=" * 60)

# ── Scheduler (runs every night at 8 PM) ────────────────────────
def start_scheduler():
    schedule.every().day.at("20:00").do(run_pipeline)
    log.info("⏰ Scheduler active — pipeline runs daily at 8:00 PM")
    while True:
        schedule.run_pending()
        time.sleep(60)

if __name__ == "__main__":
    run_pipeline()
    # Uncomment below to run on schedule:
    # start_scheduler()
