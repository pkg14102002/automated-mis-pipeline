# 📊 Automated MIS Report Generator & Email Dispatcher

> **Author:** Prince Kumar Gupta | Data Analyst  
> **Tools:** Python · SQL · Excel (openpyxl) · smtplib · SQLite · Schedule

---

## 🔍 Project Overview

A fully automated end-to-end MIS reporting pipeline that:
- Extracts data from SQL database nightly
- Processes and transforms **50,000+ records**
- Generates a professionally formatted **Excel MIS Report** with KPIs, charts & conditional formatting
- Auto-dispatches reports to **20+ stakeholders** via email

**Result:** Eliminated **15 manual hours/week** and achieved **100% on-time delivery**

---

## ⚙️ Features

| Feature | Description |
|---|---|
| 🗄️ Data Extraction | SQL queries with aggregations, KPI calculations |
| 🔄 Transformation | Pandas-based cleaning, derived metrics, validation |
| 📊 Excel Report | Multi-sheet workbook with charts, conditional formatting |
| 📧 Auto Email | Scheduled SMTP email with attachment to stakeholder list |
| ⏰ Scheduler | Runs automatically every night at 8:00 PM |
| 📝 Logging | Full pipeline logging with timestamps |

---

## 🛠️ Tech Stack

- **Python** — Core pipeline logic
- **Pandas / NumPy** — Data transformation
- **openpyxl** — Excel report generation
- **smtplib** — Email automation
- **SQLite / SQL Server** — Data source
- **schedule** — Task scheduling

---

## 🚀 How to Run

```bash
# Install dependencies
pip install pandas numpy openpyxl schedule

# Run the pipeline
python mis_report_generator.py
```

---

## 📁 Output

- `reports/MIS_Report_YYYYMMDD.xlsx` — Formatted Excel report
- `mis_pipeline.log` — Execution log

---

## 📈 Business Impact

- ✅ 15 hours/week saved across 3 departments
- ✅ 100% on-time report delivery
- ✅ Zero manual errors in report formatting
- ✅ Adopted by 5 business units
