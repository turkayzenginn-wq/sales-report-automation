# Automated Sales Report (Excel → PDF)

Turns a raw sales spreadsheet into a clean, chart-rich monthly PDF report in one command — and can email it automatically.

## What it does
- Reads sales data from Excel and validates it (missing columns, bad dates)
- Calculates KPIs: revenue, units, average daily revenue, month-over-month change
- Compares stores and products, finds the strongest/weakest weekdays
- Writes plain-English insights (e.g. "University declined 38% and may need attention")
- Builds a 2-page PDF with tables and charts
- Optional: emails the PDF via SMTP — easy to schedule monthly (cron / Task Scheduler)

## Quick start
```bash
pip install pandas openpyxl matplotlib reportlab
python generate_sample_data.py              # creates sample_sales.xlsx
python report.py sample_sales.xlsx          # report for the latest month
python report.py sample_sales.xlsx --month 2026-07 --output july.pdf
```

Email the report:
```bash
export SMTP_HOST=smtp.gmail.com SMTP_PORT=587 SMTP_USER=you@gmail.com SMTP_PASSWORD=app-password
python report.py sample_sales.xlsx --email manager@example.com
```

## Input format
| Column | Example |
|---|---|
| Date | 2026-07-14 |
| Store | Downtown |
| Product | Latte |
| Category | Coffee |
| Units | 58 |
| Revenue | 226.20 |

Extra columns are ignored, so it works with most POS exports after renaming columns.

## Tech
Python · pandas · matplotlib · ReportLab · smtplib
