# 📊 Automated Financial Reporting System

An end-to-end financial reporting pipeline built with **Python**, **SQL (SQLite)**, and **Excel (openpyxl)** — automating the month-end close reporting process with structured data, analytical queries, and a formatted management report.

---

## 🎯 Project Overview

This project simulates a real-world FP&A workflow:

```
Raw Data (SQLite DB) → SQL Analytical Views → Python Automation → Excel Management Report
```

It demonstrates the core skills required in **FP&A Analyst**, **Finance Business Analyst**, and **Contrôleur de Gestion** roles:

- Structured financial data modelling (star schema)
- Budget vs Actual variance analysis
- Automated month-end reporting
- KPI dashboards and overspend alerts

---

## 🗂 Project Structure

```
financial_reporting/
│
├── data/
│   └── financials.db          # SQLite database (generated)
│
├── sql/
│   ├── setup_database.py      # Generates synthetic data + loads DB
│   └── financial_queries.sql  # Analytical SQL views (P&L, variance, YTD)
│
├── python/
│   └── generate_report.py     # Main automation script → Excel output
│
├── output/
│   └── Financial_Report_2024_M12.xlsx   # Generated report
│
└── README.md
```

---

## 🧱 Data Architecture

The database follows a **star schema** — standard in corporate finance data warehouses:

| Table | Type | Description |
|---|---|---|
| `dim_department` | Dimension | 6 departments (Sales, Marketing, Ops, Finance, IT, HR) |
| `dim_cost_category` | Dimension | 8 cost categories (Salaries, Travel, Software, etc.) |
| `fact_budget` | Fact | Monthly budget allocations by dept × category |
| `fact_actuals` | Fact | Monthly actuals with realistic variance simulation |
| `fact_revenue` | Fact | Monthly budget vs actual revenue |

---

## 📐 SQL Analytical Views

Four reusable views built on the star schema:

| View | Purpose |
|---|---|
| `vw_monthly_pnl` | Monthly P&L: Revenue + OpEx budget vs actual + EBITDA |
| `vw_dept_variance` | Department-level variance with status flag (OVER/UNDER/ON TRACK) |
| `vw_category_breakdown` | Cost category split for a given month |
| `vw_ytd_summary` | Cumulative YTD figures using window functions |

---

## 🐍 Python Automation

`generate_report.py` runs the full pipeline:

1. Connects to SQLite and loads SQL views
2. Queries each analytical view into a pandas DataFrame
3. Writes a 5-sheet Excel report using openpyxl with:
   - Conditional formatting (green/red variance colouring)
   - Charts (line chart for revenue trend, bar chart for dept variance)
   - KPI summary cover page
   - Overspend alert tab (flags dept × category combos >5% over budget)

---

## 📈 Report Output

The generated Excel report contains:

| Sheet | Content |
|---|---|
| **Cover** | YTD KPI summary: Revenue, OpEx, EBITDA, Margin |
| **Monthly P&L** | Full year monthly P&L with revenue trend chart |
| **Dept Variance** | Department budget vs actual with bar chart |
| **Cost Breakdown** | Cost category analysis for the reporting month |
| **⚠ Alerts** | YTD overspend alerts ranked by variance amount |

---

## ▶️ How to Run

```bash
# 1. Set up the database and generate synthetic data
cd sql/
python setup_database.py

# 2. Generate the Excel report (default: December 2024)
cd ../python/
python generate_report.py
```

To change the reporting month, update `REPORT_MONTH` in `generate_report.py`.

**Requirements:**
```
pandas
openpyxl
faker
```

---

## 💡 Key Finance Concepts Demonstrated

- **Variance analysis**: Actual vs Budget with % and absolute variance
- **EBITDA calculation**: Revenue minus total OpEx
- **YTD cumulative tracking**: Window functions in SQL
- **Cost centre reporting**: Department-level cost allocation
- **Management reporting**: Structured output for non-technical stakeholders
- **Overspend alerting**: Automated flagging for finance controllers

---

## 🛠 Tools & Technologies

![Python](https://img.shields.io/badge/Python-3.10+-blue)
![SQL](https://img.shields.io/badge/SQL-SQLite-lightgrey)
![Excel](https://img.shields.io/badge/Excel-openpyxl-green)
![pandas](https://img.shields.io/badge/pandas-data%20processing-orange)

---

## 👤 Author

**Shree Hari Stalin**
MSc Global Business Management (Finance & Analytics) — ESSCA School of Management, Paris
[LinkedIn](https://www.linkedin.com/in/shreehari-stalin) | [Portfolio](https://shreehari-stalin-0bt7fv5.gamma.site/)
