"""
generate_report.py
------------------
Automated Financial Report Generator
Connects to SQLite database, runs analytical queries,
and produces a formatted Excel report with charts.

Author: Shree Hari Stalin
Project: Automated Financial Reporting System
"""

import sqlite3
import pandas as pd
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from pathlib import Path
import sys
import os

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent.parent
DB_PATH    = BASE_DIR / "data" / "financials.db"
SQL_PATH   = BASE_DIR / "sql" / "financial_queries.sql"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

REPORT_MONTH  = 12          # Which month to report on (1–12)
REPORT_YEAR   = 2024
REPORT_FILE   = OUTPUT_DIR / f"Financial_Report_{REPORT_YEAR}_M{REPORT_MONTH:02d}.xlsx"

MONTH_NAMES = {
    1:"January", 2:"February", 3:"March", 4:"April",
    5:"May", 6:"June", 7:"July", 8:"August",
    9:"September", 10:"October", 11:"November", 12:"December"
}

# ── Style constants ────────────────────────────────────────────────────────────
NAVY        = "1B3A6B"
LIGHT_BLUE  = "D6E4F0"
WHITE       = "FFFFFF"
GREEN       = "1A7A4A"
RED         = "C0392B"
AMBER       = "D4A017"
GREY_BG     = "F5F6FA"
BORDER_COL  = "BFCAD8"
FONT_MAIN   = "Calibri"


# ── Helpers ────────────────────────────────────────────────────────────────────
def hdr_fill(hex_col):
    return PatternFill("solid", fgColor=hex_col)

def thin_border():
    s = Side(style="thin", color=BORDER_COL)
    return Border(left=s, right=s, top=s, bottom=s)

def cell_font(bold=False, size=10, color="000000"):
    return Font(name=FONT_MAIN, bold=bold, size=size, color=color)

def pct_format(val):
    arrow = "▲" if val > 0 else ("▼" if val < 0 else "–")
    return f"{arrow} {abs(val):.1f}%"

def status_color(variance_pct):
    if variance_pct > 5:   return RED
    if variance_pct < -5:  return GREEN
    return AMBER


# ── Database queries ───────────────────────────────────────────────────────────
def load_views(conn):
    """Create all SQL views, dropping existing ones first."""
    view_names = ["vw_monthly_pnl", "vw_dept_variance", "vw_category_breakdown", "vw_ytd_summary"]
    cur = conn.cursor()
    for v in view_names:
        cur.execute(f"DROP VIEW IF EXISTS {v}")
    conn.commit()

    sql = SQL_PATH.read_text()
    # Split on semicolons and execute CREATE VIEW blocks
    stmts = [s.strip() for s in sql.split(";")]
    for stmt in stmts:
        # Skip comments and empty
        lines = [l for l in stmt.splitlines() if not l.strip().startswith("--")]
        clean = "\n".join(lines).strip()
        if clean.upper().startswith("CREATE VIEW"):
            cur.execute(clean)
    conn.commit()

def get_monthly_pnl(conn):
    return pd.read_sql(
        "SELECT * FROM vw_monthly_pnl WHERE year=? ORDER BY month",
        conn, params=(REPORT_YEAR,)
    )

def get_dept_variance(conn, month=None):
    q = "SELECT * FROM vw_dept_variance WHERE year=?"
    params = [REPORT_YEAR]
    if month:
        q += " AND month=?"
        params.append(month)
    return pd.read_sql(q + " ORDER BY month, dept_name", conn, params=params)

def get_category_breakdown(conn):
    return pd.read_sql(
        "SELECT * FROM vw_category_breakdown WHERE year=? AND month=? ORDER BY actual_amount DESC",
        conn, params=(REPORT_YEAR, REPORT_MONTH)
    )

def get_ytd(conn):
    return pd.read_sql(
        "SELECT * FROM vw_ytd_summary WHERE year=? AND month=?",
        conn, params=(REPORT_YEAR, REPORT_MONTH)
    ).iloc[0]

def get_overspend_alerts(conn):
    return pd.read_sql("""
        SELECT d.dept_name, c.cat_name,
               ROUND(SUM(b.amount),2) AS ytd_budget,
               ROUND(SUM(a.amount),2) AS ytd_actual,
               ROUND(SUM(a.amount)-SUM(b.amount),2) AS ytd_variance,
               ROUND((SUM(a.amount)-SUM(b.amount))/SUM(b.amount)*100,2) AS variance_pct
        FROM fact_budget b
        JOIN fact_actuals a ON a.dept_id=b.dept_id AND a.cat_id=b.cat_id
                            AND a.year=b.year AND a.month=b.month
        JOIN dim_department d ON d.dept_id=b.dept_id
        JOIN dim_cost_category c ON c.cat_id=b.cat_id
        WHERE b.year=? AND b.month<=?
        GROUP BY d.dept_name, c.cat_name
        HAVING variance_pct > 5
        ORDER BY ytd_variance DESC
        LIMIT 10
    """, conn, params=(REPORT_YEAR, REPORT_MONTH))


# ── Sheet builders ─────────────────────────────────────────────────────────────
def write_cover(wb, ytd):
    ws = wb.active
    ws.title = "Cover"
    ws.sheet_view.showGridLines = False

    # Background
    for row in ws.iter_rows(min_row=1, max_row=50, min_col=1, max_col=12):
        for cell in row:
            cell.fill = hdr_fill(GREY_BG)

    # Title block
    ws.merge_cells("B3:K3")
    ws["B3"] = "AUTOMATED FINANCIAL PERFORMANCE REPORT"
    ws["B3"].font = Font(name=FONT_MAIN, bold=True, size=20, color=NAVY)
    ws["B3"].alignment = Alignment(horizontal="center")

    ws.merge_cells("B4:K4")
    ws["B4"] = f"Period: {MONTH_NAMES[REPORT_MONTH]} {REPORT_YEAR}  |  YTD through Month {REPORT_MONTH}"
    ws["B4"].font = Font(name=FONT_MAIN, size=12, color="4A5568")
    ws["B4"].alignment = Alignment(horizontal="center")

    # KPI boxes
    kpis = [
        ("YTD Revenue", f"€{ytd['ytd_actual_revenue']:,.0f}",
         f"Budget: €{ytd['ytd_budget_revenue']:,.0f}"),
        ("YTD OpEx",    f"€{ytd['ytd_actual_opex']:,.0f}",
         f"Budget: €{ytd['ytd_budget_opex']:,.0f}"),
        ("YTD EBITDA",  f"€{ytd['ytd_actual_ebitda']:,.0f}",
         f"Budget: €{ytd['ytd_budget_ebitda']:,.0f}"),
        ("EBITDA Margin",
         f"{ytd['ytd_actual_ebitda']/ytd['ytd_actual_revenue']*100:.1f}%",
         f"Budget: {ytd['ytd_budget_ebitda']/ytd['ytd_budget_revenue']*100:.1f}%"),
    ]
    cols = [2, 4, 6, 8]
    for (label, value, sub), col in zip(kpis, cols):
        ws.merge_cells(start_row=7, start_column=col, end_row=7, end_column=col+1)
        ws.merge_cells(start_row=8, start_column=col, end_row=8, end_column=col+1)
        ws.merge_cells(start_row=9, start_column=col, end_row=9, end_column=col+1)
        ws.cell(7, col, label).font   = Font(name=FONT_MAIN, bold=True, size=10, color=WHITE)
        ws.cell(7, col).fill          = hdr_fill(NAVY)
        ws.cell(7, col).alignment     = Alignment(horizontal="center")
        ws.cell(8, col, value).font   = Font(name=FONT_MAIN, bold=True, size=16, color=NAVY)
        ws.cell(8, col).alignment     = Alignment(horizontal="center")
        ws.cell(9, col, sub).font     = Font(name=FONT_MAIN, size=9, color="4A5568")
        ws.cell(9, col).alignment     = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 2
    for c in range(2, 12):
        ws.column_dimensions[get_column_letter(c)].width = 14


def write_pnl(wb, df_pnl):
    ws = wb.create_sheet("Monthly P&L")
    ws.sheet_view.showGridLines = False

    headers = [
        "Month", "Budget Revenue", "Actual Revenue", "Revenue Variance",
        "Rev Var %", "Budget OpEx", "Actual OpEx", "OpEx Variance",
        "OpEx Var %", "Budget EBITDA", "Actual EBITDA"
    ]
    cols_map = [
        "month", "budget_revenue", "actual_revenue", "revenue_variance",
        "revenue_variance_pct", "total_budget_opex", "total_actual_opex",
        "opex_variance", "opex_variance_pct", "budget_ebitda", "actual_ebitda"
    ]

    # Header row
    ws.append([])
    ws.append([""] + headers)
    for col_idx, h in enumerate(headers, start=2):
        cell = ws.cell(2, col_idx, h)
        cell.font      = Font(name=FONT_MAIN, bold=True, size=10, color=WHITE)
        cell.fill      = hdr_fill(NAVY)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border    = thin_border()

    # Data rows
    for r_idx, row in df_pnl.iterrows():
        row_num = r_idx + 3
        ws.cell(row_num, 1, "")
        ws.cell(row_num, 2, MONTH_NAMES[int(row["month"])]).font = cell_font(bold=True)
        for c_idx, col in enumerate(cols_map[1:], start=3):
            val  = row[col]
            cell = ws.cell(row_num, c_idx, round(float(val), 2))
            cell.border    = thin_border()
            cell.alignment = Alignment(horizontal="right")
            cell.fill      = hdr_fill(WHITE if r_idx % 2 == 0 else LIGHT_BLUE)
            # Colour variance columns
            if col in ("revenue_variance", "opex_variance",
                       "revenue_variance_pct", "opex_variance_pct"):
                color = GREEN if (
                    (col.startswith("revenue") and val >= 0) or
                    (col.startswith("opex")    and val <= 0)
                ) else RED
                cell.font = Font(name=FONT_MAIN, bold=True, color=color)
            if "pct" in col:
                cell.number_format = '0.00"%"'
            elif col != "month":
                cell.number_format = '#,##0.00'

    # Column widths
    widths = [2, 10, 16, 16, 15, 12, 15, 15, 12, 12, 16, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Line chart: Revenue Budget vs Actual
    chart = LineChart()
    chart.title  = "Monthly Revenue: Budget vs Actual"
    chart.y_axis.title = "€"
    chart.x_axis.title = "Month"
    chart.style  = 10
    chart.width  = 20
    chart.height = 12

    months_ref = Reference(ws, min_col=2, min_row=3, max_row=3+len(df_pnl)-1)
    for col_idx, label in [(3, "Budget Revenue"), (4, "Actual Revenue")]:
        data = Reference(ws, min_col=col_idx, min_row=2, max_row=2+len(df_pnl))
        chart.add_data(data, titles_from_data=True)
    chart.set_categories(months_ref)
    ws.add_chart(chart, "B16")


def write_dept_variance(wb, df_dept):
    ws = wb.create_sheet("Dept Variance")
    ws.sheet_view.showGridLines = False

    df_month = df_dept[df_dept["month"] == REPORT_MONTH].copy()

    headers = ["Department", "Budget OpEx", "Actual OpEx",
               "Variance (€)", "Variance %", "Status", "Headcount"]
    ws.append([])
    ws.append([""] + headers)

    for col_idx, h in enumerate(headers, 2):
        cell = ws.cell(2, col_idx, h)
        cell.font      = Font(name=FONT_MAIN, bold=True, size=10, color=WHITE)
        cell.fill      = hdr_fill(NAVY)
        cell.alignment = Alignment(horizontal="center")
        cell.border    = thin_border()

    for r_idx, row in df_month.reset_index(drop=True).iterrows():
        r = r_idx + 3
        bg = WHITE if r_idx % 2 == 0 else LIGHT_BLUE
        status_col = status_color(float(row["variance_pct"]))
        data = [
            row["dept_name"], row["budget_opex"], row["actual_opex"],
            row["variance"], row["variance_pct"], row["status"]
        ]
        for c_idx, val in enumerate(data, 2):
            cell = ws.cell(r, c_idx, val)
            cell.border    = thin_border()
            cell.fill      = hdr_fill(bg)
            cell.alignment = Alignment(horizontal="right" if c_idx > 2 else "left")
            if c_idx == 7:   # Status column
                cell.font  = Font(name=FONT_MAIN, bold=True, color=status_col)
                cell.alignment = Alignment(horizontal="center")
            elif c_idx in (3, 4, 5):
                cell.number_format = '#,##0.00'
            elif c_idx == 6:
                cell.number_format = '0.00"%"'

    ws.column_dimensions["A"].width = 2
    widths = [2, 18, 15, 15, 15, 12, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Bar chart
    chart = BarChart()
    chart.type   = "col"
    chart.title  = f"Department OpEx — Budget vs Actual ({MONTH_NAMES[REPORT_MONTH]})"
    chart.y_axis.title = "€"
    chart.style  = 10
    chart.width  = 20
    chart.height = 12

    n = len(df_month)
    cats = Reference(ws, min_col=2, min_row=3, max_row=2+n)
    for col_idx, label in [(3, "Budget"), (4, "Actual")]:
        data = Reference(ws, min_col=col_idx, min_row=2, max_row=2+n)
        chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "B14")


def write_cost_breakdown(wb, df_cat):
    ws = wb.create_sheet("Cost Breakdown")
    ws.sheet_view.showGridLines = False

    headers = ["Cost Category", "Budget", "Actual", "Variance (€)", "Variance %"]
    ws.append([])
    ws.append([""] + headers)
    for col_idx, h in enumerate(headers, 2):
        cell = ws.cell(2, col_idx, h)
        cell.font      = Font(name=FONT_MAIN, bold=True, size=10, color=WHITE)
        cell.fill      = hdr_fill(NAVY)
        cell.alignment = Alignment(horizontal="center")
        cell.border    = thin_border()

    for r_idx, row in df_cat.reset_index(drop=True).iterrows():
        r = r_idx + 3
        bg = WHITE if r_idx % 2 == 0 else LIGHT_BLUE
        for c_idx, col in enumerate(
            ["cat_name", "budget_amount", "actual_amount", "variance", "variance_pct"], 2
        ):
            cell = ws.cell(r, c_idx, row[col])
            cell.border    = thin_border()
            cell.fill      = hdr_fill(bg)
            cell.alignment = Alignment(horizontal="right" if c_idx > 2 else "left")
            if col == "variance_pct":
                cell.number_format = '0.00"%"'
                v = float(row["variance"])
                cell.font = Font(name=FONT_MAIN, color=RED if v > 0 else GREEN)
            elif col != "cat_name":
                cell.number_format = '#,##0.00'

    ws.column_dimensions["A"].width = 2
    for i, w in enumerate([2, 26, 14, 14, 14, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_alerts(wb, df_alerts):
    ws = wb.create_sheet("⚠ Alerts")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("B2:G2")
    ws["B2"] = f"⚠  OVERSPEND ALERTS — YTD through {MONTH_NAMES[REPORT_MONTH]} {REPORT_YEAR}"
    ws["B2"].font      = Font(name=FONT_MAIN, bold=True, size=13, color=WHITE)
    ws["B2"].fill      = hdr_fill(RED)
    ws["B2"].alignment = Alignment(horizontal="center")

    headers = ["Department", "Cost Category", "YTD Budget",
               "YTD Actual", "YTD Variance", "Variance %"]
    ws.append([])
    ws.append([""] + headers)
    for col_idx, h in enumerate(headers, 2):
        cell = ws.cell(4, col_idx, h)
        cell.font      = Font(name=FONT_MAIN, bold=True, size=10, color=WHITE)
        cell.fill      = hdr_fill(NAVY)
        cell.alignment = Alignment(horizontal="center")
        cell.border    = thin_border()

    for r_idx, row in df_alerts.reset_index(drop=True).iterrows():
        r = r_idx + 5
        bg = WHITE if r_idx % 2 == 0 else "FFF0F0"
        for c_idx, col in enumerate(
            ["dept_name", "cat_name", "ytd_budget", "ytd_actual", "ytd_variance", "variance_pct"], 2
        ):
            cell = ws.cell(r, c_idx, row[col])
            cell.border    = thin_border()
            cell.fill      = hdr_fill(bg)
            cell.alignment = Alignment(horizontal="right" if c_idx > 3 else "left")
            if col == "variance_pct":
                cell.number_format = '0.00"%"'
                cell.font = Font(name=FONT_MAIN, bold=True, color=RED)
            elif col not in ("dept_name", "cat_name"):
                cell.number_format = '#,##0.00'

    ws.column_dimensions["A"].width = 2
    for i, w in enumerate([2, 18, 26, 14, 14, 14, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    if not DB_PATH.exists():
        print(f"❌  Database not found at {DB_PATH}")
        print("    Run sql/setup_database.py first.")
        sys.exit(1)

    print(f"\n🔗  Connecting to database: {DB_PATH}")
    conn = sqlite3.connect(DB_PATH)

    print("📊  Loading SQL views...")
    load_views(conn)

    print("📥  Querying data...")
    df_pnl   = get_monthly_pnl(conn)
    df_dept  = get_dept_variance(conn)
    df_cat   = get_category_breakdown(conn)
    ytd      = get_ytd(conn)
    df_alerts = get_overspend_alerts(conn)
    conn.close()

    print("📝  Building Excel report...")
    wb = openpyxl.Workbook()

    write_cover(wb, ytd)
    write_pnl(wb, df_pnl)
    write_dept_variance(wb, df_dept)
    write_cost_breakdown(wb, df_cat)
    write_alerts(wb, df_alerts)

    wb.save(REPORT_FILE)
    print(f"\n✅  Report saved: {REPORT_FILE}")
    print(f"    Sheets: {[s.title for s in wb.worksheets]}\n")


if __name__ == "__main__":
    main()
