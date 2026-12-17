"""
Budget vs Actual Analysis — Dataset & Excel Workbook Generator
Generates Star-Schema CSV files (for Power BI & Python) and a multi-sheet
formatted Excel workbook with dynamic SUMIFS formulas, conditional formatting,
and native charts.
"""

from __future__ import annotations

import csv
import os
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
EXCEL_DIR = BASE_DIR / "excel"

REGIONS = [
    ("REG-01", "North", "Aarav Sharma"),
    ("REG-02", "South", "Priya Nair"),
    ("REG-03", "East", "Rohan Das"),
    ("REG-04", "West", "Neha Kulkarni"),
    ("REG-05", "Central", "Vikram Rao"),
]

DEPARTMENTS = [
    ("DEPT-01", "Engineering", "R&D & Product", "Cloud & Software", 48000),
    ("DEPT-02", "Sales & Marketing", "Revenue", "Marketing Campaigns", 42000),
    ("DEPT-03", "Operations", "Supply Chain", "Operations & Logistics", 38000),
    ("DEPT-04", "IT Infrastructure", "Technology", "Cloud & Software", 32000),
    ("DEPT-05", "Human Resources", "People", "Payroll & Contractors", 22000),
    ("DEPT-06", "Finance & Admin", "Corporate", "Office & Equipment", 18000),
]

MONTHS = [
    ("2025-01", "Jan", 1, "Q1"),
    ("2025-02", "Feb", 2, "Q1"),
    ("2025-03", "Mar", 3, "Q1"),
    ("2025-04", "Apr", 4, "Q2"),
    ("2025-05", "May", 5, "Q2"),
    ("2025-06", "Jun", 6, "Q2"),
    ("2025-07", "Jul", 7, "Q3"),
    ("2025-08", "Aug", 8, "Q3"),
    ("2025-09", "Sep", 9, "Q3"),
    ("2025-10", "Oct", 10, "Q4"),
    ("2025-11", "Nov", 11, "Q4"),
    ("2025-12", "Dec", 12, "Q4"),
]


def _variance_multiplier(region: str, dept: str, month_num: int, rng: random.Random) -> float:
    """Return realistic actual/budget multiplier with clear analytical patterns."""
    base = 1.0 + rng.uniform(-0.04, 0.03)

    # Deliberate over-budget hotspot 1: West + Sales & Marketing (Q3/Q4 campaign push)
    if region == "West" and dept == "Sales & Marketing":
        base = 1.14 + (0.09 if month_num >= 7 else 0.02) + rng.uniform(-0.02, 0.04)
    # Deliberate over-budget hotspot 2: East + IT Infrastructure (cloud cost creep)
    elif region == "East" and dept == "IT Infrastructure":
        base = 1.12 + (month_num * 0.005) + rng.uniform(-0.02, 0.03)
    # Deliberate over-budget hotspot 3: North + Operations (Q4 logistics peak)
    elif region == "North" and dept == "Operations":
        base = (1.13 if month_num >= 10 else 1.03) + rng.uniform(-0.02, 0.03)
    # Mild overage in West + Engineering (Q2 hiring/tooling)
    elif region == "West" and dept == "Engineering":
        base = 1.06 + rng.uniform(-0.03, 0.03)
    # Disciplined under-budget support functions
    elif dept in ("Finance & Admin", "Human Resources"):
        base = 0.95 + rng.uniform(-0.03, 0.03)

    return base


def generate_star_schema_csvs() -> list[dict]:
    """Generate Dim_Date, Dim_Region, Dim_Department, and Fact_Budget_Actual CSVs."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    rng = random.Random(42)

    # Dim_Date.csv
    with (DATA_DIR / "Dim_Date.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Date_Key", "Month_Name", "Month_Num", "Quarter", "Fiscal_Year"])
        for date_key, m_name, m_num, qtr in MONTHS:
            writer.writerow([date_key, m_name, m_num, qtr, "FY2025"])

    # Dim_Region.csv
    with (DATA_DIR / "Dim_Region.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Region_ID", "Region_Name", "Regional_Director"])
        for row in REGIONS:
            writer.writerow(row)

    # Dim_Department.csv
    with (DATA_DIR / "Dim_Department.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Dept_ID", "Department_Name", "Division", "Primary_Category"])
        for d_id, d_name, div, cat, _ in DEPARTMENTS:
            writer.writerow([d_id, d_name, div, cat])

    # Fact_Budget_Actual.csv
    region_scale = {"North": 1.05, "South": 0.95, "East": 1.00, "West": 1.20, "Central": 0.85}
    fact_rows: list[dict] = []
    txn_counter = 1001

    for date_key, m_name, m_num, qtr in MONTHS:
        seasonal_budget = 1.08 if m_num >= 10 else (1.03 if m_num in (3, 6, 9) else 1.00)
        for reg_id, reg_name, _ in REGIONS:
            for dept_id, dept_name, _, category, base_budget in DEPARTMENTS:
                budget_amt = round(
                    base_budget * region_scale[reg_name] * seasonal_budget * rng.uniform(0.96, 1.04),
                    -1,
                )
                mult = _variance_multiplier(reg_name, dept_name, m_num, rng)
                actual_amt = round(budget_amt * mult, -1)
                variance_amt = actual_amt - budget_amt
                variance_pct = round(variance_amt / budget_amt, 4) if budget_amt else 0.0
                status = (
                    "Over Budget"
                    if variance_pct > 0.05
                    else ("Under Budget" if variance_pct < 0 else "Within Threshold")
                )
                fact_rows.append(
                    {
                        "Transaction_ID": f"TXN-{txn_counter}",
                        "Date_Key": date_key,
                        "Month": m_name,
                        "Quarter": qtr,
                        "Region_ID": reg_id,
                        "Region": reg_name,
                        "Dept_ID": dept_id,
                        "Department": dept_name,
                        "Category": category,
                        "Budget_USD": int(budget_amt),
                        "Actual_USD": int(actual_amt),
                        "Variance_USD": int(variance_amt),
                        "Variance_Pct": variance_pct,
                        "Status": status,
                    }
                )
                txn_counter += 1

    with (DATA_DIR / "Fact_Budget_Actual.csv").open("w", newline="", encoding="utf-8") as f:
        fieldnames = list(fact_rows[0].keys())
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(fact_rows)

    return fact_rows


def build_excel_workbook(fact_rows: list[dict], insights_summary: dict | None = None) -> Path:
    """Create multi-sheet formatted Excel workbook with formulas, conditional formatting, and charts."""
    EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # Palette & Styles
    NAVY = "1B365D"
    BLUE = "2B5C8F"
    LIGHT_BLUE = "E8F0FE"
    SLATE = "F4F6F9"
    BORDER_GRAY = "D0D7DE"
    RED_FILL = PatternFill("solid", fgColor="FDE8E8")
    RED_FONT = Font(name="Calibri", size=10, bold=True, color="9B1C1C")
    GREEN_FILL = PatternFill("solid", fgColor="DEF7EC")
    GREEN_FONT = Font(name="Calibri", size=10, bold=True, color="03543F")
    AMBER_FILL = PatternFill("solid", fgColor="FEF3C7")
    AMBER_FONT = Font(name="Calibri", size=10, bold=True, color="92400E")

    header_fill = PatternFill("solid", fgColor=NAVY)
    subhdr_fill = PatternFill("solid", fgColor=BLUE)
    card_fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    zebra_fill = PatternFill("solid", fgColor=SLATE)

    thin_side = Side(style="thin", color=BORDER_GRAY)
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    title_font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    section_font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    tbl_hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111827")
    kpi_label_font = Font(name="Calibri", size=9, bold=True, color=BLUE)
    kpi_val_font = Font(name="Calibri", size=15, bold=True, color=NAVY)

    CURRENCY_FMT = "$#,##0"
    VAR_CURRENCY_FMT = "+$#,##0;-$#,##0;$0"
    PCT_FMT = "0.0%"

    # ------------------------------------------------------------------
    # SHEET 1: Executive_Dashboard
    # ------------------------------------------------------------------
    ws_dash = wb.active
    ws_dash.title = "Executive_Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False

    # Banner
    ws_dash.merge_cells("B2:L2")
    ws_dash["B2"] = "BUDGET VS ACTUAL ANALYSIS — FY 2025 EXECUTIVE DASHBOARD"
    ws_dash["B2"].font = title_font
    ws_dash["B2"].fill = header_fill
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 30

    ws_dash.merge_cells("B3:L3")
    ws_dash["B3"] = "Dynamic Excel Model powered by SUMIFS, IF Variance Flags, Conditional Formatting & Native Charts"
    ws_dash["B3"].font = subtitle_font
    ws_dash["B3"].fill = subhdr_fill
    ws_dash["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 20

    last_fact_row = len(fact_rows) + 1

    # KPI Cards Row (Rows 5-6)
    kpis = [
        ("B", "C", "TOTAL BUDGET (FY25)", f"=SUM(Transactions_Fact!J2:J{last_fact_row})", CURRENCY_FMT),
        ("D", "E", "TOTAL ACTUAL (FY25)", f"=SUM(Transactions_Fact!K2:K{last_fact_row})", CURRENCY_FMT),
        ("F", "G", "NET VARIANCE ($)", "=D6-B6", VAR_CURRENCY_FMT),
        ("H", "I", "NET VARIANCE (%)", "=IF(B6=0,0,F6/B6)", "+0.0%;-0.0%;0.0%"),
        ("J", "L", "OVER-BUDGET RECORDS (>5%)", f'=COUNTIF(Transactions_Fact!N2:N{last_fact_row},"Over Budget")', "#,##0"),
    ]
    ws_dash.row_dimensions[5].height = 18
    ws_dash.row_dimensions[6].height = 28
    for c1, c2, label, formula, num_fmt in kpis:
        ws_dash.merge_cells(f"{c1}5:{c2}5")
        ws_dash.merge_cells(f"{c1}6:{c2}6")
        ws_dash[f"{c1}5"] = label
        ws_dash[f"{c1}5"].font = kpi_label_font
        ws_dash[f"{c1}5"].fill = card_fill
        ws_dash[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")

        ws_dash[f"{c1}6"] = formula
        ws_dash[f"{c1}6"].font = kpi_val_font
        ws_dash[f"{c1}6"].fill = card_fill
        ws_dash[f"{c1}6"].number_format = num_fmt
        ws_dash[f"{c1}6"].alignment = Alignment(horizontal="center", vertical="center")

        for col_idx in range(ord(c1) - 64, ord(c2) - 64 + 1):
            col_let = get_column_letter(col_idx)
            ws_dash[f"{col_let}5"].border = cell_border
            ws_dash[f"{col_let}6"].border = cell_border

    # Table 1: Department Summary (Rows 8-16, Cols B-G)
    ws_dash["B8"] = "DEPARTMENT-WISE BUDGET VS ACTUAL"
    ws_dash["B8"].font = section_font
    dept_headers = ["Department", "Budget ($)", "Actual ($)", "Variance ($)", "Variance (%)", "Status"]
    for idx, h in enumerate(dept_headers, start=2):
        cell = ws_dash.cell(row=9, column=idx, value=h)
        cell.font = tbl_hdr_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if idx > 2 else "left", vertical="center")
        cell.border = cell_border
    ws_dash.row_dimensions[9].height = 22

    for i, (_, d_name, _, _, _) in enumerate(DEPARTMENTS, start=10):
        ws_dash.cell(row=i, column=2, value=d_name).font = bold_font
        ws_dash.cell(row=i, column=3, value=f'=SUMIFS(Transactions_Fact!$J$2:$J${last_fact_row},Transactions_Fact!$H$2:$H${last_fact_row},B{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=4, value=f'=SUMIFS(Transactions_Fact!$K$2:$K${last_fact_row},Transactions_Fact!$H$2:$H${last_fact_row},B{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=5, value=f"=D{i}-C{i}").number_format = VAR_CURRENCY_FMT
        ws_dash.cell(row=i, column=6, value=f"=IF(C{i}=0,0,E{i}/C{i})").number_format = PCT_FMT
        ws_dash.cell(row=i, column=7, value=f'=IF(F{i}>0.05,"Over Budget",IF(F{i}<0,"Under Budget","On Track"))').alignment = Alignment(horizontal="center")
        for c in range(2, 8):
            cell = ws_dash.cell(row=i, column=c)
            if c > 2:
                cell.font = body_font
            if i % 2 == 1 and c != 7:
                cell.fill = zebra_fill
            cell.border = cell_border

    # Department Totals Row (Row 16)
    ws_dash.cell(row=16, column=2, value="Total").font = bold_font
    ws_dash.cell(row=16, column=3, value="=SUM(C10:C15)").number_format = CURRENCY_FMT
    ws_dash.cell(row=16, column=4, value="=SUM(D10:D15)").number_format = CURRENCY_FMT
    ws_dash.cell(row=16, column=5, value="=D16-C16").number_format = VAR_CURRENCY_FMT
    ws_dash.cell(row=16, column=6, value="=IF(C16=0,0,E16/C16)").number_format = PCT_FMT
    ws_dash.cell(row=16, column=7, value='=IF(F16>0.05,"Over Budget",IF(F16<0,"Under Budget","On Track"))').alignment = Alignment(horizontal="center")
    for c in range(2, 8):
        cell = ws_dash.cell(row=16, column=c)
        cell.font = bold_font
        cell.fill = card_fill
        cell.border = cell_border

    # Table 2: Region Summary (Rows 18-25, Cols B-G)
    ws_dash["B18"] = "REGION-WISE BUDGET VS ACTUAL"
    ws_dash["B18"].font = section_font
    reg_headers = ["Region", "Budget ($)", "Actual ($)", "Variance ($)", "Variance (%)", "Status"]
    for idx, h in enumerate(reg_headers, start=2):
        cell = ws_dash.cell(row=19, column=idx, value=h)
        cell.font = tbl_hdr_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if idx > 2 else "left", vertical="center")
        cell.border = cell_border
    ws_dash.row_dimensions[19].height = 22

    for i, (_, r_name, _) in enumerate(REGIONS, start=20):
        ws_dash.cell(row=i, column=2, value=r_name).font = bold_font
        ws_dash.cell(row=i, column=3, value=f'=SUMIFS(Transactions_Fact!$J$2:$J${last_fact_row},Transactions_Fact!$F$2:$F${last_fact_row},B{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=4, value=f'=SUMIFS(Transactions_Fact!$K$2:$K${last_fact_row},Transactions_Fact!$F$2:$F${last_fact_row},B{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=5, value=f"=D{i}-C{i}").number_format = VAR_CURRENCY_FMT
        ws_dash.cell(row=i, column=6, value=f"=IF(C{i}=0,0,E{i}/C{i})").number_format = PCT_FMT
        ws_dash.cell(row=i, column=7, value=f'=IF(F{i}>0.05,"Over Budget",IF(F{i}<0,"Under Budget","On Track"))').alignment = Alignment(horizontal="center")
        for c in range(2, 8):
            cell = ws_dash.cell(row=i, column=c)
            if c > 2:
                cell.font = body_font
            if i % 2 == 1 and c != 7:
                cell.fill = zebra_fill
            cell.border = cell_border

    ws_dash.cell(row=25, column=2, value="Total").font = bold_font
    ws_dash.cell(row=25, column=3, value="=SUM(C20:C24)").number_format = CURRENCY_FMT
    ws_dash.cell(row=25, column=4, value="=SUM(D20:D24)").number_format = CURRENCY_FMT
    ws_dash.cell(row=25, column=5, value="=D25-C25").number_format = VAR_CURRENCY_FMT
    ws_dash.cell(row=25, column=6, value="=IF(C25=0,0,E25/C25)").number_format = PCT_FMT
    ws_dash.cell(row=25, column=7, value='=IF(F25>0.05,"Over Budget",IF(F25<0,"Under Budget","On Track"))').alignment = Alignment(horizontal="center")
    for c in range(2, 8):
        cell = ws_dash.cell(row=25, column=c)
        cell.font = bold_font
        cell.fill = card_fill
        cell.border = cell_border

    # Table 3: Monthly Trend (Rows 8-21, Cols I-L)
    ws_dash["I8"] = "MONTHLY BURN TREND (FY 2025)"
    ws_dash["I8"].font = section_font
    m_headers = ["Month", "Budget ($)", "Actual ($)", "Variance (%)"]
    for idx, h in enumerate(m_headers, start=9):
        cell = ws_dash.cell(row=9, column=idx, value=h)
        cell.font = tbl_hdr_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if idx > 9 else "left", vertical="center")
        cell.border = cell_border

    for i, (_, m_name, _, _) in enumerate(MONTHS, start=10):
        ws_dash.cell(row=i, column=9, value=m_name).font = bold_font
        ws_dash.cell(row=i, column=10, value=f'=SUMIFS(Transactions_Fact!$J$2:$J${last_fact_row},Transactions_Fact!$C$2:$C${last_fact_row},I{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=11, value=f'=SUMIFS(Transactions_Fact!$K$2:$K${last_fact_row},Transactions_Fact!$C$2:$C${last_fact_row},I{i})').number_format = CURRENCY_FMT
        ws_dash.cell(row=i, column=12, value=f"=IF(J{i}=0,0,(K{i}-J{i})/J{i})").number_format = PCT_FMT
        for c in range(9, 13):
            cell = ws_dash.cell(row=i, column=c)
            if c > 9:
                cell.font = body_font
            if i % 2 == 1:
                cell.fill = zebra_fill
            cell.border = cell_border

    # Conditional Formatting on Status & Variance (%)
    for rng_str in ("G10:G16", "G20:G25"):
        ws_dash.conditional_formatting.add(rng_str, CellIsRule(operator="equal", formula=['"Over Budget"'], fill=RED_FILL, font=RED_FONT))
        ws_dash.conditional_formatting.add(rng_str, CellIsRule(operator="equal", formula=['"Under Budget"'], fill=GREEN_FILL, font=GREEN_FONT))
        ws_dash.conditional_formatting.add(rng_str, CellIsRule(operator="equal", formula=['"On Track"'], fill=AMBER_FILL, font=AMBER_FONT))

    # Chart 1: Department Budget vs Actual
    dept_chart = BarChart()
    dept_chart.type = "col"
    dept_chart.grouping = "clustered"
    dept_chart.title = "Department Budget vs Actual (FY 2025)"
    dept_chart.y_axis.title = "Amount (USD)"
    dept_chart.style = 10
    dept_chart.width = 17
    dept_chart.height = 10
    data_ref = Reference(ws_dash, min_col=3, max_col=4, min_row=9, max_row=15)
    cats_ref = Reference(ws_dash, min_col=2, min_row=10, max_row=15)
    dept_chart.add_data(data_ref, titles_from_data=True)
    dept_chart.set_categories(cats_ref)
    ws_dash.add_chart(dept_chart, "B27")

    # Chart 2: Monthly Trend Line Chart
    trend_chart = LineChart()
    trend_chart.title = "Monthly Budget vs Actual Burn Trend"
    trend_chart.y_axis.title = "Amount (USD)"
    trend_chart.style = 10
    trend_chart.width = 16
    trend_chart.height = 10
    m_data_ref = Reference(ws_dash, min_col=10, max_col=11, min_row=9, max_row=21)
    m_cats_ref = Reference(ws_dash, min_col=9, min_row=10, max_row=21)
    trend_chart.add_data(m_data_ref, titles_from_data=True)
    trend_chart.set_categories(m_cats_ref)
    ws_dash.add_chart(trend_chart, "I23")

    dash_widths = {"A": 3, "B": 22, "C": 14, "D": 14, "E": 14, "F": 13, "G": 15, "H": 4, "I": 12, "J": 14, "K": 14, "L": 14}
    for col_let, w in dash_widths.items():
        ws_dash.column_dimensions[col_let].width = w

    # ------------------------------------------------------------------
    # SHEET 2: Region_Dept_Matrix
    # ------------------------------------------------------------------
    ws_mat = wb.create_sheet("Region_Dept_Matrix")
    ws_mat.views.sheetView[0].showGridLines = True
    ws_mat.merge_cells("B2:H2")
    ws_mat["B2"] = "REGION × DEPARTMENT VARIANCE (%) HEATMAP MATRIX"
    ws_mat["B2"].font = title_font
    ws_mat["B2"].fill = header_fill
    ws_mat["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_mat.row_dimensions[2].height = 28

    ws_mat["B4"] = "Region \\ Department"
    ws_mat["B4"].font = tbl_hdr_font
    ws_mat["B4"].fill = subhdr_fill
    ws_mat["B4"].border = cell_border

    for idx, (_, d_name, _, _, _) in enumerate(DEPARTMENTS, start=3):
        c = ws_mat.cell(row=4, column=idx, value=d_name)
        c.font = tbl_hdr_font
        c.fill = subhdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border

    for r_idx, (_, r_name, _) in enumerate(REGIONS, start=5):
        rc = ws_mat.cell(row=r_idx, column=2, value=r_name)
        rc.font = bold_font
        rc.fill = card_fill
        rc.border = cell_border
        for c_idx in range(3, 9):
            col_let = get_column_letter(c_idx)
            formula = (
                f"=(SUMIFS(Transactions_Fact!$K$2:$K${last_fact_row},Transactions_Fact!$F$2:$F${last_fact_row},$B{r_idx},Transactions_Fact!$H$2:$H${last_fact_row},{col_let}$4)"
                f"-SUMIFS(Transactions_Fact!$J$2:$J${last_fact_row},Transactions_Fact!$F$2:$F${last_fact_row},$B{r_idx},Transactions_Fact!$H$2:$H${last_fact_row},{col_let}$4))"
                f"/SUMIFS(Transactions_Fact!$J$2:$J${last_fact_row},Transactions_Fact!$F$2:$F${last_fact_row},$B{r_idx},Transactions_Fact!$H$2:$H${last_fact_row},{col_let}$4)"
            )
            mc = ws_mat.cell(row=r_idx, column=c_idx, value=formula)
            mc.number_format = "+0.0%;-0.0%;0.0%"
            mc.font = body_font
            mc.alignment = Alignment(horizontal="center")
            mc.border = cell_border

    ws_mat.conditional_formatting.add(
        "C5:H9",
        ColorScaleRule(
            start_type="num", start_value=-0.08, start_color="63BE7B",
            mid_type="num", mid_value=0.02, mid_color="FFEB84",
            end_type="num", end_value=0.18, end_color="F8696B",
        ),
    )
    ws_mat.column_dimensions["A"].width = 3
    ws_mat.column_dimensions["B"].width = 22
    for c_idx in range(3, 9):
        ws_mat.column_dimensions[get_column_letter(c_idx)].width = 18

    # ------------------------------------------------------------------
    # SHEET 3: Transactions_Fact
    # ------------------------------------------------------------------
    ws_fact = wb.create_sheet("Transactions_Fact")
    fact_headers = list(fact_rows[0].keys())
    for c_idx, h in enumerate(fact_headers, start=1):
        cell = ws_fact.cell(row=1, column=c_idx, value=h)
        cell.font = tbl_hdr_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws_fact.row_dimensions[1].height = 22

    for r_idx, row in enumerate(fact_rows, start=2):
        values = [
            row["Transaction_ID"],
            row["Date_Key"],
            row["Month"],
            row["Quarter"],
            row["Region_ID"],
            row["Region"],
            row["Dept_ID"],
            row["Department"],
            row["Category"],
            row["Budget_USD"],
            row["Actual_USD"],
            f"=K{r_idx}-J{r_idx}",
            f"=IF(J{r_idx}=0,0,(K{r_idx}-J{r_idx})/J{r_idx})",
            f'=IF(M{r_idx}>0.05,"Over Budget",IF(M{r_idx}<0,"Under Budget","Within Threshold"))',
        ]
        for c_idx, val in enumerate(values, start=1):
            cell = ws_fact.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            cell.border = cell_border
            if c_idx in (10, 11):
                cell.number_format = CURRENCY_FMT
            elif c_idx == 12:
                cell.number_format = VAR_CURRENCY_FMT
            elif c_idx == 13:
                cell.number_format = PCT_FMT

    ws_fact.freeze_panes = "A2"
    tbl = Table(displayName="FactBudgetActual", ref=f"A1:N{last_fact_row}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws_fact.add_table(tbl)

    fact_widths = [15, 11, 9, 9, 11, 12, 10, 19, 23, 14, 14, 14, 13, 17]
    for idx, w in enumerate(fact_widths, start=1):
        ws_fact.column_dimensions[get_column_letter(idx)].width = w

    # ------------------------------------------------------------------
    # SHEET 4: AI_Insights_Summary
    # ------------------------------------------------------------------
    ws_ai = wb.create_sheet("AI_Insights_Summary")
    ws_ai.views.sheetView[0].showGridLines = False
    ws_ai.merge_cells("B2:G2")
    ws_ai["B2"] = "AI VARIANCE INSIGHTS & COST OPTIMIZATION REPORT"
    ws_ai["B2"].font = title_font
    ws_ai["B2"].fill = header_fill
    ws_ai["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_ai.row_dimensions[2].height = 28

    if insights_summary:
        row_ptr = 4
        sections = [
            ("EXECUTIVE SUMMARY", [insights_summary.get("executive_summary", "")]),
            ("TOP OVER-BUDGET HOTSPOTS (REGION × DEPARTMENT)", insights_summary.get("top_hotspots_text", [])),
            ("STATISTICAL ANOMALIES DETECTED", insights_summary.get("anomalies_text", [])),
            ("AI RECOMMENDED ACTIONS", insights_summary.get("recommendations", [])),
        ]
        for sec_title, lines in sections:
            ws_ai[f"B{row_ptr}"] = sec_title
            ws_ai[f"B{row_ptr}"].font = section_font
            row_ptr += 1
            for line in lines:
                ws_ai.merge_cells(f"B{row_ptr}:G{row_ptr}")
                cell = ws_ai[f"B{row_ptr}"]
                cell.value = f"• {line}" if len(lines) > 1 else line
                cell.font = body_font
                cell.fill = card_fill if len(lines) == 1 else zebra_fill
                cell.alignment = Alignment(wrap_text=True, vertical="center")
                cell.border = cell_border
                ws_ai.row_dimensions[row_ptr].height = 28 if len(line) > 95 else 20
                row_ptr += 1
            row_ptr += 1

    ws_ai.column_dimensions["A"].width = 3
    for col_let in ("B", "C", "D", "E", "F", "G"):
        ws_ai.column_dimensions[col_let].width = 20

    out_path = EXCEL_DIR / "Budget_vs_Actual_Analysis.xlsx"
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    rows = generate_star_schema_csvs()
    xlsx_path = build_excel_workbook(rows)
    print(f"Generated {len(rows)} rows across 4 Star-Schema CSVs and {xlsx_path}")
