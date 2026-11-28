"""Build 3 humane, ready-to-sell Gumroad digital product bundles (XLSX + PDF Guides + 1280x720 Covers)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
GUMROAD_DIR = ROOT / "output" / "gumroad"

THIN_GRAY = Side(border_style="thin", color="E2E8F0")
MED_ACCENT = Side(border_style="medium", color="0F766E")
CELL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)


def style_range_header(ws: Any, row: int, start_col: int, end_col: int, fill_hex: str) -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[row].height = 28


def set_col_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_title_banner(ws: Any, title: str, subtitle: str, end_col: int, bg_hex: str, accent_hex: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name="Calibri", size=18, bold=True, color=accent_hex)
    c1.fill = PatternFill("solid", fgColor=bg_hex)
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name="Calibri", size=10.5, italic=True, color="475569")
    c2.fill = PatternFill("solid", fgColor=bg_hex)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22


def build_stock_tracker(out_dir: Path) -> Path:
    """Product 1: Humane Clinic & Small-Business Stock + Expiry Tracker."""
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # 1. Start Here
    ws_start = wb.active
    ws_start.title = "Start Here"
    ws_start.views.sheetView[0].showGridLines = False
    add_title_banner(
        ws_start,
        "Clinic & Small-Business Stock + Expiry Tracker",
        "A calm, zero-bloat inventory system to stop expiry waste and catch low stock early.",
        6,
        "F0FDFA",
        "0F766E",
    )
    set_col_widths(ws_start, {1: 4, 2: 26, 3: 68, 4: 18, 5: 18, 6: 18})

    steps = [
        ("Step 1 — Customize Lists", "Open the 'Settings & Lists' tab to edit your categories, units, and alert threshold (default: 30 days before expiry)."),
        ("Step 2 — Add Your Items", "Open 'Inventory Master'. Clear the sample rows (columns A to I) and enter your real stock. Do not overwrite formulas in columns J to L."),
        ("Step 3 — Log Daily In & Out", "Use 'Stock Log (In-Out)' whenever supplies arrive or get used. Your Dashboard updates automatically."),
        ("Color Guide", "Soft Green = Healthy • Soft Amber = Low Stock or Expiring Soon • Soft Rose = Expired (action needed)."),
    ]
    for idx, (heading, desc) in enumerate(steps, start=4):
        ws_start.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=6)
        c_h = ws_start.cell(row=idx, column=2, value=heading)
        c_h.font = Font(name="Calibri", size=11, bold=True, color="0F766E")
        c_h.fill = PatternFill("solid", fgColor="ECFDF5")
        c_h.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_h.border = CELL_BORDER

        c_d = ws_start.cell(row=idx, column=3, value=desc)
        c_d.font = Font(name="Calibri", size=10.5, color="1E293B")
        c_d.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for col in range(3, 7):
            ws_start.cell(row=idx, column=col).border = CELL_BORDER
        ws_start.row_dimensions[idx].height = 36

    # 2. Dashboard
    ws_dash = wb.create_sheet("Dashboard")
    ws_dash.views.sheetView[0].showGridLines = False
    add_title_banner(
        ws_dash,
        "Live Inventory & Expiry Dashboard",
        "All totals update automatically from Inventory Master and Settings.",
        7,
        "F0FDFA",
        "0F766E",
    )
    set_col_widths(ws_dash, {1: 3, 2: 24, 3: 20, 4: 4, 5: 24, 6: 20, 7: 18})

    kpis = [
        (4, 2, "Total Active SKUs", "=COUNTA('Inventory Master'!A5:A200)", "0"),
        (4, 5, "Total Stock Value", "=SUM('Inventory Master'!J5:J200)", "$#,##0.00"),
        (6, 2, "Low Stock Alerts", '=COUNTIF(\'Inventory Master\'!L5:L200,"Low Stock")', "0"),
        (6, 5, "Expiring Soon", '=COUNTIF(\'Inventory Master\'!L5:L200,"Expiring Soon")', "0"),
        (8, 2, "Expired Items", '=COUNTIF(\'Inventory Master\'!L5:L200,"Expired")', "0"),
        (8, 5, "Healthy Stock Items", '=COUNTIF(\'Inventory Master\'!L5:L200,"OK")', "0"),
    ]
    for r, c, label, formula, num_fmt in kpis:
        lbl = ws_dash.cell(row=r, column=c, value=label)
        lbl.font = Font(name="Calibri", size=10.5, bold=True, color="475569")
        lbl.fill = PatternFill("solid", fgColor="F8FAFC")
        lbl.border = CELL_BORDER
        lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        val = ws_dash.cell(row=r, column=c + 1, value=formula)
        val.font = Font(name="Calibri", size=14, bold=True, color="0F766E")
        val.fill = PatternFill("solid", fgColor="F0FDFA")
        val.border = CELL_BORDER
        val.number_format = num_fmt
        val.alignment = Alignment(horizontal="right", vertical="center")
        ws_dash.row_dimensions[r].height = 28

    # Category summary table for chart
    ws_dash.cell(row=11, column=2, value="Category Breakdown").font = Font(name="Calibri", size=12, bold=True, color="0F766E")
    ws_dash.cell(row=12, column=2, value="Category")
    ws_dash.cell(row=12, column=3, value="Stock Value")
    ws_dash.cell(row=12, column=4, value="Units")
    style_range_header(ws_dash, 12, 2, 4, "0F766E")

    categories = ["Vaccines & Cold Chain", "Consumables", "Medications", "Lab Supplies", "Office & General"]
    for idx, cat in enumerate(categories, start=13):
        c_cat = ws_dash.cell(row=idx, column=2, value=cat)
        c_cat.border = CELL_BORDER
        c_val = ws_dash.cell(row=idx, column=3, value=f'=SUMIF(\'Inventory Master\'!C5:C200,B{idx},\'Inventory Master\'!J5:J200)')
        c_val.number_format = "$#,##0.00"
        c_val.border = CELL_BORDER
        c_qty = ws_dash.cell(row=idx, column=4, value=f'=SUMIF(\'Inventory Master\'!C5:C200,B{idx},\'Inventory Master\'!F5:F200)')
        c_qty.number_format = "#,##0"
        c_qty.border = CELL_BORDER

    chart = BarChart()
    chart.title = "Inventory Value by Category"
    chart.y_axis.title = "Value"
    data_ref = Reference(ws_dash, min_col=3, min_row=12, max_row=17)
    cats_ref = Reference(ws_dash, min_col=2, min_row=13, max_row=17)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend = None
    chart.width = 14
    chart.height = 8
    ws_dash.add_chart(chart, "E11")

    # 3. Inventory Master
    ws_inv = wb.create_sheet("Inventory Master")
    add_title_banner(
        ws_inv,
        "Inventory Master",
        "Columns A–I are editable inputs. Columns J–L calculate automatically.",
        12,
        "F0FDFA",
        "0F766E",
    )
    headers = [
        "SKU / Code",
        "Item Name",
        "Category",
        "Unit",
        "Batch / Lot",
        "Current Qty",
        "Reorder Level",
        "Unit Cost",
        "Expiry Date",
        "Total Value",
        "Days Left",
        "Status",
    ]
    for idx, h in enumerate(headers, start=1):
        ws_inv.cell(row=4, column=idx, value=h)
    style_range_header(ws_inv, 4, 1, 12, "0F766E")
    set_col_widths(ws_inv, {1: 12, 2: 26, 3: 22, 4: 12, 5: 14, 6: 12, 7: 13, 8: 12, 9: 14, 10: 14, 11: 12, 12: 15})
    ws_inv.freeze_panes = "A5"

    today = dt.date(2026, 11, 28)
    samples = [
        ("MED-101", "Measles Vaccine (10-dose vial)", "Vaccines & Cold Chain", "Vials", "LOT-26A", 140, 50, 4.50, today + dt.timedelta(days=120)),
        ("MED-102", "AD Syringes 0.5 ml", "Consumables", "Boxes", "SYR-882", 18, 25, 12.00, today + dt.timedelta(days=340)),
        ("MED-103", "Paracetamol 500mg", "Medications", "Packs", "PCM-411", 65, 20, 2.25, today + dt.timedelta(days=18)),
        ("LAB-201", "Rapid Antigen Test Kit", "Lab Supplies", "Kits", "LAB-09B", 12, 10, 8.75, today - dt.timedelta(days=5)),
        ("CON-301", "Nitrile Exam Gloves (M)", "Consumables", "Boxes", "GLV-550", 42, 15, 6.40, today + dt.timedelta(days=420)),
        ("VAC-104", "Cold-Chain Ice Packs", "Vaccines & Cold Chain", "Units", "ICE-019", 30, 12, 3.10, today + dt.timedelta(days=700)),
    ]
    for offset, row_vals in enumerate(samples):
        r = 5 + offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_inv.cell(row=r, column=c_idx, value=val)
            cell.border = CELL_BORDER
            cell.font = Font(name="Calibri", size=10.5)
            if c_idx == 8:
                cell.number_format = "$#,##0.00"
            elif c_idx == 9:
                cell.number_format = "yyyy-mm-dd"
        c_val = ws_inv.cell(row=r, column=10, value=f'=IF(F{r}="","",F{r}*H{r})')
        c_val.number_format = "$#,##0.00"
        c_val.border = CELL_BORDER
        c_days = ws_inv.cell(row=r, column=11, value=f'=IF(I{r}="","",I{r}-TODAY())')
        c_days.number_format = "0"
        c_days.border = CELL_BORDER
        c_stat = ws_inv.cell(
            row=r,
            column=12,
            value=f'=IF(A{r}="","",IF(AND(K{r}<>"",K{r}<0),"Expired",IF(AND(K{r}<>"",K{r}<=\'Settings & Lists\'!$B$4),"Expiring Soon",IF(F{r}<=G{r},"Low Stock","OK"))))',
        )
        c_stat.border = CELL_BORDER
        c_stat.alignment = Alignment(horizontal="center")

    # Pre-populate formulas down to row 100 cleanly
    for r in range(5 + len(samples), 101):
        for c_idx in range(1, 10):
            ws_inv.cell(row=r, column=c_idx).border = CELL_BORDER
        c_val = ws_inv.cell(row=r, column=10, value=f'=IF(F{r}="","",F{r}*H{r})')
        c_val.number_format = "$#,##0.00"
        c_val.border = CELL_BORDER
        c_days = ws_inv.cell(row=r, column=11, value=f'=IF(I{r}="","",I{r}-TODAY())')
        c_days.number_format = "0"
        c_days.border = CELL_BORDER
        c_stat = ws_inv.cell(
            row=r,
            column=12,
            value=f'=IF(A{r}="","",IF(AND(K{r}<>"",K{r}<0),"Expired",IF(AND(K{r}<>"",K{r}<=\'Settings & Lists\'!$B$4),"Expiring Soon",IF(F{r}<=G{r},"Low Stock","OK"))))',
        )
        c_stat.border = CELL_BORDER
        c_stat.alignment = Alignment(horizontal="center")

    # Conditional formatting (soft humane pastels)
    ws_inv.conditional_formatting.add("L5:L100", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="DCFCE7"), font=Font(color="166534", bold=True)))
    ws_inv.conditional_formatting.add("L5:L100", CellIsRule(operator="equal", formula=['"Low Stock"'], fill=PatternFill("solid", fgColor="FEF3C7"), font=Font(color="92400E", bold=True)))
    ws_inv.conditional_formatting.add("L5:L100", CellIsRule(operator="equal", formula=['"Expiring Soon"'], fill=PatternFill("solid", fgColor="FEF3C7"), font=Font(color="92400E", bold=True)))
    ws_inv.conditional_formatting.add("L5:L100", CellIsRule(operator="equal", formula=['"Expired"'], fill=PatternFill("solid", fgColor="FEE2E2"), font=Font(color="991B1B", bold=True)))

    # 4. Stock Log
    ws_log = wb.create_sheet("Stock Log (In-Out)")
    add_title_banner(ws_log, "Daily Stock Movement Log", "Keep a clean audit trail of deliveries, usage, and adjustments.", 6, "F0FDFA", "0F766E")
    log_headers = ["Date", "SKU / Code", "Item Name", "Movement Type", "Quantity", "Notes"]
    for idx, h in enumerate(log_headers, start=1):
        ws_log.cell(row=4, column=idx, value=h)
    style_range_header(ws_log, 4, 1, 6, "0F766E")
    set_col_widths(ws_log, {1: 14, 2: 14, 3: 28, 4: 18, 5: 12, 6: 34})
    ws_log.freeze_panes = "A5"
    dv_move = DataValidation(type="list", formula1='"Stock In,Dispensed / Used,Damaged / Expired,Adjustment"', allow_blank=True)
    ws_log.add_data_validation(dv_move)
    dv_move.add("D5:D200")
    ws_log.append([today - dt.timedelta(days=2), "MED-101", "Measles Vaccine (10-dose vial)", "Stock In", 150, "Regional cold-chain delivery"])
    ws_log.append([today - dt.timedelta(days=1), "MED-101", "Measles Vaccine (10-dose vial)", "Dispensed / Used", 10, "Morning clinic session"])

    # 5. Settings & Lists
    ws_set = wb.create_sheet("Settings & Lists")
    add_title_banner(ws_set, "Settings & Editable Dropdowns", "Change alert days or dropdown options here anytime.", 4, "F0FDFA", "0F766E")
    ws_set.cell(row=4, column=1, value="Expiry Alert Window (Days)").font = Font(bold=True)
    ws_set.cell(row=4, column=2, value=30).border = CELL_BORDER
    ws_set.cell(row=6, column=1, value="Categories").font = Font(bold=True, color="0F766E")
    ws_set.cell(row=6, column=2, value="Units").font = Font(bold=True, color="0F766E")
    units = ["Vials", "Boxes", "Packs", "Kits", "Units", "Bottles"]
    for i, cat in enumerate(categories, start=7):
        ws_set.cell(row=i, column=1, value=cat).border = CELL_BORDER
    for i, u in enumerate(units, start=7):
        ws_set.cell(row=i, column=2, value=u).border = CELL_BORDER
    set_col_widths(ws_set, {1: 28, 2: 20, 3: 20, 4: 20})

    dv_cat = DataValidation(type="list", formula1="='Settings & Lists'!$A$7:$A$20", allow_blank=True)
    dv_unit = DataValidation(type="list", formula1="='Settings & Lists'!$B$7:$B$20", allow_blank=True)
    ws_inv.add_data_validation(dv_cat)
    ws_inv.add_data_validation(dv_unit)
    dv_cat.add("C5:C100")
    dv_unit.add("D5:D100")

    xlsx_path = out_dir / "Humane_Stock_Expiry_Tracker.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path


def build_hr_hub(out_dir: Path) -> Path:
    """Product 2: Calm HR & Small Team Operations Hub."""
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws_start = wb.active
    ws_start.title = "Start Here"
    ws_start.views.sheetView[0].showGridLines = False
    add_title_banner(ws_start, "Calm HR & Small Team Operations Hub", "Manage staff directory, daily attendance, leave balances, and monthly pay in one gentle workbook.", 5, "EFF6FF", "1E3A5F")
    set_col_widths(ws_start, {1: 4, 2: 26, 3: 64, 4: 18, 5: 18})

    rows = [
        ("1. Employee Directory", "Add your team members, hourly/daily rates, and annual leave allowances."),
        ("2. Attendance & Hours", "Record daily presence, remote days, paid/sick leave, and hours worked using clean dropdowns."),
        ("3. Payroll Summary", "Automatically totals regular pay, overtime, and net pay per employee from Attendance."),
        ("4. Team Dashboard", "Gives managers an instant headcount, leave usage, and monthly payroll overview."),
    ]
    for idx, (h, d) in enumerate(rows, start=4):
        ws_start.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=5)
        ch = ws_start.cell(row=idx, column=2, value=h)
        ch.font = Font(bold=True, color="1E3A5F")
        ch.fill = PatternFill("solid", fgColor="DBEAFE")
        ch.border = CELL_BORDER
        cd = ws_start.cell(row=idx, column=3, value=d)
        cd.alignment = Alignment(wrap_text=True, vertical="center")
        for c in range(3, 6):
            ws_start.cell(row=idx, column=c).border = CELL_BORDER
        ws_start.row_dimensions[idx].height = 34

    # Dashboard
    ws_dash = wb.create_sheet("Team Dashboard")
    ws_dash.views.sheetView[0].showGridLines = False
    add_title_banner(ws_dash, "Team Operations Dashboard", "Live metrics from Employee Directory and Payroll Summary.", 6, "EFF6FF", "1E3A5F")
    set_col_widths(ws_dash, {1: 3, 2: 24, 3: 18, 4: 4, 5: 24, 6: 18})

    hr_kpis = [
        (4, 2, "Active Team Members", '=COUNTIF(\'Employee Directory\'!E5:E100,"Active")', "0"),
        (4, 5, "Monthly Payroll Total", "=SUM('Monthly Payroll Summary'!F5:F100)", "$#,##0.00"),
        (6, 2, "Total Hours Logged", "=SUM('Attendance Log'!F5:F500)", "#,##0.0"),
        (6, 5, "Overtime Hours Logged", "=SUM('Attendance Log'!G5:G500)", "#,##0.0"),
        (8, 2, "Paid Leave Days Taken", '=COUNTIF(\'Attendance Log\'!E5:E500,"Paid Leave")', "0"),
        (8, 5, "Sick Leave Days Taken", '=COUNTIF(\'Attendance Log\'!E5:E500,"Sick Leave")', "0"),
    ]
    for r, c, lbl_txt, fml, fmt in hr_kpis:
        lc = ws_dash.cell(row=r, column=c, value=lbl_txt)
        lc.font = Font(bold=True, color="475569")
        lc.fill = PatternFill("solid", fgColor="F8FAFC")
        lc.border = CELL_BORDER
        vc = ws_dash.cell(row=r, column=c + 1, value=fml)
        vc.font = Font(size=13, bold=True, color="1E3A5F")
        vc.fill = PatternFill("solid", fgColor="EFF6FF")
        vc.number_format = fmt
        vc.border = CELL_BORDER
        ws_dash.row_dimensions[r].height = 28

    # Directory
    ws_dir = wb.create_sheet("Employee Directory")
    add_title_banner(ws_dir, "Employee Directory", "Maintain staff profiles, hourly rates, and annual leave days.", 9, "EFF6FF", "1E3A5F")
    dir_headers = ["Emp ID", "Full Name", "Role", "Department", "Status", "Hourly Rate", "Leave Quota", "Leave Used", "Leave Left"]
    for idx, h in enumerate(dir_headers, start=1):
        ws_dir.cell(row=4, column=idx, value=h)
    style_range_header(ws_dir, 4, 1, 9, "1E3A5F")
    set_col_widths(ws_dir, {1: 11, 2: 22, 3: 20, 4: 16, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12})
    ws_dir.freeze_panes = "A5"

    staff = [
        ("EMP-01", "Nadia Hassan", "Clinic Coordinator", "Operations", "Active", 18.00, 21),
        ("EMP-02", "Omar Adel", "Data Clerk", "Analytics", "Active", 15.50, 21),
        ("EMP-03", "Sara Mahmoud", "Field Specialist", "Health Ops", "Active", 17.00, 21),
        ("EMP-04", "Karim Youssef", "Support Associate", "Admin", "Active", 14.00, 18),
    ]
    for offset, row_vals in enumerate(staff):
        r = 5 + offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_dir.cell(row=r, column=c_idx, value=val)
            cell.border = CELL_BORDER
            if c_idx == 6:
                cell.number_format = "$#,##0.00"
        used = ws_dir.cell(row=r, column=8, value=f'=COUNTIFS(\'Attendance Log\'!$B$5:$B$500,A{r},\'Attendance Log\'!$E$5:$E$500,"Paid Leave")')
        used.border = CELL_BORDER
        left = ws_dir.cell(row=r, column=9, value=f'=IF(A{r}="","",G{r}-H{r})')
        left.border = CELL_BORDER

    # Attendance Log
    ws_att = wb.create_sheet("Attendance Log")
    add_title_banner(ws_att, "Attendance & Hours Log", "Log shifts and leave days. Pay rolls up automatically.", 8, "EFF6FF", "1E3A5F")
    att_headers = ["Date", "Emp ID", "Employee Name", "Department", "Attendance Status", "Regular Hours", "Overtime Hours", "Notes"]
    for idx, h in enumerate(att_headers, start=1):
        ws_att.cell(row=4, column=idx, value=h)
    style_range_header(ws_att, 4, 1, 8, "1E3A5F")
    set_col_widths(ws_att, {1: 13, 2: 11, 3: 22, 4: 15, 5: 18, 6: 14, 7: 15, 8: 26})
    ws_att.freeze_panes = "A5"

    dv_status = DataValidation(type="list", formula1='"Present,Remote,Paid Leave,Sick Leave,Unpaid,Off"', allow_blank=True)
    ws_att.add_data_validation(dv_status)
    dv_status.add("E5:E500")

    base_date = dt.date(2026, 11, 24)
    att_rows = [
        (base_date, "EMP-01", "Present", 8, 1, "Monthly report review"),
        (base_date, "EMP-02", "Remote", 8, 0, "Excel cleanup"),
        (base_date + dt.timedelta(days=1), "EMP-03", "Present", 8, 2, "Field inspection"),
        (base_date + dt.timedelta(days=1), "EMP-04", "Paid Leave", 0, 0, "Approved annual leave"),
    ]
    for offset, (d, eid, st, hrs, ot, note) in enumerate(att_rows):
        r = 5 + offset
        c1 = ws_att.cell(row=r, column=1, value=d)
        c1.number_format = "yyyy-mm-dd"
        c1.border = CELL_BORDER
        ws_att.cell(row=r, column=2, value=eid).border = CELL_BORDER
        ws_att.cell(row=r, column=3, value=f'=IF(B{r}="","",IFERROR(INDEX(\'Employee Directory\'!$B$5:$B$100,MATCH(B{r},\'Employee Directory\'!$A$5:$A$100,0)),""))').border = CELL_BORDER
        ws_att.cell(row=r, column=4, value=f'=IF(B{r}="","",IFERROR(INDEX(\'Employee Directory\'!$D$5:$D$100,MATCH(B{r},\'Employee Directory\'!$A$5:$A$100,0)),""))').border = CELL_BORDER
        ws_att.cell(row=r, column=5, value=st).border = CELL_BORDER
        ws_att.cell(row=r, column=6, value=hrs).border = CELL_BORDER
        ws_att.cell(row=r, column=7, value=ot).border = CELL_BORDER
        ws_att.cell(row=r, column=8, value=note).border = CELL_BORDER

    # Payroll Summary
    ws_pay = wb.create_sheet("Monthly Payroll Summary")
    add_title_banner(ws_pay, "Monthly Payroll Summary", "Pulls hours and hourly rates automatically (Overtime calculated at 1.5x).", 6, "EFF6FF", "1E3A5F")
    pay_headers = ["Emp ID", "Employee Name", "Regular Hours", "Overtime Hours", "Hourly Rate", "Total Pay"]
    for idx, h in enumerate(pay_headers, start=1):
        ws_pay.cell(row=4, column=idx, value=h)
    style_range_header(ws_pay, 4, 1, 6, "1E3A5F")
    set_col_widths(ws_pay, {1: 12, 2: 24, 3: 15, 4: 16, 5: 14, 6: 16})
    for idx in range(len(staff)):
        r = 5 + idx
        ws_pay.cell(row=r, column=1, value=f"='Employee Directory'!A{r}").border = CELL_BORDER
        ws_pay.cell(row=r, column=2, value=f"='Employee Directory'!B{r}").border = CELL_BORDER
        ws_pay.cell(row=r, column=3, value=f"=SUMIF('Attendance Log'!$B$5:$B$500,A{r},'Attendance Log'!$F$5:$F$500)").border = CELL_BORDER
        ws_pay.cell(row=r, column=4, value=f"=SUMIF('Attendance Log'!$B$5:$B$500,A{r},'Attendance Log'!$G$5:$G$500)").border = CELL_BORDER
        cr = ws_pay.cell(row=r, column=5, value=f"='Employee Directory'!F{r}")
        cr.number_format = "$#,##0.00"
        cr.border = CELL_BORDER
        ct = ws_pay.cell(row=r, column=6, value=f'=IF(A{r}="","",(C{r}*E{r})+(D{r}*E{r}*1.5))')
        ct.number_format = "$#,##0.00"
        ct.border = CELL_BORDER

    xlsx_path = out_dir / "Calm_HR_Team_Operations_Hub.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path


def build_gentle_planner(out_dir: Path) -> Path:
    """Product 3: Gentle Weekly Focus & Habit OS (Low-Guilt Productivity)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws_welcome = wb.active
    ws_welcome.title = "Welcome"
    ws_welcome.views.sheetView[0].showGridLines = False
    add_title_banner(ws_welcome, "Gentle Weekly Focus & Habit OS", "Progress over perfection: plan your real energy, track gentle habits, and log books you love.", 5, "EEF2FF", "4338CA")
    set_col_widths(ws_welcome, {1: 4, 2: 24, 3: 64, 4: 18, 5: 18})

    notes = [
        ("How This Feels Different", "No 25-item daily guilt lists. Each day focuses on 1 Must-Do and space for rest."),
        ("Weekly Focus Tab", "Pick your Top 3 priorities for the week, rate your daily energy, and capture one small win each evening."),
        ("Habit Rhythm Tab", "Mark habits as Done, Rest, or Skip—only 'Done' counts toward completion, while 'Rest' protects you from burnout."),
        ("Reading & Learning Log", "Track books, courses, or language study pages so you never lose your place."),
    ]
    for idx, (h, d) in enumerate(notes, start=4):
        ws_welcome.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=5)
        ch = ws_welcome.cell(row=idx, column=2, value=h)
        ch.font = Font(bold=True, color="4338CA")
        ch.fill = PatternFill("solid", fgColor="E0E7FF")
        ch.border = CELL_BORDER
        cd = ws_welcome.cell(row=idx, column=3, value=d)
        cd.alignment = Alignment(wrap_text=True, vertical="center")
        for c in range(3, 6):
            ws_welcome.cell(row=idx, column=c).border = CELL_BORDER
        ws_welcome.row_dimensions[idx].height = 34

    # Weekly Focus
    ws_week = wb.create_sheet("Weekly Focus")
    add_title_banner(ws_week, "Weekly Focus & Energy Planner", "Pick 3 meaningful outcomes for this week—and celebrate small daily wins.", 6, "EEF2FF", "4338CA")
    ws_week.cell(row=4, column=1, value="Top 3 Priorities This Week").font = Font(bold=True, color="4338CA")
    ws_week.cell(row=5, column=1, value="1. Finish portfolio & Gumroad starter pack")
    ws_week.cell(row=6, column=1, value="2. 30 min daily German reading practice")
    ws_week.cell(row=7, column=1, value="3. Take one offline evening walk without screens")

    w_headers = ["Day", "Energy (1-5)", "One Must-Do", "Nice If Energy Allows", "Status", "Small Win of the Day"]
    for idx, h in enumerate(w_headers, start=1):
        ws_week.cell(row=9, column=idx, value=h)
    style_range_header(ws_week, 9, 1, 6, "4338CA")
    set_col_widths(ws_week, {1: 14, 2: 14, 3: 30, 4: 28, 5: 14, 6: 32})

    days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    dv_wstat = DataValidation(type="list", formula1='"Planned,In Progress,Done,Rest Day"', allow_blank=True)
    ws_week.add_data_validation(dv_wstat)
    dv_wstat.add("E10:E16")
    for idx, d in enumerate(days, start=10):
        ws_week.cell(row=idx, column=1, value=d).border = CELL_BORDER
        ws_week.cell(row=idx, column=2, value=4 if idx < 15 else 3).border = CELL_BORDER
        ws_week.cell(row=idx, column=3, value="Focus session (45 min)" if idx < 15 else "Rest & recharge").border = CELL_BORDER
        ws_week.cell(row=idx, column=4, value="Light inbox tidy" if idx < 15 else "Read 10 pages").border = CELL_BORDER
        ws_week.cell(row=idx, column=5, value="Done" if idx < 13 else "Planned").border = CELL_BORDER
        ws_week.cell(row=idx, column=6, value="Kept scope calm and finished on time" if idx < 13 else "").border = CELL_BORDER

    ws_week.cell(row=18, column=1, value="Weekly Completion").font = Font(bold=True, color="4338CA")
    c_comp = ws_week.cell(row=18, column=2, value='=COUNTIF(E10:E16,"Done")/COUNTA(A10:A16)')
    c_comp.number_format = "0%"
    c_comp.font = Font(bold=True, size=12, color="4338CA")

    # Habit Rhythm
    ws_hab = wb.create_sheet("Habit Rhythm")
    add_title_banner(ws_hab, "Gentle Habit Rhythm", "Track up to 8 habits without burnout. Use Done, Rest, or Skip.", 10, "EEF2FF", "4338CA")
    h_headers = ["Habit", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun", "Done Count", "Consistency %"]
    for idx, h in enumerate(h_headers, start=1):
        ws_hab.cell(row=4, column=idx, value=h)
    style_range_header(ws_hab, 4, 1, 10, "4338CA")
    set_col_widths(ws_hab, {1: 28, 2: 9, 3: 9, 4: 9, 5: 9, 6: 9, 7: 9, 8: 9, 9: 13, 10: 15})
    dv_hab = DataValidation(type="list", formula1='"Done,Rest,Skip"', allow_blank=True)
    ws_hab.add_data_validation(dv_hab)
    dv_hab.add("B5:H12")

    habits = [
        ("Morning water & stretch", ["Done", "Done", "Done", "Rest", "Done", "Done", "Rest"]),
        ("20 min language reading", ["Done", "Done", "Skip", "Done", "Done", "Rest", "Done"]),
        ("Deep focus block (45m)", ["Done", "Done", "Done", "Done", "Skip", "Rest", "Rest"]),
        ("Evening screen wind-down", ["Done", "Rest", "Done", "Done", "Done", "Done", "Done"]),
    ]
    for offset, (name, states) in enumerate(habits):
        r = 5 + offset
        ws_hab.cell(row=r, column=1, value=name).border = CELL_BORDER
        for d_i, st in enumerate(states, start=2):
            c = ws_hab.cell(row=r, column=d_i, value=st)
            c.border = CELL_BORDER
            c.alignment = Alignment(horizontal="center")
        c_cnt = ws_hab.cell(row=r, column=9, value=f'=COUNTIF(B{r}:H{r},"Done")')
        c_cnt.border = CELL_BORDER
        c_cnt.alignment = Alignment(horizontal="center")
        c_pct = ws_hab.cell(row=r, column=10, value=f"=I{r}/7")
        c_pct.number_format = "0%"
        c_pct.border = CELL_BORDER
        c_pct.alignment = Alignment(horizontal="center")

    ws_hab.conditional_formatting.add("B5:H12", CellIsRule(operator="equal", formula=['"Done"'], fill=PatternFill("solid", fgColor="DCFCE7"), font=Font(color="166534", bold=True)))
    ws_hab.conditional_formatting.add("B5:H12", CellIsRule(operator="equal", formula=['"Rest"'], fill=PatternFill("solid", fgColor="E0E7FF"), font=Font(color="3730A3", bold=True)))

    # Reading & Learning Log
    ws_read = wb.create_sheet("Reading & Learning Log")
    add_title_banner(ws_read, "Reading & Learning Log", "Keep your place across books, courses, and notes.", 5, "EEF2FF", "4338CA")
    r_headers = ["Title", "Category", "Current Page / Module", "Status", "Favorite Takeaway"]
    for idx, h in enumerate(r_headers, start=1):
        ws_read.cell(row=4, column=idx, value=h)
    style_range_header(ws_read, 4, 1, 5, "4338CA")
    set_col_widths(ws_read, {1: 30, 2: 18, 3: 22, 4: 15, 5: 38})
    ws_read.append(["150 German Short Stories", "Language Study", "Story 42 / 150", "In Progress", "Short daily reading beats marathon cramming"])
    ws_read.append(["Cisco Intro to Cybersecurity", "Certification", "Completed", "Finished", "Strong foundation on threat hygiene"])

    xlsx_path = out_dir / "Gentle_Weekly_Focus_OS.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path


def render_pdf_and_cover(page: Any, out_dir: Path, title: str, subtitle: str, badge: str, accent: str, tint: str, guide_points: list[tuple[str, str]], cover_name: str, pdf_name: str) -> None:
    """Render a 1280x720 Gumroad Cover PNG and a warm printable Quick-Start PDF via Chromium."""
    cover_html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  body {{
    margin: 0; width: 1280px; height: 720px; overflow: hidden;
    font-family: 'Segoe UI', system-ui, sans-serif;
    background: linear-gradient(135deg, {tint} 0%, #ffffff 55%, {tint} 100%);
    display: flex; align-items: center; justify-content: center; padding: 56px; box-sizing: border-box;
  }}
  .card {{
    width: 100%; height: 100%; background: rgba(255,255,255,0.92);
    border: 3px solid {accent}; border-radius: 28px; padding: 52px 60px; box-sizing: border-box;
    display: flex; flex-direction: column; justify-content: space-between;
    box-shadow: 0 24px 60px rgba(15,23,42,0.12);
  }}
  .badge {{
    display: inline-block; background: {accent}; color: #fff; font-weight: 700;
    font-size: 22px; padding: 10px 24px; border-radius: 999px; letter-spacing: 0.04em;
  }}
  h1 {{ font-size: 56px; line-height: 1.12; color: #0f172a; margin: 22px 0 16px; }}
  p {{ font-size: 27px; line-height: 1.45; color: #475569; margin: 0; max-width: 960px; }}
  .footer {{
    display: flex; justify-content: space-between; align-items: center;
    border-top: 2px solid #e2e8f0; padding-top: 24px; font-size: 22px; color: #334155; font-weight: 600;
  }}
</style></head>
<body>
  <div class="card">
    <div>
      <span class="badge">{badge}</span>
      <h1>{title}</h1>
      <p>{subtitle}</p>
    </div>
    <div class="footer">
      <span>Excel (.xlsx) + Printable Quick-Start PDF • Instant Download</span>
      <span>Crafted by Wael Sayed</span>
    </div>
  </div>
</body></html>"""
    page.set_viewport_size({"width": 1280, "height": 720})
    page.set_content(cover_html, wait_until="load")
    page.screenshot(path=str(out_dir / cover_name))

    points_html = "".join(
        f'<div class="step"><h3>{h}</h3><p>{d}</p></div>' for h, d in guide_points
    )
    pdf_html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  @page {{ size: A4; margin: 16mm; }}
  body {{ font-family: 'Segoe UI', Arial, sans-serif; color: #1e293b; line-height: 1.55; margin: 0; }}
  .hero {{ background: {tint}; border-left: 5px solid {accent}; padding: 18px 22px; border-radius: 8px; margin-bottom: 18px; }}
  h1 {{ margin: 0 0 6px; color: {accent}; font-size: 22pt; }}
  .sub {{ margin: 0; color: #475569; font-size: 10.5pt; }}
  .step {{ border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px 16px; margin-bottom: 12px; }}
  .step h3 {{ margin: 0 0 4px; color: {accent}; font-size: 11.5pt; }}
  .step p {{ margin: 0; font-size: 10pt; }}
  .note {{ margin-top: 18px; font-size: 9.5pt; color: #475569; border-top: 1px solid #e2e8f0; padding-top: 10px; }}
</style></head>
<body>
  <div class="hero">
    <h1>{title}</h1>
    <p class="sub">{subtitle}</p>
  </div>
  {points_html}
  <p class="note"><strong>Support &amp; More Tools:</strong> Crafted with care by Wael Sayed • Waelsayed022@gmail.com • https://wael-sayed-portfolio.vercel.app</p>
</body></html>"""
    page.set_content(pdf_html, wait_until="load")
    page.pdf(path=str(out_dir / pdf_name), format="A4", print_background=True)


def main() -> None:
    GUMROAD_DIR.mkdir(parents=True, exist_ok=True)
    p1_dir = GUMROAD_DIR / "01_Stock_And_Expiry_Tracker"
    p2_dir = GUMROAD_DIR / "02_Calm_HR_Team_Hub"
    p3_dir = GUMROAD_DIR / "03_Gentle_Life_Focus_Planner"

    build_stock_tracker(p1_dir)
    build_hr_hub(p2_dir)
    build_gentle_planner(p3_dir)

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()

        render_pdf_and_cover(
            page,
            p1_dir,
            "Clinic & Small-Business Stock + Expiry Tracker",
            "Stop losing money to expired inventory or surprise shortages. A calm, ready-to-use Excel dashboard built from real healthcare field experience.",
            "EXCEL SYSTEM • ZERO SUBSCRIPTION",
            "#0F766E",
            "#F0FDFA",
            [
                ("1. Customize Your Lists", "Open 'Settings & Lists' to set your own categories, units, and how many days early you want expiry warnings (default 30 days)."),
                ("2. Enter Your Real Stock", "Replace the sample items in 'Inventory Master' (columns A–I). Total Value, Days Left, and Status alerts update automatically."),
                ("3. Spot Alerts at a Glance", "Check the Dashboard anytime for Low Stock, Expiring Soon, and Expired counts—plus a clean category breakdown chart."),
            ],
            "cover_stock_tracker.png",
            "Humane_Stock_Expiry_QuickStart.pdf",
        )

        render_pdf_and_cover(
            page,
            p2_dir,
            "Calm HR & Small Team Operations Hub",
            "Track staff profiles, daily attendance, paid & sick leave balances, and monthly payroll in one friendly Excel workbook.",
            "HR & PAYROLL EXCEL • SMALL TEAMS",
            "#1E3A5F",
            "#EFF6FF",
            [
                ("1. Set Up Your Roster", "Add team members, roles, hourly rates, and annual leave allowances in 'Employee Directory'."),
                ("2. Log Shifts & Leave", "Record Present, Remote, Paid Leave, or Sick Leave in 'Attendance Log'—leave remaining calculates automatically."),
                ("3. Review Monthly Pay", "Open 'Monthly Payroll Summary' for regular hours, 1.5x overtime, and total pay per team member."),
            ],
            "cover_hr_hub.png",
            "Calm_HR_Team_Hub_Guide.pdf",
        )

        render_pdf_and_cover(
            page,
            p3_dir,
            "Gentle Weekly Focus & Habit OS",
            "A warm, low-guilt Excel & printable planner built for real energy levels, deep focus blocks, gentle habits, and reading progress.",
            "MINDFUL PLANNER • EXCEL + PRINT PDF",
            "#4338CA",
            "#EEF2FF",
            [
                ("1. Pick Only 3 Weekly Priorities", "Start each week calm. Choose 3 outcomes that truly matter instead of a 25-item guilt list."),
                ("2. Track Energy & Small Wins", "Match your daily Must-Do to your energy (1–5) and write down one honest small win each evening."),
                ("3. Honor Rest Days in Habits", "Use Done, Rest, or Skip in 'Habit Rhythm' so taking a rest day never feels like breaking a chain."),
            ],
            "cover_gentle_planner.png",
            "Gentle_Weekly_Focus_Printable_Guide.pdf",
        )
        browser.close()

    playbook = """# Gumroad Best-Seller Launch Pack — Wael Sayed

Every product below solves an everyday headache using clear, friendly design and zero monthly subscription fees.

---

## Product 1: Clinic & Small-Business Stock + Expiry Tracker
- **Folder:** `output/gumroad/01_Stock_And_Expiry_Tracker/`
- **Files to Upload to Gumroad:** `Humane_Stock_Expiry_Tracker.xlsx` + `Humane_Stock_Expiry_QuickStart.pdf`
- **Cover Image:** `cover_stock_tracker.png` (1280×720)
- **Suggested Price:** `$12` (or `$9+` Pay-What-You-Want during launch week)
- **Gumroad Description (Copy & Paste):**
  > **Stop losing money to expired supplies or sudden stockouts—without paying for bloated monthly software.**
  >
  > I built this workbook from real public-health field inspections where tracking batch expiry dates and stock levels accurately actually matters.
  >
  > **What’s inside:**
  > - **Live Dashboard:** Instant counts for Low Stock, Expiring Soon, Expired items, and total inventory value.
  > - **Smart Inventory Master:** Automatic Days-Left countdowns and calm color alerts (no harsh neon spreadsheets).
  > - **Daily In/Out Log & Editable Lists:** Customize categories, units, and warning thresholds in seconds.
  > - **Printable Quick-Start PDF Guide** so anyone on your team can use it in 5 minutes.

---

## Product 2: Calm HR & Small Team Operations Hub
- **Folder:** `output/gumroad/02_Calm_HR_Team_Hub/`
- **Files to Upload to Gumroad:** `Calm_HR_Team_Operations_Hub.xlsx` + `Calm_HR_Team_Hub_Guide.pdf`
- **Cover Image:** `cover_hr_hub.png` (1280×720)
- **Suggested Price:** `$15`
- **Gumroad Description (Copy & Paste):**
  > **Run attendance, leave balances, and monthly payroll for your small team in one calm spreadsheet.**
  >
  > Small teams don’t need complicated \$100/month HR platforms just to know who is in, how many leave days are left, and what payroll looks like this month.
  >
  > **What’s inside:**
  > - **Employee Directory:** Track roles, hourly rates, and automatic remaining paid leave.
  > - **Attendance & Hours Log:** Clean dropdowns for Present, Remote, Paid Leave, and Sick Leave.
  > - **Monthly Payroll Summary:** Automatic regular + 1.5x overtime pay rollup per person.
  > - **Manager Dashboard + Quick-Start PDF.**

---

## Product 3: Gentle Weekly Focus & Habit OS (Low-Guilt Planner)
- **Folder:** `output/gumroad/03_Gentle_Life_Focus_Planner/`
- **Files to Upload to Gumroad:** `Gentle_Weekly_Focus_OS.xlsx` + `Gentle_Weekly_Focus_Printable_Guide.pdf`
- **Cover Image:** `cover_gentle_planner.png` (1280×720)
- **Suggested Price:** `$7` (great high-volume lead product — also offer a **$24 "All-3 Complete Bundle"**!)
- **Gumroad Description (Copy & Paste):**
  > **A productivity planner for real humans—built around energy, rest, and steady progress.**
  >
  > Most planners punish you if you miss a day. This one gives you space for **Top 3 weekly priorities**, **energy check-ins**, **Rest-friendly habit tracking**, and a **Reading & Learning Log** so you never lose your place.
  >
  > Includes both the **Excel Workbook** and a **Printable A4 PDF Guide**.

---

## Recommended Gumroad Bundle Strategy
- List all 3 separately (`$7`, `$12`, `$15`) **plus a 4th "Complete Humane Operations & Focus Bundle" at `$24`** (saves buyers `$10` and lifts average order value).
- Add your Gumroad store link to your **Portfolio Web App** and **LinkedIn Featured** section once your Gumroad page is published!
"""
    (GUMROAD_DIR / "GUMROAD_LAUNCH_PLAYBOOK.md").write_text(playbook, encoding="utf-8")
    print("Built all 3 Gumroad product bundles + playbook in output/gumroad/")


if __name__ == "__main__":
    main()
