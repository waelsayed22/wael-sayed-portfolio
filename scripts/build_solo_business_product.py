"""Build Product 4: Solo Business & Freelancer Profit, CRM & Invoice OS (7-Tab Excel + Standalone Offline HTML App + PDF Guide + 1280x720 Cover)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "output" / "gumroad" / "04_Solo_Business_Profit_Invoice_OS"

THIN_BORDER = Side(border_style="thin", color="E2E8F0")
CELL_BORDER = Border(left=THIN_BORDER, right=THIN_BORDER, top=THIN_BORDER, bottom=THIN_BORDER)


def style_header_row(ws: Any, row: int, start_col: int, end_col: int, fill_hex: str) -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[row].height = 28


def set_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_banner(ws: Any, title: str, subtitle: str, end_col: int, bg_hex: str, accent_hex: str) -> None:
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


def build_excel(out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # 1. Start Here
    ws_start = wb.active
    ws_start.title = "Start Here"
    ws_start.views.sheetView[0].showGridLines = False
    add_banner(
        ws_start,
        "Solo Business & Freelancer Profit, CRM & Invoice OS",
        "One calm workbook to track clients, unpaid invoices, real profit, and tax reserves — paired with the offline Invoice PDF app.",
        6,
        "ECFDF5",
        "065F46",
    )
    set_widths(ws_start, {1: 4, 2: 26, 3: 68, 4: 18, 5: 18, 6: 18})

    guide_rows = [
        ("1. Set Your Tax % & Lists", "Open 'Settings' to adjust your estimated tax reserve rate (default 20%) and customize expense categories."),
        ("2. Add Clients in CRM", "Enter clients in 'Client CRM'. They immediately appear as a clean dropdown in 'Income & Invoices'."),
        ("3. Log Invoices & Expenses", "Record billed invoices and business expenses. Balances, overdue alerts, and monthly profit update automatically."),
        ("4. Generate Client PDFs", "Double-click 'Offline_Invoice_And_Quote_Builder.html' in this bundle to create branded A4 PDF invoices anytime."),
    ]
    for idx, (h, d) in enumerate(guide_rows, start=4):
        ws_start.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=6)
        ch = ws_start.cell(row=idx, column=2, value=h)
        ch.font = Font(bold=True, color="065F46", size=11)
        ch.fill = PatternFill("solid", fgColor="D1FAE5")
        ch.border = CELL_BORDER
        ch.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        cd = ws_start.cell(row=idx, column=3, value=d)
        cd.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        for c in range(3, 7):
            ws_start.cell(row=idx, column=c).border = CELL_BORDER
        ws_start.row_dimensions[idx].height = 36

    # 2. Executive Dashboard
    ws_dash = wb.create_sheet("Executive Dashboard")
    ws_dash.views.sheetView[0].showGridLines = False
    add_banner(
        ws_dash,
        "Executive Profit & Cashflow Dashboard",
        "Live business health metrics rolled up from Invoices, Expenses, Client CRM, and Monthly Cashflow.",
        8,
        "ECFDF5",
        "065F46",
    )
    set_widths(ws_dash, {1: 3, 2: 24, 3: 18, 4: 4, 5: 24, 6: 18, 7: 4, 8: 22})

    kpis = [
        (4, 2, "Total Collected Revenue", "=SUM('Income & Invoices'!H5:H250)", "$#,##0.00"),
        (4, 5, "Total Business Expenses", "=SUM('Expense Ledger'!F5:F250)", "$#,##0.00"),
        (6, 2, "Net Profit (Cash Basis)", "=C4-F4", "$#,##0.00"),
        (6, 5, "Profit Margin %", '=IF(C4=0,0,C6/C4)', "0.0%"),
        (8, 2, "Unpaid / Pending Balance", "=SUM('Income & Invoices'!J5:J250)", "$#,##0.00"),
        (8, 5, "Suggested Tax Reserve", "=MAX(0,C6*Settings!$B$4)", "$#,##0.00"),
        (10, 2, "Overdue Invoices", '=COUNTIF(\'Income & Invoices\'!I5:I250,"Overdue")', "0"),
        (10, 5, "Active Clients", '=COUNTIF(\'Client CRM\'!E5:E150,"Active")', "0"),
    ]
    for r, c, label, formula, fmt in kpis:
        lc = ws_dash.cell(row=r, column=c, value=label)
        lc.font = Font(bold=True, color="475569", size=10.5)
        lc.fill = PatternFill("solid", fgColor="F8FAFC")
        lc.border = CELL_BORDER
        lc.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        vc = ws_dash.cell(row=r, column=c + 1, value=formula)
        vc.font = Font(bold=True, color="065F46", size=13.5)
        vc.fill = PatternFill("solid", fgColor="ECFDF5")
        vc.number_format = fmt
        vc.border = CELL_BORDER
        vc.alignment = Alignment(horizontal="right", vertical="center")
        ws_dash.row_dimensions[r].height = 28

    # Chart 1: Monthly Revenue vs Expenses from Monthly Cashflow tab
    chart1 = BarChart()
    chart1.title = "Monthly Revenue vs. Expenses vs. Net Profit"
    chart1.y_axis.title = "Amount"
    data_ref = Reference(wb.create_sheet("Monthly Cashflow"), min_col=3, max_col=5, min_row=4, max_row=16)
    cats_ref = Reference(wb["Monthly Cashflow"], min_col=2, min_row=5, max_row=16)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.width = 16
    chart1.height = 9
    ws_dash.add_chart(chart1, "B12")

    # Expense Breakdown summary on Dashboard rows 12-20 cols G-H (actually F-H? Use cols 7-8 cleanly)
    ws_dash.cell(row=12, column=7, value="Category")
    ws_dash.cell(row=12, column=8, value="Spend")
    style_header_row(ws_dash, 12, 7, 8, "065F46")
    exp_cats = ["Software & AI", "Hardware", "Marketing", "Contractors", "Office", "Taxes & Fees", "Travel", "Other"]
    for idx, cat in enumerate(exp_cats, start=13):
        ws_dash.cell(row=idx, column=7, value=cat).border = CELL_BORDER
        cs = ws_dash.cell(row=idx, column=8, value=f"=SUMIF('Expense Ledger'!D5:D250,G{idx},'Expense Ledger'!F5:F250)")
        cs.number_format = "$#,##0.00"
        cs.border = CELL_BORDER

    chart2 = BarChart()
    chart2.title = "Expenses by Category"
    d2 = Reference(ws_dash, min_col=8, min_row=12, max_row=20)
    c2 = Reference(ws_dash, min_col=7, min_row=13, max_row=20)
    chart2.add_data(d2, titles_from_data=True)
    chart2.set_categories(c2)
    chart2.legend = None
    chart2.width = 13
    chart2.height = 9
    ws_dash.add_chart(chart2, "G22")

    # 3. Income & Invoices
    ws_inv = wb.create_sheet("Income & Invoices")
    add_banner(ws_inv, "Income & Invoices Tracker", "Columns A–I are inputs. Columns J–K auto-calculate Balance Due and Days Overdue.", 11, "ECFDF5", "065F46")
    inv_headers = ["Invoice #", "Client", "Project / Service", "Month #", "Issue Date", "Due Date", "Invoiced Amt", "Paid Amt", "Status", "Balance Due", "Days Overdue"]
    for idx, h in enumerate(inv_headers, start=1):
        ws_inv.cell(row=4, column=idx, value=h)
    style_header_row(ws_inv, 4, 1, 11, "065F46")
    set_widths(ws_inv, {1: 12, 2: 22, 3: 26, 4: 10, 5: 13, 6: 13, 7: 14, 8: 14, 9: 13, 10: 14, 11: 13})
    ws_inv.freeze_panes = "A5"

    inv_samples = [
        ("INV-101", "Northstar Clinic", "Stock Dashboard & Excel Setup", 9, dt.date(2026, 9, 5), dt.date(2026, 9, 19), 950.0, 950.0, "Paid"),
        ("INV-102", "BrightPath Learning", "Bilingual Study Portal MVP", 10, dt.date(2026, 10, 10), dt.date(2026, 10, 24), 1450.0, 1450.0, "Paid"),
        ("INV-103", "Oasis Logistics", "HR & Shift Automation Sheet", 11, dt.date(2026, 11, 2), dt.date(2026, 11, 16), 780.0, 0.0, "Overdue"),
        ("INV-104", "Horizon Media", "Technical Copy & Prompt Audit", 11, dt.date(2026, 11, 20), dt.date(2026, 12, 5), 620.0, 300.0, "Pending"),
    ]
    for offset, row_vals in enumerate(inv_samples):
        r = 5 + offset
        for c_i, val in enumerate(row_vals, start=1):
            c = ws_inv.cell(row=r, column=c_i, value=val)
            c.border = CELL_BORDER
            if c_i in (5, 6):
                c.number_format = "yyyy-mm-dd"
            elif c_i in (7, 8):
                c.number_format = "$#,##0.00"
        cb = ws_inv.cell(row=r, column=10, value=f'=IF(A{r}="","",MAX(0,G{r}-H{r}))')
        cb.number_format = "$#,##0.00"
        cb.border = CELL_BORDER
        cd = ws_inv.cell(row=r, column=11, value=f'=IF(AND(I{r}="Overdue",F{r}<TODAY()),TODAY()-F{r},0)')
        cd.number_format = "0"
        cd.border = CELL_BORDER

    for r in range(5 + len(inv_samples), 151):
        for c_i in range(1, 10):
            ws_inv.cell(row=r, column=c_i).border = CELL_BORDER
        cb = ws_inv.cell(row=r, column=10, value=f'=IF(A{r}="","",MAX(0,G{r}-H{r}))')
        cb.number_format = "$#,##0.00"
        cb.border = CELL_BORDER
        cd = ws_inv.cell(row=r, column=11, value=f'=IF(AND(I{r}="Overdue",F{r}<TODAY()),TODAY()-F{r},0)')
        cd.number_format = "0"
        cd.border = CELL_BORDER

    ws_inv.conditional_formatting.add("I5:I150", CellIsRule(operator="equal", formula=['"Paid"'], fill=PatternFill("solid", fgColor="DCFCE7"), font=Font(color="166534", bold=True)))
    ws_inv.conditional_formatting.add("I5:I150", CellIsRule(operator="equal", formula=['"Pending"'], fill=PatternFill("solid", fgColor="FEF3C7"), font=Font(color="92400E", bold=True)))
    ws_inv.conditional_formatting.add("I5:I150", CellIsRule(operator="equal", formula=['"Overdue"'], fill=PatternFill("solid", fgColor="FEE2E2"), font=Font(color="991B1B", bold=True)))

    # 4. Expense Ledger
    ws_exp = wb.create_sheet("Expense Ledger")
    add_banner(ws_exp, "Expense Ledger", "Track software, tools, contractors, and tax-deductible costs cleanly.", 8, "ECFDF5", "065F46")
    exp_headers = ["Date", "Month #", "Vendor", "Category", "Tax Deductible", "Amount", "Payment Method", "Notes"]
    for idx, h in enumerate(exp_headers, start=1):
        ws_exp.cell(row=4, column=idx, value=h)
    style_header_row(ws_exp, 4, 1, 8, "065F46")
    set_widths(ws_exp, {1: 13, 2: 10, 3: 22, 4: 18, 5: 15, 6: 13, 7: 16, 8: 30})
    ws_exp.freeze_panes = "A5"

    exp_samples = [
        (dt.date(2026, 9, 8), 9, "Vercel Pro / Hosting", "Software & AI", "Yes", 20.0, "Card", "Web portfolio & client staging"),
        (dt.date(2026, 10, 14), 10, "Adobe Creative Cloud", "Software & AI", "Yes", 22.99, "Card", "Photoshop design tools"),
        (dt.date(2026, 11, 3), 11, "LinkedIn / Ads Test", "Marketing", "Yes", 45.0, "Card", "Template launch promotion"),
        (dt.date(2026, 11, 15), 11, "Domain Renewal", "Office", "Yes", 14.0, "Card", "Annual domain registration"),
    ]
    for offset, row_vals in enumerate(exp_samples):
        r = 5 + offset
        for c_i, val in enumerate(row_vals, start=1):
            c = ws_exp.cell(row=r, column=c_i, value=val)
            c.border = CELL_BORDER
            if c_i == 1:
                c.number_format = "yyyy-mm-dd"
            elif c_i == 6:
                c.number_format = "$#,##0.00"

    # 5. Client CRM
    ws_crm = wb.create_sheet("Client CRM")
    add_banner(ws_crm, "Client CRM", "Every client added here automatically populates the dropdown in Income & Invoices.", 9, "ECFDF5", "065F46")
    crm_headers = ["Client Name", "Primary Contact", "Email", "Country / TZ", "Status", "Total Billed", "Total Paid", "Outstanding", "Notes"]
    for idx, h in enumerate(crm_headers, start=1):
        ws_crm.cell(row=4, column=idx, value=h)
    style_header_row(ws_crm, 4, 1, 9, "065F46")
    set_widths(ws_crm, {1: 22, 2: 20, 3: 26, 4: 15, 5: 12, 6: 14, 7: 14, 8: 14, 9: 28})
    ws_crm.freeze_panes = "A5"

    clients = [
        ("Northstar Clinic", "Dr. Samira Ali", "ops@northstarclinic.example", "Egypt (UTC+2)", "Active", "Monthly stock templates"),
        ("BrightPath Learning", "Lukas Weber", "team@brightpath.example", "Germany (UTC+1)", "Active", "EdTech web MVP"),
        ("Oasis Logistics", "Tariq Mansour", "hr@oasislogistics.example", "UAE (UTC+4)", "Active", "HR Excel automation"),
        ("Horizon Media", "Claire Evans", "claire@horizonmedia.example", "UK (UTC+0)", "Lead", "Bilingual content retainer"),
    ]
    for offset, (name, contact, email, tz, st, note) in enumerate(clients):
        r = 5 + offset
        ws_crm.cell(row=r, column=1, value=name).border = CELL_BORDER
        ws_crm.cell(row=r, column=2, value=contact).border = CELL_BORDER
        ws_crm.cell(row=r, column=3, value=email).border = CELL_BORDER
        ws_crm.cell(row=r, column=4, value=tz).border = CELL_BORDER
        ws_crm.cell(row=r, column=5, value=st).border = CELL_BORDER
        c_b = ws_crm.cell(row=r, column=6, value=f"=SUMIF('Income & Invoices'!$B$5:$B$250,A{r},'Income & Invoices'!$G$5:$G$250)")
        c_b.number_format = "$#,##0.00"
        c_b.border = CELL_BORDER
        c_p = ws_crm.cell(row=r, column=7, value=f"=SUMIF('Income & Invoices'!$B$5:$B$250,A{r},'Income & Invoices'!$H$5:$H$250)")
        c_p.number_format = "$#,##0.00"
        c_p.border = CELL_BORDER
        c_o = ws_crm.cell(row=r, column=8, value=f"=F{r}-G{r}")
        c_o.number_format = "$#,##0.00"
        c_o.border = CELL_BORDER
        ws_crm.cell(row=r, column=9, value=note).border = CELL_BORDER

    # 6. Monthly Cashflow (already created earlier for chart reference!)
    ws_mon = wb["Monthly Cashflow"]
    add_banner(ws_mon, "Monthly Cashflow & Tax Reserve", "Automatic 12-month summary rolled up by Month # (1–12).", 7, "ECFDF5", "065F46")
    mon_headers = ["Month #", "Month", "Revenue", "Expenses", "Net Profit", "Margin %", "Tax Reserve"]
    for idx, h in enumerate(mon_headers, start=1):
        ws_mon.cell(row=4, column=idx, value=h)
    style_header_row(ws_mon, 4, 1, 7, "065F46")
    set_widths(ws_mon, {1: 11, 2: 14, 3: 15, 4: 15, 5: 15, 6: 13, 7: 15})
    months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
    for m_idx, m_name in enumerate(months, start=1):
        r = 4 + m_idx
        ws_mon.cell(row=r, column=1, value=m_idx).border = CELL_BORDER
        ws_mon.cell(row=r, column=2, value=m_name).border = CELL_BORDER
        cr = ws_mon.cell(row=r, column=3, value=f"=SUMIF('Income & Invoices'!$D$5:$D$250,A{r},'Income & Invoices'!$H$5:$H$250)")
        cr.number_format = "$#,##0.00"
        cr.border = CELL_BORDER
        ce = ws_mon.cell(row=r, column=4, value=f"=SUMIF('Expense Ledger'!$B$5:$B$250,A{r},'Expense Ledger'!$F$5:$F$250)")
        ce.number_format = "$#,##0.00"
        ce.border = CELL_BORDER
        cn = ws_mon.cell(row=r, column=5, value=f"=C{r}-D{r}")
        cn.number_format = "$#,##0.00"
        cn.border = CELL_BORDER
        cm = ws_mon.cell(row=r, column=6, value=f"=IF(C{r}=0,0,E{r}/C{r})")
        cm.number_format = "0.0%"
        cm.border = CELL_BORDER
        ct = ws_mon.cell(row=r, column=7, value=f"=MAX(0,E{r}*Settings!$B$4)")
        ct.number_format = "$#,##0.00"
        ct.border = CELL_BORDER

    # 7. Settings
    ws_set = wb.create_sheet("Settings")
    add_banner(ws_set, "Settings & Editable Dropdowns", "Adjust your tax reserve percentage and dropdown choices here.", 4, "ECFDF5", "065F46")
    ws_set.cell(row=4, column=1, value="Estimated Tax Reserve Rate").font = Font(bold=True)
    c_tax = ws_set.cell(row=4, column=2, value=0.20)
    c_tax.number_format = "0%"
    c_tax.border = CELL_BORDER

    ws_set.cell(row=6, column=1, value="Expense Categories").font = Font(bold=True, color="065F46")
    ws_set.cell(row=6, column=2, value="Invoice Statuses").font = Font(bold=True, color="065F46")
    for i, cat in enumerate(exp_cats, start=7):
        ws_set.cell(row=i, column=1, value=cat).border = CELL_BORDER
    for i, st in enumerate(["Paid", "Pending", "Overdue", "Draft"], start=7):
        ws_set.cell(row=i, column=2, value=st).border = CELL_BORDER
    set_widths(ws_set, {1: 28, 2: 20, 3: 18, 4: 18})

    # Dropdowns
    dv_client = DataValidation(type="list", formula1="='Client CRM'!$A$5:$A$100", allow_blank=True)
    dv_inv_stat = DataValidation(type="list", formula1="='Settings'!$B$7:$B$12", allow_blank=True)
    ws_inv.add_data_validation(dv_client)
    ws_inv.add_data_validation(dv_inv_stat)
    dv_client.add("B5:B150")
    dv_inv_stat.add("I5:I150")

    dv_exp_cat = DataValidation(type="list", formula1="='Settings'!$A$7:$A$20", allow_blank=True)
    dv_deduct = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws_exp.add_data_validation(dv_exp_cat)
    ws_exp.add_data_validation(dv_deduct)
    dv_exp_cat.add("D5:D200")
    dv_deduct.add("E5:E200")

    xlsx_path = out_dir / "Solo_Business_Profit_Client_OS.xlsx"
    wb.save(str(xlsx_path))
    return xlsx_path


def write_offline_invoice_app(out_dir: Path) -> Path:
    """Create a standalone, zero-dependency, offline interactive Invoice & Quote Builder HTML app."""
    html_code = """<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Solo Business — Offline Invoice &amp; Quote Builder</title>
<style>
  :root {
    --bg: #f3f7f6;
    --card: #ffffff;
    --border: #d8e3e0;
    --text: #0f172a;
    --muted: #475569;
    --accent: #065f46;
    --accent-soft: #ecfdf5;
  }
  :root[data-theme="dark"] {
    --bg: #0b1120;
    --card: #111827;
    --border: #1e293b;
    --text: #f8fafc;
    --muted: #94a3b8;
    --accent: #34d399;
    --accent-soft: rgba(52, 211, 153, 0.12);
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0; overflow-x: clip;
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    background: var(--bg); color: var(--text); line-height: 1.5;
  }
  .wrap { max-width: 1120px; margin: 0 auto; padding: 1.25rem; }
  .topbar {
    display: flex; justify-content: space-between; align-items: center;
    flex-wrap: wrap; gap: 0.75rem; margin-bottom: 1.25rem;
  }
  .btn {
    min-height: 44px; padding: 0.55rem 1rem; border-radius: 10px;
    border: 1px solid var(--border); background: var(--card); color: var(--text);
    font-weight: 600; cursor: pointer; font-size: 0.9rem; touch-action: manipulation;
  }
  .btn-primary { background: var(--accent); color: #ffffff; border-color: transparent; }
  :root[data-theme="dark"] .btn-primary { color: #022c22; }
  .layout { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 340px), 1fr)); gap: 1.25rem; align-items: start; }
  .panel {
    background: var(--card); border: 1px solid var(--border); border-radius: 16px;
    padding: 1.25rem; min-width: 0;
  }
  .grid2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 0.75rem; }
  label { display: block; font-size: 0.82rem; font-weight: 700; color: var(--muted); margin-bottom: 0.25rem; }
  input, select, textarea {
    width: 100%; min-height: 44px; padding: 0.5rem 0.75rem; border-radius: 8px;
    border: 1px solid var(--border); background: var(--card); color: var(--text);
    font-family: inherit; font-size: 16px;
  }
  textarea { min-height: 76px; resize: vertical; }
  .item-row {
    display: grid; grid-template-columns: 2fr 0.7fr 1fr auto; gap: 0.5rem;
    align-items: center; margin-bottom: 0.5rem;
  }
  @media (max-width: 520px) { .item-row { grid-template-columns: 1fr 1fr; } }
  .invoice-paper {
    background: #ffffff; color: #0f172a; border: 1px solid #cbd5e1;
    border-radius: 14px; padding: clamp(1.2rem, 3vw, 2.2rem);
    box-shadow: 0 12px 35px rgba(15, 23, 42, 0.08); min-width: 0;
  }
  .inv-head {
    display: flex; justify-content: space-between; align-items: flex-start;
    flex-wrap: wrap; gap: 1rem; border-bottom: 2px solid #065f46; padding-bottom: 1rem; margin-bottom: 1.25rem;
  }
  .inv-title { font-size: 1.8rem; font-weight: 800; color: #065f46; margin: 0; }
  table { width: 100%; border-collapse: collapse; margin-block: 1rem; font-size: 0.92rem; }
  th { text-align: left; background: #ecfdf5; color: #065f46; padding: 0.55rem; border-bottom: 1px solid #a7f3d0; }
  td { padding: 0.55rem; border-bottom: 1px solid #e2e8f0; }
  .num { text-align: right; white-space: nowrap; }
  .totals { margin-left: auto; max-width: 280px; display: grid; gap: 0.35rem; font-size: 0.95rem; }
  .total-grand { font-size: 1.15rem; font-weight: 800; color: #065f46; border-top: 2px solid #065f46; padding-top: 0.45rem; }
  @media print {
    .no-print { display: none !important; }
    body { background: #ffffff !important; }
    .wrap { max-width: 100%; padding: 0; }
    .layout { display: block; }
    .invoice-paper { border: none; box-shadow: none; padding: 0; }
  }
</style>
</head>
<body>
<div class="wrap">
  <header class="topbar no-print">
    <div>
      <h1 style="margin:0;font-size:1.25rem;">Offline Invoice &amp; Quote Builder</h1>
      <span style="color:var(--muted);font-size:0.88rem;">100% local &amp; private — auto-saves in your browser and prints clean A4 PDFs.</span>
    </div>
    <div style="display:flex;gap:0.5rem;flex-wrap:wrap;">
      <button class="btn" type="button" id="themeBtn">Toggle Theme</button>
      <button class="btn" type="button" id="exportJsonBtn">Export JSON</button>
      <button class="btn btn-primary" type="button" onclick="window.print()">Print / Save PDF</button>
    </div>
  </header>

  <main class="layout">
    <section class="panel no-print" aria-label="Invoice Editor">
      <div class="grid2">
        <div>
          <label for="docType">Document Type</label>
          <select id="docType"><option value="INVOICE">INVOICE</option><option value="QUOTE">QUOTE / ESTIMATE</option></select>
        </div>
        <div>
          <label for="docNum">Number</label>
          <input id="docNum" type="text" value="INV-105" />
        </div>
        <div>
          <label for="currency">Currency</label>
          <select id="currency">
            <option value="$">$ USD</option>
            <option value="€">€ EUR</option>
            <option value="£">£ GBP</option>
            <option value="EGP ">EGP</option>
            <option value="AED ">AED</option>
          </select>
        </div>
        <div>
          <label for="taxPct">Tax %</label>
          <input id="taxPct" type="number" min="0" max="50" step="0.5" value="0" />
        </div>
        <div>
          <label for="issueDate">Issue Date</label>
          <input id="issueDate" type="date" />
        </div>
        <div>
          <label for="dueDate">Due Date</label>
          <input id="dueDate" type="date" />
        </div>
      </div>

      <hr style="border:none;border-top:1px solid var(--border);margin:1rem 0;" />
      <div class="grid2">
        <div>
          <label for="fromName">Your Name / Studio</label>
          <input id="fromName" type="text" value="Your Business Name" />
        </div>
        <div>
          <label for="fromEmail">Your Email</label>
          <input id="fromEmail" type="email" value="hello@yourdomain.com" />
        </div>
        <div>
          <label for="toName">Client Name</label>
          <input id="toName" type="text" value="Northstar Clinic" />
        </div>
        <div>
          <label for="toEmail">Client Email</label>
          <input id="toEmail" type="email" value="billing@client.com" />
        </div>
      </div>

      <hr style="border:none;border-top:1px solid var(--border);margin:1rem 0;" />
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.5rem;">
        <strong style="font-size:0.9rem;">Line Items</strong>
        <button class="btn" type="button" id="addItemBtn" style="min-height:38px;padding:0.3rem 0.75rem;">+ Add Line</button>
      </div>
      <div id="itemsContainer"></div>

      <div style="margin-top:0.75rem;">
        <label for="notes">Payment Instructions / Notes</label>
        <textarea id="notes">Thank you for your business. Payment is due within 14 days via bank transfer or Payoneer.</textarea>
      </div>
    </section>

    <section class="invoice-paper" aria-label="Printable Invoice Preview">
      <div class="inv-head">
        <div>
          <h2 class="inv-title" id="pDocType">INVOICE</h2>
          <div style="font-weight:700;color:#475569;" id="pDocNum">#INV-105</div>
        </div>
        <div style="text-align:right;font-size:0.9rem;">
          <strong id="pFromName">Your Business Name</strong><br />
          <span id="pFromEmail" style="color:#475569;">hello@yourdomain.com</span>
        </div>
      </div>

      <div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:1rem;font-size:0.9rem;">
        <div>
          <div style="font-weight:700;color:#475569;">BILL TO</div>
          <strong id="pToName">Northstar Clinic</strong><br />
          <span id="pToEmail" style="color:#475569;">billing@client.com</span>
        </div>
        <div style="text-align:right;">
          <div><strong>Issued:</strong> <span id="pIssueDate">—</span></div>
          <div><strong>Due:</strong> <span id="pDueDate">—</span></div>
        </div>
      </div>

      <div style="overflow-x:auto;">
        <table>
          <thead><tr><th>Description</th><th class="num">Qty</th><th class="num">Rate</th><th class="num">Amount</th></tr></thead>
          <tbody id="pItemsBody"></tbody>
        </table>
      </div>

      <div class="totals">
        <div style="display:flex;justify-content:space-between;"><span>Subtotal</span><strong id="pSubtotal">$0.00</strong></div>
        <div style="display:flex;justify-content:space-between;"><span>Tax (<span id="pTaxPct">0</span>%)</span><strong id="pTaxAmt">$0.00</strong></div>
        <div class="total-grand" style="display:flex;justify-content:space-between;"><span>Total Due</span><span id="pTotal">$0.00</span></div>
      </div>

      <div style="margin-top:1.5rem;padding-top:0.75rem;border-top:1px solid #e2e8f0;font-size:0.88rem;color:#475569;" id="pNotes"></div>
    </section>
  </main>
</div>

<script>
(function () {
  const STORAGE_KEY = 'solo_biz_invoice_builder_v1';
  const today = new Date();
  const due = new Date(Date.now() + 14 * 86400000);
  const fmtDate = (d) => d.toISOString().slice(0, 10);

  let state = {
    docType: 'INVOICE',
    docNum: 'INV-105',
    currency: '$',
    taxPct: 0,
    issueDate: fmtDate(today),
    dueDate: fmtDate(due),
    fromName: 'Your Business Name',
    fromEmail: 'hello@yourdomain.com',
    toName: 'Northstar Clinic',
    toEmail: 'billing@client.com',
    notes: 'Thank you for your business. Payment is due within 14 days via bank transfer or Payoneer.',
    items: [
      { desc: 'Custom Excel Dashboard & Automation', qty: 1, rate: 450 },
      { desc: 'Onboarding & Team Quick-Start Guide', qty: 1, rate: 150 }
    ]
  };

  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) state = Object.assign(state, JSON.parse(saved));
  } catch (_) {}

  const el = (id) => document.getElementById(id);
  const fields = ['docType', 'docNum', 'currency', 'taxPct', 'issueDate', 'dueDate', 'fromName', 'fromEmail', 'toName', 'toEmail', 'notes'];
  fields.forEach((f) => {
    el(f).value = state[f];
    el(f).addEventListener('input', () => {
      state[f] = f === 'taxPct' ? Number(el(f).value || 0) : el(f).value;
      render();
    });
  });

  function money(val) {
    return state.currency + Number(val || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function renderItemsEditor() {
    const container = el('itemsContainer');
    container.innerHTML = '';
    state.items.forEach((item, idx) => {
      const row = document.createElement('div');
      row.className = 'item-row';
      row.innerHTML = `
        <input type="text" aria-label="Item description" value="${String(item.desc).replace(/"/g, '&quot;')}" />
        <input type="number" aria-label="Quantity" min="0" step="1" value="${item.qty}" />
        <input type="number" aria-label="Rate" min="0" step="0.01" value="${item.rate}" />
        <button type="button" class="btn" aria-label="Remove item">✕</button>
      `;
      const inputs = row.querySelectorAll('input');
      inputs[0].addEventListener('input', (e) => { state.items[idx].desc = e.target.value; renderPreview(); });
      inputs[1].addEventListener('input', (e) => { state.items[idx].qty = Number(e.target.value || 0); renderPreview(); });
      inputs[2].addEventListener('input', (e) => { state.items[idx].rate = Number(e.target.value || 0); renderPreview(); });
      row.querySelector('button').addEventListener('click', () => {
        if (state.items.length > 1) { state.items.splice(idx, 1); render(); }
      });
      container.appendChild(row);
    });
  }

  function renderPreview() {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(state)); } catch (_) {}
    el('pDocType').textContent = state.docType;
    el('pDocNum').textContent = '#' + state.docNum;
    el('pFromName').textContent = state.fromName;
    el('pFromEmail').textContent = state.fromEmail;
    el('pToName').textContent = state.toName;
    el('pToEmail').textContent = state.toEmail;
    el('pIssueDate').textContent = state.issueDate;
    el('pDueDate').textContent = state.dueDate;
    el('pNotes').textContent = state.notes;

    const tbody = el('pItemsBody');
    tbody.innerHTML = '';
    let subtotal = 0;
    state.items.forEach((it) => {
      const amt = Number(it.qty || 0) * Number(it.rate || 0);
      subtotal += amt;
      const tr = document.createElement('tr');
      const td1 = document.createElement('td'); td1.textContent = it.desc || 'Service';
      const td2 = document.createElement('td'); td2.className = 'num'; td2.textContent = String(it.qty);
      const td3 = document.createElement('td'); td3.className = 'num'; td3.textContent = money(it.rate);
      const td4 = document.createElement('td'); td4.className = 'num'; td4.textContent = money(amt);
      tr.append(td1, td2, td3, td4);
      tbody.appendChild(tr);
    });

    const taxAmt = subtotal * (Number(state.taxPct || 0) / 100);
    el('pSubtotal').textContent = money(subtotal);
    el('pTaxPct').textContent = String(state.taxPct || 0);
    el('pTaxAmt').textContent = money(taxAmt);
    el('pTotal').textContent = money(subtotal + taxAmt);
  }

  function render() {
    renderItemsEditor();
    renderPreview();
  }

  el('addItemBtn').addEventListener('click', () => {
    state.items.push({ desc: 'New Line Item', qty: 1, rate: 100 });
    render();
  });

  el('themeBtn').addEventListener('click', () => {
    const cur = document.documentElement.getAttribute('data-theme');
    document.documentElement.setAttribute('data-theme', cur === 'dark' ? 'light' : 'dark');
  });

  el('exportJsonBtn').addEventListener('click', () => {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (state.docNum || 'invoice') + '.json';
    a.click();
  });

  render();
})();
</script>
</body>
</html>
"""
    html_path = out_dir / "Offline_Invoice_And_Quote_Builder.html"
    html_path.write_text(html_code, encoding="utf-8")
    return html_path


def render_cover_and_guide(out_dir: Path) -> None:
    cover_html = """<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  body {
    margin: 0; width: 1280px; height: 720px; overflow: hidden;
    font-family: 'Segoe UI', system-ui, sans-serif;
    background: linear-gradient(135deg, #ecfdf5 0%, #ffffff 50%, #eff6ff 100%);
    display: flex; align-items: center; justify-content: center; padding: 52px; box-sizing: border-box;
  }
  .card {
    width: 100%; height: 100%; background: rgba(255,255,255,0.94);
    border: 3px solid #065f46; border-radius: 28px; padding: 50px 58px; box-sizing: border-box;
    display: flex; flex-direction: column; justify-content: space-between;
    box-shadow: 0 24px 60px rgba(6,95,70,0.14);
  }
  .pill-row { display: flex; gap: 12px; flex-wrap: wrap; }
  .badge {
    display: inline-block; background: #065f46; color: #fff; font-weight: 700;
    font-size: 20px; padding: 10px 22px; border-radius: 999px;
  }
  .badge-alt { background: #1e3a5f; }
  h1 { font-size: 54px; line-height: 1.12; color: #0f172a; margin: 22px 0 14px; }
  p { font-size: 25px; line-height: 1.45; color: #475569; margin: 0; max-width: 980px; }
  .footer {
    display: flex; justify-content: space-between; align-items: center;
    border-top: 2px solid #e2e8f0; padding-top: 22px; font-size: 21px; color: #334155; font-weight: 600;
  }
</style></head>
<body>
  <div class="card">
    <div>
      <div class="pill-row">
        <span class="badge">7-TAB EXCEL SYSTEM</span>
        <span class="badge badge-alt">+ OFFLINE INVOICE PDF APP</span>
      </div>
      <h1>Solo Business &amp; Freelancer Profit, CRM &amp; Invoice OS</h1>
      <p>Track clients, overdue invoices, expenses, monthly profit, and tax reserves in Excel—plus generate branded A4 PDF invoices offline in seconds.</p>
    </div>
    <div class="footer">
      <span>XLSX + Standalone HTML App + Quick-Start PDF</span>
      <span>Crafted by Wael Sayed</span>
    </div>
  </div>
</body></html>"""

    guide_html = """<!DOCTYPE html>
<html><head><meta charset="utf-8" />
<style>
  @page { size: A4; margin: 16mm; }
  body { font-family: 'Segoe UI', Arial, sans-serif; color: #1e293b; line-height: 1.55; margin: 0; }
  .hero { background: #ecfdf5; border-left: 5px solid #065f46; padding: 16px 20px; border-radius: 8px; margin-bottom: 16px; }
  h1 { margin: 0 0 6px; color: #065f46; font-size: 20pt; }
  .box { border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px 15px; margin-bottom: 11px; }
  .box h3 { margin: 0 0 4px; color: #065f46; font-size: 11.2pt; }
  .box p { margin: 0; font-size: 9.8pt; }
  .foot { margin-top: 16px; font-size: 9.2pt; color: #475569; border-top: 1px solid #e2e8f0; padding-top: 10px; }
</style></head>
<body>
  <div class="hero">
    <h1>Solo Business &amp; Freelancer Profit, CRM &amp; Invoice OS</h1>
    <p style="margin:0;color:#475569;font-size:10.5pt;">Everything you need to run a calm, profitable solo business without monthly software fees.</p>
  </div>
  <div class="box"><h3>1. Set Your Tax Reserve Rate</h3><p>Open the <strong>Settings</strong> tab in Excel and set your estimated tax percentage (default: 20%). The Executive Dashboard and Monthly Cashflow tabs automatically reserve this from net profit.</p></div>
  <div class="box"><h3>2. Add Clients Once in Client CRM</h3><p>Add clients in <strong>Client CRM</strong>. Their names automatically populate the Client dropdown inside <strong>Income &amp; Invoices</strong>, and total billed/paid/outstanding amounts roll up live.</p></div>
  <div class="box"><h3>3. Track Monthly Profit &amp; Overdue Alerts</h3><p>Log invoices and expenses with Month # (1–12). Overdue invoices highlight automatically and show Days Overdue, while Monthly Cashflow plots revenue vs. expenses.</p></div>
  <div class="box"><h3>4. Create Branded Client PDFs Offline</h3><p>Double-click <strong>Offline_Invoice_And_Quote_Builder.html</strong> in any browser. Enter your details, add line items, choose currency (USD, EUR, GBP, EGP, AED), and click <strong>Print / Save PDF</strong>.</p></div>
  <div class="foot"><strong>Crafted by Wael Sayed</strong> • Waelsayed022@gmail.com • https://wael-sayed-portfolio.vercel.app</div>
</body></html>"""

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720})
        page.set_content(cover_html, wait_until="load")
        page.screenshot(path=str(out_dir / "cover_solo_business_os.png"))

        page.set_content(guide_html, wait_until="load")
        page.pdf(path=str(out_dir / "Solo_Business_OS_QuickStart.pdf"), format="A4", print_background=True)
        browser.close()


def main() -> None:
    build_excel(OUT_DIR)
    write_offline_invoice_app(OUT_DIR)
    render_cover_and_guide(OUT_DIR)
    print("Built Product 4 bundle in:", OUT_DIR)


if __name__ == "__main__":
    main()
