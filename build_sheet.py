#!/usr/bin/env python3
"""FreelancerKitPH — all-in-one freelancer ops workbook (PH). full|demo"""
import sys, datetime, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

MODE = sys.argv[1] if len(sys.argv) > 1 else "full"
DIST = os.path.join(os.path.dirname(__file__), "dist")
os.makedirs(DIST, exist_ok=True)

INDIGO = "312E81"; DARK = "101828"; GREY = "667085"
HEAD_FILL = PatternFill("solid", fgColor=INDIGO)
HEAD_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(bold=True, size=16, color=DARK)
THIN = Border(*[Side(style="thin", color="E4E7EC")]*4)
MONEY = '#,##0.00'
DATEF = 'yyyy-mm-dd'
N = 8 if MODE == "demo" else 200
last = N + 1
today = datetime.date.today()

wb = Workbook()

def style_header(ws):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

# ============ README ============
ws = wb.active; ws.title = "README"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3; ws.column_dimensions["B"].width = 100
rows = [
    ("title", "FREELANCERKITPH — Buong Sistema ng Solo Freelancer"),
    ("sub", "Clients · Pipeline · Rate sheet · Invoices · Tax — sa isang Excel/Google Sheets file."),
    ("blank", ""),
    ("h", "PAANO GAMITIN:"),
    ("li", "1. PIPELINE — i-log ang bawat application (job o client pitch). May overdue alert ang follow-up."),
    ("li", "2. CLIENTS — ang mga confirmed. Ito na ang listahan mo ng SINO ang bayaran/billan."),
    ("li", "3. RATE SHEET — i-set ang hourly rate mo (galing RateCalcPH!), lista ng services, auto presyo."),
    ("li", "4. INVOICE LOG — bawat invoice: amount, status, aging. Ang unpaid ay pumapula."),
    ("li", "5. TAX ESTIMATOR — kada quarter: gross, expenses → 8% vs graduated auto-compare."),
    ("li", "6. DASHBOARD — lahat ng totals: follow-ups due, unpaid invoices, YTD gross, est. tax."),
    ("blank", ""),
    ("h", "MGA RULE:"),
    ("li", "• Wag i-edit ang grey formula cells."),
    ("li", "• Ang dating formats ay yyyy-mm-dd (hal. 2026-08-22)."),
    ("li", "• Gumagana sa Excel at Google Sheets."),
    ("blank", ""),
    ("sub2", f"FreelancerKitPH v1.0 · {today.isoformat()} · Kasama ng Closer (makakuha) + RateCalcPH (magpresyo) + InvoicePH (mag-bill)"),
]
r = 2
for kind, text in rows:
    cell = ws.cell(row=r, column=2, value=text)
    if kind == "title": cell.font = TITLE_FONT
    elif kind == "sub": cell.font = Font(size=12, color=GREY)
    elif kind == "sub2": cell.font = Font(size=9, color=GREY)
    elif kind == "h": cell.font = Font(bold=True, size=12, color=DARK)
    elif kind == "li": cell.font = Font(size=11)
    r += 1
if MODE == "demo":
    ws.cell(row=r+1, column=2, value="*** DEMO VERSION — limited rows. Full: 200 rows per sheet. ***").font = Font(bold=True, color="DC2626")

# ============ PIPELINE ============
ws = wb.create_sheet("PIPELINE")
headers = ["Date", "Company / Client", "Role / Project", "Source", "Stage", "Follow-up Due", "Status", "Notes"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([12, 24, 24, 14, 14, 13, 14, 26], 1): ws.column_dimensions[get_column_letter(i)].width = w
for j, s in enumerate([(today, "Acme Corp", "Jr Web Dev", "JobStreet", "Applied", today.replace(day=today.day + 3) if today.day <= 25 else today, "", "Day-3 follow-up ready")], start=2):
    for i, v in enumerate(s, 1):
        if i != 7: ws.cell(row=j, column=i, value=v)
for r in range(2, last+1):
    ws.cell(row=r, column=7, value=f'=IF(E{r}="","",IF(OR(E{r}="Offer",E{r}="Rejected"),"—",IF(F{r}="","",IF(F{r}<TODAY(),"🔴 LATE","🕒 bantay"))))')
    for c in range(1, 9):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (1, 6): cell.number_format = DATEF
dvStage = DataValidation(type="list", formula1='"Researching,Applied,Followed up,Interview,Offer,Rejected"', allow_blank=True, showDropDown=False)
ws.add_data_validation(dvStage); dvStage.add(f"E2:E{last}")
ws.conditional_formatting.add(f"G2:G{last}", FormulaRule(formula=['$G2="🔴 LATE"'], fill=PatternFill("solid", fgColor="FEE2E2"), font=Font(color="991B1B", bold=True)))
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:H{last}"

# ============ CLIENTS ============
ws = wb.create_sheet("CLIENTS")
headers = ["Client", "Company", "Type", "Rate (₱/hr)", "Total Billed (₱)", "Status", "Last Contact", "Next Touch"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([20, 22, 14, 11, 15, 12, 12, 12], 1): ws.column_dimensions[get_column_letter(i)].width = w
for j, srow in enumerate([("Maria Santos", "Acme Corp", "Retainer", 500, "Active"), ("John Bautista", "Beta LLC", "Project", 450, "Active")], start=2):
    for i, v in enumerate(srow, 1):
        if i != 5: ws.cell(row=j, column=i, value=v)
for r in range(2, last+1):
    ws.cell(row=r, column=5, value=f'=IF(B{r}="","",SUMIF(\'INVOICE LOG\'!B:B,B{r},\'INVOICE LOG\'!C:C))')
    for c in range(1, 9):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (4, 5): cell.number_format = MONEY
        if c in (7, 8): cell.number_format = DATEF
dvCS = DataValidation(type="list", formula1='"Active,Slow,Dormant,Prospect"', allow_blank=True, showDropDown=False)
ws.add_data_validation(dvCS); dvCS.add(f"F2:F{last}")
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:H{last}"

# ============ RATE SHEET ============
ws = wb.create_sheet("RATE SHEET")
headers = ["Service / Deliverable", "Est. Hours", "Hourly Rate (₱)", "Suggested Price (₱)", "Min Acceptable (₱)"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([30, 10, 14, 16, 16], 1): ws.column_dimensions[get_column_letter(i)].width = w
ws.cell(row=2, column=3, value=500).number_format = MONEY  # sample hourly rate
for j, s in enumerate([("Website build (WordPress)", 20), ("Landing page", 8), ("Monthly maintenance", 4)], start=2):
    ws.cell(row=j, column=1, value=s[0]); ws.cell(row=j, column=2, value=s[1])
for r in range(2, last+1):
    ws.cell(row=r, column=4, value=f'=IF(OR(A{r}="",B{r}=""),"",$C$2*B{r})')
    ws.cell(row=r, column=5, value=f'=IF(OR(A{r}="",B{r}=""),"",$C$2*B{r}*0.8)')
    for c in range(1, 6):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (3, 4, 5): cell.number_format = MONEY
ws.freeze_panes = "A2"

# ============ INVOICE LOG ============
ws = wb.create_sheet("INVOICE LOG")
headers = ["Date", "Client", "Amount (₱)", "Status", "Paid Date", "Age (days)", "Flag"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([12, 22, 13, 12, 12, 10, 13], 1): ws.column_dimensions[get_column_letter(i)].width = w
for j, s in enumerate([(today, "Acme Corp", 12000, "Pending", None), (today.replace(day=1), "Beta LLC", 8000, "Paid", today)], start=2):
    for i, v in enumerate(s, 1):
        if i not in (6, 7) and v is not None: ws.cell(row=j, column=i, value=v)
for r in range(2, last+1):
    ws.cell(row=r, column=6, value=f'=IF(C{r}="","",IF(E{r}<>"",E{r}-A{r},TODAY()-A{r}))')
    ws.cell(row=r, column=7, value=f'=IF(C{r}="","",IF(D{r}="Paid","✅",IF(F{r}>30,"🔴 30+ DAYS","🕒 ok")))')
    for c in range(1, 8):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c == 3: cell.number_format = MONEY
        if c in (1, 5): cell.number_format = DATEF
dvInv = DataValidation(type="list", formula1='"Draft,Sent,Paid,Pending,Overdue"', allow_blank=True, showDropDown=False)
ws.add_data_validation(dvInv); dvInv.add(f"D2:D{last}")
ws.conditional_formatting.add(f"G2:G{last}", FormulaRule(formula=['$G2="🔴 30+ DAYS"'], fill=PatternFill("solid", fgColor="FEE2E2"), font=Font(color="991B1B", bold=True)))
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:G{last}"

# ============ TAX ESTIMATOR ============
ws = wb.create_sheet("TAX ESTIMATOR")
headers = ["Quarter", "Gross (₱)", "Expenses (₱)", "8% option (₱)", "Graduated+OSD (₱)", "Savings (₱)", "Winner"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([10, 14, 14, 15, 17, 13, 14], 1): ws.column_dimensions[get_column_letter(i)].width = w
def grad_quarter(taxable):
    """TRAIN annual table applied to annualized taxable, prorated to the quarter (cumulative-style approximation)."""
    B = [(250000,0,0,0),(400000,0,.15,250000),(800000,22500,.20,400000),(2000000,102500,.25,800000),(8000000,402500,.30,2000000),(float('inf'),2202500,.35,8000000)]
    for cap, base, rate, over in B:
        if taxable <= cap: return base + (taxable - over) * rate
    return 0
for j, q in enumerate(["Q1", "Q2", "Q3", "Q4"], start=2):
    ws.cell(row=j, column=1, value=q)
for r in range(2, 6):
    ws.cell(row=r, column=4, value=f'=IF(B{r}="","",MAX(0,(B{r}-62500))*0.08)')  # 250k/4 quarterly share of exemption
    ws.cell(row=r, column=5, value=f'=IF(B{r}="","",MAX(0,(B{r}-C{r})*0.6*0.15)+MAX(0,(B{r}-C{r})*0.6-25000)*0.0)')
    ws.cell(row=r, column=5, value=f'=IF(B{r}="","",MAX(0,B{r}*0.6-C{r}*0.6)*0+IF(B{r}*0.6-C{r}*0.6<=25000,0,IF(B{r}*0.6-C{r}*0.6<=40000,(B{r}*0.6-C{r}*0.6-25000)*0.15,22500+(B{r}*0.6-C{r}*0.6-40000)*0.2)))')
    ws.cell(row=r, column=6, value=f'=IF(D{r}="","",ABS(D{r}-E{r}))')
    ws.cell(row=r, column=7, value=f'=IF(D{r}="","",IF(D{r}<E{r},"8%","Graduated+OSD"))')
    for c in range(1, 8):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (2, 3, 4, 5, 6): cell.number_format = MONEY
ws.cell(row=7, column=1, value="TOTAL").font = Font(bold=True)
for c in (2, 3, 4, 5, 6):
    col = get_column_letter(c)
    ws.cell(row=7, column=c, value=f"=SUM({col}2:{col}5)").number_format = MONEY
    ws.cell(row=7, column=c).font = Font(bold=True)
ws.cell(row=9, column=1, value="Approximation lang (quarterly brackets on quarterly base, OSD 40%); para sa eksakto: TaxCalcPH.").font = Font(size=9, color=GREY)

# ============ DASHBOARD ============
ws = wb.create_sheet("DASHBOARD", 0)
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3
for col, w in zip("BCDEFG", [30, 18, 4, 30, 18, 4]): ws.column_dimensions[col].width = w
ws.cell(row=2, column=2, value="💼 FREELANCER DASHBOARD").font = TITLE_FONT
ws.cell(row=3, column=2, value="Auto — wag i-edit").font = Font(color=GREY, size=10)

def card(ws, row, col, label, formula, fmt='#,##0.00', fill="EEF2FF"):
    ws.cell(row=row, column=col, value=label).font = Font(bold=True, size=11, color=GREY)
    c = ws.cell(row=row+1, column=col, value=formula)
    c.font = Font(bold=True, size=18, color=DARK); c.number_format = fmt
    for cc in (col, col+1):
        for rr in (row, row+1):
            ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=fill)

card(ws, 5, 2, "FOLLOW-UPS DUE (late na)", f'=COUNTIF(PIPELINE!G2:G{last},"🔴 LATE")', fmt='0', fill="FEE2E2")
card(ws, 5, 5, "ACTIVE PIPELINE", f'=COUNTIFS(PIPELINE!E2:E{last},"Applied")+COUNTIFS(PIPELINE!E2:E{last},"Followed up")+COUNTIFS(PIPELINE!E2:E{last},"Interview")', fmt='0')
card(ws, 8, 2, "UNPAID INVOICES (₱)", f'=SUMIF(\'INVOICE LOG\'!D2:D{last},"Pending",\'INVOICE LOG\'!C2:C{last})+SUMIF(\'INVOICE LOG\'!D2:D{last},"Overdue",\'INVOICE LOG\'!C2:C{last})', fill="FEF3C7")
card(ws, 8, 5, "PAID YTD (₱)", f'=SUMIF(\'INVOICE LOG\'!D2:D{last},"Paid",\'INVOICE LOG\'!C2:C{last})', fill="ECFDF5")
card(ws, 11, 2, "ACTIVE CLIENTS", f'=COUNTIF(CLIENTS!F2:F{last},"Active")', fmt='0')
card(ws, 11, 5, "EST. TAX YTD (best option)", "=MIN('TAX ESTIMATOR'!D7,'TAX ESTIMATOR'!E7)", fill="FEF3C7")

if MODE == "demo":
    ws.cell(row=15, column=2, value="DEMO VERSION — limited rows.").font = Font(bold=True, color="DC2626")

out = os.path.join(DIST, "FreelancerKitPH.xlsx" if MODE == "full" else "FreelancerKitPH-Demo.xlsx")
wb.save(out)
print("saved", out, os.path.getsize(out), "bytes")
