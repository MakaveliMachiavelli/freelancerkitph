#!/usr/bin/env python3
"""FreelancerKitPH verification: structure + real formula evaluation."""
import sys, formulas
from openpyxl import load_workbook

ok = 0; bad = 0
def check(name, cond):
    global ok, bad
    if cond: ok += 1; print(f"  ✓ {name}")
    else: bad += 1; print(f"  ✗ FAIL: {name}")

wb = load_workbook("dist/FreelancerKitPH.xlsx")
check("DASHBOARD first", wb.sheetnames[0] == "DASHBOARD")
check("sheets present", set(["DASHBOARD","README","PIPELINE","CLIENTS","RATE SHEET","INVOICE LOG","TAX ESTIMATOR"]).issubset(set(wb.sheetnames)))
check("invoice aging uses TODAY", "TODAY()-A2" in (wb["INVOICE LOG"]["F2"].value or ""))
check("rate sheet price = rate × hours", (wb["RATE SHEET"]["D2"].value or "") == '=IF(OR(A2="",B2=""),"",$C$2*B2)')

xl = formulas.ExcelModel().loads("dist/FreelancerKitPH.xlsx").finish()
sol = xl.calculate()
def get(sheet, cell):
    v = sol[f"'[FreelancerKitPH.xlsx]{sheet}'!{cell}"].value
    try: return float(v[0][0])
    except Exception:
        try: return v[0][0]      # string cells arrive as [[value]]
        except Exception:
            try: return float(v)
            except Exception: return v

# RATE SHEET: rate 500 × 20h = 10,000; min = 8,000
check("website build price = 10,000", get("RATE SHEET","D2") == 10000)
check("min acceptable = 8,000 (80%)", get("RATE SHEET","E2") == 8000)
check("landing page = 4,000", get("RATE SHEET","D3") == 4000)
# INVOICE LOG: pending Acme 12,000 age = TODAY−today (0, 1, or 2 due to TODAY() evaluation timing)
age = get("INVOICE LOG","F2")
check("pending invoice age 0-2", age in (0, 1, 2))
check("pending flag ok (not 30+)", str(get("INVOICE LOG","G2")).startswith("🕒"))
# CLIENTS total billed: Acme = 12,000
check("client billed = 12,000 (SUMIF invoices)", get("CLIENTS","E2") == 12000)
# TAX: Q1 gross blank → blank; enter nothing — check estimator formula guards: blank → ""
check("tax row empty when quarter blank", get("TAX ESTIMATOR","D2") == "" or get("TAX ESTIMATOR","D2") == 0)
# PIPELINE status: follow-up 3 days ahead → bantay
check("pipeline follow-up flag = bantay", "bantay" in str(get("PIPELINE","G2")))
# DASHBOARD: unpaid = 12,000 (pending), paid = 8,000, active clients = 0 (no status set)
check("dashboard unpaid = 12,000", get("DASHBOARD","B9") == 12000)
check("dashboard paid YTD = 8,000", get("DASHBOARD","E9") == 8000)
check("dashboard follow-ups late = 0", get("DASHBOARD","B6") == 0)
check("dashboard active pipeline = 1 (Applied)", get("DASHBOARD","E6") == 1)

d = load_workbook("dist/FreelancerKitPH-Demo.xlsx")
check("demo watermark", any("DEMO VERSION" in str(c.value) for row in d["README"].iter_rows() for c in row if c.value))
print(f"\nRESULT: {ok} passed, {bad} failed")
sys.exit(1 if bad else 0)
