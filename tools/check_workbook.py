#!/usr/bin/env python3
"""Check the live workbook against the compiled statement.

Usage: python tools/check_workbook.py [workbook.xlsx] [compiled.csv]
Recomputes every member's Current Balance from the INPUT cells (Excel formulas are
not evaluated by openpyxl) and ties it to data/compiled_2026-07-30.csv.
Requires: pip install openpyxl
"""
import csv, sys
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
WB = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "workbook" / "AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx"
CSV = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "data" / "compiled_2026-07-30.csv"
FUND_TOTAL = 119939314.29
errors = []
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0

wb = openpyxl.load_workbook(WB)
eb, ct, sm = wb["Earnings & Balances 2026"], wb["Contributions 2026"], wb["Summary"]
comp = {r["member_no"]: r for r in csv.DictReader(open(CSV, newline="", encoding="utf-8"))}

contrib = {}
for r in range(5, 61):
    no = ct[f"B{r}"].value
    if no:
        contrib[no] = sum(num(ct.cell(r, c).value) for c in range(4, 16))  # D:O = Jan..Dec

members = 0; total = 0.0
for r in range(5, 61):
    no = eb[f"B{r}"].value
    if not no or not str(no).startswith("AWI-"):
        continue
    members += 1
    E, F = num(eb[f"E{r}"].value), contrib.get(no, 0.0)
    G, H, N, O = (num(eb[f"{c}{r}"].value) for c in "GHNO")
    J = E + F + G + H + N - O
    total += J
    want = float(comp[no]["total"]) if no in comp else None
    if want is None or abs(J - want) > 0.01:
        errors.append(no); print(f"ERROR {no}: workbook balance {J:,.2f} vs compiled {want}")
    for c in "IJ":
        f = str(eb[f"{c}{r}"].value)
        if not f.startswith("="):
            errors.append(f"{no} {c} not a formula"); print(f"ERROR {no} column {c} is not a formula")

fees = float(comp["ACC-FEES"]["total"]); welfare = float(comp["ACC-WELFARE"]["total"])
print(f"members={members}  member balances={total:,.2f}  fund={total + fees + welfare:,.2f}")
if members != 48: errors.append("member count")
if abs(total + fees + welfare - FUND_TOTAL) > 0.05: errors.append("fund total")
for cell in ("B13", "B42"):
    if not str(sm[cell].value).startswith("="):
        errors.append(f"Summary {cell}"); print(f"ERROR Summary {cell} formula missing")
print("PASS: workbook ties to the compiled statement." if not errors else f"FAIL: {errors}")
sys.exit(1 if errors else 0)
