#!/usr/bin/env python3
"""Reconciliation check for the AWIVEST Financial Report.

Ties data/compiled_2026-07-30.csv to the AWI Final Compiled Statement
2018 to Jul 2026 (the latest audited position).

Usage:  python tools/check_report.py [path/to/compiled.csv]
Exit code 0 = all checks pass, 1 = at least one ERROR.
"""
import csv, sys
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CSV = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "data" / "compiled_2026-07-30.csv"

# Control totals from the compiled statement header (KES)
FUND_TOTAL         = Decimal("119939314.29")
FUND_EXCL_EXITS    = Decimal("105865369.74")
MEMBERS_TOTAL      = Decimal("117289397.17")
FEES_TOTAL         = Decimal("1614427.56")
WELFARE_TOTAL      = Decimal("1035489.57")
HDR_CONTRIBUTIONS  = Decimal("83202428.38")   # members + membership fees (welfare excluded)
HDR_INTEREST       = Decimal("37157396.35")   # members + membership fees (welfare excluded)
HDR_WITHDRAWALS    = Decimal("1456000.00")    # AWI-007 1,455,000 + fees pool 1,000
EXITS              = ("AWI-007", "AWI-022")
TOL                = Decimal("0.05")          # rounding tolerance in the source statement
INTEREST_COLS = ["interest_2018_2023", "interest_col2_britam_per_portal",
                 "interest_col3_jubilee_mmf_per_portal", "interest_col4_jubilee_fif_per_portal",
                 "interest_col5_jubilee_fif_apr_jul"]

errors, warnings = [], []
def D(x): return Decimal(x or "0")
def check(label, got, want, tol=TOL):
    diff = got - want
    status = "ok" if abs(diff) <= tol else "ERROR"
    print(f"{status:5} {label:58} {got:>18,.2f}  expected {want:>18,.2f}  diff {diff:,.2f}")
    if status == "ERROR":
        errors.append(label)

rows = list(csv.DictReader(open(CSV, newline="", encoding="utf-8")))
members = [r for r in rows if r["type"] == "member"]
fees    = [r for r in rows if r["member_no"] == "ACC-FEES"]
welfare = [r for r in rows if r["member_no"] == "ACC-WELFARE"]

print(f"Source: {CSV.name}  rows={len(rows)}  members={len(members)}\n")
if len(members) != 48: errors.append("member count"); print("ERROR member count is", len(members))
if len(fees) != 1 or len(welfare) != 1: errors.append("pooled accounts"); print("ERROR pooled accounts missing")

# 1. Each row: contributions + interest columns + withdrawal = total ; interest columns = total_interest
for r in rows:
    parts = sum(D(r[c]) for c in INTEREST_COLS)
    if abs(parts - D(r["total_interest"])) > TOL:
        errors.append(f"{r['member_no']} interest split"); print(f"ERROR {r['member_no']} interest columns {parts} != total_interest {r['total_interest']}")
    built = D(r["contributions"]) + D(r["total_interest"]) + D(r["withdrawal"])
    if abs(built - D(r["total"])) > TOL:
        errors.append(f"{r['member_no']} row total"); print(f"ERROR {r['member_no']} contributions+interest+withdrawal {built} != total {r['total']}")

m_total = sum(D(r["total"]) for r in members)
f_total = D(fees[0]["total"]) if fees else Decimal(0)
w_total = D(welfare[0]["total"]) if welfare else Decimal(0)
grand = m_total + f_total + w_total
excl = grand - sum(D(r["total"]) for r in members if r["member_no"] in EXITS)

check("Member balances (48 accounts)", m_total, MEMBERS_TOTAL)
check("Membership fees pool (ACC-FEES)", f_total, FEES_TOTAL)
check("Welfare pool (ACC-WELFARE)", w_total, WELFARE_TOTAL)
check("FUND TOTAL = members + fees + welfare", grand, FUND_TOTAL)
check("Fund excluding exits (AWI-007, AWI-022)", excl, FUND_EXCL_EXITS)

non_welfare = members + fees
check("Header contributions (members + fees)", sum(D(r["contributions"]) for r in non_welfare), HDR_CONTRIBUTIONS)
check("Header interest (members + fees)", sum(D(r["total_interest"]) for r in non_welfare), HDR_INTEREST)
check("Withdrawals", -sum(D(r["withdrawal"]) for r in rows), HDR_WITHDRAWALS)
check("Bridge: contrib + interest - withdrawals + welfare",
      HDR_CONTRIBUTIONS + HDR_INTEREST - HDR_WITHDRAWALS + WELFARE_TOTAL, FUND_TOTAL)

print()
print("PASS: all checks tie to the compiled statement." if not errors else f"FAIL: {len(errors)} error(s): {', '.join(errors)}")
sys.exit(1 if errors else 0)
