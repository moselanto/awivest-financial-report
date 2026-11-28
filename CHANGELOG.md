# Changelog

## 2026-11-28, update 13: Board resolutions, scoring template, investment paper v2
- Added draft Board resolutions (investment strategy, RFPs, opinions, IPS, Investment Committee) and the fund manager proposal scoring template (Word and Excel with formulas); builder `tools/build_board_pack.py`.
- Investment Strategy Options draft v2 (`tools/build_investment_options_v2.py`): summary for the Chairlady, key terms, market today, member impact, real returns, sensitivity (rates -2 / +1 points, 30% corporation tax), five-year projection, weighted scoring, risk matrix, timeline Dec 2026 to Dec 2027.

## 2026-11-28, update 12: investment pack
- Added Board summary of the investment options paper (draft v1), Investment Policy Statement (draft v1, for Board approval), builder `tools/build_investment_pack.py`.
- Added `correspondence/`: RFP emails to five fund managers (proposals due Fri 18 Dec 2026); letters requesting a legal opinion (capital markets advocate) and a tax opinion.

## 2026-11-28, update 11: investment strategy options paper
- Added `reports/2026-11-28 AWIVEST Investment Strategy Options (draft v1).docx` (builder `tools/build_investment_options.py`): Scenario 1 KES 1M in 13 options (current Jubilee/Britam funds, top MMFs/FIFs, IFB, T-bonds, T-bill, bank FD); Scenario 2 KES 100M direct (government, banks, SACCOs, NSE) vs the 15% target; Scenario 3 50/50 with manager shortlist and process; Scenario 4 fully self-managed with staffing and controls; side-by-side, pre-conditions, sources. Market data to 26 Nov 2026.

## 2026-11-28, update 10: expense register email
- Added `correspondence/2026-11-28 Email to Agnes, expense register 2026.md`. Flag: personally paid amount is KES 109,741.80 in this email vs 119,191.80 in AGENTS.md and the Financial Report (to reconcile against the expense register).

## 2026-11-28, update 9: emails to Dr. Agnes
- Added `correspondence/` with the two copy-paste emails to Dr. Agnes: minutes cover email, and the four draft documents with the exit-payment question.
- HANDOVER and README updated (minutes, correspondence, next steps).

## 2026-11-28, update 8: minutes simplified
- Minutes of the 27 Nov 2026 Chairlady call rewritten short and simple (v2): four sections, one options table, seven actions; appendix removed (screenshots kept in `minutes/src/`).

## 2026-11-28, update 7: minutes of the Chairlady call, 27 Nov 2026
- Added `minutes/2026-11-27 AWIVEST Minutes, Chairlady call (draft v1).docx` (built by `tools/build_minutes_2026_11_27.py`): agenda, reports, work report request, Chairlady's return by Sat 5 Dec, social media with Mercy's team, KOFISI party Fri 11 Dec, four investment scenarios, reference material (Appendix A), action items A1 to A10.

## 2026-11-28, update 6: exits as a question to Dr. Agnes; four documents refreshed
- Treasurer Data Request v2: new section 2, Questions for Dr. Agnes (exit payments, Treasurer contact); Part A renumbered; Received column; reference number.
- Annual Report draft v6, Financial Report draft v2, Welfare Report draft v3: document control table; consistent exit section with not-paid vs paid comparison; information-awaited tables point exit questions to the Chairlady. No figures changed; both checks PASS.

## 2026-11-28, update 5: reports generated in the house style
- Added `tools/build_reports.py` and `tools/awi_charts.py`; extended `tools/awi_docx.py` (KPI tiles, pictures, page breaks, totals rows).
- Added Annual Report draft v5, Financial Report draft v1 and Welfare Report draft v2 in `reports/`, all built from `data/compiled_2026-07-30.csv` and the reconciled appendix. No figures changed; both checks PASS.

## 2026-11-28, update 4: document standard, director name, Treasurer data request
- Added `docs/DOCUMENT-STANDARD.md`: how every AWIVEST document must look (palette, logo, A4 layout, Calibri type scale, header/footer, tables that never split rows, callouts, writing rules, file naming, pre-share checklist).
- Added `tools/awi_docx.py` (house-style helpers for python-docx) and `tools/build_data_request.py`.
- Added `reports/2026-11-28 AWIVEST Treasurer Data Request 2026.docx` (Part A by Fri 11 Dec 2026, Part B by Fri 15 Jan 2027).
- Annual Report draft v4: governance table now reads Everlyn Akelo Oketch (was Okech). No figures changed.
- AGENTS.md sections 7 and 8 updated; HANDOVER items 10 resolved, 11 and 14 updated.

## 2026-11-28, update 3: interest headings confirmed, legal name, exits
- Confirmed from the compiled statement header (column positions): Britam 2024-30 Jul 2026 = 17,883,723.44; Jubilee MMF = 5,013,993.43; Jubilee FIF Apr-Jul 2026 = 281,504.63; 2018-2023 has two columns (3,027,291.99 and 10,950,882.85). Workbook v4 and the members portal had these one column off.
- Workbook v6: Compiled tab headings corrected; "AWIVEST LTD" replaced by "AWIVEST Enterprises Limited"; reconciliation section 8.
- CSV interest headers renamed; `check_report.py` updated (PASS).
- Annual Report draft v3: "provider labels to confirm" removed from Figures 5, 7 and section 6; legal name added to the AGM notice and section 2; Lydia Kasera exit now "Exiting ... payment of the remaining balance not yet confirmed".

## 2026-11-28, update 2: sources, workbook v5, agent guide
- Added `source/` with the original compiled statement PDF, Annual Report draft v1 and workbook v4.
- Added `workbook/AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx` v5: 2026 growth (5,321,134.17, column N) and withdrawals (1,455,000.00, column O) posted from the compiled statement; balance formula now deducts withdrawals; Summary total fund now 119,939,314.30 with an "Agrees" check; Member Statement date 30 July 2026; Cover v5; reconciliation section 7.
- Added `tools/check_workbook.py` (PASS) and `AGENTS.md`.
- Added AWIVEST logos to `assets/`.
- Re-audited Annual Report draft v2 (appendix, balance bands, ratios): no further numeric errors; open naming and status items listed in HANDOVER.

## 2026-11-28, update 1: repository set up
- Added README, HANDOVER, CHANGELOG.
- Added `data/compiled_2026-07-30.csv` from the AWI Final Compiled Statement 2018 to Jul 2026 (48 members + ACC-FEES + ACC-WELFARE).
- Added `tools/check_report.py`; result PASS (fund 119,939,314.29 = members 117,289,397.17 + fees 1,614,427.56 + welfare 1,035,489.57).
- Added `reports/2026-11-28 AWIVEST Annual Report 2026 (draft v2).docx`: member balances corrected to 117,289,397; 4.77% money-weighted Jan to Jul return replaces 8.6% annualised; table 5.2 shows welfare pool separately; Figure 4 donut data aligned (68.2% / 31.0% / 0.9%); interest provider labels marked to confirm.
