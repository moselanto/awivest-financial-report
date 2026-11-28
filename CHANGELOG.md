# Changelog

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
