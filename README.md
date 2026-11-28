# AWIVEST Financial Report 2026

Private working repository for the **AWIVEST 2026 Annual (Financial) Report**, the **Welfare Report 2026** and the **member contributions and earnings workbook**, kept up to date until the audited 31 December 2026 position.

**Confidential:** member-level financial data. Keep this repo private.

**AI agents and new contributors: start with [AGENTS.md](AGENTS.md), then [HANDOVER.md](HANDOVER.md).**

## Status (28 Nov 2026)

| Item | Status |
|---|---|
| Base position | AWI Final Compiled Statement 2018 to Jul 2026 (latest audited) |
| Fund value 30 Jul 2026 | KES 119,939,314.29 (members 117,289,397.17 + fees 1,614,427.56 + welfare 1,035,489.57) |
| Checks | `tools/check_report.py` PASS, `tools/check_workbook.py` PASS |
| Annual Report | `reports/2026-11-28 AWIVEST Annual Report 2026 (draft v6).docx` |
| Financial Report | `reports/2026-11-28 AWIVEST Financial Report 2026 (draft v2).docx` |
| Workbook | `workbook/AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx` (v6) |
| Welfare Report | `reports/2026-11-28 AWIVEST Welfare Report 2026 (draft v3).docx` |
| Year-end data | Treasurer data request drafted (`reports/2026-11-28 AWIVEST Treasurer Data Request 2026 (v2).docx`) |
| Minutes | `minutes/` (latest: 27 Nov 2026 Chairlady call, v2) |
| Correspondence | `correspondence/` (emails drafted for sending) |
| Document standard | `docs/DOCUMENT-STANDARD.md` (all documents follow it) |

## Layout

```
AGENTS.md        rules and how everything fits together (read first)
HANDOVER.md      where things stand, open items
CHANGELOG.md     every change, newest first
source/          original documents as received (never edit)
data/            reconciled CSV extracts
workbook/        live contributions and earnings workbook
reports/         dated report drafts
tools/           check_report.py, check_workbook.py
assets/          AWIVEST logos
```

## Quick start

```bash
pip install openpyxl
python tools/check_report.py
python tools/check_workbook.py
```
