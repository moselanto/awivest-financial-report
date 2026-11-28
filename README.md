# AWIVEST Financial Report 2026

Private working repository for the **AWIVEST 2026 Financial (Annual) Report** and the **Welfare Report 2026**.

**Confidential:** this repo holds member-level financial data. Keep it private. Do not copy data from here into `awiportal/membersportal`, which must never hold real member data.

## Status (28 Nov 2026)

| Item | Status |
|---|---|
| Base position | AWI Final Compiled Statement 2018 to Jul 2026 (latest audited), loaded in `data/compiled_2026-07-30.csv` |
| Reconciliation | `python tools/check_report.py` PASS: members 117,289,397.17 + fees 1,614,427.56 + welfare 1,035,489.57 = 119,939,314.29 |
| Annual Report draft | `reports/2026-11-28 AWIVEST Annual Report 2026 (draft v2).docx` |
| Welfare Report draft | Town document (July 2026 position); to be added here once figures to 31 Dec 2026 are in |
| Year-end data | Requested from the Treasurer (see HANDOVER.md, section 4) |

## Layout

```
data/compiled_2026-07-30.csv   per member + ACC-FEES + ACC-WELFARE, from the compiled statement
tools/check_report.py          ties every total to the compiled statement (exit 1 on error)
reports/                       dated report drafts (.docx / .pdf)
HANDOVER.md                    where things stand and how to update
CHANGELOG.md                   every change, newest first
```

## Related repos

- `awiportal/membersportal`: members portal (system of record for live data; schema only in git)
- `moselanto/awivest2026expenses`: AWIVEST Enterprises Limited operating expense register (separate ledger)
