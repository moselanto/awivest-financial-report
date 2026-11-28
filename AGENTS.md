# AGENTS.md - working on the AWIVEST Financial Report repo

Read this file, then HANDOVER.md (where things stand), then CHANGELOG.md (latest entry at top), before changing anything.

## 1. What this repo is

Private working repo for African Women Investors (AWIVEST). Legal registered name: **AWIVEST Enterprises Limited** (KRA PIN P051725161K).

| Deliverable | Live file |
|---|---|
| Annual Report 2026 | `reports/2026-11-28 AWIVEST Annual Report 2026 (draft v6).docx` (house style, built by `tools/build_reports.py`; newest dated file in `reports/` is current) |
| Financial Report 2026 | `reports/2026-11-28 AWIVEST Financial Report 2026 (draft v2).docx` (statements of members' funds and changes, notes) |
| Welfare Report 2026 | `reports/2026-11-28 AWIVEST Welfare Report 2026 (draft v3).docx` |
| Treasurer data request | `reports/2026-11-28 AWIVEST Treasurer Data Request 2026 (v2).docx` |
| Member contributions and earnings workbook | `workbook/AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx` (v6) |
| Reconciled data | `data/compiled_2026-07-30.csv` |

The workbook and reports are updated through to the audited 31 December 2026 position (audit due Feb 2027; AGM proposed 20 March 2027).

## 2. Golden rules

1. **The audited compiled statement is authoritative.** Today: `source/AWI Final Compiled Stmnt 2018-Jul 2026 excl exits.pdf`. When the audited 31 Dec 2026 statement arrives it replaces it. Every figure must tie to it to the cent.
2. **Never invent figures, names, dates or provider splits.** If a number is not in a source, write "Awaiting data" or "To confirm".
3. **Never edit `source/`.** It holds the original documents as received. Work on copies in `workbook/` and `reports/`.
4. **Run both checks before every commit; both must print PASS:**
   `python tools/check_report.py` and `python tools/check_workbook.py` (needs `pip install openpyxl`).
5. **Privacy.** This repo holds real member names and balances. Keep it private. Never copy member data into `awiportal/membersportal` (its rules forbid real PII in git).
6. **One commit per update to `main`**, with HANDOVER.md and CHANGELOG.md updated in the same commit.
7. Plain, professional British English; no emojis; KES with two decimals in tables.

## 3. How the numbers fit together (30 July 2026)

```
Member balances (48 accounts, AWI-001..AWI-048)   117,289,397.17
+ Membership fees pool (ACC-FEES)                    1,614,427.56
+ Welfare pool (ACC-WELFARE)                         1,035,489.57
= Fund value                                       119,939,314.29   (sum is .30; .01 rounding in the source)
- Exiting members AWI-007 + AWI-022                (14,073,944.55)
= Fund excluding exits                             105,865,369.74
```

Statement header columns cover **members + ACC-FEES only** (welfare excluded):
contributions 83,202,428.38 + interest 37,157,396.35 - withdrawals 1,456,000.00 (AWI-007 1,455,000 + fees pool 1,000) + welfare 1,035,489.57 = 119,939,314.30.
Member-only lifetime interest = 37,157,396.35 - 701,165.17 (fees interest) = 36,456,231.18 (the portal's "36,456,231.20").

2026 per member: closing (30 Jul) = opening 31 Dec 2025 + 2026 contributions + 2026 growth - 2026 withdrawals.
Totals: 106,396,145.00 + 7,027,118.00 + 5,321,134.17 - 1,455,000.00 = 117,289,397.17.

2026 return (Jan to Jul, member capital): **4.77% money-weighted** (Modified Dietz 4.7676%, XIRR 4.7688%), from the members portal (`lib/performance.ts`, `member_valuations`). Do not annualise it in the report.

### Interest columns (confirmed from the statement header, 28 Nov 2026)
Column positions in the PDF header (x-coordinates checked) give:

| CSV column | Amount | Statement heading |
|---|---:|---|
| interest_2018_2023 | 3,027,291.99 | 2018-2023: Interest 2018-2023 |
| interest_2018_2023_col2 | 10,950,882.85 | 2018-2023: second column, no heading in the statement |
| britam_2024_jul2026 | 17,883,723.44 | 2024-30 Jul 2026: Britam Interest |
| jubilee_mmf_2024_jul2026 | 5,013,993.43 | 2024-30 Jul 2026: Jubilee MMF Interest |
| jubilee_fif_apr_jul2026 | 281,504.63 | April 2026-July 2026: Jubilee FIF |

Earlier placements 2018-2023 = 3,027,291.99 + 10,950,882.85 = 13,978,174.84 (the Annual Report reading is correct). Welfare income: Britam 27,148.18, Jubilee MMF 7,393.92, Jubilee FIF 947.46.
**Warning:** the members portal (`awiportal/membersportal`, `web/lib/interestSources.ts`) and workbook v4 labelled these one column off (Britam = 10.95M). Workbook v6 is fixed; the portal is not (separate repo, needs its own change).

## 4. The workbook (`workbook/AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx`)

| Sheet | Purpose | Type here? |
|---|---|---|
| Member Register | AWI numbers, names, status (Active / Exiting / Exited), annual goal 300,000 | Status, dates |
| Contributions 2026 | Monthly contributions D:O (Jan..Dec); P = total | **Yes**, one amount per member per month |
| Earnings & Balances 2026 | E opening 31 Dec 2025; F contributions (formula); G Britam, H Jubilee interest (inputs); **N unallocated 2026 growth** (from the compiled statement, not yet split by provider); **O withdrawals paid**; I = G+H+N; J = E+F+I-O; K/L refund logic on "Exited" | G, H, N, O |
| Member Statement | Pick a member in B4; "As at" in B5 | B4, B5 |
| Summary | Fund totals; B13 total fund; **B42 must read "Agrees"** | No (formulas) |
| Reconciliation & Queries | Audit trail of every reconciliation (sections 1-7) | Add a new section per update |
| Cover | Version and date ("Prepared on") | Update each version |
| 31 Dec 2025 Statement, Compiled 2018-Jul 2026, 2026 Contribution Schedule | Source copies | Only to replace with a newer audited source |

Rules:
- Edit with Excel, or with openpyxl loaded **without** `data_only=True` (otherwise formulas are lost). openpyxl does not compute formulas: set `wb.calculation.fullCalcOnLoad = True` before saving so Excel recalculates on open.
- When provider statements arrive: move each member's amount from N into G and H so that N becomes 0 and I does not change.
- Status "Exited" only after the full refund is paid; then K = refund and L = 0. Record the paid amount in O only for partial withdrawals.
- Never type over formula columns A, F, I, J, K, L, M.

## 5. The Annual Report (`reports/*.docx`)

From draft v5 the Annual, Financial and Welfare reports are generated by `python tools/build_reports.py` (house style from `tools/awi_docx.py`, charts from `tools/awi_charts.py`, figures from `data/` with assertions). To change them, edit the script and re-run; do not hand-edit the .docx. Drafts v1 to v4 below were built in Word with native charts: Each chart's data lives in `word/charts/chartN.xml` (cached values) **and** `word/embeddings/Microsoft_Excel_WorksheetN.xlsx` (Edit Data). Update both, or edit in Word via right-click > Edit Data.

| Chart | Content |
|---|---|
| chart1 / chart2 | Contributions by year / cumulative (year-tagged 76.35M; audited lifetime 83.20M) |
| chart3 | Fund value bridge 31 Dec 2025 to 30 Jul 2026 |
| chart4 | Figure 4 sources of fund value: contributions net of withdrawals 81.75 / income 37.16 / welfare 1.04 (68.2% / 31.0% / 0.9%) |
| chart5, chart7 | Income by provider (Britam 17.88, Jubilee MMF 5.01, Jubilee FIF 0.28; earlier placements 13.98) |
| chart6 | Members by balance band (10 / 5 / 13 / 14 / 2 / 4) |
| chart8 | Welfare fund build-up |
| chart9 | 2027 operating budget (KES 1,116,834) |

Sections marked "AWAITING DATA" are filled when the data in HANDOVER section 4 arrives. Save each revision as a new dated file in `reports/` (`YYYY-MM-DD AWIVEST Annual Report 2026 (draft vN).docx`); keep older ones.

## 6. Related sources

- `awiportal/membersportal`: the members portal (Next.js + Supabase). Live data is in Supabase, not git. Use its staff Reports export for new figures. Do **not** use `member_finances.opening_balance_2025` or `total_interest_2026` (overwritten in a 12 Sep 2026 re-import); use `member_valuations` for period start/end balances.
- `moselanto/awivest2026expenses`: AWIVEST Enterprises Limited 2026 operating expense register (separate ledger; v1.9 = KES 395,124.45, of which 119,191.80 paid personally by Dr. Agnes). The report quotes its totals; treatment (company cost vs fund vs director's advance) is a Board decision.

## 7. People

Dr. Agnes A. Odinga, Founder and Chairlady (reviewer). Moses Munyi, Digital and Systems Support (prepares the files). Directors include Rachel Anyango Mirindo and **Everlyn Akelo Oketch** (spelling confirmed 28 Nov 2026; not "Okech"). Treasurer: name and email not yet known; requests to the Treasurer go through Dr. Agnes.

## 8. Brand and document standard

All documents follow [`docs/DOCUMENT-STANDARD.md`](docs/DOCUMENT-STANDARD.md): AWI palette (purple `#702070`, magenta `#E00080`, gold `#B7791F` for status, lilac `#E3D6E5`, tint `#F8F4F9`, text `#2B2B2B`, grey `#6B6B6B`), Calibri, A4, logo top left, branded header and footer, purple-header tables whose rows never split across pages. Build Word files with `tools/awi_docx.py`. Logos in `assets/` (`logo-black.png` for light backgrounds, `logo-white.png` for dark).

## 9. Update checklist (every time)

1. Save the new source document in `source/` as `YYYY-MM-DD <description>.<ext>`.
2. Add or refresh `data/` (new dated CSV if the reporting date changes; update control totals in both tools).
3. Update the workbook (section 4) and bump the Cover version.
4. Update the report as a new dated file in `reports/`, formatted per `docs/DOCUMENT-STANDARD.md`.
5. Run both checks until PASS.
6. Update HANDOVER.md (status, figures, open items) and add a CHANGELOG entry at the top.
7. One commit to `main` naming what changed.
