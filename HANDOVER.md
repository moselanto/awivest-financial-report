# Handover: AWIVEST Financial Report 2026

Last updated: **28 November 2026** (update 9: minutes of 27 Nov call; emails to Dr. Agnes drafted in `correspondence/`; reports Annual v6, Financial v2, Welfare v3, data request v2). Read AGENTS.md first.

Read this first. Update it every time data or reports change.

## 1. Background

| | |
|---|---|
| Entity | African Women Investors (AWIVEST); legal name AWIVEST Enterprises Limited |
| Reports | Annual (Financial) Report 2026, Welfare Report 2026 |
| Period | Financial year to 31 December 2026; current figures at 30 July 2026 |
| Authoritative source | AWI Final Compiled Statement 2018 to Jul 2026 (excl exits), the latest audited position |
| Reviewed by | Dr. Agnes Odinga, Founder and Chairlady |
| AGM (proposed) | Saturday 20 March 2027 |

## 2. Key figures at 30 July 2026 (reconciled)

| Item | KES |
|---|---:|
| Member balances (48 accounts) | 117,289,397.17 |
| Membership fees pool (ACC-FEES) | 1,614,427.56 |
| Welfare pool (ACC-WELFARE) | 1,035,489.57 |
| **Fund value** | **119,939,314.29** |
| Fund excluding exits (AWI-007, AWI-022) | 105,865,369.74 |
| 2026 money-weighted return, Jan to Jul (member capital, not annualised) | 4.77% |

How the statement header reconciles: contributions 83,202,428.38 and interest 37,157,396.35 cover members + the fees pool only (welfare excluded). 83,202,428.38 + 37,157,396.35 - withdrawals 1,456,000.00 + welfare 1,035,489.57 = 119,939,314.30 (0.01 rounding). Member-only lifetime interest = 37,157,396.35 - fees interest 701,165.17 = 36,456,231.18.

## 3. What has been done

1. Repo set up with README, this handover, CHANGELOG.
2. `data/compiled_2026-07-30.csv` built from the compiled statement (48 members, ACC-FEES, ACC-WELFARE). Withdrawals stored as negatives (AWI-007 -1,455,000; ACC-FEES -1,000).
3. `tools/check_report.py` checks each row (interest columns = total interest; contributions + interest + withdrawal = total) and the control totals. Current result: PASS.
4. Annual Report draft v2 (`reports/`), corrections to the draft received 28 Nov 2026:
   - Highlights: member balances 117,289,397 (was 117,289,418).
   - Return: 8.6% annualised replaced with the 4.77% money-weighted return for Jan to Jul (Modified Dietz 4.7676%, XIRR 4.7688%) in the Chairlady's statement, highlights, section 5.3, basis of preparation and glossary.
   - Table 5.2: welfare pool shown separately at 1,035,489.57 (0.9%); note corrected (welfare income is not in the 37.16M interest).
   - Figure 4 donut: contributions net of withdrawals 81.75 / income 37.16 / welfare 1.04, giving 68.2% / 31.0% / 0.9%, consistent with table 5.2. Embedded chart data updated too.
   - Figures 5 and 7 and the section 6 concentration paragraph marked "provider labels to confirm".
5. Welfare Report 2026 drafted as a Town document on the 30 July position.
6. **Update 2 (28 Nov 2026):**
   - `source/` holds the originals as received: compiled statement PDF, Annual Report draft v1 (.docx), workbook v4 (.xlsx). Never edit these.
   - `workbook/AWI_Member_Contributions_Earnings_Cleaned_2026.xlsx` is now **v5**. Errors fixed:
     - Earnings & Balances showed 2026 interest as 0 and did not deduct Lydia Kasera's KES 1,455,000 withdrawal, so balances were understated by 5,321,134.17 and AWI-007 overstated by 1,455,000. Added column N (unallocated 2026 growth, from the compiled statement) and O (withdrawals paid); I = G + H + N, J = E + F + I - O. All 48 balances now tie to the compiled statement to the cent.
     - Summary showed total fund 114,997,403 (old fees figure, no welfare, no 2026 growth). Now members + fees (1,614,427.56) + welfare (1,035,489.57) = 119,939,314.30, with an "Agrees" check in B42.
     - Member Statement "As at" corrected from 4 August to 30 July 2026; Cover version v5; Reconciliation & Queries section 7 records the changes.
   - Annual Report draft v2 re-audited: the 48-row member appendix ties row by row and in total to the compiled statement; Figure 6 balance bands (10/5/13/14/2/4) confirmed; growth +11.1% and +10.2% confirmed; 1.44x and 44.7% confirmed.
   - `tools/check_workbook.py` added (PASS); `AGENTS.md` added with full rules for any agent; logos added to `assets/`.
7. **Update 3 (28 Nov 2026):**
   - Interest headings confirmed from the statement PDF header: Britam = 17,883,723.44, Jubilee MMF = 5,013,993.43, Jubilee FIF (Apr-Jul 2026) = 281,504.63, and two 2018-2023 columns (3,027,291.99 and 10,950,882.85). The Annual Report reading was right; workbook v4 / portal labels were one column off. Workbook Compiled tab headings, CSV headers and `check_report.py` corrected; "to confirm" removed from report Figures 5, 7 and section 6.
   - Legal name AWIVEST Enterprises Limited: workbook titles changed from "AWIVEST LTD"; report section 1 (AGM notice) and section 2 now name it.
   - Exits: Wigsby is not sure whether Lydia Kasera's remaining balance or Nelly Opiyo's balance has been paid. Report 5.5 now reads "Exiting ... payment of the remaining balance not yet confirmed" (was "Exited ... settled per the deed"). Both stay "Exiting" in the workbook.
   - Report: `reports/2026-11-28 AWIVEST Annual Report 2026 (draft v3).docx`.
8. **Update 4 (28 Nov 2026):**
   - Document standard added: `docs/DOCUMENT-STANDARD.md` (AWI palette, type, header/footer, tables, writing rules) and `tools/awi_docx.py` (python-docx helpers). All future documents follow it.
   - Director name confirmed as Everlyn Akelo Oketch; governance table corrected in report draft v4 (no other changes).
   - Treasurer data request drafted in the house style (`tools/build_data_request.py`).
9. **Update 5 (28 Nov 2026):**
   - `tools/build_reports.py` generates three reports from `data/` with assertions on every control total: Annual Report draft v5 (full rebuild in the house style, charts in AWI palette), Financial Report draft v1 (new: highlights, statement of members' funds with 31 Dec 2025 comparatives, statement of changes by pool, sources of value, income by provider, notes 6.1 to 6.11 presented with reference to IFRS principles, member appendix) and Welfare Report draft v2 (docx in house style).
   - Welfare pool shown without a 31 Dec 2025 comparative until the Treasurer confirms when the KES 1,000,000 was received (request A3).
   - No figures changed; both checks PASS.
10. **Update 6 (28 Nov 2026):**
   - Exit payments are a question to Dr. Agnes, not the Treasurer: data request v2 adds section 2 (Q1 Lydia Kasera remaining 6,208,245.71; Q2 Nelly Opiyo 7,865,698.84; Q3 expected date if unpaid; Q4 Treasurer name and email). Treasurer Part A renumbered (old A2 removed); Received column added; reference AWI/FIN/2026/DR-01.
   - All reports show the two exits the same way (`exit_block` in `build_reports.py`): balances still in the fund, "Question for Dr. Agnes" callout, and a side-by-side of not paid (48 accounts, fund 119,939,314.29) vs both paid (46 accounts, fund 105,865,369.74).
   - Document control table added to each report.
11. **Update 7 to 9 (28 Nov 2026):**
   - Minutes of the Chairlady call on Fri 27 Nov 2026: `minutes/2026-11-27 AWIVEST Minutes, Chairlady call (v2).docx` (short version; builder `tools/build_minutes_2026_11_27.py`). Actions: reports and work report by Fri 4 Dec (Moses); exit payments and Treasurer contact (Dr. Agnes); KOFISI party Fri 11 Dec; Mercy's team on social media week of 7 Dec; investment options paper on four scenarios.
   - Two emails to Dr. Agnes saved in `correspondence/` (minutes cover email; four draft documents with the exit question). Next: when she answers, rebuild the reports with `tools/build_reports.py`; any payment after 30 Jul 2026 goes in as a 2026 withdrawal in the 31 Dec figures.

## 3a. Investment strategy (minutes action 7)

Draft paper: `reports/2026-11-28 AWIVEST Investment Strategy Options (draft v1).docx`. Net return on KES 100M at current rates: S1 managers 8.57%; S2 direct government 11.53%; S3 half and half 10.38%; S4 fully self-managed 8.64% after about KES 3.18M staff and dealing costs. Recommendation: phase in S3, then S2/S4. Open: legal opinion (CIS rules, 50-member cap), tax opinion (corporation tax on company income), actual provider fees, manager and bank quotes. Refresh rates before the Board meeting.
Paper now at draft v2 (`reports/2026-11-28 AWIVEST Investment Strategy Options (draft v2).docx`). Draft Board resolutions and the manager scoring template (`reports/2026-12-18 ... Scoring Template.docx/.xlsx`) added 28 Nov.
Pack prepared 28 Nov: Board summary, draft IPS (`reports/`), RFP emails to GenAfrica, ICEA Lion, CIC, Old Mutual, Sanlam Allianz (due Fri 18 Dec), and opinion letters to an advocate and a tax adviser (`correspondence/`; names and addresses to fill in, signed by Dr. Agnes).

## 4. Open items

| # | Item | Owner |
|---|---|---|
| 1 | RESOLVED 28 Nov 2026: interest headings confirmed from the statement (Britam 17,883,723.44). Still to correct in the members portal `web/lib/interestSources.ts` (separate repo; labels one column off) | Portal developer |
| 2 | Contributions Aug to Dec 2026 with bank / M-PESA statements | Treasurer |
| 3 | Provider statements to 31 Dec 2026 (Britam, Jubilee MMF, Jubilee FIF) | Treasurer |
| 4 | Welfare: breakdown of the 1,000,000 contributions; claims paid after 30 Jul | Treasurer / Welfare lead |
| 5 | Exit settlements: Lydia Kasera (AWI-007) final, Nelly Opiyo (AWI-022) | Chairlady / Treasurer |
| 6 | Treatment of 2026 operating expenses (expense register v1.9, KES 395,124.45; 119,191.80 paid personally by Dr. Agnes) | Board |
| 7 | Board/committee meetings and attendance; office bearers; previous AGM minutes | Secretary |
| 8 | Audited financial statements 2026 | Auditor (Feb 2027) |
| 9 | Exit payments NOT confirmed (question with Dr. Agnes, data request section 2): Lydia Kasera (AWI-007) remaining 6,208,245.71 and Nelly Opiyo (AWI-022) 7,865,698.84. Get bank evidence (date, amount, reference) before marking either "Exited" | Treasurer / Chairlady |
| 10 | RESOLVED 28 Nov 2026: director is Everlyn Akelo Oketch (report draft v4 governance table corrected) | - |
| 11 | Member list: "Agnes' " (AWI-039) needs a full name (pending; asked in data request A5); Jennifer Barassa and Silper Pesa on the 2026 schedule have no balances | Treasurer |
| 12 | RESOLVED 28 Nov 2026: legal name is AWIVEST Enterprises Limited | - |
| 13 | Provider split of 2026 growth (workbook column N) once provider statements arrive | Treasurer |
| 14 | Treasurer name and email still unknown. Data request drafted (`reports/2026-11-28 AWIVEST Treasurer Data Request 2026 (v2).docx`: Part A by Fri 11 Dec 2026, Part B by Fri 15 Jan 2027); to be shared with Dr. Agnes for forwarding | Wigsby / Chairlady |

## 5. Rules

- The compiled statement is authoritative. Every report figure must tie to it (or, later, to the 31 Dec 2026 audited statements).
- Run `python tools/check_report.py` before every commit; it must print PASS.
- Portal exports: do NOT use `member_finances.opening_balance_2025` or `total_interest_2026` (overwritten by the 12 Sep 2026 re-import). Use `member_valuations` for period endpoints.
- Never invent figures; mark anything unconfirmed "Awaiting data" or "To confirm".
- Keep member names out of anything shared outside this private repo.

## 6. Update procedure

1. Add new source data under `data/` with a dated filename (for example `compiled_2026-12-31.csv`).
2. Update the control totals in `tools/check_report.py` if the reporting date changes; run it until PASS.
3. Update the report in `reports/` as a new dated version.
4. Update this file (sections 2 to 4) and add a CHANGELOG entry.
5. One commit to `main` naming what changed.
