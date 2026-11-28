"""Builds reports/2026-11-28 AWIVEST Treasurer Data Request 2026.docx in the house style.
Run from the repo root: python tools/build_data_request.py"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO

OUT = REPO / "reports" / "2026-11-28 AWIVEST Treasurer Data Request 2026 (v2).docx"
doc = AwiDoc(header="Year-end data request 2026")
doc.cover("Data request", "Year-end information for the 2026 Annual Report and Welfare Report")
doc.key_value([
    ("Reference", "AWI/FIN/2026/DR-01, version 2"),
    ("To", "The Treasurer, AWIVEST Enterprises Limited (name to be confirmed)"),
    ("Through", "Dr. Agnes A. Odinga, Founder and Chairlady"),
    ("From", "Moses Munyi, Digital and Systems Support"),
    ("Date", "Saturday 28 November 2026"),
    ("Responses requested", "Section 2 (Chairlady) and Part A by Friday 11 December 2026; Part B by Friday 15 January 2027"),
])

doc.h1("1  Purpose")
doc.para("The 2026 Annual Report and Welfare Report are drafted and reconcile to the AWI Final Compiled Statement "
         "2018 to July 2026, which shows a total fund value of KES 119,939,314.29 at 30 July 2026. To bring both "
         "reports to the full year ending 31 December 2026, we need the records listed below from the Treasurer.")
doc.para("The audited financial statements are due in February 2027, the AGM notice is planned for Saturday "
         "27 February 2027 and the AGM is proposed for Saturday 20 March 2027. Receiving this information on time "
         "lets the reports go to the Board and the auditor without delay.")

H = ["#", "Information required", "Format", "Used in", "Received"]
W = [1.0, 8.6, 3.2, 2.6, 1.6]
doc.h1("2  Questions for Dr. Agnes (Chairlady)")
doc.note("These questions are for the Chairlady. Please answer them before the request is passed to the Treasurer, or in the same reply.")
doc.data_table(["#", "Question", "Answer"], [
    ["Q1", ("Lydia Kasera (AWI-007). ", "The compiled statement shows KES 1,455,000.00 refunded in 2026 and a remaining balance of "
            "KES 6,208,245.71. Has the remaining balance been paid out? If yes: date, amount and bank reference."), ""],
    ["Q2", ("Nelly Opiyo (AWI-022). ", "The compiled statement shows her full balance of KES 7,865,698.84 still in the fund. "
            "Has it been paid out, in full or in part? If yes: date, amount and bank reference."), ""],
    ["Q3", ("If not yet paid. ", "When are the two payments expected, and from which account will they be made?"), ""],
    ["Q4", ("Treasurer. ", "Name and email address of the Treasurer, so the year-end request can be addressed to her directly."), ""],
], [1.0, 10.4, 5.6], first_col_accent=True)
doc.status_callout("Why this matters", "Until payment is confirmed, both members stay in the reports as exiting and their "
                   "KES 14,073,944.55 stays in the fund value. Once paid, the fund falls to KES 105,865,369.74 and the "
                   "member count to 46; no continuing member's balance changes.")

doc.h1("3  Part A: by Friday 11 December 2026")
doc.note("Records already available for the period since the compiled statement (30 July to 30 November 2026), "
         "plus items needed to close open queries. Tick the Received column as items are sent.")
doc.data_table(H, [r + [""] for r in [
    ["A1", ("Member contributions, August to November 2026. ", "Amount, date and member number for each payment."),
     "Excel, plus bank and M-PESA statements (PDF)", "Annual Report 4, 5"],
    ["A2", ("Welfare contributions breakdown. ", "How the KES 1,000,000.00 welfare contributions were received: by "
            "member and date, or confirmation that it was a single transfer."), "Excel or short note", "Welfare Report 3, 7"],
    ["A3", ("Welfare claims. ", "Any claims received, approved or paid after 30 July 2026, including any payments "
            "made outside the pooled welfare account."), "List with dates, amounts and approvers", "Welfare Report 5"],
    ["A4", ("Member register. ", "Full name of member AWI-039 (recorded in the statement only as \"Agnes'\"), and "
            "whether Jennifer Barassa and Silper Pesa, who appear on the 2026 schedule without balances, are members."),
     "Short note", "Appendix A; workbook"],
]], W, first_col_accent=True)

doc.h1("4  Part B: by Friday 15 January 2027")
doc.note("Year-end records, available once December 2026 statements are issued.")
doc.data_table(H, [r + [""] for r in [
    ["B1", ("Member contributions, December 2026. ", "Same detail as A1."),
     "Excel, plus bank and M-PESA statements (PDF)", "Annual Report 4, 5"],
    ["B2", ("Investment statements to 31 December 2026. ", "Britam, Jubilee Money Market Fund and Jubilee Fixed "
            "Income Fund, showing opening balance, deposits, withdrawals and income for 2026."),
     "Provider statements (PDF)", "Annual Report 5, 6; workbook column N"],
    ["B3", ("Bank statements to 31 December 2026. ", "All AWIVEST bank accounts."), "PDF", "Annual Report 5"],
    ["B4", ("Welfare pool, August to December 2026. ", "Contributions received, income earned by provider, and any "
            "disbursements."), "Excel or provider statements", "Welfare Report 3, 7"],
    ["B5", ("Operating expenses 2026. ", "Expenses and receipts to 31 December 2026, to update the expense register "
            "(v1.9, KES 395,124.45 to date)."), "Excel, receipts (PDF)", "Annual Report 5"],
]], W, first_col_accent=True)

doc.h1("5  How to send the information")
doc.bullet("Please send the files to Moses Munyi, copying Dr. Agnes Odinga.", lead="Where:")
doc.bullet("Label each file with its item number, for example \"B2 Britam statement Dec 2026.pdf\".", lead="Labelling:")
doc.bullet("If an item is not available or not applicable, a one-line note saying so is enough, so the item can be "
           "closed rather than left waiting.", lead="Gaps:")
doc.bullet("Any questions on this request can go to Moses Munyi.", lead="Questions:")

doc.h2("Thank you")
doc.para("Your support in closing these items is much appreciated. With this information the 2026 reports can be "
         "finalised for the Board, the auditor and members ahead of the AGM.")
doc.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  28 November 2026")
doc.save(OUT)
print("saved", OUT)
