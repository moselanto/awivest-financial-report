"""Builds the 2026 Financial Report, Welfare Report and Annual Report (draft v5) in the AWIVEST house style.
Run from the repo root: python tools/build_reports.py
Every figure ties to data/compiled_2026-07-30.csv and the audited compiled statement (see AGENTS.md section 3)."""
import csv, sys, statistics, tempfile
from decimal import Decimal as D
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, MAGENTA, PURPLE, GREY
import awi_charts as ch
from docx import Document

DATE = "2026-11-28"
TMP = Path(tempfile.mkdtemp())
OUT = REPO / "reports"

def k(x):  # KES with two decimals; negatives in brackets
    x = D(str(x)).quantize(D("0.01"))
    return f"({abs(x):,.2f})" if x < 0 else f"{x:,.2f}"

# ---------- data ----------
rows = list(csv.DictReader(open(REPO / "data" / "compiled_2026-07-30.csv")))
members = [r for r in rows if r["type"] == "member"]
fees = next(r for r in rows if r["member_no"] == "ACC-FEES")
welf = next(r for r in rows if r["member_no"] == "ACC-WELFARE")
MEM_TOTAL = sum(D(r["total"]) for r in members)
assert MEM_TOTAL == D("117289397.17"), MEM_TOTAL
FEES_TOTAL, WELF_TOTAL = D(fees["total"]), D(welf["total"])
FUND = D("119939314.29")          # per the compiled statement; components sum to .30 (source rounding)
EXITS = {r["member_no"]: D(r["total"]) for r in members if r["member_no"] in ("AWI-007", "AWI-022")}
EXIT_TOTAL = sum(EXITS.values())
INC = {"Earlier placements (2018 to 2023)": D("13978174.84"), "Britam (2024 to Jul 2026)": D("17883723.44"),
       "Jubilee Money Market Fund (2024 to Jul 2026)": D("5013993.43"), "Jubilee Fixed Income Fund (Apr to Jul 2026)": D("281504.63")}
INC_TOTAL = sum(INC.values())
CONTRIB_LIFE = D("83202428.38")
W_INC = {"Britam": D(welf["britam_2024_jul2026"]), "Jubilee Money Market Fund": D(welf["jubilee_mmf_2024_jul2026"]),
         "Jubilee Fixed Income Fund": D(welf["jubilee_fif_apr_jul2026"])}
W_CONTRIB = D(welf["contributions"])
bal = sorted([D(r["total"]) for r in members], reverse=True)
MEDIAN, AVG = statistics.median(bal), MEM_TOTAL / len(bal)
TOP10 = sum(bal[:10]) / MEM_TOTAL
BANDS = [("Under 0.5M", 0, 5e5), ("0.5M to 1M", 5e5, 1e6), ("1M to 2.5M", 1e6, 2.5e6), ("2.5M to 5M", 2.5e6, 5e6),
         ("5M to 7.5M", 5e6, 7.5e6), ("Over 7.5M", 7.5e6, 1e15)]
BAND_N = [sum(1 for b in bal if lo <= b < hi) for _, lo, hi in BANDS]

# appendix rows (opening, 2026 contributions, growth, withdrawal) from the reconciled Annual Report draft v4
src = Document(str(OUT / "2026-11-28 AWIVEST Annual Report 2026 (draft v4).docx"))
APPX = []
for t in src.tables:
    for r in t.rows:
        c = [x.text.strip() for x in r.cells]
        if c and c[0].startswith("AWI-") and len(c) >= 7:
            APPX.append(c[:7])
assert len(APPX) == 48
num = lambda s: D("0") if s in ("–", "-", "") else D(s.replace(",", ""))
assert sum(num(a[6]) for a in APPX) == MEM_TOTAL
OPEN, C26, G26, W26 = (sum(num(a[i]) for a in APPX) for i in (2, 3, 4, 5))
assert (OPEN, C26, G26, W26) == (D("106396145.00"), D("7027118.00"), D("5321134.17"), D("1455000.00"))


CONTINUING = len(members) - len(EXITS)

def doc_control(d, title, version):
    d.h2("Document control")
    d.key_value([("Document", title), ("Version", version), ("Date", "Saturday 28 November 2026"),
                 ("Status", "Draft for Board review. Not audited"),
                 ("Prepared by", "Moses Munyi, Digital and Systems Support"),
                 ("Reviewer", "Dr. Agnes A. Odinga, Founder and Chairlady"),
                 ("Open questions", "Exit payments (Lydia Kasera, Nelly Opiyo): with the Chairlady. Year-end data: with the Treasurer")])

def exit_block(d):
    """The two exiting members: payment status is a question to the Chairlady. Show both positions."""
    t = d.data_table(["Member", "Position in the compiled statement", "Balance (KES)", "Paid out?"], [
        ["Lydia Kasera (AWI-007)", "Exiting. Deed of Withdrawal 31 Jul 2026. KES 1,455,000.00 already refunded in 2026 and deducted", k(EXITS["AWI-007"]), "To confirm"],
        ["Nelly Opiyo (AWI-022)", "Exiting. Full balance still held in the fund", k(EXITS["AWI-022"]), "To confirm"],
        ["Total still held for exiting members", "", k(EXIT_TOTAL), ""]], [4.0, 7.6, 3.2, 2.2], number_cols=(2,))
    d.bold_last_row(t)
    d.status_callout("Question for Dr. Agnes", "Have the remaining balances of Lydia Kasera and Nelly Opiyo been paid "
                     "out? For each payment we need the date, amount and bank reference. Until this is confirmed, both "
                     "balances stay in the fund and both members are shown as exiting, not exited.")
    t = d.data_table(["Effect on the fund at 30 July 2026", "Not yet paid (as reported)", "If both paid in full"], [
        ["Member accounts in the fund", str(len(members)), str(CONTINUING)],
        ["Member balances (KES)", k(MEM_TOTAL), k(MEM_TOTAL - EXIT_TOTAL)],
        ["Fund value (KES)", k(FUND), k(FUND - EXIT_TOTAL)]], [7.0, 5.0, 5.0], number_cols=(1, 2))
    d.caption("Paying out the exits does not change any continuing member's balance; it only reduces the size of the fund. "
              "A payment made after 30 July 2026 will appear as a withdrawal in the 31 December 2026 figures.")

# ---------- charts ----------
CH = {}
CH["contrib"] = ch.bars(TMP / "c1.png", ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026*"],
                        [1.89, 10.31, 12.5, 11.43, 10.36, 7.94, 12.1, 2.79, 7.03], highlight_last=True)
CH["bridge"] = ch.bridge(TMP / "c3.png", [("31 Dec 2025", 107.97, "start"), ("Contributions", 7.03, "up"),
                         ("Investment\nincome", 5.36, "up"), ("Welfare pool", 1.04, "up"), ("Withdrawals", 1.46, "down"),
                         ("30 Jul 2026", 119.94, "end")])
CH["sources"] = ch.donut(TMP / "c4.png", ["Contributions (net)", "Investment income", "Welfare pool"],
                         [81.75, 37.16, 1.04])
CH["income"] = ch.hbars(TMP / "c5.png", ["Earlier placements\n(2018 to 2023)", "Britam\n(2024 to Jul 2026)",
                        "Jubilee MMF\n(2024 to Jul 2026)", "Jubilee FIF\n(Apr to Jul 2026)"],
                        [float(v) / 1e6 for v in INC.values()], colors=[ch.L, ch.P, ch.M, ch.G])
CH["bands"] = ch.bars(TMP / "c6.png", [b[0] for b in BANDS], BAND_N, fmt="{:.0f}", ylabel="Members")
CH["welfare"] = ch.hbars(TMP / "c8.png", ["Contributions", "Income: Britam", "Income: Jubilee MMF", "Income: Jubilee FIF"],
                         [float(W_CONTRIB), *[float(v) for v in W_INC.values()]], fmt="{:,.2f}", xlabel="KES",
                         colors=[ch.P, ch.M, ch.G, ch.L])
CH["budget"] = ch.hbars(TMP / "c9.png", ["Premises", "Secretariat and\nsystems support", "Technology", "Contingency (10%)",
                        "Annual General\nMeeting"], [460014, 300000, 195290, 101530, 60000], fmt="{:,.0f}", xlabel="KES",
                        colors=[ch.P, ch.M, ch.G, ch.L, ch.GR])

STATUS = "Draft for Board review"
SRC_NOTE = "Source: AWI Final Compiled Statement 2018 to July 2026 (audited position at 30 July 2026)."

def contents(doc, items):
    doc.h2("Contents")
    doc.data_table(["", "Section"], [[a, b] for a, b in items], [1.4, 15.6], first_col_accent=True)

# ======================================================================
# 1. FINANCIAL REPORT
# ======================================================================
def financial():
    d = AwiDoc(header="Financial Report 2026", status=STATUS)
    d.cover("Financial Report 2026", "Statement of members' funds and notes, position at 30 July 2026")
    d.key_value([("Entity", "African Women Investors (AWIVEST), registered as AWIVEST Enterprises Limited"),
                 ("Reporting date", "30 July 2026, with comparatives at 31 December 2025"),
                 ("Currency", "Kenya Shillings (KES)"),
                 ("Status", "Draft, unaudited. To be updated to 31 December 2026 and replaced by audited figures"),
                 ("Prepared for", "The Board of Directors and members")])
    d.status_callout("Draft", "Figures are at 30 July 2026, the latest audited position. The full-year statements to "
                     "31 December 2026 will follow when the data listed in Note 11 is received.")
    doc_control(d, "AWIVEST Financial Report 2026", "Draft v2")
    contents(d, [("1", "Financial highlights"), ("2", "Statement of members' funds"), ("3", "Statement of changes in members' funds"),
                 ("4", "Sources of fund value since 2018"), ("5", "Investment income"), ("6", "Notes to the financial information"),
                 ("A", "Appendix: member balances")])
    d.page_break()

    d.h1("1  Financial highlights")
    d.kpi_tiles([("KES 119.94M", "Fund value at 30 July 2026 (31 Dec 2025: KES 107.97M)"),
                 ("+11.1%", "Growth in fund value since 31 December 2025"),
                 ("4.77%", "Money-weighted return on member capital, Jan to Jul 2026 (not annualised)"),
                 ("KES 7.03M", "Member contributions, Jan to Jul 2026"),
                 ("KES 5.32M", "Investment growth on member balances, Jan to Jul 2026"),
                 ("1.44x", "Fund value for every shilling contributed since 2018")])
    d.para("In plain terms: members' money grew from KES 107.97 million to KES 119.94 million in the first seven months of "
           "2026. About KES 7.03 million came from new contributions and KES 5.36 million from investment income; one "
           "partial exit refund of KES 1.455 million was paid out. Two members are exiting; whether their remaining balances "
           "(KES 14.07 million in total) have been paid out is being confirmed with the Chairlady (Note 6.6).")

    d.h1("2  Statement of members' funds")
    d.para("What the fund holds on behalf of members, by pool.", 9.5, color=GREY)
    t = d.data_table(["", "Note", "30 Jul 2026 (KES)", "31 Dec 2025 (KES)"], [
        ["Member balances (48 accounts)", "6.3", k(MEM_TOTAL), k(OPEN)],
        ["Membership fees pool", "6.4", k(FEES_TOTAL), k("1574140.00")],
        ["Welfare pool", "6.5", k(WELF_TOTAL), "Note 6.5"],
        ["Total members' funds (fund value)", "6.2", k(FUND), k("107970285.00")]],
        [7.6, 1.4, 4.0, 4.0], number_cols=(2, 3))
    d.bold_last_row(t)
    d.caption("The components add to KES 119,939,314.30; the compiled statement shows 119,939,314.29. The KES 0.01 "
              "difference is rounding in the source. " + SRC_NOTE)
    t = d.data_table(["Of which", "30 Jul 2026 (KES)"], [
        ["Balances of the two exiting members, payment status to be confirmed (Note 6.6)", k(EXIT_TOTAL)],
        ["Fund value attributable to continuing members and pools", k(FUND - EXIT_TOTAL)]], [13.0, 4.0], number_cols=(1,))
    d.bold_last_row(t)

    d.h1("3  Statement of changes in members' funds")
    d.para("How each pool moved from 1 January to 30 July 2026.", 9.5, color=GREY)
    t = d.data_table(["KES", "Member balances", "Fees pool", "Welfare pool", "Total"], [
        ["At 31 December 2025", k(OPEN), k("1574140.00"), "-", k("107970285.00")],
        ["Contributions received", k(C26), "-", "Note 6.5", k(C26)],
        ["Investment income", k(G26), k("41287.56"), "-", k(G26 + D("41287.56"))],
        ["Welfare pool recognised (contributions and income)", "-", "-", k(WELF_TOTAL), k(WELF_TOTAL)],
        ["Withdrawals and refunds paid", k(-W26), k("-1000.00"), "-", k(-W26 - 1000)],
        ["At 30 July 2026", k(MEM_TOTAL), k(FEES_TOTAL), k(WELF_TOTAL), k(MEM_TOTAL + FEES_TOTAL + WELF_TOTAL)]],
        [5.4, 3.2, 2.6, 2.6, 3.2], number_cols=(1, 2, 3, 4), size=9)
    d.bold_last_row(t)
    d.figure_title("Figure 1  Fund value bridge, 31 December 2025 to 30 July 2026 (KES millions)")
    d.picture(CH["bridge"], 16.5)
    d.caption("Withdrawals: KES 1,455,000.00 partial refund to Lydia Kasera (AWI-007) and a KES 1,000.00 bank withdrawal "
              "from the fees pool. Investment income includes KES 41,287.56 earned on the fees pool.")

    d.h1("4  Sources of fund value since 2018")
    t = d.data_table(["Component", "KES", "Share"], [
        ["Member contributions, 2018 to July 2026", k(CONTRIB_LIFE), "69.4%"],
        ["Investment income, 2018 to July 2026", k("37157396.35"), "31.0%"],
        ["Less: withdrawals", k("-1456000.00"), "(1.2%)"],
        ["Welfare pool (including KES 35,489.57 income)", k(WELF_TOTAL), "0.9%"],
        ["Total fund value", k(FUND), "100.0%"]], [10.0, 4.4, 2.6], number_cols=(1, 2))
    d.bold_last_row(t)
    d.figure_title("Figure 2  Sources of fund value (KES millions)")
    d.picture(CH["sources"], 15.5)
    d.para("For every shilling members have contributed since 2018, the fund is now worth KES 1.44. Investment income has "
           "added 44.7% on top of contributions.")

    d.h1("5  Investment income")
    rows_ = [[n.split(" (")[0], n.split(" (")[1].rstrip(")"), k(v), f"{v / INC_TOTAL:.1%}"] for n, v in INC.items()]
    rows_.append(["Total investment income", "", k(INC_TOTAL), "100.0%"])
    t = d.data_table(["Source", "Period", "KES", "Share"], rows_, [6.2, 4.2, 4.0, 2.6], number_cols=(2, 3))
    d.bold_last_row(t)
    d.caption("Provider headings as shown in the compiled statement. Totals 37,157,396.34 against 37,157,396.35 in the "
              "statement header (rounding). Includes income on the fees pool (KES 701,165.17); excludes welfare pool income.")
    d.figure_title("Figure 3  Lifetime investment income by source (KES millions)")
    d.picture(CH["income"], 16)
    d.para("Britam generated 48.1% of lifetime income and about 77% of income earned since 2024. This concentration is "
           "the main investment risk and is addressed in the Annual Report (Investment review and Risk management).")

    d.page_break()
    d.h1("6  Notes to the financial information")
    d.h2("6.1  Reporting entity and basis of preparation")
    d.para("African Women Investors (AWIVEST), registered as AWIVEST Enterprises Limited, is an investment community "
           "that pools members' contributions and places them with regulated collective investment schemes in Kenya.")
    d.para("This financial information is presented with reference to the presentation principles of International "
           "Financial Reporting Standards (IFRS): comparatives, a statement of changes, explanatory notes and disclosure "
           "of related parties and subsequent events. It is management information and is not a complete set of IFRS "
           "financial statements. The audited financial statements for the year ending 31 December 2026 are due in "
           "February 2027 and will take precedence.")
    d.para("The source of all balances is the AWI Final Compiled Statement 2018 to July 2026, treated as authoritative. "
           "It agrees to the 31 December 2025 member statements and the 2026 contribution schedule.")
    d.h2("6.2  Accounting policies")
    for lead, txt in [("Contributions", "are recognised when received in AWIVEST's accounts and credited to the member's balance."),
                      ("Investment income", "is recognised as reported by each provider and allocated to members' balances "
                       "and to the pools in proportion to their holdings."),
                      ("Withdrawals and refunds", "are recognised when paid. An exiting member's balance remains in her "
                       "account until payment is evidenced by the bank."),
                      ("Pools", "The membership fees pool and the welfare pool are held separately and do not form part "
                       "of any member's balance."),
                      ("Return", "Return on member capital is money-weighted (Modified Dietz 4.7676%, cross-checked by "
                       "XIRR 4.7688%) for 1 January to 30 July 2026 and is not annualised.")]:
        d.bullet(txt, lead=lead)
    d.h2("6.3  Member balances")
    d.para(f"48 member accounts, totalling KES {k(MEM_TOTAL)}. The median balance is KES {k(MEDIAN)} and the average "
           f"is KES {k(AVG)}. The ten largest accounts hold {TOP10:.0%} of member balances.")
    d.figure_title("Figure 4  Number of members by balance at 30 July 2026 (KES)")
    d.picture(CH["bands"], 15)
    d.h2("6.4  Membership fees pool")
    d.para(f"Fees collected since 2018 of KES {k(fees['contributions'])}, plus investment income of KES "
           f"{k(fees['total_interest'])}, less a bank withdrawal of KES 1,000.00, giving KES {k(FEES_TOTAL)}.")
    d.h2("6.5  Welfare pool")
    d.para(f"Contributions of KES {k(W_CONTRIB)} and investment income of KES {k(welf['total_interest'])}, with no "
           f"disbursements recorded, giving KES {k(WELF_TOTAL)}. The dates on which the contributions were received are "
           "awaiting confirmation from the Treasurer, so the pool is shown as recognised in 2026 without a 31 December "
           "2025 comparative. Full detail is in the Welfare Report 2026.")
    d.h2("6.6  Members exiting the fund")
    exit_block(d)
    d.h2("6.7  Operating expenses")
    d.para("Operating expenses are recorded in a separate company expense register (version 1.9: KES 395,124.45 for 2026 "
           "to date) and have not been charged to members' funds. Whether they are borne by the company, charged to the "
           "fund or treated as a director's advance is a decision for the Board.")
    d.h2("6.8  Related parties")
    d.para("Of the 2026 operating expenses, KES 119,191.80 was paid personally by Dr. Agnes A. Odinga, Founder and "
           "Chairlady. Directors who are members hold their balances on the same terms as all other members.")
    d.h2("6.9  Events after the reporting date")
    d.para("Information for 1 August to 31 December 2026 (contributions, investment income, welfare movements, exit "
           "settlements and expenses) has been requested from the Treasurer and will be reflected in the full-year statements.")
    d.h2("6.10  Rounding")
    d.para("Amounts are shown to the cent as in the source. Differences of KES 0.01 between totals are rounding in the "
           "compiled statement.")
    d.h2("6.11  Information awaited")
    d.data_table(["#", "Information", "Owner", "Due"], [
        ["1", "Contributions August to December 2026, with bank and M-PESA statements", "Treasurer", "11 Dec 2026 / 15 Jan 2027"],
        ["2", "Provider statements to 31 December 2026 (Britam, Jubilee MMF, Jubilee FIF)", "Treasurer", "15 Jan 2027"],
        ["3", "Whether the exit balances of Lydia Kasera and Nelly Opiyo have been paid, with date, amount and reference", "Dr. Agnes (Chairlady)", "11 Dec 2026"],
        ["4", "Operating expenses and receipts to 31 December 2026", "Treasurer", "15 Jan 2027"],
        ["5", "Audited financial statements 2026", "Auditor", "February 2027"]], [1.0, 9.0, 3.4, 3.6], first_col_accent=True)

    d.page_break()
    appendix(d)
    d.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  Draft, 28 November 2026")
    p = OUT / f"{DATE} AWIVEST Financial Report 2026 (draft v2).docx"; d.save(p); return p

def appendix(d, letter="A"):
    d.h1(f"{letter}  Appendix: member balances (KES)")
    d.note("Confidential to members. Each member can view her own statement on the members' portal.")
    body = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6]] for a in APPX]
    body.append(["", "Total (48 accounts)", k(OPEN), k(C26), k(G26), k(W26), k(MEM_TOTAL)])
    t = d.data_table(["No.", "Member", "31 Dec 2025", "2026 contrib.", "2026 growth", "2026 withdrawn", "30 Jul 2026"],
                     body, [1.6, 4.0, 2.5, 2.2, 2.1, 2.2, 2.4], number_cols=(2, 3, 4, 5, 6), size=7.5)
    d.bold_last_row(t)

# ======================================================================
# 2. WELFARE REPORT
# ======================================================================
def welfare():
    d = AwiDoc(header="Welfare Fund Report 2026", status=STATUS, footer_title="AWIVEST Welfare Fund Report 2026")
    d.cover("Welfare Fund Report 2026", "Position at 30 July 2026 and proposed welfare policy")
    d.key_value([("Fund", "AWIVEST Welfare Fund (pooled account)"), ("Reporting date", "30 July 2026"),
                 ("Status", "Draft for Board review; to be updated to 31 December 2026"),
                 ("For decision at", "Annual General Meeting, Saturday 20 March 2027 (proposed)")])
    doc_control(d, "AWIVEST Welfare Fund Report 2026", "Draft v3")
    d.h1("1  Summary")
    d.kpi_tiles([(f"KES {WELF_TOTAL / 1000000:.2f}M", "Welfare fund balance at 30 July 2026"),
                 (f"KES {k(W_CONTRIB)}", "Contributions received"),
                 (f"KES {k(welf['total_interest'])}", "Investment income earned (3.55% of contributions)")])
    d.para("The Welfare Fund supports members and their immediate families during bereavement, illness and other "
           "hardship. It is held as a separate pooled account, is not part of any member's investment balance and does "
           "not affect members' individual statements. It is invested alongside the main portfolio with the same "
           "regulated collective investment schemes, so it earns income while it waits to be used.")
    d.para(f"At 30 July 2026 the fund stood at KES {k(WELF_TOTAL)}. No payments from the pool are recorded up to that "
           f"date. The pool is about {WELF_TOTAL / FUND:.1%} of the total AWIVEST fund value of KES {k(FUND)}.")

    d.h1("2  Welfare fund position at 30 July 2026")
    t = d.data_table(["Line item", "KES"], [
        ["Welfare contributions received", k(W_CONTRIB)],
        *[[f"Add: income earned, {n}", k(v)] for n, v in W_INC.items()],
        ["Less: welfare disbursements recorded", k(0)],
        ["Welfare fund balance at 30 July 2026", k(WELF_TOTAL)]], [12.5, 4.5], number_cols=(1,))
    d.bold_last_row(t)
    d.caption(SRC_NOTE)
    d.figure_title("Figure 1  Welfare fund build-up (KES)")
    d.picture(CH["welfare"], 16)

    d.h1("3  Income by provider")
    t = d.data_table(["Provider", "Income (KES)", "Share"],
                     [[n, k(v), f"{v / D(welf['total_interest']):.1%}"] for n, v in W_INC.items()] +
                     [["Total", k(welf["total_interest"]), "100.0%"]], [10.0, 4.4, 2.6], number_cols=(1, 2))
    d.bold_last_row(t)
    d.caption("Provider names follow the column headings of the compiled statement (Britam Interest, Jubilee MMF "
              "Interest and Jubilee FIF, April to July 2026).")

    d.h1("4  Register of welfare support")
    d.para("The compiled statement records no payments from the welfare pool up to 30 July 2026. The register below is "
           "the standing record of every welfare payment; each payment must be entered and reported at every General Meeting.")
    d.data_table(["No.", "Date of request", "Member (AWI No.)", "Type of support", "Approved (KES)", "Approved by", "Date paid", "Reference"],
                 [[str(i), "", "", "", "", "", "", ""] for i in range(1, 5)] + [["", "Total disbursed", "", "", "0.00", "", "", ""]],
                 [1.0, 2.2, 2.4, 2.6, 2.2, 2.4, 2.0, 2.2], size=8.5)
    d.note("Types of support: bereavement (member); bereavement (immediate family); hospitalisation (member); other "
           "hardship (Board discretion). Claims filed on the members' portal are reviewed by staff; only the Admin or the "
           "Chairlady can mark a claim as paid, and each decision is written to the audit log.")
    d.status_callout("Awaiting data", "Any welfare claims received, approved or paid after 30 July 2026, including "
                     "payments made outside the pooled account (Treasurer and Welfare lead).")

    d.h1("5  Proposed welfare policy")
    d.para("For adoption at the Annual General Meeting.", 9.5, color=GREY)
    d.data_table(["Area", "Proposal"], [
        ["Purpose", "To support members and their immediate families in times of bereavement, illness and hardship"],
        ["Eligibility", "Members in good standing, enrolled in the welfare scheme, whose contributions have been up to date for at least six months"],
        ["Support covered", "Bereavement of a member or an immediate family member (spouse, child, parent); hospitalisation of a member; other hardship at the Board's discretion"],
        ["Limits", "A fixed amount per event, set by the AGM each year; total payouts capped at 30% of the welfare balance in any one year"],
        ["How to apply", "A written request to the Secretariat, or a claim on the members' portal, with supporting documents (for example a burial permit or hospital invoice)"],
        ["Approval", "Any two of the Chairlady, Treasurer and Secretary; a decision within seven days of a complete request"],
        ["Payment", "Within seven days of approval, to an account in the member's name or a named beneficiary"],
        ["Funding", "An annual welfare contribution per member, set by the AGM, plus income earned on the pool"],
        ["Investment", "Low-risk, liquid instruments so that claims can be paid quickly"],
        ["Records and reporting", "Every request, decision and payment logged in the register; a welfare statement at every General Meeting and a full report in the Annual Report"],
        ["Review", "Reviewed by the Board every year; changes put to the AGM"]], [3.6, 13.4])

    d.h1("6  Decisions for members at the AGM")
    d.data_table(["#", "Decision", "Proposed"], [
        ["1", "To adopt the welfare policy in section 5", "For approval"],
        ["2", "To set the annual welfare contribution per member for 2027", "KES ______ (Board to propose)"],
        ["3", "To set the fixed support amount per event for 2027", "KES ______ (Board to propose)"]], [1.0, 10.5, 5.5],
        first_col_accent=True)

    d.h1("7  Information awaited")
    d.data_table(["#", "Information required", "Owner", "Status"], [
        ["1", "Breakdown of the KES 1,000,000 contributions, by member and date, or confirmation of a single transfer", "Treasurer", "Requested (A3)"],
        ["2", "Welfare claims received, approved or paid after 30 July 2026", "Treasurer / Welfare lead", "Requested (A4)"],
        ["3", "Welfare contributions, income and disbursements, August to December 2026", "Treasurer", "Requested (B4)"],
        ["4", "Number of members enrolled in the welfare scheme", "Secretary", "Requested"],
        ["5", "Confirmation of provider labels for the interest columns", "Treasurer", "Resolved from statement headings"],
        ["6", "Welfare pool balance at 31 December 2026, per the audited statements", "Auditor", "Due February 2027"]],
        [1.0, 9.4, 3.6, 3.0], first_col_accent=True)
    d.h2("Position at 31 December 2026 (to be completed)")
    t = d.data_table(["Line item", "KES"], [["Balance at 30 July 2026", k(WELF_TOTAL)],
                     ["Add: contributions, August to December 2026", "Awaiting data"],
                     ["Add: income, August to December 2026", "Awaiting data"],
                     ["Less: disbursements, August to December 2026", "Awaiting data"],
                     ["Balance at 31 December 2026", "Awaiting data"]], [12.5, 4.5], number_cols=(1,))
    d.bold_last_row(t)
    d.h1("8  Basis of preparation")
    d.bullet("The source is the AWI Final Compiled Statement 2018 to July 2026, which is treated as authoritative.")
    d.bullet("The welfare pool is reported separately from member balances and from the membership fees pool.")
    d.bullet("Figures are in Kenya Shillings and are not yet audited for the full year.")
    d.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  Draft, 28 November 2026")
    p = OUT / f"{DATE} AWIVEST Welfare Report 2026 (draft v3).docx"; d.save(p); return p


# ======================================================================
# 3. ANNUAL REPORT (draft v5)
# ======================================================================
def annual():
    d = AwiDoc(header="Annual Report 2026", status=STATUS, footer_title="AWIVEST Annual Report 2026")
    d.cover("Annual Report 2026", "Building wealth together: disciplined, transparent and growing")
    d.key_value([("Annual General Meeting", "Saturday 20 March 2027, 5:00 PM EAT (proposed)"),
                 ("Venue", "KOFISI Keystone Park, 95 Riverside Drive, Nairobi, and online"),
                 ("Figures", "At 30 July 2026, the latest audited position; to be updated to 31 December 2026"),
                 ("Contact", "info@awivest.com  |  www.awivest.com  |  P.O. Box 4801-00100, Nairobi, Kenya")])
    d.kpi_tiles([("KES 119.94M", "Fund value at 30 July 2026"), ("+11.1%", "Growth since 31 December 2025"),
                 ("48", "Member accounts, reconciled to the cent"), ("KES 83.20M", "Lifetime member contributions"),
                 ("KES 37.16M", "Lifetime investment income"), ("KES 1.04M", "Welfare fund")])
    doc_control(d, "AWIVEST Annual Report 2026", "Draft v6")
    contents(d, [("1", "Notice of Annual General Meeting"), ("2", "AWIVEST at a glance"), ("3", "Chairlady's statement"),
                 ("4", "Performance highlights"), ("5", "Financial review"), ("6", "Investment review"),
                 ("7", "Welfare fund"), ("8", "Governance"), ("9", "Risk management"), ("10", "Operations and progress in 2026"),
                 ("11", "Looking ahead: 2027"), ("12", "Resolutions for members' approval"),
                 ("13", "Basis of preparation and information awaited"), ("A", "Appendix: member balances"), ("B", "Glossary")])
    d.page_break()

    d.h1("1  Notice of Annual General Meeting")
    d.para("NOTICE IS HEREBY GIVEN that the Annual General Meeting of African Women Investors (AWIVEST Enterprises "
           "Limited) for the financial year ended 31 December 2026 will be held on Saturday 20 March 2027 at 5:00 PM "
           "East Africa Time at KOFISI Keystone Park, 95 Riverside Drive, Nairobi, and online for members abroad, to "
           "transact the business set out below.")
    d.data_table(["#", "Agenda item", "Lead", "Time"], [
        ["1", "Call to order, opening prayer and confirmation of quorum", "Chairlady", "10 min"],
        ["2", "Adoption of the agenda", "Chairlady", "5 min"],
        ["3", "Minutes of the previous General Meeting and matters arising", "Secretary", "15 min"],
        ["4", "Chairlady's statement", "Chairlady", "15 min"],
        ["5", "Financial review and audited accounts for 2026", "Treasurer", "30 min"],
        ["6", "Welfare fund report", "Treasurer / Welfare lead", "15 min"],
        ["7", "Governance and risk report", "Secretary", "15 min"],
        ["8", "2027 strategic plan and budget", "Chairlady / Board", "30 min"],
        ["9", "Resolutions and voting", "Chairlady", "20 min"],
        ["10", "Election or confirmation of office bearers", "Returning officer", "15 min"],
        ["11", "Any other business and closing", "Chairlady", "10 min"]], [1.0, 9.6, 4.2, 2.2], first_col_accent=True)
    d.h2("Notes for members")
    d.bullet("Members may attend in person or online. The online link will be sent with the meeting pack.", lead="Attendance:")
    d.bullet("A member who cannot attend may appoint a proxy using the form in the meeting pack, lodged with the "
             "Secretary at least 48 hours before the meeting.", lead="Proxies:")
    d.bullet("The meeting pack, including the audited accounts, will be circulated by Saturday 13 March 2027.", lead="Papers:")
    d.bullet("Please send questions to info@awivest.com before the meeting.", lead="Questions:")
    d.para("By order of the Board", bold=True, color=PURPLE, before=6, after=0)
    d.caption("Secretary  |  Date of notice: Saturday 27 February 2027 (proposed)")

    d.h1("2  AWIVEST at a glance")
    d.para("African Women Investors (AWIVEST), registered as AWIVEST Enterprises Limited, is an investment community of "
           "African women founded in Nairobi in 2018. It pools members' regular contributions and invests them with "
           "regulated providers to build long-term wealth. Members are based in Kenya and across the diaspora.")
    d.key_value([("Our mission", "To grow the wealth of African women through disciplined saving, prudent investment and mutual support."),
                 ("Our vision", "A leading, well-governed investment community of African women, trusted across Africa and the diaspora."),
                 ("Our values", "Integrity, transparency, discipline, sisterhood and accountability.")])
    d.h2("Our journey")
    d.data_table(["Year", "Milestone"], [
        ["2018", "AWIVEST founded in Nairobi; first contributions pooled"],
        ["2019 to 2021", "Rapid membership growth; contributions above KES 10M each year"],
        ["2022 to 2023", "Steady investing through a challenging economic period"],
        ["2024", "Investments placed with Britam and the Jubilee Money Market Fund"],
        ["2025", "Fund value reaches KES 107.97M at 31 December"],
        ["2026", "Office at KOFISI; all balances reconciled; governance framework and members' portal prepared; Jubilee Fixed Income Fund added"]],
        [3.2, 13.8], first_col_accent=True)

    d.h1("3  Chairlady's statement")
    for t in ["Dear Members,",
              "It is my privilege to present the 2026 Annual Report of African Women Investors. Since 2018 we have grown "
              "from a small circle of committed women into a disciplined investment community of 48 member accounts, with "
              "a fund value of KES 119.94 million at 30 July 2026.",
              "2026 has been a year of building strong foundations. We secured our first office at KOFISI Keystone Park, "
              "reconciled every member balance to our audited statements to the cent, prepared a full governance "
              "framework, and built a members' portal that will give every member secure, real-time access to her statement.",
              "Our investments continued to work for us. In the first seven months of 2026, members contributed KES 7.03 "
              "million and the fund earned KES 5.32 million on member balances, a money-weighted return of 4.77% for the "
              "seven months. Our welfare fund stands at KES 1.04 million, ready to support members in times of need.",
              "Two members, Lydia Kasera and Nelly Opiyo, are leaving the fund, and we thank them for the part they played in our journey.",
              "For 2027 our focus is clear: take the members' portal live, put our governance framework into practice, "
              "diversify our investments responsibly and prepare AWIVEST for its next stage of growth.",
              "Thank you for your trust, your commitment and your contributions. Together, we are proving what African women can build."]:
        d.para(t)
    d.para("Dr. Agnes A. Odinga, PhD, MBA", 11, True, PURPLE, 0, 6)
    d.caption("Founder and Chairlady, African Women Investors")
    d.status_callout("Awaiting data", "Update the fund value, full-year contributions and return once the 31 December 2026 figures are received.")

    d.h1("4  Performance highlights")
    d.data_table(["Indicator", "31 Dec 2025", "30 Jul 2026", "31 Dec 2026", "Change"], [
        ["Fund value (KES)", "107,970,285", "119,939,314", "Awaiting data", "+11.1%"],
        ["Member balances (KES)", "106,396,145", "117,289,397", "Awaiting data", "+10.2%"],
        ["Contributions in year (KES)", "2,791,198", "7,027,118", "Awaiting data", "7 months"],
        ["Growth on member balances (KES)", "n/a", "5,321,134", "Awaiting data", "7 months"],
        ["Money-weighted return", "n/a", "4.77%", "Awaiting data", "Jan to Jul"],
        ["Welfare fund (KES)", "n/a", "1,035,490", "Awaiting data", "New"],
        ["Member accounts", "48", "48", "Awaiting data", "2 exiting, payment to confirm"]], [5.2, 2.9, 2.9, 3.0, 3.0], number_cols=(1, 2, 3))
    d.caption("Member balances at 30 July 2026 are after the 2026 partial refund to Lydia Kasera. The return is "
              "money-weighted on the 48 member accounts, 1 January to 30 July 2026 (Modified Dietz, cross-checked by XIRR); not annualised.")
    d.figure_title("Figure 1  Member contributions by year (KES millions)")
    d.picture(CH["contrib"], 16)
    d.caption("Source: AWI Master File v8, annual contributions excluding membership fees. *2026 covers January to July. "
              "Year-tagged records total KES 76.35M; the audited lifetime figure of KES 83.20M is authoritative, the "
              "difference being deposits not yet tagged to a year.")

    d.h1("5  Financial review")
    d.para("This review explains how the fund moved in 2026, what it is made of and where its income comes from. Full "
           "statements and notes are in the separate Financial Report 2026.")
    d.h2("5.1  Movement in fund value, 1 January to 30 July 2026")
    t = d.data_table(["Line item", "KES"], [
        ["Fund value at 31 December 2025", k("107970285.00")],
        ["Add: member contributions", k(C26)],
        ["Add: investment income on member balances", k(G26)],
        ["Add: income on membership fees pool", k("41287.56")],
        ["Add: welfare pool (contributions and income)", k(WELF_TOTAL)],
        ["Less: exit refund paid (Lydia Kasera)", k(-W26)],
        ["Less: membership fees pool withdrawal (bank)", k("-1000.00")],
        ["Fund value at 30 July 2026", k(FUND)]], [12.5, 4.5], number_cols=(1,))
    d.bold_last_row(t)
    d.caption("Reconciles to the compiled statement within KES 0.01 (rounding).")
    d.figure_title("Figure 2  Fund value bridge (KES millions)")
    d.picture(CH["bridge"], 16.5)
    d.h2("5.2  What the fund is made of")
    d.figure_title("Figure 3  Sources of fund value since 2018 (KES millions)")
    d.picture(CH["sources"], 15.5)
    d.para("For every shilling members have contributed since 2018, the fund is now worth KES 1.44. Investment income has "
           "added 44.7% on top of contributions, which shows the value of staying invested.")
    d.h2("5.3  Investment income and return")
    rows_ = [[n.split(" (")[0], n.split(" (")[1].rstrip(")"), k(v), f"{v / INC_TOTAL:.1%}"] for n, v in INC.items()]
    rows_.append(["Total investment income", "", k(INC_TOTAL), "100.0%"])
    t = d.data_table(["Source", "Period", "KES", "Share"], rows_, [6.2, 4.2, 4.0, 2.6], number_cols=(2, 3))
    d.bold_last_row(t)
    d.para("The money-weighted return on member capital from 1 January to 30 July 2026 was 4.77%. Member capital grew "
           "from KES 106.40M to KES 117.29M after contributions of KES 7.03M and a withdrawal of KES 1.455M. This is a "
           "seven-month figure and is not annualised.")
    d.h2("5.4  Members' balances")
    d.figure_title("Figure 4  Number of members by balance at 30 July 2026 (KES)")
    d.picture(CH["bands"], 15)
    d.para(f"The median member balance is KES {MEDIAN:,.0f} and the average is KES {AVG:,.0f}. The ten largest accounts "
           f"hold {TOP10:.0%} of member balances, so growing the number of regular contributors is a priority for 2027.")
    d.h2("5.5  Members exiting the fund")
    d.para("Two members are leaving AWIVEST. Their balances are still included in the fund value above.")
    exit_block(d)

    d.h1("6  Investment review")
    d.para("AWIVEST invests members' funds with regulated collective investment schemes in Kenya. In 2026 funds were "
           "held with Britam, the Jubilee Money Market Fund and, from April 2026, the Jubilee Fixed Income Fund. The "
           "Investment Policy Statement prepared in July 2026 sets how funds are placed, the limits per provider and how "
           "performance is reviewed.")
    d.figure_title("Figure 5  Lifetime investment income by source (KES millions)")
    d.picture(CH["income"], 16)
    d.h2("Allocation and concentration")
    d.para("Britam generated 48% of lifetime income and about 77% of income since 2024. Relying this heavily on one "
           "provider increases risk. The move into the Jubilee Fixed Income Fund was a first step towards balance, and "
           "the 2027 plan continues it within limits set by the Investment Committee.")
    d.h2("Outlook")
    d.bullet("Interest rates in Kenya have eased (Central Bank Rate 8.75% in October 2026), so money market yields are "
             "likely to drift lower. Fixed income funds and government securities can help lock in returns.")
    d.bullet("The Investment Committee will review allocations every quarter and report at each General Meeting.")
    d.bullet("Any new asset class, such as listed equities or real estate, will only be considered under the Investment "
             "Policy Statement and with Board approval.")
    d.status_callout("Awaiting data", "Closing balance with each provider, yield earned in 2026 and allocation against "
                     "Investment Policy Statement limits, from the provider statements.")

    d.h1("7  Welfare fund")
    d.para(f"The welfare fund supports members and their families during bereavement, illness and other hardship. It is "
           f"held as a separate pool. At 30 July 2026 it stood at KES {k(WELF_TOTAL)}: contributions of KES "
           f"{k(W_CONTRIB)} and income of KES {k(welf['total_interest'])}, with no payments recorded. The full Welfare "
           f"Fund Report 2026, including the proposed welfare policy for adoption, accompanies this report.")
    d.figure_title("Figure 6  Welfare fund build-up (KES)")
    d.picture(CH["welfare"], 16)

    d.h1("8  Governance")
    d.para("Good governance protects members' money and builds trust. In 2026 the Board prepared a full governance "
           "framework, grounded in the Companies Act, 2015, for adoption at this meeting.")
    d.h2("Board of Directors")
    d.data_table(["Director", "Role", "Status in 2026"], [
        ["Dr. Agnes A. Odinga, PhD, MBA", "Founder and Chairlady", "Serving"],
        ["Rachel Anyango Mirindo", "Director", "Serving"],
        ["Everlyn Akelo Oketch", "Director", "Serving"],
        ["Lydia Adhiambo Kasera", "Director", "Withdrew, 31 July 2026"]], [7.0, 5.0, 5.0])
    d.h2("Governance framework prepared in 2026")
    for t in ["Board Governance Roles and Responsibilities Manual", "Investment Committee Charter and Terms of Reference",
              "Investment Policy Statement", "Data Protection Policy, aligned to the Data Protection Act, 2019",
              "Templates for Board resolutions, committee minutes and quarterly investment reports",
              "Members' portal Terms and Conditions and Non-Disclosure Agreement (to be finalised)"]:
        d.bullet(t)
    d.status_callout("Awaiting data", "Office bearers (Treasurer, Secretary), any director changes, and Board, committee "
                     "and General Meetings held in 2026 with attendance (Secretary).")

    d.h1("9  Risk management")
    d.data_table(["Risk", "Description", "Rating", "How we manage it"], [
        ["Concentration", "A large share of funds and income with one provider", "High", "Diversify within IPS limits; quarterly review"],
        ["Interest rate", "Falling rates reduce money market returns", "Medium", "Blend money market and fixed income"],
        ["Liquidity for exits", "Large exits require quick pay-outs", "Medium", "Exit notice periods; hold a liquid buffer"],
        ["Records and data", "Incomplete year and month history for 2018 to 2025", "Medium", "Weekly verification; portal as single source of truth"],
        ["Cyber and data protection", "Member personal data held digitally", "Medium", "Portal security, two-factor sign-in, Data Protection Policy, ODPC registration"],
        ["Regulatory", "Changes in rules for investment groups and fund managers", "Low", "Legal advice; track CMA guidance"],
        ["Key person", "Reliance on a few people for operations", "Medium", "Documented processes; formal secretariat support"]],
        [3.2, 5.4, 1.8, 6.6], size=9)

    d.h1("10  Operations and progress in 2026")
    d.data_table(["Area", "What we achieved", "Status"], [
        ["Office", "KOFISI Keystone Park, 95 Riverside Drive; onboarding completed 25 August 2026", "Done"],
        ["Member records", "All 48 balances reconciled to the audited statements to the cent", "Done"],
        ["Members' portal", "Secure registration, KYC, statements and e-signing; in testing with real data", "Testing"],
        ["Governance", "Governance manual, committee charter, investment policy and templates", "Prepared"],
        ["Policies", "Data Protection Policy aligned to the Data Protection Act, 2019", "In progress"],
        ["Strategy", "Business Plan 2026 to 2031 and five-year financial model", "Prepared"],
        ["Payments", "M-PESA Paybill and Safaricom corporate line applications", "In progress"],
        ["Communications", "AWIVEST email accounts; website and social media maintained", "Done"],
        ["Legal", "Quotation for fund manager licensing advice received", "Under review"]], [3.4, 10.8, 2.8], size=9)

    d.h1("11  Looking ahead: 2027")
    d.status_callout("Our 2027 goal", "A fully digital, well-governed and diversified investment community, ready for its next stage of growth.")
    d.data_table(["#", "Priority", "Key actions", "Target"], [
        ["1", "Members' portal live", "Complete testing; adopt Terms and NDA; launch", "Q1"],
        ["2", "Complete contribution history", "Every statement ties by year and month", "Q1"],
        ["3", "Payment infrastructure", "Activate M-PESA Paybill and corporate line", "Q1"],
        ["4", "Governance in action", "Adopt the framework; quarterly Board and Investment Committee meetings", "Q1 to Q4"],
        ["5", "Diversify investments", "Rebalance under the Investment Policy Statement", "Q2"],
        ["6", "Welfare fund", "Adopt policy; set annual contribution and limits", "AGM"],
        ["7", "Membership growth", "Structured recruitment and onboarding through the portal", "Q1 to Q4"],
        ["8", "Corporate structure", "Legal advice on fund manager licensing and holding structure", "Q3"],
        ["9", "Audit and compliance", "Timely audit, KRA returns and data protection registration", "Q2"]],
        [1.0, 4.4, 9.4, 2.2], first_col_accent=True, size=9)
    d.h2("2027 operating budget")
    d.figure_title("Figure 7  2027 operating budget, priced lines (KES)")
    d.picture(CH["budget"], 16)
    d.para("The proposed 2027 operating budget is KES 1,116,834 for lines already priced, about 1.05% of the fund. "
           "Accounting, audit, General Meetings, compliance and marketing are to be quoted. The full budget is presented as a separate paper.")
    d.h2("Key performance indicators for 2027")
    d.data_table(["KPI", "Target"], [
        ["Members registered on the portal with signed documents", "100%"],
        ["Member statements tying by year and month to the audit", "100%"],
        ["Quarterly investment report issued after quarter end", "Within 30 days"],
        ["Largest single provider share of the portfolio", "Within IPS limit"],
        ["Welfare requests decided", "Within 7 days"],
        ["Operating cost as a share of fund value", "Below 2%"]], [12.0, 5.0])

    d.h1("12  Resolutions for members' approval")
    d.data_table(["#", "Resolution", "For", "Against", "Abstain"], [
        [str(i), r, "", "", ""] for i, r in enumerate([
            "To confirm the minutes of the previous General Meeting.",
            "To receive and adopt the Annual Report and audited financial statements for the year ended 31 December 2026.",
            "To receive the Welfare Fund Report and adopt the welfare policy, including the annual welfare contribution.",
            "To ratify the exits of Lydia Kasera and Nelly Opiyo and approve the settlement of their balances.",
            "To adopt the governance framework: Board manual, Investment Committee charter, Investment Policy Statement and Data Protection Policy.",
            "To approve the members' portal Terms and Conditions and Non-Disclosure Agreement.",
            "To approve the 2027 strategic plan and operating budget.",
            "To approve the formal engagement of secretariat and systems support.",
            "To appoint or reappoint the auditors for 2027 and authorise the Board to agree their fees.",
            "To elect or confirm office bearers."], 1)], [1.0, 11.0, 1.6, 1.8, 1.6], first_col_accent=True, size=9)

    d.h1("13  Basis of preparation and information awaited")
    for t in ["Balances are taken from the AWI Final Compiled Statement 2018 to July 2026, treated as authoritative, which "
              "agrees to the 31 December 2025 member statements and the 2026 contribution schedule.",
              "Figures are at 30 July 2026. The final report will present the year to 31 December 2026 and the audited financial statements.",
              "Returns are money-weighted (Modified Dietz, cross-checked by XIRR) for 1 January to 30 July 2026 and are not annualised.",
              "Year and month tagging of contributions for 2018 to 2025 is still being completed; this affects the history "
              "charts only, not any member's balance."]:
        d.bullet(t)
    d.data_table(["#", "Information required", "Owner", "Status"], [
        ["1", "Contributions August to December 2026, with bank and M-PESA statements", "Treasurer", "Requested"],
        ["2", "Investment statements to 31 December 2026: Britam, Jubilee MMF, Jubilee FIF", "Treasurer", "Requested"],
        ["3", "2026 operating expenses and receipts", "Treasurer", "Requested"],
        ["4", "Welfare payments after 30 July 2026", "Treasurer / Welfare lead", "Requested"],
        ["5", "Whether the exit balances of Lydia Kasera and Nelly Opiyo have been paid (date, amount, reference)", "Dr. Agnes (Chairlady)", "Asked"],
        ["6", "Minutes of the previous General Meeting", "Secretary", "Requested"],
        ["7", "Board and committee meetings and attendance in 2026; office bearers", "Secretary", "Requested"],
        ["8", "Audited financial statements for 2026", "Auditor", "Due Feb 2027"]], [1.0, 9.4, 3.8, 2.8], first_col_accent=True)

    d.page_break()
    appendix(d, "A")
    d.h1("B  Glossary")
    d.data_table(["Term", "Meaning"], [
        ["Fund value", "Total of member balances, the membership fees pool and the welfare pool"],
        ["Member balance", "A member's contributions plus her share of investment growth, less withdrawals"],
        ["Investment income", "Interest and returns earned on invested funds"],
        ["Money-weighted return", "Growth in the period after allowing for the timing of contributions and withdrawals (Modified Dietz); not annualised"],
        ["IPS", "Investment Policy Statement: the Board-approved rules for investing"],
        ["MMF / FIF", "Money market fund / fixed income fund: regulated collective investment schemes"],
        ["Welfare fund", "A separate pool to support members in hardship"],
        ["CMA", "Capital Markets Authority, the regulator of investment schemes in Kenya"],
        ["ODPC", "Office of the Data Protection Commissioner"]], [4.0, 13.0])
    d.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  Draft, 28 November 2026")
    p = OUT / f"{DATE} AWIVEST Annual Report 2026 (draft v6).docx"; d.save(p); return p

if __name__ == "__main__":
    for f in (financial, welfare, annual):
        print("saved", f())
