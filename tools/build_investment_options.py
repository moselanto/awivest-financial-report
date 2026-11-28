"""AWIVEST investment strategy options: four scenarios, current market data (late Nov 2026).
Run from the repo root: python tools/build_investment_options.py"""
import sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE, GREY
import awi_charts as ch

OUT = REPO / "reports" / "2026-11-28 AWIVEST Investment Strategy Options (draft v1).docx"
TMP = Path(tempfile.mkdtemp())
k0 = lambda x: f"{x:,.0f}"
pc = lambda x: f"{x:.2f}%"

# ---------------- Scenario 1: KES 1M in each option ----------------
# (name, type, gross yield % after fees before tax, fee/TER text, WHT %, note)
S1 = [
 ("Jubilee Money Market Fund", "Money market fund (current)", 10.24, "TER 2.62% (2.00% fee + VAT + costs)", 15, "Weekly average, 3 Nov 2026"),
 ("Jubilee Fixed Income Fund", "Fixed income fund (current)", 10.59, "TER 2.62%", 15, "October 2026 average"),
 ("Britam Money Market Fund", "Money market fund (current)", 9.40, "TER 1.89% (fee charged 1.61%)", 15, "20 Nov 2026"),
 ("Britam Bond Plus Fund", "Fixed income fund", 10.49, "TER 1.89%", 15, "Jul to Sep 2026 average"),
 ("GenAfrica Money Market Fund", "Money market fund", 11.50, "2.00% fee", 15, "20 Nov 2026; minimum to confirm"),
 ("Cytonn Money Market Fund", "Money market fund", 11.00, "2.00% fee", 15, "20 Nov 2026"),
 ("Lofty-Corban Money Market Fund", "Money market fund", 10.70, "2.00% fee", 15, "20 Nov 2026"),
 ("ICEA Lion Fixed Income Fund", "Fixed income fund", 12.78, "To confirm", 15, "October 2026 average"),
 ("Etica Money Market Fund", "Money market fund", 10.40, "Up to 2.00% fee", 15, "20 Nov 2026"),
 ("Infrastructure bond IFB1/2021/021", "Government bond, direct", 13.05, "No management fee", 0, "Accepted yield, Aug 2026 auction"),
 ("Treasury bond FXD3/2019/015", "Government bond, direct", 12.74, "No management fee", 10, "Accepted yield, 4 Nov 2026"),
 ("364-day Treasury bill", "Government bill, direct", 8.99, "No management fee", 15, "Auction of 26 Nov 2026"),
 ("Bank fixed deposit (industry average)", "Bank deposit", 7.23, "None", 15, "CBK, September 2026"),
]
rows1 = []
for n, t, g, f, w, note in S1:
    net = g * (1 - w / 100)
    rows1.append((n, t, g, f, w, net, 1_000_000 * net / 100))
current = rows1[:3]
cur_total = sum(r[6] for r in current)

# ---------------- Scenario 2: KES 100M direct, no management fees ----------------
S2 = [  # (place, gross, wht, net, liquidity, note)
 ("Infrastructure bond (IFB1/2021/021)", 13.05, 0, "Sell on NSE; price can move", "Tax-free"),
 ("30-year Treasury bond (FXD1/2026/030)", 14.13, 10, "Sell on NSE; long duration", "Highest current yield"),
 ("15-year Treasury bond (FXD3/2019/015)", 12.74, 10, "Sell on NSE", ""),
 ("364-day Treasury bill", 8.99, 15, "Matures in a year", ""),
 ("91-day Treasury bill", 8.75, 15, "Matures in 3 months", ""),
 ("Bank fixed deposit, highest average (ABC Bank)", 10.90, 15, "Locked for the term", "Deposit cover only KES 500,000"),
 ("Bank fixed deposit, industry average", 7.23, 15, "Locked for the term", "Large deposits negotiated"),
 ("SACCO deposits (Tower Sacco, 2025)", 13.00, None, "Notice to withdraw; membership rules", "Corporate membership not confirmed"),
 ("NSE dividend shares (six large payers, average)", 7.79, 5, "Sell any day; price can fall", "Plus or minus share price changes"),
 ("Target discussed: 15%, no fees", 15.00, 0, "-", "Not available today"),
]
rows2 = []
for p, g, w, liq, note in S2:
    if w is None:
        rows2.append((p, g, "To confirm", None, None, liq, note))
    else:
        net = g * (1 - w / 100)
        rows2.append((p, g, f"{w}%", net, 100_000_000 * net / 100, liq, note))

# ---------------- portfolio builder ----------------
def port(lines, cost=0.0):
    gross = sum(a * g / 100 for _, a, g, w in lines)
    net = sum(a * g / 100 * (1 - w / 100) for _, a, g, w in lines)
    return gross, net, net - cost

S1_PORT = [("Jubilee MMF", 33_333_333, 10.24, 15), ("Jubilee FIF", 33_333_333, 10.59, 15), ("Britam MMF", 33_333_334, 9.40, 15)]
S2_PORT = [("IFB (tax-free)", 50_000_000, 13.05, 0), ("30-year T-bond", 20_000_000, 14.13, 10),
           ("15-year T-bond", 20_000_000, 12.74, 10), ("364-day T-bill (liquidity)", 10_000_000, 8.99, 15)]
S3_TP = [("Segregated bond mandate, net of 1.5% fee and 0.2% custody", 50_000_000, 12.74 - 1.70, 10)]
S3_DIR = [("IFB (tax-free)", 30_000_000, 13.05, 0), ("15-year T-bond", 15_000_000, 12.74, 10), ("364-day T-bill (liquidity)", 5_000_000, 8.99, 15)]
S4_PORT = [("Money market fund (liquidity: exits, welfare)", 10_000_000, 11.00, 15), ("IFBs (core, tax-free)", 50_000_000, 13.05, 0),
           ("Long Treasury bonds (core)", 30_000_000, 13.43, 10), ("NSE dividend shares", 10_000_000, 7.79, 5)]
COST_S2 = 600_000     # part-time investment and accounting support (assumption)
COST_S3 = 600_000
COST_S4 = 3_000_000 + 184_000   # investment officer ~1.3M + senior accountant ~1.7M (median salaries) + 1.84% dealing on 10M shares (one-off)
p1 = port(S1_PORT); p2 = port(S2_PORT, COST_S2); p4 = port(S4_PORT, COST_S4)
tp = port(S3_TP); dr = port(S3_DIR); p3 = (tp[0] + dr[0], tp[1] + dr[1], tp[1] + dr[1] - COST_S3)
FEES_S1 = 33_333_333 * 0.0262 * 2 + 33_333_334 * 0.0189
FEES_S3 = 50_000_000 * 0.017

# ---------------- charts ----------------
c1 = ch.hbars(TMP / "s1.png", [r[0].replace(" Money Market Fund", " MMF").replace(" Fixed Income Fund", " FIF") for r in rows1],
              [r[6] for r in rows1], fmt="{:,.0f}", xlabel="Interest after withholding tax on KES 1,000,000 (KES)",
              size=(6.8, 4.6), colors=[ch.M] * 3 + [ch.P] * 6 + [ch.G] * 3 + [ch.L])
c2 = ch.bars(TMP / "s5.png", ["1 Managers\n(today)", "2 Government\nsecurities", "3 Half and\nhalf", "4 Fully\nself-managed"],
             [p1[2] / 1e6, p2[2] / 1e6, p3[2] / 1e6, p4[2] / 1e6], ylabel="Net income on KES 100M (KES millions)")

# ---------------- document ----------------
d = AwiDoc(header="Investment strategy options", status="Draft for Board discussion")
d.cover("Investment strategy options", "How should AWIVEST invest and manage its funds? Four scenarios compared with current market data")
d.key_value([("Prepared for", "Dr. Agnes A. Odinga, Founder and Chairlady, and the Board"),
             ("Prepared by", "Moses Njeru Munyi, Digital and Systems Support"),
             ("Date", "Saturday 28 November 2026 (market data to 26 November 2026)"),
             ("Follows", "Chairlady call of Friday 27 November 2026, action 7"),
             ("Status", "Draft for discussion. Not investment, tax or legal advice")])

d.h1("1  Summary")
d.kpi_tiles([(pc(p1[2] / 1e6), "Scenario 1: current fund managers, net return on KES 100M"),
             (pc(p2[2] / 1e6), "Scenario 2: government securities held directly"),
             (pc(p3[2] / 1e6), "Scenario 3: half managers, half direct"),
             (pc(p4[2] / 1e6), "Scenario 4: fully self-managed, after staff costs"),
             ("13.05%", "Best tax-free yield today (infrastructure bond)"),
             ("8.75%", "Central Bank Rate; inflation 7.3% (October)")])
for t in [
    "AWIVEST's money is with Britam and Jubilee funds earning about 9.4% to 10.6% a year after fees. After 15% withholding tax that is about 8.6%. The fees, about 1.9% to 2.6% a year, are already deducted from the published yields, so they never appear as a bill.",
    "Government securities bought directly through the Central Bank (DhowCSD) pay more and carry no management fee: infrastructure bonds about 13.05% tax-free, long Treasury bonds 12.7% to 14.1% (taxed at 10%).",
    "The 15% a year with no fees discussed on 27 November is not available today. The best realistic net return from government paper is about 12.5% to 13%.",
    "Moving from today's arrangement to Scenario 2 would add about KES 3.7 million a year on KES 100 million, enough to pay part-time investment and accounting support many times over.",
    "Before money moves, AWIVEST needs: an Investment Policy Statement, an Investment Committee, a DhowCSD corporate account, enough cash for the two exits (KES 14.07M), and a legal and tax opinion (Section 7).",
]:
    d.bullet(t)
d.status_callout("Recommendation", "Phase in Scenario 3 first (half direct government securities, half with a licensed manager on a "
                 "segregated mandate), then move towards Scenario 2 or 4 once the Investment Committee, systems and legal opinion are in place.")

d.h1("2  Scenario 1: KES 1 million in each option")
d.para("What KES 1,000,000 placed today would earn in a year, at current published yields. Fund yields are after the "
       "manager's fees and before withholding tax (WHT), which is how Kenyan funds publish them.")
t = d.data_table(["Option", "Yield", "Fees", "WHT", "Net yield", "Interest (KES)", "Value at year end (KES)"],
                 [[(r[0], "\n" + r[1]), pc(r[2]), r[3], f"{r[4]}%", pc(r[5]), k0(r[6]), k0(1_000_000 + r[6])] for r in rows1],
                 [4.6, 1.5, 3.2, 1.1, 1.6, 2.2, 2.8], number_cols=(1, 3, 4, 5, 6), size=8)
d.caption("Sources: Cytonn Weekly #46 (20 Nov 2026), Vasili October 2026 fund returns, Jubilee and Britam factsheets, CBK auction "
          "results (26 Nov, 4 Nov and Aug 2026), CBK deposit rates (Sep 2026). Yields change daily and are not guaranteed; fixed "
          "income fund returns move with bond prices. Value at year end assumes the yield holds for 12 months.")
d.figure_title("Figure 1  Interest after tax on KES 1,000,000 for one year (KES)")
d.picture(c1, 16.5)
d.para(f"The three funds AWIVEST uses today would earn KES {k0(cur_total)} together on KES 3 million. The same KES 3 million "
       f"in a tax-free infrastructure bond would earn KES {k0(3 * rows1[9][6])}, about KES {k0(3 * rows1[9][6] - cur_total)} more.")

d.h1("3  Scenario 2: KES 100 million direct, no management fees")
d.para("Where KES 100 million could be placed directly, with no fund manager, and what it would earn in a year at current rates.")
t = d.data_table(["Place", "Gross", "WHT", "Net", "Net income on KES 100M", "Access to money", "Note"],
                 [[r[0], pc(r[1]), r[2], pc(r[3]) if r[3] is not None else "To confirm",
                   k0(r[4]) if r[4] is not None else "To confirm", r[5], r[6]] for r in rows2],
                 [4.4, 1.4, 1.3, 1.4, 2.6, 3.2, 2.7], number_cols=(1, 2, 3, 4), size=8)
d.bold_last_row(t, top_rule=True)
d.caption("Bank rates are CBK weighted averages for September 2026; deposits of KES 10M to 100M are negotiated, so written quotes are "
          "needed. SACCO rates are 2025 rates declared in 2026; dividends (paid on shares) and deposit interest must not be added "
          "together. NSE yields use the latest full-year dividends and November 2026 prices (BAT 12.8%, Stanbic 8.0%, KCB 7.8%, "
          "Co-op 6.4%, Safaricom 6.0%, Equity 5.75%).")
d.h2("A realistic government-securities portfolio")
d.data_table(["Holding", "Amount (KES)", "Yield", "WHT", "Net income (KES)"],
             [[n, k0(a), pc(g), f"{w}%", k0(a * g / 100 * (1 - w / 100))] for n, a, g, w in S2_PORT] +
             [["Less: part-time investment and accounting support (assumption)", "", "", "", f"({k0(COST_S2)})"],
              ["Net income for the year", k0(100_000_000), "", "", k0(p2[2])]],
             [7.0, 2.8, 1.8, 1.6, 3.8], number_cols=(1, 2, 3, 4), size=9)
d.para(f"Net return about {pc(p2[2] / 1e6)}, against {pc(p1[2] / 1e6)} with today's managers: about KES {k0(p2[2] - p1[2])} "
       f"more a year. Today's fund fees on KES 100 million are about KES {k0(FEES_S1)} a year.")
for lead, txt in [("How:", "open a corporate DhowCSD account with CBK (board resolution, company KRA PIN, registration documents, "
                   "two signatories, settlement bank account; about 48 working hours). Bid at the weekly T-bill and monthly bond auctions."),
                  ("Limits:", "non-competitive bids are capped at KES 50 million per account per auction; competitive bids need at least "
                   "KES 2 million. KES 100 million would be placed over two or more auctions."),
                  ("Risks:", "all the money is lent to one borrower, the Government of Kenya. Bonds sold before maturity can fetch "
                   "less than was paid. Keep cash for exits and welfare claims.")]:
    d.bullet(txt, lead=lead)

d.h1("4  Scenario 3: 50% with a manager, 50% managed directly")
d.para("Half of the money goes to a licensed fund manager on a segregated mandate (AWIVEST's own account, invested to "
       "AWIVEST's policy and held by a custodian bank). The other half is held directly in government securities.")
d.h2("Managers to approach for quotes")
d.data_table(["Manager (CMA licence)", "What they offer", "Published terms"], [
    ["GenAfrica Asset Managers (035)", "Institutional specialist: pensions, SACCOs, corporates; over KES 774bn managed", "Fees on quote; quarterly reporting"],
    ["ICEA Lion Asset Management (036)", "Segregated and private wealth mandates for companies", "Minimum KES 6.5M; fee 1.5% a year; custody at NCBA"],
    ["CIC Asset Management (030)", "Discretionary mandates run to the client's investment policy", "Fees on quote; client appoints custodian"],
    ["Old Mutual Investment Group (038)", "Institutional and private wealth mandates", "Minimum KES 10M; fees on quote"],
    ["Sanlam Allianz Investments (040)", "Tailor-made portfolios for companies and institutions", "Fees on quote"],
    ["NCBA Investment Bank", "Bespoke segregated portfolios", "Minimum KES 50M; fees on quote"],
], [4.6, 7.4, 5.0], size=8.5)
d.h2("Process")
for i, s in enumerate(["Board approves the Investment Policy Statement (asset limits, liquidity, risk).",
                       "Request written proposals from three managers: fees, custody, reporting, track record.",
                       "Investment Committee scores proposals; Board appoints one manager.",
                       "Sign the investment management agreement and custodian agreement; complete KYC (registration documents, KRA PIN, board resolution, signatories).",
                       "Transfer funds; manager invests within the policy and reports monthly; Committee reviews quarterly."], 1):
    d.bullet(s, lead=f"Step {i}.")
d.h2("Results on KES 100 million")
d.data_table(["Part", "Amount (KES)", "Basis", "Net income (KES)"], [
    ["Manager: segregated bond mandate", k0(50_000_000), "12.74% bond yield less 1.5% fee and 0.2% custody; 10% WHT", k0(tp[1])],
    *[["Direct: " + n, k0(a), f"{pc(g)}, {w}% WHT", k0(a * g / 100 * (1 - w / 100))] for n, a, g, w in S3_DIR],
    ["Less: part-time support for the direct half (assumption)", "", "", f"({k0(COST_S3)})"],
    ["Net income for the year", k0(100_000_000), "", k0(p3[2])]], [5.6, 2.6, 5.6, 3.2], number_cols=(1, 3), size=9)
d.para(f"Net return about {pc(p3[2] / 1e6)}. On AWIVEST's continuing capital of KES 105.87 million the same mix would earn "
       f"about KES {k0(p3[2] * 1.0586537)} a year. Manager and custody fees are about KES {k0(FEES_S3)} a year, a third less than today.")

d.h1("5  Scenario 4: 100% managed directly by AWIVEST")
d.para("AWIVEST runs the whole portfolio itself, giving every asset a clear job.")
d.data_table(["Job", "Holding", "Amount (KES)", "Yield", "WHT", "Net income (KES)"],
             [["Liquidity", S4_PORT[0][0], k0(S4_PORT[0][1]), pc(11.0), "15%", k0(S4_PORT[0][1] * 0.11 * 0.85)],
              ["Core income", S4_PORT[1][0], k0(S4_PORT[1][1]), pc(13.05), "0%", k0(S4_PORT[1][1] * 0.1305)],
              ["Core income", S4_PORT[2][0], k0(S4_PORT[2][1]), pc(13.43), "10%", k0(S4_PORT[2][1] * 0.1343 * 0.9)],
              ["Growth and income", S4_PORT[3][0], k0(S4_PORT[3][1]), pc(7.79), "5%", k0(S4_PORT[3][1] * 0.0779 * 0.95)],
              ["", "Less: investment officer and accountant (median Nairobi salaries) and share dealing costs", "", "", "", f"({k0(COST_S4)})"],
              ["", "Net income for the year", k0(100_000_000), "", "", k0(p4[2])]],
             [2.4, 6.0, 2.4, 1.6, 1.2, 3.4], number_cols=(2, 3, 4, 5), size=8.5)
d.caption("Long bonds at 13.43% = average of the 15-year (12.74%) and 30-year (14.13%) accepted yields. Share income excludes price "
          "gains or losses. Staff costs exclude employer statutory contributions and benefits.")
d.h2("What AWIVEST would need")
for lead, txt in [("Governance:", "an Investment Committee with written terms of reference, and an Investment Policy Statement approved by the Board."),
                  ("People:", "an investment officer and an accountant (about KES 3.0M a year at median Nairobi salaries), with four-eyes approval on every transaction."),
                  ("Accounts:", "DhowCSD for government securities; a CDS account through a licensed stockbroker for shares (dealing costs about 1.8% on large trades)."),
                  ("Controls:", "monthly valuation and reconciliation, quarterly reports to members, annual external audit."),
                  ("Legal:", "a written opinion on whether managing members' pooled money needs CMA approval (Section 7). A fund manager licence would need at least KES 20M shareholders' funds.")]:
    d.bullet(txt, lead=lead)

d.h1("6  The four scenarios side by side")
d.figure_title("Figure 2  Net income for one year on KES 100 million (KES millions)")
d.picture(c2, 15.5)
d.data_table(["", "1 Managers (today)", "2 Government, direct", "3 Half and half", "4 Fully self-managed"], [
    ["Net income on KES 100M", k0(p1[2]), k0(p2[2]), k0(p3[2]), k0(p4[2])],
    ["Net return", pc(p1[2] / 1e6), pc(p2[2] / 1e6), pc(p3[2] / 1e6), pc(p4[2] / 1e6)],
    ["Fees and running costs", f"About {k0(FEES_S1)} (inside yields)", f"About {k0(COST_S2)}", f"About {k0(FEES_S3 + COST_S3)}", f"About {k0(COST_S4)}"],
    ["Access to money", "2 to 5 days", "Auction and market dependent", "Mixed", "Planned liquidity sleeve"],
    ["Main risk", "Fees; provider concentration", "One borrower; bond prices", "Manager selection", "Key people; operations"],
    ["Work for AWIVEST", "Low", "Medium", "Medium", "High"],
    ["Legal opinion needed", "No", "Yes", "Yes", "Yes"]], [3.4, 3.4, 3.4, 3.4, 3.4], size=8.5)
d.status_callout("Tax caution", "AWIVEST Enterprises Limited is a company. For companies, withholding tax on interest may not be "
                 "the final tax; corporation tax (30%) could apply with WHT credited. Infrastructure bond interest is exempt, "
                 "which makes IFBs even more attractive. Confirm with a tax adviser.")

d.h1("7  Before any money moves")
d.data_table(["#", "Step", "Owner"], [
    ["1", "Legal opinion: whether AWIVEST's member accounts fall within the collective investment scheme rules; the 50-member limit for a private company (48 today)", "Chairlady"],
    ["2", "Tax opinion: corporation tax on investment income and WHT credits", "Chairlady / Treasurer"],
    ["3", "Confirm actual fees from Britam and Jubilee statements (the 2.7% discussed)", "Treasurer / Moses"],
    ["4", "Board approves the Investment Policy Statement and Investment Committee", "Board"],
    ["5", "Keep cash for the two exits (KES 14.07M) before reinvesting", "Treasurer"],
    ["6", "Open a corporate DhowCSD account; request manager and bank quotes", "Moses / Treasurer"],
], [1.0, 12.4, 3.6], first_col_accent=True, size=9)

d.h1("8  Sources and assumptions")
d.data_table(["Data", "Source", "Date"], [
    ["Fund yields (money market)", "Cytonn Weekly #46, cytonnreport.com", "20 Nov 2026"],
    ["Fund yields (fixed income)", "Vasili Africa, Kenya fund returns October 2026", "9 Nov 2026"],
    ["Jubilee fees and fund sizes", "Jubilee factsheets (MMF Sep 2026, FIF Jun 2026)", "Jul to Oct 2026"],
    ["Britam fees", "Britam 2025 annual report via Business Radar", "9 Nov 2026"],
    ["T-bill rates", "CBK auction of 26 Nov 2026", "26 Nov 2026"],
    ["Bond and IFB yields", "CBK auction results (18 Nov, 4 Nov, 12 Aug 2026)", "Aug to Nov 2026"],
    ["Central Bank Rate", "CBK MPC statement", "7 Oct 2026"],
    ["Bank deposit rates", "CBK data via Business Daily and Money254", "19 to 20 Nov 2026"],
    ["SACCO rates", "Co-op News, Business Radar, SASRA 2025 report", "Feb to Nov 2026"],
    ["Withholding tax", "KRA; Cytonn; CBK prospectuses", "2026"],
    ["DhowCSD rules", "CBK corporate account requirements; CBK T-bill page", "Current"],
    ["Managers and licensing", "CMA licensee list; Capital Markets Act; CIS Regulations 2023; Licensing Regulations 2025", "2023 to 2025"],
    ["Salaries", "Glassdoor; Two Max Group benchmarks (indicative)", "2024 to 2025"],
], [5.0, 8.6, 3.4], size=8.5)
d.note("All returns are one-year estimates at today's rates, which will change. Past returns do not guarantee future returns. "
       "Figures are rounded. This paper supports a Board discussion and is not investment, tax or legal advice.")
d.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  Draft, 28 November 2026")
d.save(OUT)
print("saved", OUT)
for n, p in [("S1", p1), ("S2", p2), ("S3", p3), ("S4", p4)]: print(n, [round(x) for x in p])
print("cur", cur_total, "fees", FEES_S1)
