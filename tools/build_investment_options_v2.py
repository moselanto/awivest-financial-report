"""AWIVEST Investment Strategy Options, draft v2: four scenarios with market context, sensitivity, 5-year projection,
per-member effect, weighted scoring, risk matrix and implementation timeline. Market data to 26 Nov 2026.
Run from the repo root: python tools/build_investment_options_v2.py"""
import sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE, GREY
import awi_charts as ch
import matplotlib.pyplot as plt

OUT = REPO / "reports" / "2026-11-28 AWIVEST Investment Strategy Options (draft v2).docx"
TMP = Path(tempfile.mkdtemp())
k0 = lambda x: f"{x:,.0f}"
pc = lambda x: f"{x:.2f}%"
INFL = 7.3
FUND, CONT = 119_939_314.29, 105_865_369.74

# ---------- data ----------
S1 = [("Jubilee Money Market Fund", "MMF, current", 10.24, "TER 2.62%", 15, "Jubilee weekly report, 3 Nov 2026"),
      ("Jubilee Fixed Income Fund", "Fixed income fund, current", 10.59, "TER 2.62%", 15, "Vasili, Oct 2026 average"),
      ("Britam Money Market Fund", "MMF, current", 9.40, "TER 1.89%", 15, "Cytonn, 20 Nov 2026"),
      ("Britam Bond Plus Fund", "Fixed income fund", 10.49, "TER 1.89%", 15, "WealthPro, Jul to Sep 2026"),
      ("GenAfrica Money Market Fund", "MMF", 11.50, "Fee 2.00%", 15, "Cytonn, 20 Nov 2026"),
      ("Cytonn Money Market Fund", "MMF", 11.00, "Fee 2.00%", 15, "Cytonn, 20 Nov 2026"),
      ("Lofty-Corban Money Market Fund", "MMF", 10.70, "Fee 2.00%", 15, "Cytonn, 20 Nov 2026"),
      ("Etica Money Market Fund", "MMF", 10.40, "Fee up to 2.00%", 15, "Cytonn, 20 Nov 2026"),
      ("ICEA Lion Fixed Income Fund", "Fixed income fund", 12.78, "To confirm", 15, "Vasili, Oct 2026 average"),
      ("Infrastructure bond IFB1/2021/021", "Government bond, direct", 13.05, "None", 0, "CBK auction, Aug 2026"),
      ("Treasury bond FXD3/2019/015", "Government bond, direct", 12.74, "None", 10, "CBK auction, 4 Nov 2026"),
      ("364-day Treasury bill", "Government bill, direct", 8.99, "None", 15, "CBK auction, 26 Nov 2026"),
      ("Bank fixed deposit (average)", "Bank deposit", 7.23, "None", 15, "CBK, Sep 2026")]

def pf(lines, cost=0.0, shift=0.0, corp=False):
    """lines: (name, amount, gross%, wht%). shift: change in yields (pp). corp: 30% corporation tax instead of WHT on taxable income (IFB exempt; dividends stay 5%)."""
    net = 0.0
    for _, a, g, w in lines:
        g2 = max(g + shift, 0)
        if corp and w not in (0, 5):
            net += a * g2 / 100 * 0.70
        else:
            net += a * g2 / 100 * (1 - w / 100)
    return net - cost

SC = {
 1: dict(name="Current fund managers", lines=[("Jubilee MMF", 33_333_333, 10.24, 15), ("Jubilee FIF", 33_333_333, 10.59, 15), ("Britam MMF", 33_333_334, 9.40, 15)], cost=0, fees=2_376_667),
 2: dict(name="Government securities, direct", lines=[("IFB", 50_000_000, 13.05, 0), ("30-year T-bond", 20_000_000, 14.13, 10), ("15-year T-bond", 20_000_000, 12.74, 10), ("364-day T-bill", 10_000_000, 8.99, 15)], cost=600_000, fees=600_000),
 3: dict(name="Half manager, half direct", lines=[("Segregated bond mandate (net of 1.7% fees)", 50_000_000, 11.04, 10), ("IFB", 30_000_000, 13.05, 0), ("15-year T-bond", 15_000_000, 12.74, 10), ("364-day T-bill", 5_000_000, 8.99, 15)], cost=600_000, fees=1_450_000),
 4: dict(name="Fully self-managed", lines=[("MMF liquidity", 10_000_000, 11.00, 15), ("IFBs", 50_000_000, 13.05, 0), ("Long T-bonds", 30_000_000, 13.43, 10), ("NSE dividend shares", 10_000_000, 7.79, 5)], cost=3_184_000, fees=3_184_000),
}
for s in SC.values():
    s["net"] = pf(s["lines"], s["cost"]); s["r"] = s["net"] / 1e6
    s["down2"] = pf(s["lines"], s["cost"], shift=-2) / 1e6
    s["up1"] = pf(s["lines"], s["cost"], shift=1) / 1e6
    s["corp"] = pf(s["lines"], s["cost"], corp=True) / 1e6
    s["y5"] = 100_000_000 * (1 + s["r"] / 100) ** 5
# weighted scoring (initial assessment)
CRIT = [("Net return", 30), ("Cost", 15), ("Access to money (liquidity)", 15), ("Risk and diversification", 15), ("Work and skills needed", 10), ("Legal and regulatory readiness", 15)]
SCORES = {1: [2, 2, 5, 4, 5, 5], 2: [5, 5, 3, 3, 3, 3], 3: [4, 4, 4, 4, 3, 3], 4: [3, 2, 4, 2, 1, 1]}
WS = {i: sum(w * s for (_, w), s in zip(CRIT, SCORES[i])) / 100 for i in SC}

# ---------- charts ----------
rows1 = [(n, t, g, f, w, g * (1 - w / 100), 10_000 * g * (1 - w / 100), src) for n, t, g, f, w, src in S1]
c1 = ch.hbars(TMP / "c1.png", [r[0].replace(" Money Market Fund", " MMF").replace(" Fixed Income Fund", " FIF") for r in rows1],
              [r[6] for r in rows1], fmt="{:,.0f}", xlabel="Interest after withholding tax on KES 1,000,000 for one year (KES)",
              size=(6.8, 4.6), colors=[ch.M] * 3 + [ch.P] * 6 + [ch.G] * 3 + [ch.L])
labels = ["1 Managers\n(today)", "2 Government\ndirect", "3 Half and\nhalf", "4 Fully\nself-managed"]
c2 = ch.bars(TMP / "c2.png", labels, [SC[i]["net"] / 1e6 for i in SC], ylabel="Net income on KES 100M (KES millions)")
fig, ax = plt.subplots(figsize=(6.6, 2.9))
cols = [ch.L, ch.P, ch.M, ch.G]
for i in SC:
    vals = [100 * (1 + SC[i]["r"] / 100) ** y for y in range(0, 6)]
    ax.plot(range(0, 6), vals, marker="o", color=cols[i - 1], linewidth=2, label=f"Scenario {i}: {vals[-1]:.1f}M")
ax.set_xlabel("Years", color=ch.GR); ax.set_ylabel("KES millions", color=ch.GR)
for sp in ["top", "right"]: ax.spines[sp].set_visible(False)
ax.grid(axis="y", color=ch.L, linewidth=0.6); ax.legend(frameon=False, fontsize=8)
fig.tight_layout(); c3 = str(TMP / "c3.png"); fig.savefig(c3, dpi=200, bbox_inches="tight"); plt.close(fig)

# ---------- document ----------
d = AwiDoc(header="Investment strategy options", status="Draft v2 for Board discussion")
d.cover("Investment strategy options", "How should AWIVEST invest and manage its funds? Four scenarios, analysed with current Kenyan market data")
d.key_value([("Prepared for", "Dr. Agnes A. Odinga, Founder and Chairlady, and the Board of AWIVEST Enterprises Limited"),
             ("Prepared by", "Moses Njeru Munyi, Digital and Systems Support"),
             ("Date", "Saturday 28 November 2026; market data to Thursday 26 November 2026"),
             ("Version", "Draft v2 (adds market context, sensitivity, five-year projection, member impact, scoring, risks and timeline)"),
             ("Status", "For discussion. Not investment, tax or legal advice")])
d.h2("Contents")
d.data_table(["", "Section"], [[a, b] for a, b in [("1", "Summary for the Chairlady"), ("2", "Key terms"), ("3", "Market today"),
    ("4", "Scenario 1: KES 1 million in each option"), ("5", "Scenario 2: government securities held directly"),
    ("6", "Scenario 3: half with a manager, half direct"), ("7", "Scenario 4: fully self-managed"),
    ("8", "Comparing the scenarios"), ("9", "What could go wrong"), ("10", "Recommendation and timeline"),
    ("11", "Before any money moves"), ("12", "Sources and assumptions")]], [1.4, 15.6], first_col_accent=True)
d.page_break()

d.h1("1  Summary for the Chairlady")
d.kpi_tiles([(pc(SC[1]["r"]), "Scenario 1: today's managers, net return"), (pc(SC[2]["r"]), "Scenario 2: government securities direct"),
             (pc(SC[3]["r"]), "Scenario 3: half and half"), (pc(SC[4]["r"]), "Scenario 4: fully self-managed, after staff"),
             ("13.05%", "Best tax-free yield today (infrastructure bond)"), ("7.3%", "Inflation, October 2026")])
d.h2("The answer in five points")
for lead, t in [("1. Today:", f"AWIVEST earns about {pc(SC[1]['r'])} a year after tax with Britam and Jubilee. After inflation that is only about {SC[1]['r'] - INFL:.1f}% a year in real terms."),
                ("2. Fees:", "the funds take about 1.9% to 2.6% a year. The fee is taken before the yield is published, so it never appears as a bill. On KES 100 million that is about KES 2.4 million a year."),
                ("3. Better options exist:", "government infrastructure bonds pay about 13.05% with no tax and no fee; long Treasury bonds pay 12.7% to 14.1%, taxed at 10%."),
                ("4. 15% is not available:", "the 15% with no fees discussed on 27 November cannot be achieved safely today. A realistic net target is 11% to 12.5%."),
                ("5. Recommendation:", f"phase in Scenario 3 first. It adds about KES {k0(SC[3]['net'] - SC[1]['net'])} a year on KES 100 million (about KES {k0((SC[3]['net'] - SC[1]['net']) * CONT / 1e8)} on our continuing capital), with professional management on half the money while AWIVEST builds its own capacity.")]:
    d.bullet(t, lead=lead)
d.h2("What it means for a member")
d.data_table(["For a member with", "Scenario 1", "Scenario 2", "Scenario 3", "Scenario 4"],
             [["KES 1,000,000 balance: income a year"] + [k0(10_000 * SC[i]["r"]) for i in SC],
              ["KES 2,443,529 (average balance): income a year"] + [k0(24_435.29 * SC[i]["r"]) for i in SC],
              ["KES 1,000,000 after five years"] + [k0(1e6 * (1 + SC[i]["r"] / 100) ** 5) for i in SC]],
             [6.2, 2.7, 2.7, 2.7, 2.7], number_cols=(1, 2, 3, 4), size=9)
d.caption("Illustration at today's rates, held constant and reinvested. Real results will differ as rates change.")

d.h1("2  Key terms")
d.data_table(["Term", "Plain meaning"], [
    ["Gross yield", "The return before tax. For unit trusts it is already after the manager's fee."],
    ["Withholding tax (WHT)", "Tax deducted at source: 15% on money market funds, T-bills, short bonds and bank interest; 10% on bonds of 10 years or more; 0% on infrastructure bonds; 5% on dividends."],
    ["Net yield", "What is left after withholding tax."],
    ["TER (total expense ratio)", "All the fund's yearly costs as a % of the money invested, including VAT."],
    ["Infrastructure bond (IFB)", "A Government of Kenya bond whose interest is tax-free."],
    ["Segregated mandate", "A manager invests AWIVEST's own account to AWIVEST's rules; the assets are held by a custodian bank in AWIVEST's name."],
    ["DhowCSD", "The Central Bank's online platform for buying government securities directly, without a broker or fee."],
    ["Real return", "Net return minus inflation: the growth in what the money can actually buy."]], [4.4, 12.6], size=9)

d.h1("3  Market today")
d.data_table(["Indicator", "Latest", "Date", "What it means"], [
    ["Central Bank Rate", "8.75%", "7 Oct 2026", "Rates have eased; next decision 9 Dec 2026"],
    ["Inflation", "7.3%", "Oct 2026", "Returns below this lose buying power"],
    ["91 / 182 / 364-day T-bill", "8.75% / 8.82% / 8.99%", "26 Nov 2026", "Short-term rates under 9%"],
    ["15-year Treasury bond", "12.74%", "4 Nov 2026", "Taxed at 10%"],
    ["30-year Treasury bond", "14.13%", "4 Nov 2026", "Highest yield; long lock-in"],
    ["Infrastructure bonds", "12.20% to 13.05%", "Aug 2026", "Tax-free"],
    ["Money market funds, average", "About 9.1% to 9.3%", "Oct 2026", "After fees, before tax"],
    ["Bank deposits, average", "7.23%", "Sep 2026", "Large deposits negotiated"]], [4.6, 3.6, 2.6, 6.2], size=9)

d.h1("4  Scenario 1: KES 1 million in each option")
d.para("What KES 1,000,000 placed today would earn in one year. Fund yields are after the manager's fee and before tax.")
d.data_table(["Option", "Gross", "Fees", "WHT", "Net", "Real", "Interest (KES)", "Year-end value (KES)"],
             [[(r[0], "\n" + r[1]), pc(r[2]), r[3], f"{r[4]}%", pc(r[5]), f"{r[5] - INFL:+.1f}%", k0(r[6]), k0(1e6 + r[6])] for r in rows1],
             [4.4, 1.4, 2.2, 1.0, 1.4, 1.3, 2.1, 2.4], number_cols=(1, 3, 4, 5, 6, 7), size=8)
d.figure_title("Figure 1  Interest after tax on KES 1,000,000 for one year (KES)")
d.picture(c1, 16.5)
cur = sum(r[6] for r in rows1[:3])
d.h2("What this shows")
for t in [f"AWIVEST's three current funds would earn KES {k0(cur)} together on KES 3 million; a tax-free infrastructure bond would earn KES {k0(3 * rows1[9][6])}, KES {k0(3 * rows1[9][6] - cur)} more.",
          "The best money market funds (GenAfrica, Cytonn) pay about 1 to 2 points more than Britam's, with the same tax.",
          "Bank deposits and T-bills now earn barely above inflation after tax.",
          "Fund yields change daily; GenAfrica moved from 11.44% to 10.99% in three days in late November."]:
    d.bullet(t)

def scen_table(i):
    s = SC[i]
    t = d.data_table(["Holding", "Amount (KES)", "Yield", "WHT", "Net income (KES)"],
                     [[n, k0(a), pc(g), f"{w}%", k0(a * g / 100 * (1 - w / 100))] for n, a, g, w in s["lines"]] +
                     ([["Less: running costs", "", "", "", f"({k0(s['cost'])})"]] if s["cost"] else []) +
                     [["Net income for the year", k0(100_000_000), "", "", k0(s["net"])]],
                     [6.8, 2.8, 1.8, 1.4, 4.2], number_cols=(1, 2, 3, 4), size=9)
    d.bold_last_row(t)

d.h1("5  Scenario 2: government securities held directly")
d.para("All KES 100 million is placed directly with the Government of Kenya through DhowCSD. No fund manager, no management fee.")
d.data_table(["Where KES 100M could go", "Gross", "WHT", "Net", "Net income a year (KES)", "Access to money"], [
    ["Infrastructure bond", "13.05%", "0%", "13.05%", "13,050,000", "Sell on NSE; price moves"],
    ["30-year Treasury bond", "14.13%", "10%", "12.72%", "12,717,000", "Sell on NSE; long lock-in"],
    ["15-year Treasury bond", "12.74%", "10%", "11.47%", "11,466,000", "Sell on NSE"],
    ["364-day Treasury bill", "8.99%", "15%", "7.64%", "7,641,500", "Matures in a year"],
    ["Bank deposit, best average (ABC Bank)", "10.90%", "15%", "9.27%", "9,265,000", "Locked for term; cover only KES 500,000"],
    ["SACCO deposits (Tower, 2025)", "13.00%", "To confirm", "To confirm", "To confirm", "Corporate membership not confirmed"],
    ["NSE dividend shares (six large payers)", "7.79%", "5%", "7.40%", "7,400,500", "Daily; price can fall"],
    ["Target discussed", "15.00%", "0%", "15.00%", "15,000,000", "Not available today"]],
    [5.0, 1.5, 1.5, 1.5, 3.2, 4.3], number_cols=(1, 2, 3, 4), size=8.5)
d.h2("A balanced government portfolio")
scen_table(2)
for lead, t in [("How it works:", "open a corporate DhowCSD account (board resolution, company registration, KRA PIN, two signatories, settlement bank; about 48 working hours); bid at weekly T-bill and monthly bond auctions."),
                ("Limits:", "non-competitive bids up to KES 50 million per account per auction; competitive bids from KES 2 million. KES 100 million is placed over two or more auctions."),
                ("Strengths:", "highest net return of the four; no management fee; IFB income tax-free."),
                ("Weaknesses:", "all money lent to one borrower; bond prices fall if sold early when rates rise; AWIVEST must run it.")]:
    d.bullet(t, lead=lead)

d.h1("6  Scenario 3: half with a manager, half direct")
d.para("KES 50 million goes to a licensed manager on a segregated fixed-income mandate; KES 50 million is held directly in government securities.")
scen_table(3)
d.caption("Manager half: 12.74% bond yield less 1.5% management fee (ICEA Lion published rate) and 0.2% custody (Prime Bank published rate) = 11.04%, taxed at 10%. Actual quotes are requested by Friday 18 December 2026.")
d.h2("Managers invited to propose")
d.data_table(["Manager (CMA licence)", "Strength", "Published terms"], [
    ["GenAfrica Asset Managers (035)", "Institutional specialist; over KES 774bn managed", "On quote"],
    ["ICEA Lion Asset Management (036)", "Segregated mandates for companies", "Minimum KES 6.5M; fee 1.5%; NCBA custody"],
    ["CIC Asset Management (030)", "Discretionary mandates to client policy", "On quote"],
    ["Old Mutual Investment Group (038)", "Institutional and private wealth", "Minimum KES 10M"],
    ["Sanlam Allianz Investments (040)", "Largest manager in Kenya by fund size", "On quote"]], [5.0, 6.6, 5.4], size=8.5)
d.h2("Process")
for i, t in enumerate(["Board approves the Investment Policy Statement and Investment Committee.", "Requests for proposals sent; replies by 18 December 2026.",
                       "Committee scores proposals with the scoring template; Board appoints one manager.", "Sign the investment management and custody agreements; complete KYC.",
                       "Transfer funds in stages; monthly reports; quarterly Committee review."], 1):
    d.bullet(t, lead=f"Step {i}.")

d.h1("7  Scenario 4: fully self-managed")
d.para("AWIVEST runs the whole portfolio, giving every asset a clear job.")
scen_table(4)
d.caption("Running costs: investment officer and accountant at median Nairobi salaries (about KES 3.0M) plus share dealing (about 1.84% on KES 10M). Share income excludes price gains or losses.")
for lead, t in [("Needs:", "Investment Committee, written policy, two qualified staff, DhowCSD and stockbroker accounts, monthly reconciliation, annual audit."),
                ("Strengths:", "full control; no external fees; can add shares for long-term growth."),
                ("Weaknesses:", "staff costs absorb most of the gain at our size; key-person risk; the legal question (Section 11) is sharpest here.")]:
    d.bullet(t, lead=lead)

d.h1("8  Comparing the scenarios")
d.figure_title("Figure 2  Net income for one year on KES 100 million (KES millions)")
d.picture(c2, 15)
d.data_table(["", "1 Managers", "2 Government", "3 Half and half", "4 Self-managed"], [
    ["Net income on KES 100M", *[k0(SC[i]["net"]) for i in SC]],
    ["Net return", *[pc(SC[i]["r"]) for i in SC]],
    ["Real return (less 7.3% inflation)", *[f"{SC[i]['r'] - INFL:+.2f}%" for i in SC]],
    ["Fees and running costs a year", *[k0(SC[i]["fees"]) for i in SC]],
    ["On our continuing capital (KES 105.87M)", *[k0(SC[i]["net"] * CONT / 1e8) for i in SC]],
    ["Value of KES 100M after 5 years", *[k0(SC[i]["y5"]) for i in SC]]], [5.4, 2.9, 2.9, 2.9, 2.9], number_cols=(1, 2, 3, 4), size=8.5)
d.figure_title("Figure 3  KES 100 million over five years, income reinvested (KES millions)")
d.picture(c3, 15)
d.h2("Sensitivity: what if conditions change?")
d.data_table(["Net return if...", "1 Managers", "2 Government", "3 Half and half", "4 Self-managed"], [
    ["Rates stay as today", *[pc(SC[i]["r"]) for i in SC]],
    ["All yields fall by 2 points", *[pc(SC[i]["down2"]) for i in SC]],
    ["All yields rise by 1 point", *[pc(SC[i]["up1"]) for i in SC]],
    ["30% corporation tax applies (IFB exempt)", *[pc(SC[i]["corp"]) for i in SC]]], [5.4, 2.9, 2.9, 2.9, 2.9], number_cols=(1, 2, 3, 4), size=8.5)
d.caption("Bonds bought now lock in today's coupon until maturity, so the direct scenarios are less affected by falling rates than shown. The corporation tax case is the reason a tax opinion is needed; IFBs gain most.")
d.h2("Weighted scoring (initial assessment for discussion)")
d.data_table(["Criterion", "Weight", "1", "2", "3", "4"],
             [[c, f"{w}%", *[str(SCORES[i][j]) for i in SC]] for j, (c, w) in enumerate(CRIT)] +
             [["Weighted score (out of 5)", "100%", *[f"{WS[i]:.2f}" for i in SC]]], [6.6, 1.8, 2.15, 2.15, 2.15, 2.15], number_cols=(2, 3, 4, 5), size=9)
d.para(f"Scenario 2 scores highest on paper ({WS[2]:.2f}) and Scenario 3 is close ({WS[3]:.2f}). Scenario 3 is recommended first "
       "because it captures most of the gain while keeping professional management, spreading execution risk and giving "
       "AWIVEST time to build its own capacity and obtain the legal opinion. Scores are 1 (weak) to 5 (strong).")

d.h1("9  What could go wrong")
d.data_table(["Risk", "Likelihood", "Impact", "Scenarios most affected", "How we manage it"], [
    ["Interest rates fall", "Medium", "Medium", "1, and new money in 2 to 4", "Lock in long bonds now; quarterly review"],
    ["Government payment stress", "Low", "High", "2, 3, 4", "Limit to 90% in government paper; keep MMF buffer"],
    ["Selling bonds early at a loss", "Medium", "Medium", "2, 3, 4", "Liquidity sleeve covers exits and welfare"],
    ["Wrong manager chosen", "Low", "Medium", "3", "Scored RFP; Board approval; annual review"],
    ["Key person leaves", "Medium", "High", "4", "Two-person approvals; documented procedures"],
    ["Regulatory challenge (CMA)", "Unknown", "High", "2, 3, 4", "Legal opinion before money moves"],
    ["Tax assessment on past income", "Unknown", "Medium", "All", "Tax opinion; regularise if needed"]], [3.8, 1.9, 1.6, 3.2, 6.5], size=8.5)

d.h1("10  Recommendation and timeline")
d.status_callout("Recommendation", "Phase in Scenario 3, subject to the legal and tax opinions. Review after 12 months and move towards Scenario 2 if results and capacity allow.")
d.data_table(["When", "Step"], [
    ["Dec 2026", "Board resolutions; opinion requests sent; RFPs sent (replies by Fri 18 Dec); confirm exit payments with the Chairlady"],
    ["Jan 2027", "Score proposals; receive opinions; Board approves Investment Policy Statement and Committee; open DhowCSD account"],
    ["Feb to Mar 2027", "Phase 1: first KES 25M into government securities; appoint manager; audit of 2026 accounts"],
    ["Apr to Jun 2027", "Phase 2: complete the 50/50 split; first quarterly investment report"],
    ["Dec 2027", "Annual review against the policy; decide whether to move towards Scenario 2"]], [3.2, 13.8], size=9)

d.h1("11  Before any money moves")
d.data_table(["#", "Step", "Owner"], [
    ["1", "Legal opinion: CMA collective investment scheme rules; 50-member limit (48 today)", "Chairlady"],
    ["2", "Tax opinion: corporation tax, WHT credits, IFB exemption", "Chairlady / Treasurer"],
    ["3", "Confirm actual Britam and Jubilee fees from statements", "Treasurer / Moses"],
    ["4", "Board approves the Investment Policy Statement and Investment Committee", "Board"],
    ["5", "Hold cash for the two exits (KES 14.07M) and the welfare pool", "Treasurer"],
    ["6", "Open DhowCSD account; score manager proposals; obtain bank quotes", "Committee / Moses"]], [1.0, 12.2, 3.8], first_col_accent=True, size=9)

d.h1("12  Sources and assumptions")
d.data_table(["Data", "Source", "Date"], [
    ["Money market fund yields", "Cytonn Weekly #46 (cytonnreport.com)", "20 Nov 2026"],
    ["Fixed income fund yields", "Vasili Africa, Kenya fund returns", "9 Nov 2026"],
    ["Jubilee fees", "Jubilee factsheets", "Jun to Sep 2026"],
    ["Britam fees", "Britam 2025 annual report (via Business Radar)", "9 Nov 2026"],
    ["T-bills, bonds, IFBs", "Central Bank of Kenya auction results", "Aug to 26 Nov 2026"],
    ["CBR and inflation", "CBK MPC; KNBS via Cytonn", "Oct to Nov 2026"],
    ["Bank deposit rates", "CBK data via Business Daily, Money254", "Nov 2026"],
    ["SACCO rates", "Co-op News; Business Radar; SASRA", "2026"],
    ["Fund managers, licensing", "CMA licensee list; Capital Markets Act; CIS Regulations 2023", "2023 to 2026"],
    ["Custody and manager fees", "Prime Bank custody schedule; ICEA Lion", "2025 to 2026"],
    ["Salaries", "Glassdoor; Two Max Group (indicative)", "2024 to 2025"]], [4.8, 8.6, 3.6], size=8.5)
for t in ["Returns are one-year estimates at the rates shown, held constant; they are not guaranteed.",
          "Scenario 1 splits money equally across the three current funds. Running costs in Scenarios 2 and 3 (KES 0.6M) are an estimate for part-time support.",
          "Net figures use withholding tax rates for residents; the company's actual tax position is subject to the tax opinion.",
          "Figures are rounded. This paper supports a Board discussion and is not investment, tax or legal advice."]:
    d.bullet(t)
d.caption("Prepared for the Board of AWIVEST Enterprises Limited  |  Draft v2, 28 November 2026")
d.save(OUT)
print("saved")
for i in SC: print(i, round(SC[i]["r"], 2), round(SC[i]["down2"], 2), round(SC[i]["up1"], 2), round(SC[i]["corp"], 2), round(WS[i], 2), round(SC[i]["y5"]))
