"""Board summary of the investment options paper, Investment Policy Statement (draft), and opinion request letters.
Run from the repo root: python tools/build_investment_pack.py"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE, GREY

R = REPO / "reports"

# ---------------- 1. Board summary (2 pages) ----------------
d = AwiDoc(header="Board summary: investment strategy options", status="For Board discussion")
d.cover("Board summary", "Investment strategy options: how should AWIVEST invest and manage its funds?")
d.key_value([("Date", "Saturday 28 November 2026 (market data to 26 November 2026)"),
             ("Prepared by", "Moses Njeru Munyi, Digital and Systems Support"),
             ("Full paper", "AWIVEST Investment Strategy Options (draft v1), 28 November 2026")])
d.h1("1  Why this matters")
d.para("AWIVEST's funds (KES 119.94M at 30 July 2026) sit in Britam and Jubilee funds earning about 9.4% to 10.6% a "
       "year after fees, or about 8.6% after 15% withholding tax. Fees of about 1.9% to 2.6% a year are deducted inside "
       "the published yields. Government securities bought directly from the Central Bank now pay more with no "
       "management fee: infrastructure bonds about 13.05% tax-free, long Treasury bonds 12.7% to 14.1% (10% tax).")
d.h1("2  The four scenarios on KES 100 million")
t = d.data_table(["Scenario", "Net income a year", "Net return", "Costs", "Work for AWIVEST"], [
    ["1  Current fund managers (Britam, Jubilee)", "KES 8,565,167", "8.57%", "About KES 2.38M fees inside yields", "Low"],
    ["2  Government securities held directly", "KES 11,525,750", "11.53%", "About KES 0.6M support", "Medium"],
    ["3  Half with a licensed manager, half direct", "KES 10,384,975", "10.38%", "About KES 1.45M fees and support", "Medium"],
    ["4  Fully managed by AWIVEST", "KES 8,642,150", "8.64%", "About KES 3.18M staff and dealing", "High"]],
    [5.6, 2.9, 1.9, 4.2, 2.4], number_cols=(1, 2), size=8.5)
d.caption("One-year estimates at current rates after withholding tax. The 15% a year with no fees discussed on 27 November "
          "is not available today; the best realistic net return from government paper is about 12.5% to 13%.")
d.h1("3  Recommendation")
d.status_callout("Recommendation", "Phase in Scenario 3 first: about half in Kenyan government securities held directly "
                 "through a CBK DhowCSD corporate account, and half with a licensed fund manager on a segregated "
                 "fixed-income mandate. Move towards Scenario 2 or 4 only once the Investment Committee, systems and the "
                 "legal and tax opinions are in place.")
for lead, txt in [("Why:", "about KES 1.8M more a year than today on KES 100M, while keeping professional management and a fallback."),
                  ("Managers to ask for proposals:", "GenAfrica, ICEA Lion, CIC Asset Management, Old Mutual Investment Group, Sanlam Allianz Investments."),
                  ("Main risks:", "one borrower (Government of Kenya), bond prices if sold early, manager selection, liquidity for exits.")]:
    d.bullet(txt, lead=lead)
d.h1("4  Before any money moves")
d.data_table(["#", "Step", "Owner"], [
    ["1", "Legal opinion: CMA collective investment scheme rules; the 50-member limit for a private company (48 today)", "Chairlady"],
    ["2", "Tax opinion: corporation tax on investment income, WHT credits, infrastructure bond exemption", "Chairlady / Treasurer"],
    ["3", "Confirm actual fees from Britam and Jubilee statements", "Treasurer / Moses"],
    ["4", "Board approves the Investment Policy Statement and appoints the Investment Committee", "Board"],
    ["5", "Keep cash for the two exits (KES 14.07M) before reinvesting", "Treasurer"],
    ["6", "Open a CBK DhowCSD corporate account; obtain manager proposals and bank quotes", "Moses / Treasurer"],
], [1.0, 12.2, 3.8], first_col_accent=True, size=9)
d.h2("Decisions requested from the Board")
d.bullet("Note the four scenarios and endorse phasing in Scenario 3, subject to the legal and tax opinions.")
d.bullet("Authorise requests for proposals to the five managers and the opinion requests.")
d.bullet("Consider the draft Investment Policy Statement for approval.")
d.caption("Not investment, tax or legal advice. Rates change weekly; figures to be refreshed before any decision.")
d.save(R / "2026-11-28 AWIVEST Investment Options Board Summary (draft v1).docx")

# ---------------- 2. Investment Policy Statement ----------------
p = AwiDoc(header="Investment Policy Statement", status="Draft for Board approval")
p.cover("Investment Policy Statement", "AWIVEST Enterprises Limited: how members' funds are invested, controlled and reported")
p.key_value([("Status", "DRAFT FOR BOARD APPROVAL. Not in force until approved by the Board"),
             ("Version", "Draft v1, 28 November 2026"), ("Owner", "Board of Directors"),
             ("Applies to", "All funds held by AWIVEST: member balances, membership fees pool and welfare pool"),
             ("Review", "At least once a year, and after any material change in markets, law or membership")])
p.status_callout("Draft", "Limits below are proposals based on the Investment Strategy Options paper (28 November 2026). "
                 "They should be confirmed after the legal and tax opinions and approved by the Board.")
p.h1("1  Purpose")
p.para("This statement sets the rules for investing AWIVEST's funds: what we aim to achieve, where money may be placed, "
       "how much in each place, who decides, and how results are reported. Anyone managing AWIVEST's funds, in house or "
       "as an appointed manager, must follow it.")
p.h1("2  Investment objectives")
for lead, txt in [("Protect capital:", "members' contributions come first; no investment may put capital at undue risk."),
                  ("Earn a real return:", "target a net return above inflation (7.3% in October 2026) and above the average net return of Kenyan money market funds."),
                  ("Stay liquid:", "always be able to pay exits, welfare claims and operating costs on time."),
                  ("Keep costs low:", "total fees and running costs below 1.5% of funds a year."),
                  ("Be transparent:", "every member can see how her money is invested and what it earned.")]:
    p.bullet(txt, lead=lead)
p.h1("3  Liquidity sleeve")
p.para("A liquidity sleeve is held at all times in money market funds and Treasury bills maturing within 12 months.")
p.data_table(["Purpose", "Minimum held"], [
    ["Approved exits not yet paid", "100% of the amounts due (currently KES 14,073,944.55 for two exiting members, until paid or otherwise settled)"],
    ["Welfare pool", "100% of the welfare pool balance (KES 1,035,489.57 at 30 July 2026)"],
    ["Operating costs", "Six months of budgeted operating expenses"],
    ["General buffer", "At least 5% of total funds"]], [5.0, 12.0], size=9)
p.h1("4  Asset allocation limits")
p.data_table(["Asset class", "Job in the portfolio", "Minimum", "Target", "Maximum"], [
    ["Infrastructure bonds (IFB)", "Core, tax-free income", "20%", "40%", "60%"],
    ["Treasury bonds", "Core, predictable income", "10%", "25%", "40%"],
    ["Treasury bills (up to 364 days)", "Liquidity and short-term placement", "0%", "10%", "30%"],
    ["Money market funds (CMA-approved)", "Liquidity: exits, welfare, operating cash", "5%", "15%", "30%"],
    ["NSE-listed shares", "Income and long-term growth", "0%", "0% (phase 1)", "10%"],
    ["Bank fixed deposits", "Short-term placement only", "0%", "0%", "10%"]], [4.6, 5.4, 2.2, 2.6, 2.2], size=9)
p.h2("Further limits")
for t in ["Government of Kenya securities (IFBs, T-bonds and T-bills combined): up to 90% of funds.",
          "Any single money market fund or fund manager: no more than 25% of funds.",
          "Any single bank: no more than 5% of funds; any single listed company: no more than 2% of funds.",
          "Average time to maturity of the bond holdings: no more than 12 years.",
          "Not permitted without a Board resolution and an amended policy: property, private companies, offshore assets, "
          "derivatives, cryptocurrency, loans to members or related parties, and unregulated schemes.",
          "If a limit is breached by market movement, the Investment Committee restores it within 30 days and reports the breach to the Board."]:
    p.bullet(t)
p.h1("5  Investment Committee terms of reference")
p.data_table(["Item", "Terms"], [
    ["Membership", "Three to five members appointed by the Board, including the Treasurer and at least one person with investment or finance experience; the Chairlady may attend"],
    ["Chair and quorum", "Chair appointed by the Board; quorum is three members"],
    ["Meetings", "At least quarterly, and whenever an exit, large contribution or market event requires a decision"],
    ["Duties", "Implement this policy; decide placements within its limits; select and monitor fund managers; monitor liquidity, risk and performance; recommend changes to the Board"],
    ["Conflicts", "Members declare any interest and do not vote on matters where they have one"],
    ["Records", "Minutes of every meeting kept by the Secretary and shared with the Board"]], [3.6, 13.4], size=9)
p.h1("6  Approval rules")
p.data_table(["Decision", "Who approves"], [
    ["Placements within this policy up to KES 10M", "Investment Committee (two members, including the Treasurer)"],
    ["Placements within this policy above KES 10M", "Investment Committee meeting, minuted"],
    ["Appointing or removing a fund manager or custodian", "Board, on the Committee's recommendation"],
    ["Any change to this policy or its limits", "Board resolution"],
    ["Payments and transfers", "Two authorised signatories; payments only to accounts in AWIVEST's name or to verified member accounts"],
    ["Exit and welfare payments", "As set out in the membership terms and welfare policy"]], [7.0, 10.0], size=9)
p.h1("7  Reporting")
p.data_table(["Report", "Frequency", "To"], [
    ["Holdings, valuation and liquidity position", "Monthly", "Investment Committee"],
    ["Performance against objectives and limits; manager review", "Quarterly, within 30 days of quarter end", "Board"],
    ["Member statements", "Quarterly (members' portal)", "Members"],
    ["Investment review in the Annual Report and audited accounts", "Annually", "Members at the AGM"],
    ["Breaches of this policy", "Within 7 days", "Board"]], [8.0, 5.0, 4.0], size=9)
p.h1("8  Approval")
p.key_value([("Approved by the Board on", "____________________"),
             ("Chairlady", "Dr. Agnes A. Odinga    Signature: ____________________"),
             ("Director", "____________________    Signature: ____________________")])
p.caption("Draft for Board approval  |  AWIVEST Enterprises Limited  |  28 November 2026")
p.save(R / "2026-11-28 AWIVEST Investment Policy Statement (draft v1).docx")

# ---------------- 3. Letters ----------------
def letter(fname, ref, paras, questions):
    l = AwiDoc(header="Request for opinion", confidential=True)
    l.cover("Letter", ref)
    for t in ["28 November 2026", "[Name]\n[Firm]\n[Address]", "Dear [Name],"]:
        l.para(t)
    l.para("Re: " + ref, bold=True, color=PURPLE)
    for t in paras[0]: l.para(t)
    for i, q in enumerate(questions, 1): l.bullet(q, lead=f"{i}.")
    for t in paras[1]: l.para(t)
    l.para("Yours faithfully,", before=6)
    l.para("Dr. Agnes A. Odinga\nFounder and Chairlady\nAWIVEST Enterprises Limited", bold=True, color=PURPLE, before=24)
    l.caption("Contact: Moses Njeru Munyi, Digital and Systems Support")
    l.save(REPO / "correspondence" / fname)

letter("2026-11-28 Letter to capital markets advocate, legal opinion.docx",
       "Request for a written legal opinion for AWIVEST Enterprises Limited",
       ([ "AWIVEST (African Women Investors) is registered as AWIVEST Enterprises Limited, a private company in Nairobi, founded in 2018. It has 48 members whose regular contributions are pooled and invested. The fund was worth about KES 120 million at 30 July 2026. Each member holds an individual account (her contributions plus her share of investment income, less withdrawals), and members may exit and be repaid their balance. The funds are currently held in regulated collective investment schemes (Britam and Jubilee money market and fixed income funds).",
          "The Board is considering investing part or all of the funds directly in Kenyan government securities through a CBK DhowCSD corporate account, and possibly appointing a licensed fund manager for part of the funds on a segregated mandate. We request your written opinion on the following:"],
        ["Please send us your fee estimate and timeline before you begin work. We can provide the company's registration documents, articles, member register and recent statements on request.",
         "We look forward to your response."]),
       ["Whether pooling members' money and investing it directly, as described, falls within the Capital Markets Act definition of a collective investment scheme and the Capital Markets (Collective Investment Schemes) Regulations 2023, or within the Alternative Investment Funds Regulations 2023, or whether any exclusion applies (for example, for members of a club or association with a common interest).",
        "Whether AWIVEST or its officers would need CMA approval or a fund manager licence under each of these options: (a) direct government securities only; (b) half direct and half through a licensed fund manager; (c) fully self-managed, including NSE shares.",
        "What the 50-member limit for a private company under section 9 of the Companies Act 2015 means for AWIVEST with 48 members, including the options for admitting new members (for example conversion to a public company or another structure) and their consequences.",
        "Any other compliance steps you recommend, including the constitution or articles, member agreements and data protection."])
letter("2026-11-28 Letter to tax adviser, tax opinion.docx",
       "Request for a written tax opinion, AWIVEST Enterprises Limited (KRA PIN P051725161K)",
       (["AWIVEST (African Women Investors) is registered as AWIVEST Enterprises Limited, a private company in Nairobi, founded in 2018. It has 48 members whose contributions are pooled and invested. The fund was worth about KES 120 million at 30 July 2026, and lifetime investment income stands at about KES 37.16 million.",
         "Income is currently earned through money market and fixed income unit trusts (Britam and Jubilee), where 15% withholding tax is deducted. The Board is considering investing directly in Treasury bills, Treasury bonds and infrastructure bonds through CBK DhowCSD, and possibly in dividend shares listed on the NSE.",
         "We request your written opinion on the following:"],
        ["Please send us your fee estimate and timeline before you begin any work.", "Thank you for your assistance."]),
       ["Whether AWIVEST Enterprises Limited is liable to corporation tax (currently 30% for resident companies) on its investment income, given that the income is credited to individual member accounts.",
        "Whether withholding tax deducted on unit trust distributions, Treasury bill discount, Treasury bonds (at 15% or 10%) and bank interest is a final tax for the company, or must be declared with a credit, and how such credits and any refunds work.",
        "Whether interest on infrastructure bonds is exempt from income tax for a company as well as from withholding tax, and on what conditions.",
        "The tax treatment of dividends received from NSE-listed companies.",
        "The tax position of members when income is credited or paid out to them.",
        "The company's filing obligations, and any steps needed to regularise past years."])
print("ok")
