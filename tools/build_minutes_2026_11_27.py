"""Minutes: Chairlady call, Friday 27 November 2026. Run from repo root: python tools/build_minutes_2026_11_27.py"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE, GREY

OUT = REPO / "minutes" / "2026-11-27 AWIVEST Minutes, Chairlady call (draft v1).docx"
IMG = REPO / "minutes" / "src"
d = AwiDoc(header="Minutes of meeting, 27 November 2026", status="Draft for approval")
d.cover("Minutes of meeting", "Chairlady and Secretariat call: reports, communications, events and investment strategy")
d.key_value([
    ("Date", "Friday 27 November 2026"),
    ("Time", "8:30 PM (EAT)"),
    ("Platform", "WhatsApp voice call"),
    ("Chaired by", "Dr. Agnes A. Odinga, Founder and Chairlady"),
    ("Present", "Dr. Agnes A. Odinga (Founder and Chairlady); Moses Njeru Munyi (Digital and Systems Support)"),
    ("Minutes by", "Moses Njeru Munyi"),
    ("Reference", "AWI/MIN/2026/11-27"),
    ("Status", "Draft, for confirmation by the Chairlady"),
])

d.h1("Agenda")
d.data_table(["#", "Item", "Lead"], [
    ["1", "Opening and purpose", "Chairlady"],
    ["2", "2026 reports: Financial Report, Welfare Report and Annual Report", "Moses"],
    ["3", "Comprehensive report of work done for AWIVEST", "Moses"],
    ["4", "Chairlady's return to Kenya and diary", "Chairlady"],
    ["5", "Photography and social media: keeping AWIVEST visible", "Chairlady / Moses"],
    ["6", "KOFISI end-of-year party invitation", "Moses"],
    ["7", "AWIVEST finances and investment strategy: four scenarios", "Chairlady"],
    ["8", "Investment reference material shared by the Chairlady", "Chairlady"],
    ["9", "Action items and next steps", "All"],
], [1.0, 12.0, 4.0], first_col_accent=True)

d.h1("1  Opening and purpose")
d.para("The Chairlady called the Secretariat to review progress on the 2026 reporting work, agree the immediate "
       "deliverables before her return to Kenya, and discuss options for how AWIVEST's funds should be invested and managed.")

d.h1("2  2026 reports")
d.para("Moses briefed the Chairlady on the reporting work completed in the AWIVEST report repository. All figures are "
       "reconciled to the AWI Final Compiled Statement 2018 to July 2026 (fund value KES 119,939,314.29 at 30 July 2026).")
d.data_table(["Document", "Status at the meeting"], [
    ["Annual Report 2026", "Draft prepared in the AWIVEST house style; figures at 30 July 2026"],
    ["Financial Report 2026", "Draft prepared: statement of members' funds, statement of changes, notes"],
    ["Welfare Fund Report 2026", "Draft prepared: fund at KES 1,035,489.57; proposed welfare policy"],
    ["Year-end data request", "Drafted; to be shared with the Chairlady for forwarding to the Treasurer"],
], [5.0, 12.0])
d.para("The Chairlady requested that the Financial Report and the Welfare Report be finalised for her review.")
d.status_callout("Matter arising", "Two members are exiting: Lydia Kasera (AWI-007, remaining balance KES 6,208,245.71) "
                 "and Nelly Opiyo (AWI-022, KES 7,865,698.84). Whether these balances have been paid out is to be "
                 "confirmed by the Chairlady, with the date, amount and bank reference of each payment.")

d.h1("3  Comprehensive report of work done")
d.para("The Chairlady requested a comprehensive report of the work Moses has carried out for AWIVEST, covering "
       "systems, the members' portal, records reconciliation, governance documents, reporting and operations.")

d.h1("4  Chairlady's return to Kenya")
d.para("The Chairlady advised that she will be back in Kenya by Saturday 5 December 2026. Deliverables and in-person "
       "meetings are to be planned around this date.")

d.h1("5  Photography and social media")
d.para("It was agreed to organise a meeting with Mercy and her team, who handled AWIVEST's photography, to discuss how "
       "to keep AWIVEST's social media more active and engaging. The meeting is to be held after the Chairlady's return.")

d.h1("6  KOFISI end-of-year party")
d.para("Moses shared KOFISI's invitation to its end-of-year party on Friday 11 December 2026, 6:00 PM to 10:00 PM, at "
       "KOFISI Kaskazi. The Chairlady is to confirm her availability so the RSVP can be sent.")

d.h1("7  AWIVEST finances and investment strategy")
d.para("The meeting discussed how AWIVEST's funds should be invested and who should manage them. Four scenarios were "
       "considered. They are recorded below as discussed; the figures are indicative and are to be tested in an options paper.")
d.data_table(["Scenario", "Description as discussed", "Points to analyse"], [
    [("1  Third-party managed", ""), "Funds stay with regulated managers such as Britam and Jubilee. About 2.7% of the "
     "fund goes to the managers as fees.", "Confirm the actual fees from provider statements. On KES 100M, 2.7% is about KES 2.7M a year."],
    [("2  Direct, government securities", ""), "100% invested directly, for example KES 100M in government bonds earning "
     "around 15% a year, with no management fees. The fees saved can pay AWIVEST's own staff.", "Confirm current yields "
     "(the shared material shows IFBs at about 13%). Tax: IFBs 0%; long-term T-bonds 10%. Liquidity for exits and welfare."],
    [("3  Hybrid, 50 / 50", ""), "50% managed by third parties and 50% managed directly by AWIVEST.", "Balances cost "
     "savings with professional management and liquidity; fees fall by about half."],
    [("4  Fully self-managed", ""), "100% of the fund managed directly by AWIVEST.", "Requires an Investment Committee, "
     "custody arrangements, staff and controls. Legal advice needed on Capital Markets Authority licensing."],
], [3.6, 7.0, 6.4], size=9)
d.h2("Illustration on KES 100 million (to be validated)")
d.data_table(["Measure", "As discussed", "Note"], [
    ["Fees at 2.7% (Scenario 1)", "KES 2,700,000 a year", "Paid to fund managers"],
    ["Income at 15% (Scenario 2)", "KES 15,000,000 a year, gross", "Before any withholding tax"],
    ["If held in a long-term T-bond (10% tax)", "KES 13,500,000 a year, net", "Tax rate per shared material; confirm with KRA"],
    ["If held in a tax-free IFB at 15%", "KES 15,000,000 a year, net", "Current IFB yields to be confirmed"],
], [6.0, 5.4, 5.6], number_cols=(), size=9)
d.caption("Arithmetic only, on the assumptions stated in the meeting. Not investment or tax advice. Actual yields, fees and "
          "tax rates are to be confirmed before any decision, and any change must follow the Investment Policy Statement "
          "and be approved by the Board.")

d.h1("8  Investment reference material")
d.para("The Chairlady shared three infographics from social media as inspiration for AWIVEST's investment approach "
       "(attached as Appendix A). The main points noted:")
d.bullet("Compare investments by what is kept after tax, not the headline rate. A 13% tax-free IFB returns more than a "
         "14% T-bond taxed at 10% (13.0% against 12.6% net).", lead="After-tax return:")
d.bullet("Every asset should have a clear job: money market funds for liquidity, T-bonds and IFBs for predictable "
         "income, NSE dividend stocks for income and growth, offshore stocks and ETFs for long-term growth in US dollars.",
         lead="Give each asset a job:")
d.bullet("To earn KES 50,000 a month after tax needs about KES 4.6M in an IFB against KES 19.9M in a bank savings "
         "account, so the choice of asset class matters more than the amount saved.", lead="Capital efficiency:")
d.h2("How this could apply to AWIVEST (for the options paper)")
d.data_table(["Asset", "Possible job for AWIVEST", "Withholding tax (per material)"], [
    ["Money market fund", "Liquidity: exit pay-outs, welfare claims, operating cash", "15%"],
    ["Infrastructure bonds (IFB)", "Core, tax-free income", "0%"],
    ["Treasury bonds (10+ years)", "Core, predictable income", "10%"],
    ["Treasury bills and shorter bonds", "Short-term placement", "15%"],
    ["NSE dividend stocks", "Income plus growth, within IPS limits", "5%"],
    ["Offshore stocks and ETFs", "Long-term growth in US dollars (later stage)", "To confirm"],
], [4.6, 8.0, 4.4], size=9)
d.caption("Tax rates as shown in the shared material at the time of posting; to be confirmed with KRA or a tax adviser.")

d.h1("9  Action items")
d.data_table(["Ref", "Action", "Owner", "Target"], [
    ["A1", "Finalise the Financial Report 2026 for the Chairlady's review", "Moses", "Fri 4 Dec 2026"],
    ["A2", "Finalise the Welfare Fund Report 2026 for the Chairlady's review", "Moses", "Fri 4 Dec 2026"],
    ["A3", "Prepare a comprehensive report of work done for AWIVEST", "Moses", "Fri 4 Dec 2026"],
    ["A4", "Confirm whether the exit balances of Lydia Kasera and Nelly Opiyo have been paid (date, amount, reference)", "Chairlady", "Fri 11 Dec 2026"],
    ["A5", "Forward the year-end data request to the Treasurer and share her name and email", "Chairlady", "On return"],
    ["A6", "Schedule a meeting with Mercy and the photography team on social media", "Moses", "Week of 7 Dec 2026"],
    ["A7", "Confirm availability for the KOFISI end-of-year party (Fri 11 Dec, 6 to 10 PM, KOFISI Kaskazi); then RSVP", "Chairlady / Moses", "Before 11 Dec 2026"],
    ["A8", "Prepare an investment options paper on the four scenarios: yields, fees, tax, liquidity, risk and governance", "Moses", "For discussion after 5 Dec"],
    ["A9", "Obtain the actual fees charged by Britam and Jubilee from provider statements", "Treasurer / Moses", "With year-end data"],
    ["A10", "Seek legal and tax advice on direct management (CMA licensing, withholding tax)", "Chairlady", "Q1 2027"],
], [1.2, 9.4, 3.2, 3.2], first_col_accent=True, size=9)

d.h1("10  Next steps")
d.bullet("Circulate these minutes to the Chairlady for confirmation.")
d.bullet("Deliver A1 to A3 before the Chairlady's return on Saturday 5 December 2026.")
d.bullet("Next meeting: in person after the Chairlady's return, date to be agreed.")

d.para("Confirmed as a true record:", 10, True, PURPLE, 4, 14)
d.key_value([("Chairlady", "Dr. Agnes A. Odinga    Signature: ____________________    Date: __________"),
             ("Minutes by", "Moses Njeru Munyi    Signature: ____________________    Date: __________")])

d.page_break()
d.h1("A  Appendix: reference material shared by the Chairlady")
d.note("Infographics shared on WhatsApp on 27 November 2026. Third-party educational material, reproduced for reference only; not financial or tax advice.")
for i, cap in [(1, "Figure A1  Capital needed for KES 50,000 a month passive income, by asset class"),
               (2, "Figure A2  Every asset in a portfolio should have a job"),
               (3, "Figure A3  Tax on investment returns in Kenya")]:
    d.figure_title(cap)
    d.picture(IMG / f"insp{i}.jpeg", 11.5)
d.caption("Prepared for AWIVEST Enterprises Limited  |  Draft, 28 November 2026")
OUT.parent.mkdir(exist_ok=True)
d.save(OUT); print("saved", OUT)
