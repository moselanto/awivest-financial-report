"""Board resolutions (draft) and fund manager proposal scoring template (Word + Excel).
Run from the repo root: python tools/build_board_pack.py"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE, GREY

R = REPO / "reports"
# ---------------- Board resolutions ----------------
d = AwiDoc(header="Draft Board resolutions", status="Draft for Board approval")
d.cover("Draft Board resolutions", "Investment strategy, fund manager proposals, opinions, Investment Policy Statement and Investment Committee")
d.key_value([("Company", "AWIVEST Enterprises Limited (African Women Investors)"),
             ("Meeting", "Meeting of the Board of Directors held on ____________________ at ____________________"),
             ("Present", "______________________________________________________________"),
             ("Quorum", "Confirmed: Yes / No"),
             ("Papers considered", "Investment Strategy Options (draft, 28 Nov 2026); Board summary; draft Investment Policy Statement; draft requests for proposals and opinion letters")])
res = [
 ("Investment strategy", [
   "The Board notes the Investment Strategy Options paper dated 28 November 2026 and the four scenarios it compares.",
   "The Board endorses phasing in Scenario 3: about half of AWIVEST's investable funds held directly in Kenyan government securities through a CBK DhowCSD corporate account, and about half with a licensed fund manager on a segregated fixed-income mandate.",
   "This endorsement is subject to (a) a written legal opinion from a capital markets advocate and (b) a written tax opinion, both satisfactory to the Board. No funds shall be moved under Scenario 3 until both opinions have been received and considered by the Board.",
   "Funds required for approved member exits and the welfare pool shall be held in liquid form and shall not be reinvested under Scenario 3."]),
 ("Requests for proposals", [
   "The Board authorises requests for written proposals for a segregated fixed-income mandate of about KES 50 million from GenAfrica Asset Managers, ICEA Lion Asset Management, CIC Asset Management, Old Mutual Investment Group and Sanlam Allianz Investments, with proposals due on Friday 18 December 2026.",
   "Proposals shall be evaluated by the Investment Committee using the approved scoring template, and the Committee shall make a recommendation to the Board. Appointment of any manager or custodian is reserved to the Board."]),
 ("Legal and tax opinions", [
   "The Board authorises the Chairlady to request written opinions from a capital markets advocate (on the CMA collective investment scheme rules and the 50-member limit for a private company) and a tax adviser (on corporation tax on investment income, withholding tax credits and the infrastructure bond exemption).",
   "The Chairlady may accept fee estimates up to KES ____________ for each opinion; any higher amount requires Board approval."]),
 ("Investment Policy Statement", [
   "The Board approves the Investment Policy Statement (draft v1, 28 November 2026) [as tabled / with the amendments recorded in the minutes], with effect from ____________________.",
   "The asset allocation limits in the Investment Policy Statement shall be reviewed once the legal and tax opinions are received, and at least once a year."]),
 ("Investment Committee", [
   "The Board establishes an Investment Committee with the terms of reference set out in section 5 of the Investment Policy Statement.",
   "The following are appointed as members of the Investment Committee until the next Annual General Meeting:\n1. ______________________________ (Chair)\n2. ______________________________ (Treasurer)\n3. ______________________________\n4. ______________________________ (optional)\n5. ______________________________ (optional)",
   "The Committee shall report to the Board at least quarterly."]),
 ("Authority", [
   "The Chairlady and any one director are authorised to sign all documents and take all steps needed to give effect to these resolutions, within the limits set above."]),
]
n = 0
for i, (title, items) in enumerate(res, 1):
    d.h2(f"{i}  {title}")
    for t in items:
        n += 1
        p = d.para(after=4)
        r = p.add_run(f"{i}.{items.index(t) + 1}  RESOLVED THAT "); r.bold = True; r.font.color.rgb = __import__("docx").shared.RGBColor.from_string(PURPLE)
        p.add_run(t)
d.h1("Signatures")
d.para("Certified as a true record of resolutions passed by the Board:")
d.key_value([("Chairlady", "Dr. Agnes A. Odinga    Signature: ____________________    Date: __________"),
             ("Director", "______________________    Signature: ____________________    Date: __________"),
             ("Director", "______________________    Signature: ____________________    Date: __________"),
             ("Director", "______________________    Signature: ____________________    Date: __________"),
             ("Secretary", "______________________    Signature: ____________________    Date: __________")])
d.caption("Draft for Board approval. Wording to be reviewed by the company's advocate before signature.")
d.save(R / "2026-11-28 AWIVEST Draft Board Resolutions, investment strategy (draft v1).docx")

# ---------------- Scoring template (Word) ----------------
MGRS = ["GenAfrica", "ICEA Lion", "CIC AM", "Old Mutual", "Sanlam Allianz"]
s = AwiDoc(header="Fund manager proposal scoring", status="Template")
s.cover("Scoring template", "Fund manager proposals: segregated fixed-income mandate of about KES 50 million")
s.key_value([("Proposals due", "Friday 18 December 2026"), ("Scored by", "Investment Committee (each member scores independently, then agree)"),
             ("Scale", "1 = poor, 2 = below expectations, 3 = acceptable, 4 = good, 5 = excellent"),
             ("Companion file", "Excel version with formulas: same file name, .xlsx")])
s.h1("1  Proposal facts")
s.para("Copy the facts from each proposal before scoring.", 9.5, color=GREY)
facts = ["Management fee (% a year, incl. VAT)", "Custody fee (% a year)", "Custodian bank", "Other costs (% a year: trustee, audit, transactions)",
         "Minimum mandate size (KES)", "Reporting frequency and content", "Onboarding documents required", "Assets under management (KES)",
         "Fixed-income return, 1 / 3 / 5 years (after fees)", "Team and investment process", "Proposal received on time (Y/N)"]
s.data_table(["Item"] + MGRS, [[f] + [""] * 5 for f in facts], [5.0, 2.4, 2.4, 2.4, 2.4, 2.4], size=8.5)
s.h1("2  Total cost on a KES 50 million mandate")
s.data_table(["Line"] + MGRS, [["Management fee (KES a year) = 50,000,000 x fee %"] + [""] * 5,
                               ["Custody fee (KES a year) = 50,000,000 x custody %"] + [""] * 5,
                               ["Other costs (KES a year)"] + [""] * 5,
                               ["Total cost (KES a year)"] + [""] * 5,
                               ["Total cost as % of mandate"] + [""] * 5], [5.0, 2.4, 2.4, 2.4, 2.4, 2.4], size=8.5)
s.note("Example: fee 1.5% and custody 0.2% on KES 50M = KES 750,000 + KES 100,000 = KES 850,000 a year (1.70%).")
s.h1("3  Scores")
crit = [("Total cost on KES 50M", "25%", "5 = 1.0% or less; 4 = up to 1.25%; 3 = up to 1.5%; 2 = up to 2.0%; 1 = above 2.0%"),
        ("Management fee", "10%", "Lower is better; check VAT treatment"),
        ("Custody fee and custodian", "10%", "Independent, reputable custodian bank; low fee"),
        ("Minimum size fit", "5%", "KES 50M meets the minimum comfortably"),
        ("Reporting", "15%", "Monthly holdings and valuations; quarterly performance against benchmark; online access"),
        ("Onboarding documents", "5%", "Clear, short list; reasonable timeline"),
        ("Track record", "30%", "Consistent 1, 3 and 5-year fixed-income returns after fees; AUM; experienced team")]
s.data_table(["Criterion", "Weight", "Guide"] + MGRS, [[c, w, g] + [""] * 5 for c, w, g in crit] +
             [["Weighted score (out of 5)", "100%", "Sum of score x weight"] + [""] * 5, ["Rank", "", ""] + [""] * 5],
             [3.2, 1.3, 4.5, 1.6, 1.6, 1.6, 1.6, 1.6], size=8)
s.h1("4  Recommendation to the Board")
s.key_value([("Recommended manager", "______________________________"), ("Reasons", "______________________________________________________"),
             ("Conditions", "Subject to the legal and tax opinions and the Investment Policy Statement"),
             ("Committee members", "______________________________________________________"), ("Date", "______________")])
s.save(R / "2026-12-18 AWIVEST Fund Manager Proposal Scoring Template.docx")

# ---------------- Scoring template (Excel, with formulas) ----------------
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
wb = Workbook(); ws = wb.active; ws.title = "Scoring"
P = PatternFill("solid", fgColor="702070"); T = PatternFill("solid", fgColor="F8F4F9"); L = PatternFill("solid", fgColor="E3D6E5")
W = Font(name="Calibri", bold=True, color="FFFFFF"); B = Font(name="Calibri", bold=True, color="702070"); N = Font(name="Calibri", color="2B2B2B")
M = Font(name="Calibri", bold=True, color="E00080", size=14)
ws["A1"] = "AWIVEST: fund manager proposal scoring (segregated fixed-income mandate)"; ws["A1"].font = M
ws["A2"] = "Mandate size (KES)"; ws["B2"] = 50000000; ws["B2"].number_format = "#,##0"; ws["A2"].font = B
ws["A3"] = "Proposals due Friday 18 December 2026. Enter blue-cell inputs; scores 1 to 5."; ws["A3"].font = Font(name="Calibri", italic=True, color="6B6B6B")
hdr = ["Item", "Weight"] + MGRS
def header(row):
    for c, v in enumerate(hdr, 1):
        x = ws.cell(row=row, column=c, value=v); x.fill = P; x.font = W; x.alignment = Alignment(horizontal="center", wrap_text=True)
header(5); ws.cell(row=4, column=1, value="1  Costs (inputs as % a year)").font = B
costs = ["Management fee %", "Custody fee %", "Other costs %"]
for i, c in enumerate(costs, 6):
    ws.cell(row=i, column=1, value=c).font = N
    for col in range(3, 8):
        x = ws.cell(row=i, column=col); x.number_format = "0.00%"; x.fill = T; x.font = Font(name="Calibri", color="1F4E9E")
ws.cell(row=9, column=1, value="Total cost % a year").font = B
ws.cell(row=10, column=1, value="Total cost KES a year on mandate").font = B
for col in range(3, 8):
    cl = ws.cell(row=6, column=col).column_letter
    ws.cell(row=9, column=col, value=f"=SUM({cl}6:{cl}8)").number_format = "0.00%"
    ws.cell(row=10, column=col, value=f"={cl}9*$B$2").number_format = "#,##0"
    ws.cell(row=9, column=col).fill = L; ws.cell(row=10, column=col).fill = L
ws.cell(row=12, column=1, value="2  Scores (1 to 5)").font = B; header(13)
start = 14
for i, (c, w, g) in enumerate(crit):
    r = start + i
    ws.cell(row=r, column=1, value=c).font = N
    ws.cell(row=r, column=2, value=float(w.strip("%")) / 100).number_format = "0%"
    for col in range(3, 8):
        x = ws.cell(row=r, column=col); x.fill = T; x.font = Font(name="Calibri", color="1F4E9E")
end = start + len(crit) - 1
ws.cell(row=end + 1, column=1, value="Weighted score (out of 5)").font = B
ws.cell(row=end + 1, column=2, value=f"=SUM(B{start}:B{end})").number_format = "0%"
ws.cell(row=end + 2, column=1, value="Rank").font = B
for col in range(3, 8):
    cl = ws.cell(row=start, column=col).column_letter
    ws.cell(row=end + 1, column=col, value=f"=SUMPRODUCT($B${start}:$B${end},{cl}{start}:{cl}{end})").number_format = "0.00"
    ws.cell(row=end + 2, column=col, value=f"=IF(COUNT({cl}{start}:{cl}{end})=0,\"\",RANK({cl}{end + 1},$C${end + 1}:$G${end + 1}))")
    ws.cell(row=end + 1, column=col).fill = L
ws.cell(row=end + 4, column=1, value="Cost score guide: 5 = total cost 1.0% or less; 4 = up to 1.25%; 3 = up to 1.5%; 2 = up to 2.0%; 1 = above 2.0%.").font = Font(name="Calibri", italic=True, color="6B6B6B")
ws.column_dimensions["A"].width = 38; ws.column_dimensions["B"].width = 10
for c in "CDEFG": ws.column_dimensions[c].width = 16
fs = wb.create_sheet("Facts")
for c, v in enumerate(["Item"] + MGRS, 1):
    x = fs.cell(row=1, column=c, value=v); x.fill = P; x.font = W
for i, f in enumerate(facts, 2):
    fs.cell(row=i, column=1, value=f).font = N
    for col in range(2, 7): fs.cell(row=i, column=col).fill = T
fs.column_dimensions["A"].width = 46
for c in "BCDEF": fs.column_dimensions[c].width = 22
wb.calculation.fullCalcOnLoad = True
wb.save(R / "2026-12-18 AWIVEST Fund Manager Proposal Scoring Template.xlsx")
print("ok")
