"""Minutes (short version): Chairlady call, Friday 27 November 2026. Run: python tools/build_minutes_2026_11_27.py"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from awi_docx import AwiDoc, REPO, PURPLE

OUT = REPO / "minutes" / "2026-11-27 AWIVEST Minutes, Chairlady call (v2).docx"
d = AwiDoc(header="Minutes of meeting, 27 November 2026", status="Draft")
d.cover("Minutes of meeting", "Call with the Chairlady, 27 November 2026")
d.key_value([
    ("Date and time", "Friday 27 November 2026, 8:30 PM (EAT)"),
    ("Platform", "WhatsApp call"),
    ("Present", "Dr. Agnes A. Odinga, Founder and Chairlady (chair); Moses Njeru Munyi, Digital and Systems Support (minutes)"),
])

d.h1("1  Reports")
d.bullet("The Chairlady asked for three documents: the Financial Report, the Welfare Report, and a full report of the work Moses has done for AWIVEST.")
d.bullet("Financial, Welfare and Annual Report drafts are ready, based on the audited statement to 30 July 2026 (fund value KES 119.94M).")
d.bullet("Exits: the Chairlady to confirm whether Lydia Kasera (KES 6.21M) and Nelly Opiyo (KES 7.87M) have been paid out.")

d.h1("2  Diary and events")
d.bullet("The Chairlady returns to Kenya by Saturday 5 December 2026.")
d.bullet("Social media: meet Mercy and her photography team after her return, on keeping AWIVEST's pages active.")
d.bullet("KOFISI end-of-year party: Friday 11 December, 6 to 10 PM, KOFISI Kaskazi. The Chairlady to confirm if she can attend.")

d.h1("3  Investment options")
d.para("Four ways of investing and managing AWIVEST's funds were discussed:")
d.data_table(["#", "Option", "What was said"], [
    ["1", "Fund managers (Britam, Jubilee)", "About 2.7% of the fund goes to the managers as fees"],
    ["2", "100% in government bonds", "For example KES 100M earning about 15% a year with no fees; the savings can pay AWIVEST staff"],
    ["3", "Half and half", "50% with fund managers, 50% managed by AWIVEST"],
    ["4", "Fully managed by AWIVEST", "100% managed directly by AWIVEST"],
], [1.0, 5.4, 10.6], first_col_accent=True)
d.para("The Chairlady also shared three articles on Kenyan investments. The main lesson: compare investments by what you "
       "keep after tax. Infrastructure bonds pay about 13% tax-free; money market funds and T-bills are taxed at 15%.")
d.note("The 2.7% fee, the 15% return, tax rates and any licensing needs are to be checked before a decision.")

d.h1("4  Actions")
d.data_table(["#", "Action", "Who", "When"], [
    ["1", "Finalise the Financial and Welfare Reports", "Moses", "Fri 4 Dec"],
    ["2", "Write the report of work done for AWIVEST", "Moses", "Fri 4 Dec"],
    ["3", "Confirm whether the two exiting members have been paid", "Chairlady", "Fri 11 Dec"],
    ["4", "Send the data request to the Treasurer", "Chairlady", "On return"],
    ["5", "Set up the meeting with Mercy's team", "Moses", "Week of 7 Dec"],
    ["6", "Confirm KOFISI party attendance; send RSVP", "Chairlady / Moses", "Before 11 Dec"],
    ["7", "Prepare a short paper comparing the four investment options", "Moses", "After 5 Dec"],
], [1.0, 9.6, 3.4, 3.0], first_col_accent=True)

d.para("Next meeting: in person after the Chairlady's return, date to be agreed.", before=6)
d.key_value([("Confirmed by", "Dr. Agnes A. Odinga    ____________________    Date: ________"),
             ("Recorded by", "Moses Njeru Munyi    ____________________    Date: ________")])
d.save(OUT); print("saved", OUT)
