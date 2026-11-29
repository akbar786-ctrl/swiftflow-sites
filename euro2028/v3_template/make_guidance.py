"""
Guidance sheet for the EURO 2028 Resource Collection Template V2, in the style of the
national team's previous collections (yellow section bars, definitions table).
Produces a one-sheet workbook; copy the sheet into the template with
Right-click tab > Move or Copy > (choose the template) > tick Create a copy.

Usage: python3 make_guidance.py [out.xlsx]
"""
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "output", "EURO_2028_Guidance_Sheet.xlsx")
NAVY, YELLOW, RED, GREY = "1F3864", "FFFF00", "C00000", "F2F2F2"
FONT = "Aptos Narrow"
thin = Side(style="thin", color="A6A6A6")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

OVERVIEW = [
    "UEFA EURO 2028 will be hosted across the United Kingdom and Ireland. The National Police Coordination Centre "
    "(NPoCC) EURO 2028 Police Planning Team is building a national picture of the policing resources the tournament "
    "will require, and their cost.",
    "This form collects each force's forecast of the resources it needs - by resource, rank and origin (force supplied "
    "or mutual aid) - for match days and for the wider tournament. Returns from all forces are combined in a national "
    "Power BI dashboard used for capacity, mutual aid and budget planning at force, regional and national level.",
    "Fixture allocations and competing nations are not yet confirmed, so you are asked to complete every risk level "
    "(Low, Medium, High and Super High). The planning team will apply the appropriate risk level to each fixture.",
]
INSTRUCTIONS = [
    "%TABS%",
    "Match Day Resource: what your force needs for ONE fixture at each risk level, for each of Match Day -2, Match "
    "Day -1, Match Day and Match Day +1.",
    "Wider Tournament Resource: what your force needs on a TYPICAL tournament day when there is no fixture in your "
    "area, at each risk level.",
    "For every line and day you use, complete every white cell: Total Officers required, Opportunity Cost (hours "
    "per officer) and Chargeable Hours (hours per officer). Enter 0 where there are none. Once one cell for a day is "
    "filled, the other white cells for that day turn red until they are completed.",
    "Only type in the white cells. Grey hatched cells are not required for that resource, rank or day and are "
    "locked (see 'Locked cells' below).",
    "Do not insert, delete, move or rename rows, columns or tabs - the returns are read automatically and any change "
    "to the layout will stop your figures being counted.",
    "Save the completed form as your force name, e.g. 'West Midlands Police.xlsx'.",
]
DEADLINE = "Returns should be provided by [DATE / TIME - TBC] to [EMAIL ADDRESS - TBC]."
NOTES = [
    ("PSU / Serial Configurations (own tab)",
     "On the PSU Configurations tab, enter how many officers of each rank make up ONE of your Level 2 PSUs and ONE of "
     "your Level 3 BDUs - for example 1 Inspector, 3 Sergeants and 21 Constables is entered as 1, 3 and 21. You only "
     "enter this once. Then, on the Public Order / Public Safety lines of each tab, enter the NUMBER of units in "
     "'Total Officers required' and the hours PER OFFICER in Opportunity Cost and Chargeable Hours. Officers are "
     "calculated as number of units x officers per unit, so both parts must be completed. Mutual aid PSUs / BDUs: "
     "enter the number of units only - they are costed as a package per unit, so their hours cells are hatched."),
    ("Match Day only and Non-Match Day resources",
     "Resources marked (Match Day) or (Match Day Only) are completed in the Match Day columns only. Resources marked "
     "(Non-Match Day) are completed in the Match Day -2, Match Day -1 and Match Day +1 columns only. Location-based "
     "public order lines (In Stadium, Stadium Vicinity, Town Centre) are Match Day only. The columns that do not apply "
     "are hatched."),
    ("Locked cells", "Grey hatched cells cannot be completed: Chargeable Hours for Force Supplied Inspectors; "
                     "Chargeable Hours for all In Stadium lines (In Stadium is costed on Opportunity Cost, which is "
                     "open for every rank and origin); and Opportunity Cost for all other Mutual Aid lines (only "
                     "Chargeable Hours are costed for mutual aid, including Mutual Aid Inspectors). On Additional "
                     "Resources lines the same rules apply automatically once you choose the origin and rank."),
    ("Missing figures", "Once any white cell for a day on a line is filled, the other white cells for that day turn "
                        "red until they are completed (enter 0 if none), so the line can be counted and costed."),
    ("Blank or zero",
     "Leave a line blank if you do not need that resource. If you need officers but no chargeable (extra) hours, "
     "enter 0 - do not leave it blank - so we know it has not been missed."),
    ("Hours", "Opportunity Cost and Chargeable Hours are hours PER OFFICER for that day, not totals for the team "
              "(e.g. 20 officers each working 10 hours with 2 extra hours: 20, 10, 2)."),
    ("Mutual aid", "Mutual Aid Requested lines are the resources you need from other forces. Chargeable Hours are "
                   "costed for mutual aid, so Opportunity Cost is hatched - except In Stadium, where Opportunity Cost "
                   "is completed and Chargeable Hours is hatched."),
    ("Ranks and roles", "Each line is one rank. Where a resource is a role or skill (e.g. Bronze Commander, CBRN "
                        "Search), use the line provided for it - the rank is already set."),
    ("Additional Resources", "Use these lines for anything not listed: describe the resource and choose the origin "
                             "and rank from the drop-down lists."),
    ("Risk levels", "Low, Medium, High and Super High are the assumed risk of a fixture or tournament day. Complete "
                    "every level, even if your current planning assumption is a single level."),
    ("Notes", "If you need to explain an assumption, add it in the Notes column (or contact the team) - do not type "
              "notes in the number cells."),
    ("Handling", "This form and your return are OFFICIAL. Data will be shared with the NPoCC EURO 2028 Police "
                 "Planning Team and partners involved in tournament planning."),
]
FIELDS = [
    ("Overlay", "Whether the resource is an overlay (e.g. Armed Response Overlay).", "Pre-filled"),
    ("Deployment Location", "Where the resource is deployed: In Stadium, Stadium Vicinity, Town Centre / Any other "
                            "location; Wider Community or Fan Zone on the Wider Tournament tab.", "Pre-filled"),
    ("Resource", "The resource or role required.", "Pre-filled (type it only on Additional Resources lines)"),
    ("Resource Origin", "Force Supplied = your own officers. Mutual Aid Requested = officers you need from other "
                        "forces.", "Pre-filled (choose on Additional Resources lines)"),
    ("Rank", "The rank of the officers on that line (Inspector, Sergeant, Constable ...). On PSU lines: the unit "
             "type (Level 2 PSU / Level 3 BDU).", "Pre-filled (choose on Additional Resources lines)"),
    ("Total Officers required", "Number of officers needed that day. On PSU / BDU lines: the NUMBER OF UNITS.",
     "ESSENTIAL - whole number"),
    ("Opportunity Cost", "Normal rostered (tour of duty) hours per officer for that day - the time officers are "
                         "taken away from their usual duties. Any hours that are not chargeable go here.",
     "ESSENTIAL - hours per officer; 0 if none (locked for Mutual Aid, except In Stadium)"),
    ("Chargeable Hours", "Extra (overtime) hours per officer for that day caused by EURO 2028: planning, the event "
                         "itself or follow-up work (e.g. post-event investigations); overtime for match day resources; "
                         "and, for Mutual Aid officers, all hours worked including travel and briefing time.",
     "ESSENTIAL - hours per officer; 0 if none (locked for Force Supplied Inspectors and In Stadium)"),
    ("Match Day -2 / -1 / Match Day / +1", "Two days before, the day before, the day of and the day after the "
                                           "fixture.", "Match Day tab"),
    ("Low / Medium / High / Super High", "Risk level of the fixture or tournament day.", "Complete every level"),
    ("PSU Configurations tab", "Officers of each rank in ONE Level 2 PSU / Level 3 BDU (e.g. 1 / 3 / 21).",
     "ESSENTIAL if you request any force supplied PSUs / BDUs"),
]
CHECKLIST = [
    "Every risk level (Low, Medium, High, Super High) completed.",
    "Your details completed at the top of this tab.",
    "PSU Configurations tab completed (Status shows OK) for every PSU / BDU type you have requested.",
    "No red cells remain - 0 entered where there are no hours.",
    "Nothing typed in hatched cells; no rows, columns or tabs added, removed or renamed.",
    "Additional Resources lines have a description, origin and rank.",
    "File saved as your force name and sent by the deadline.",
]


TABS = {False: "Complete Your details (above), the PSU Configurations tab if you need any PSUs / BDUs, then the "
               "Match Day Resource and Wider Tournament Resource tabs.",
        True: "Complete Your details (above), the PSU Configurations tab if you need any PSUs / BDUs, then the "
              "Match Day Resource, Wider Tournament Resource and Pan London tabs."}
DETAILS = [("Force", "Return_Force", "Your force name"), ("Completed by", "Return_CompletedBy", "Name and role"),
           ("Contact email", "Return_Email", ""), ("Contact phone", "Return_Phone", ""),
           ("Date completed", "Return_Date", "dd/mm/yyyy"),
           ("Version", "Return_Version", "1 for your first return; 2, 3 ... if you send an update")]
TEMPLATE_VERSION = "3.0"
# original layout (PSU / Serial configurations at the top of each tab, no PSU tab)
ORIG_TABS = {False: "Complete Your details (above), then the Match Day Resource and Wider Tournament Resource tabs.",
             True: "Complete Your details (above), then the Match Day Resource, Wider Tournament Resource and Pan "
                   "London tabs."}
ORIG_PSU_NOTE = (
    "PSU / Serial Configurations (top of each tab)",
    "Enter how many officers of each rank make up ONE unit - for example a Level 2 PSU of 1 Inspector, 3 Sergeants "
    "and 21 Constables is entered as 1, 3 and 21 - with the hours each officer works (Opportunity Cost and "
    "Chargeable Hours). Then, in the Public Order / Public Safety section, enter the NUMBER of PSUs or BDUs required. "
    "Officers are calculated as number of units x officers per unit, so both parts must be completed. On the PSU / "
    "BDU number lines only the number of units is needed, so the hours cells there are hatched. Mutual aid PSUs / "
    "BDUs are costed as a package per unit.")
ORIG_PSU_FIELD = ("PSU / Serial Configurations", "Officers of each rank in ONE PSU / BDU (e.g. 1 / 3 / 21), with "
                  "hours per officer.", "ESSENTIAL if you request any force supplied PSUs / BDUs")
ORIG_PSU_CHECK = "PSU / Serial Configurations completed for every PSU / BDU type you have requested."
HATCH_KEY = ("lightDown", "BFBFBF", "F2F2F2")
RETURN_CELLS = {}
PAN_LONDON = ("Pan London tab", "Complete in the same way as the Wider Tournament Resource tab - Number required, "
              "Opportunity Cost and Chargeable Hours at each risk level - for the London-wide resources supporting "
              "the fixtures at Wembley Stadium and Tottenham Hotspur Stadium.")


def build(out=OUT, met=False, psu_tab=True, version=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Guidance"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 70
    ws.column_dimensions["D"].width = 42
    r = 1

    def fill_row(row, colour):
        for c in range(2, 5):
            ws.cell(row, c).fill = PatternFill("solid", fgColor=colour)

    ws.merge_cells("B1:D1")
    ws["B1"] = "EURO 2028 Resource Data Collection - Instructions and Guidance"
    ws["B1"].font = Font(name=FONT, size=16, bold=True, color="FFFFFF")
    ws["B1"].alignment = Alignment(vertical="center")
    fill_row(1, NAVY)
    ws.row_dimensions[1].height = 34
    ws["B2"] = f"Template version {version or TEMPLATE_VERSION}"
    ws["B2"].font = Font(name=FONT, size=9, italic=True, color="808080")
    ws["D2"] = "OFFICIAL"
    ws["D2"].font = Font(name=FONT, size=11, bold=True, color=RED)
    ws["D2"].alignment = Alignment(horizontal="right")
    r = 3

    def heading(text):
        nonlocal r
        r += 1
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c = ws.cell(r, 2, text)
        c.font = Font(name=FONT, size=12, bold=True)
        fill_row(r, YELLOW)
        r += 1

    def text(t, bold=False, color="000000", height=None):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c = ws.cell(r, 2, t)
        c.font = Font(name=FONT, size=11, bold=bold, color=color)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = height or max(16, 15 * (len(t) // 150 + 1))
        r += 1

    heading("Your details (please complete):")
    RETURN_CELLS.clear()
    for label, name, hint in DETAILS:
        a = ws.cell(r, 2, label)
        a.font = Font(name=FONT, size=11, bold=True)
        a.fill = PatternFill("solid", fgColor="DDEBF7")
        a.border = BOX
        b = ws.cell(r, 3)
        b.fill = PatternFill("solid", fgColor="FFF2CC")
        b.border = BOX
        b.font = Font(name=FONT, size=11)
        b.protection = Protection(locked=False)
        if name == "Return_Date":
            b.number_format = "dd/mm/yyyy"
        if hint:
            h = ws.cell(r, 4, hint)
            h.font = Font(name=FONT, size=9, italic=True, color="808080")
        RETURN_CELLS[name] = f"$C${r}"
        ws.row_dimensions[r].height = 18
        r += 1
    heading("Overview:")
    for t in OVERVIEW:
        text(t)
    heading("Instructions for forces:")
    tabs = TABS if psu_tab else ORIG_TABS
    notes = NOTES if psu_tab else [ORIG_PSU_NOTE] + NOTES[1:]
    fields = FIELDS if psu_tab else FIELDS[:-1] + [ORIG_PSU_FIELD]
    checklist = CHECKLIST if psu_tab else [ORIG_PSU_CHECK if t.startswith("PSU Configurations tab") else t
                                           for t in CHECKLIST]
    for i, t in enumerate([x.replace("%TABS%", tabs[met]) for x in INSTRUCTIONS], 1):
        text(f"{i}. {t}")
    text(DEADLINE, bold=True, color=RED)
    heading("Important notes and guidance:")
    for title, t in notes[:1] + ([PAN_LONDON] if met else []) + notes[1:]:
        c = ws.cell(r, 2, title)
        c.font = Font(name=FONT, size=11, bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c = ws.cell(r, 3, t)
        c.font = Font(name=FONT, size=11)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = max(16, 15 * (len(t) // 105 + 1))
        r += 1
    heading("Column definitions:")
    for j, h in enumerate(["Field", "Definition", "What to enter"], 2):
        c = ws.cell(r, j, h)
        c.font = Font(name=FONT, size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.border = BOX
    r += 1
    for f, d, w in fields:
        for j, v in enumerate([f, d, w], 2):
            c = ws.cell(r, j, v)
            c.font = Font(name=FONT, size=10.5, bold=(j == 2 or "ESSENTIAL" in v and j == 4),
                          color=RED if (j == 4 and "ESSENTIAL" in v) else "000000")
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BOX
            c.fill = PatternFill("solid", fgColor=GREY)
        ws.row_dimensions[r].height = max(16, 15 * max(len(d) // 70 + 1, len(w) // 38 + 1, len(f) // 34 + 1))
        r += 1
    heading("Colour key:")
    for label, colour, pattern in (("Type here", "FFFFFF", None), ("Your details - type here", "FFF2CC", None),
                                   ("Not required - locked", HATCH_KEY[2], HATCH_KEY[0]),
                                   ("Missing figures - please complete", "FFC7CE", None),
                                   ("Section heading - no entry", NAVY, None)):
        c = ws.cell(r, 2)
        c.fill = PatternFill(patternType=pattern or "solid", fgColor=HATCH_KEY[1] if pattern else colour,
                             bgColor=colour if pattern else None) if pattern else PatternFill("solid", fgColor=colour)
        c.border = BOX
        ws.cell(r, 3, label).font = Font(name=FONT, size=11)
        r += 1
    heading("Before you submit - checklist:")
    for t in checklist:
        text("[  ]  " + t)
    heading("Contacts:")
    text("NPoCC EURO 2028 Police Planning Team - [NAME / EMAIL / PHONE - TBC]", color=RED)
    ws.oddHeader.center.text = ws.oddFooter.center.text = "OFFICIAL"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    os.makedirs(os.path.dirname(out), exist_ok=True)
    wb.save(out)
    return out


if __name__ == "__main__":
    print(build(OUT))
    print(build(OUT.replace(".xlsx", "_MPS_Pan_London.xlsx"), met=True))
