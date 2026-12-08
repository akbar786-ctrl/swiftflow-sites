"""Word guide: building the EURO 2028 Power BI dashboard from the final collection template (Option 3)."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from queries import DAX, QUERIES

NAVY = RGBColor(0x1F, 0x38, 0x64)


def build(path):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Arial", Pt(10)
    for n in ("Heading 1", "Heading 2"):
        doc.styles[n].font.name, doc.styles[n].font.color.rgb = "Arial", NAVY
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(1.8)
    for p in (sec.header.paragraphs[0], sec.footer.paragraphs[0]):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("OFFICIAL")
        r.bold, r.font.color.rgb = True, RGBColor(0x1F, 0x4E, 0x9A)

    def h1(t):
        doc.add_heading(t, level=1)

    def h2(t):
        doc.add_heading(t, level=2)

    def para(t, bold=False, italic=False):
        p = doc.add_paragraph()
        r = p.add_run(t)
        r.bold, r.italic = bold, italic

    def steps(items):
        for i, t in enumerate(items, 1):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.7)
            p.paragraph_format.first_line_indent = Cm(-0.7)
            p.add_run(f"{i}.  ").bold = True
            p.add_run(t)

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    def code(t):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        r = p.add_run(t)
        r.font.name, r.font.size = "Consolas", Pt(8)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:fill"), "F2F2F2")
        p._p.get_or_add_pPr().append(shd)

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("EURO 2028 Resourcing Dashboard\nPower BI build guide (Option 3: Power BI reads the forces' forms)")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(16), NAVY
    para("Built for the final collection template (December 2026). Work through the parts in order. Times are "
         "approximate.", italic=True)

    h1("How it works (read once)")
    bullets([
        "Forces fill in the normal template and send it back. You save every return, unchanged, in ONE folder, named "
        "after the force (e.g. 'Devon and Cornwall Police.xlsx'). The file name becomes the force name.",
        "Power BI opens every file in that folder and reads the Match Day, Wider Tournament and Pan London tabs.",
        "It works out what each line is from the labels on the sheet itself (Resource Origin, Deployment Location, "
        "Resource, Rank) and what each column is from its position (risk level, day, officers / opportunity / "
        "chargeable). So there is no hidden master sheet and nothing in the template for forces to break.",
        "It turns every form into one long master table: force x line x risk level x day, with officers, hours, PSU / "
        "BDU units and cost. All rates live in one small Reference file that you control.",
        "Public Order is costed per unit: the number of PSUs / BDUs = the Inspector figure on the PSU Commander / Level "
        "3 Inspector line; cost = units x the daily unit rate. Sergeant and Constable lines count officers but carry no "
        "separate cost. Everything else is costed per officer: officers x chargeable hours x hourly rate.",
        "Two cost figures are shown: Legacy (chargeable + units, the old workbook's basis) and Agreed (Legacy plus the "
        "opportunity cost of In Stadium lines). Choose one for headline figures later.",
    ])

    h1("Part A - Get set up (15 minutes)")
    steps([
        "Get the pack onto your work laptop: EURO_2028_Power_BI_Pack.zip (Returns folder with four dummy forces, "
        "EURO_2028_Reference.xlsx, EXPECTED_results.xlsx, EURO_2028_PowerQuery_and_DAX.txt and this guide). If files "
        "cannot be transferred, the queries are also printed at the end of this guide to type in.",
        "Create C:\\EURO2028\\ and unzip the pack into it, so you have C:\\EURO2028\\Returns\\ (four 'Sample Force' "
        "files) and C:\\EURO2028\\EURO_2028_Reference.xlsx. Keep the Reference file OUTSIDE the Returns folder - every "
        "file in Returns is treated as a force.",
        "Install / open Power BI Desktop (Microsoft Store or Company Portal) and sign in with your work account.",
        "File > Options and settings > Options > Current file > Data load: untick 'Auto date/time'. (Keeps the model "
        "small; we build our own date table.)",
    ])

    h1("Part B - The Reference file (10 minutes)")
    para("Open C:\\EURO2028\\EURO_2028_Reference.xlsx. Each tab holds one Excel table that Power BI reads by name. Only "
         "change the yellow cells; never rename the tables or column headings.")
    bullets([
        "Rates (tblRates): hourly rate by Supplied by (Force supplied / Mutual aid) and Rank - June 2028 values from "
        "the old costing workbook. Force supplied Inspector and above are 0, as in the old workbook.",
        "Unit rates (tblUnitRates): daily cost per PSU / BDU for Force supplied and Mutual aid. ONLY the mutual aid PSU "
        "figure (GBP 35,716.16) comes from the old workbook - the other three are placeholders until agreed.",
        "WT days (tblWTDays): days at each risk level in the tournament (7 / 11 / 11 / 3) - used to turn a typical "
        "Wider Tournament day into a tournament total.",
        "Fixtures (tblFixtures): one row per fixture per force - Fixture, Date, Risk, Force, Venue. Force must match the "
        "return's file name exactly. Venue: leave blank, or Wembley / Tottenham when a force has a tab per venue. The "
        "rows there now are DUMMY fixtures for testing.",
    ])

    h1("Part C - Create the queries in Power BI (45-60 minutes)")
    para("Every query is in EURO_2028_PowerQuery_and_DAX.txt (and at the end of this guide), numbered 01-19. Create "
         "them in number order.", bold=True)
    steps([
        "Home > Transform data. The Power Query Editor opens.",
        "Query 01 and 02 (the two paths): Home > Manage Parameters > New. Name: ReturnsFolder, Type: Text, Current "
        "value: C:\\EURO2028\\Returns\\ > OK. Again for ReferenceFile with C:\\EURO2028\\EURO_2028_Reference.xlsx. "
        "(Or create them as Blank Queries by pasting queries 01 and 02.)",
        "For each of queries 03 to 19: Home > New Source > Blank Query. Then Home > Advanced Editor, delete everything, "
        "paste (or type) the query text, Done.",
        "Rename it exactly as listed (right-hand pane > Query Settings > Name), e.g. fnReadTab. Names matter - the "
        "queries call each other by name.",
        "For queries marked 'function' or 'do not load' (03-11): right-click the query in the left pane > untick "
        "'Enable load'. They are working steps, not tables for the report.",
        "Earlier queries may show an error until the later ones exist - carry on to the end, then click each query once "
        "to refresh its preview.",
        "If a privacy prompt appears ('Information is required about data privacy'), choose Organizational for both "
        "sources > Save.",
        "Click 'Lines'. You should see one row per force / line / risk / day, with Origin, Location, Resource, Rank, "
        "Officers, Opportunity, Chargeable, Page (MD / WT / PL) and Force. If it is empty, check the ReturnsFolder path "
        "ends with a backslash.",
        "Click 'MD_Fact' and check a Public Order line: the PSU Commander (Inspector) row shows Units = the number of "
        "PSUs and a Unit cost; its Sergeant and Constable rows show officers and zero cost.",
        "Home > Close & Apply. Power BI loads MD_Fact, WT_Fact, Calendar_Fact, DataQuality and the four Dim tables.",
    ])

    h1("Part D - Build the model (15 minutes)")
    steps([
        "Model view (left bar, third icon). Drag to create these relationships (Many-to-one, single direction):",
    ])
    bullets([
        "MD_Fact[Force] -> DimForce[Force];  MD_Fact[Risk] -> DimRisk[Risk];  MD_Fact[Day] -> DimDay[Day]",
        "WT_Fact[Force] -> DimForce[Force];  WT_Fact[Risk] -> DimRisk[Risk]",
        "Calendar_Fact[Force] -> DimForce[Force];  Calendar_Fact[Risk] -> DimRisk[Risk];  "
        "Calendar_Fact[Day] -> DimDay[Day];  Calendar_Fact[Calendar date] -> DimDate[Date]",
    ])
    steps([
        "Sort orders: Table view > DimRisk > select Risk > Column tools > Sort by column > Risk order. Same for "
        "DimDay[Day] and DimDay[Day name] (sort by Day order).",
        "Measures table: Home > Enter data > name it 'Measures' > Load. Select it > New measure > paste ONE measure line "
        "from the DAX list > Enter. Repeat for every line.",
        "Format: select each cost measure > Measure tools > Format: Currency, GBP, 0 decimals. Officer / unit measures: "
        "Whole number with thousands separator.",
        "Hide the helper column 'Measures'[Column1] and hide the Line, Page and Tab columns from report view "
        "(right-click > Hide in report view) to keep the field list tidy.",
    ])

    h1("Part E - Prove it with the dummy data (15 minutes)")
    steps([
        "Report view > add a Card for each measure on the 'Cards' sheet of EXPECTED_results.xlsx (Forces Returned, MD "
        "Officer Deployments, MD PSU BDU Units, MD Cost (Legacy), MD Cost (Agreed), Calendar Cost (Legacy), WT Cost "
        "(Legacy), WT Cost (Agreed), Tournament Cost (Legacy)). Every value should match to the penny.",
        "Add a Table visual: DimForce[Force], DimRisk[Risk], MD Officer Deployments, MD PSU BDU Units, MD Unit Cost, MD "
        "Chargeable Cost, MD Cost (Legacy), MD Cost (Agreed). Compare with the 'Match Day by force & risk' sheet.",
        "If a number differs: check the Reference file has not been edited, the four Sample Force files are the only "
        "files in Returns, and query names are exact. Then check DataQuality.",
        "Do one manual check yourself: open 'Sample Force A.xlsx', pick one filled line, and work out officers x "
        "chargeable hours x rate on a calculator. It should match that line in MD_Fact.",
    ])

    h1("Part F - Build the report pages (1-2 hours)")
    h2("1. Overview")
    bullets(["Cards: Forces Returned, Tournament Cost (Legacy), Tournament Cost (Agreed), Issues to Chase.",
             "Stacked bar: Y = DimForce[Force]; X = Calendar Cost (Legacy) and WT Cost (Legacy).",
             "Column chart: X = DimRisk[Risk]; Y = MD Officer Deployments."])
    h2("2. Match Day (one fixture)")
    bullets(["Slicers: DimRisk[Risk] (single select), DimForce[Force], MD_Fact[Supplied by], MD_Fact[Location].",
             "Cards: MD Officer Deployments, MD PSUs, MD BDUs, MD Cost (Legacy), MD Mutual Aid Share.",
             "Clustered column: X = DimDay[Day name]; Y = MD Officer Deployments; Legend = MD_Fact[Supplied by].",
             "Matrix: rows MD_Fact[Resource] > MD_Fact[Rank]; columns DimRisk[Risk]; values MD Officer Deployments."])
    h2("3. Public Order (PSUs / BDUs)")
    bullets(["Filter the page: MD_Fact[Unit] is not blank.",
             "Matrix: rows DimForce[Force] > MD_Fact[Location]; columns MD_Fact[Unit]; values MD PSU BDU Units, "
             "MD Unit Cost; slicers DimRisk[Risk], DimDay[Day name], MD_Fact[Supplied by]."])
    h2("4. Fixture calendar")
    bullets(["Stacked column: X = DimDate[Date]; Y = Calendar Officers; Legend = DimForce[Force].",
             "Line chart: X = DimDate[Date]; Y = Calendar Cost (Legacy). Tooltip: Calendar_Fact[Fixtures]."])
    h2("5. Wider Tournament and Pan London")
    bullets(["Slicer: WT_Fact[Page] (WT / PL).  Cards: WT Officer Days, WT Cost (Legacy).",
             "Stacked bar: Y = DimForce[Force]; X = WT Cost (Legacy); Legend = DimRisk[Risk]."])
    h2("6. Data quality")
    bullets(["Table visual of DataQuality (Force, Tab, Line, Resource, Rank, Risk, Day, Issue). Empty = clean."])
    para("Save the file as C:\\EURO2028\\EURO_2028_Dashboard.pbix.", bold=True)

    h1("Part G - Go live with real returns")
    steps([
        "Agree the unit rates, costing basis and fixture list; update the Reference file (yellow cells).",
        "Send the template to forces as a protected file. Ask them to return it unchanged, named as the force.",
        "Make a SharePoint / Teams folder for returns (access limited to the team - returns are OFFICIAL). Save each "
        "return there as '<Force name>.xlsx'. If a force re-submits, replace the old file - do not keep both.",
        "Point Power BI at it: Transform data > Manage Parameters > ReturnsFolder. For a SharePoint folder, replace query "
        "09 'Returns' with the SharePoint version at the end of this guide (needs the site address).",
        "Home > Refresh. Check the Data quality page, chase forces, re-save their files, refresh again.",
        "Publish: Home > Publish > choose the team workspace. In the Power BI Service set up scheduled refresh "
        "(dataset > Settings > Scheduled refresh) and share the report only with the people who need it.",
    ])

    h1("Part H - Later: Fabric and the shared lakehouse")
    bullets([
        "When the workspace is approved, the same queries move into a Fabric Dataflow Gen2 (copy them across; they run "
        "unchanged) that writes MD_Fact, WT_Fact and Calendar_Fact as tables in the EURO 2028 lakehouse.",
        "Your report then reads those tables, and your colleague's national dashboard links to them with a OneLake "
        "shortcut - one copy of the figures, as set out in the one-pager.",
    ])

    h1("Troubleshooting")
    bullets([
        "'Reference table missing': the Reference file path is wrong or a table was renamed.",
        "A force is missing: the file is not .xlsx, is open (a ~$ lock file), or is outside the Returns folder.",
        "A force's numbers look wrong: they inserted or moved columns - columns are read by position. Ask for the return "
        "on a fresh template. (Inserted ROWS are fine: lines are read from their labels.)",
        "Sergeants / Constables show 0 for a PSU: the return was saved without calculating - open it in Excel, press "
        "Ctrl+Alt+F9, save, refresh.",
        "Fixture force not found (Data quality): the fixture's Force must equal the file name.",
    ])

    h1("To confirm before going live")
    bullets([
        "Unit rates: force supplied PSU / BDU and mutual aid BDU (placeholders at GBP 35,716.16).",
        "Headline basis: Legacy or Agreed.",
        "Hourly rates (old workbook, June 2028) still current; host-force overtime rates were marked 'to be updated'.",
        "Police staff lines, if added, need staff rates adding to the Rates table.",
    ])

    h1("Appendix 1 - SharePoint version of query 09 'Returns'")
    code('let\n    Files = SharePoint.Files("https://YOURTENANT.sharepoint.com/sites/YOURSITE", [ApiVersion = 15]),\n'
         '    InFolder = Table.SelectRows(Files, each Text.Contains([Folder Path], "/EURO2028 Returns/")\n'
         '        and Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),\n'
         '    Force = Table.AddColumn(InFolder, "Force", each Text.Trim(Text.BeforeDelimiter([Name], ".", '
         '{0, RelativePosition.FromEnd})), type text)\nin\n    Table.SelectColumns(Force, {"Force", "Name", "Content"})')

    h1("Appendix 2 - All queries (type exactly)")
    for n, name, kind, body in QUERIES:
        para(f"{n}  {name}   ({kind})", bold=True)
        code(body.strip())
    h1("Appendix 3 - DAX measures")
    code(DAX.strip())
    doc.save(path)
