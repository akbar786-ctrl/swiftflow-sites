"""Word guide: getting the EURO 2028 returns into Fabric (SharePoint -> Dataflow Gen2 -> Lakehouse -> Power BI)."""
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from queries_fabric import DAX, QUERIES, SQL_CHECK

NAVY = RGBColor(0x1F, 0x38, 0x64)
WS = "EURO 28 - Demand and Resourcing Dashboard - DEV"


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
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.first_line_indent = Cm(-0.8)
            p.paragraph_format.space_after = Pt(3)
            p.add_run(f"{i}.  ").bold = True
            # **bold** segments
            parts = t.split("**")
            for j, s in enumerate(parts):
                p.add_run(s).bold = bool(j % 2)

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

    def check(t):
        p = doc.add_paragraph()
        r = p.add_run("CHECK:  ")
        r.bold, r.font.color.rgb = True, RGBColor(0x00, 0x7A, 0x33)
        p.add_run(t)

    def table(rows, widths):
        tb = doc.add_table(rows=0, cols=len(rows[0]))
        tb.style = "Light Grid Accent 1"
        for i, row in enumerate(rows):
            cells = tb.add_row().cells
            for j, v in enumerate(row):
                cells[j].text = str(v)
                cells[j].width = Cm(widths[j])
                if i == 0:
                    cells[j].paragraphs[0].runs[0].bold = True
        doc.add_paragraph()

    # ------------------------------------------------------------------ title
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("EURO 2028 Resourcing Dashboard\nGetting the returns into Fabric and Power BI: click by click")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(16), NAVY
    para(f"Workspace: {WS}.  Template: final collection form (December 2026).  Work through the parts in order. "
         "Every part ends with a CHECK. Do not move on until the check passes.", italic=True)

    h1("What you will have at the end")
    code("Host forces' returns (.xlsx)\n"
         "      |   saved, unchanged, in ONE SharePoint folder\n"
         "      v\n"
         "Dataflow Gen2  DF_EURO28_Returns      reads every tab of every return\n"
         "      |\n"
         "      v\n"
         "Lakehouse      LH_EURO28              6 tables: returns_lines, returns_files, data_quality,\n"
         "      |                                          dim_force, dim_risk, dim_day\n"
         "      v\n"
         "Semantic model SM_EURO28              relationships + starter measures (Direct Lake)\n"
         "      |\n"
         "      v\n"
         "Report         EURO 28 Resourcing Dashboard (DEV)   - ready for you to shape\n"
         "\nLater: OneLake shortcut to the national resourcing lakehouse, joined on force name.")
    bullets([
        "Nothing is typed into a master sheet. The dataflow reads the forms themselves: the labels on each row (Resource "
        "Origin, Deployment Location, Resource, Rank) say what the line is; the column position says risk level, day and "
        "officers / opportunity hours / chargeable hours.",
        "Tabs are recognised by name. MD..., Match Day... = Match Day; WT..., Wider Tournament... = Wider Tournament; "
        "anything containing Pan London = Pan London. Whatever follows MD / WT is the venue, so the Met's 'MD Wembley' and "
        "'MD Tottenham' come through as two venues. Guidance and the hidden tabs are ignored.",
        "The force is worked out from the file name (e.g. 'GMP - EUROs 2028 return.xlsx' = Greater Manchester Police), "
        "using the short names in dim_force. If a force sends two files, the newest is used.",
        "Public Order is counted in units: the number of PSUs / BDUs is the figure on the Inspector line of the PSU "
        "Commander / Level 2 PSU / Level 3 Public Order block (3/9/63 = 3 PSUs). Costs are added in the next stage, once "
        "the unit rates are agreed.",
    ])

    h1("Time plan for tonight")
    table([["Part", "What", "Time"],
           ["1", "Dummy returns ready", "10 min (pack) / 45 min (by hand)"],
           ["2", "SharePoint folder + upload", "10 min"],
           ["3", "Create the lakehouse", "5 min"],
           ["4", "Dataflow Gen2: 9 queries + destinations", "60-90 min"],
           ["5", "Run and check the lakehouse tables", "15 min"],
           ["6", "Semantic model: relationships + measures", "30 min"],
           ["7", "Starter report (3 pages)", "45 min"],
           ["8", "Prepare for the presentation", "15 min"]], [1.2, 9.5, 5.5])
    para("Before you start, have: Excel; access to a SharePoint site (a Teams channel's Files tab is a SharePoint site) "
         "where you can create a folder; Contributor (or higher) role in the workspace; this guide open on a second screen "
         "or printed. The code you paste is in Appendix A and in the text file EURO28_Fabric_Queries.txt.", italic=True)

    # ------------------------------------------------------------------ part 1
    h1("Part 1 - Dummy returns (10-45 minutes)")
    para("You need test returns that look exactly like the real ones. Use option A if you can get the pack onto your "
         "work laptop; otherwise option B.")
    h2("Option A - use the six dummy returns in the pack")
    steps([
        "Unzip the pack. In the folder **Dummy returns** you have six files: Metropolitan Police Service.xlsx (tabs: "
        "Guidance, MD Wembley, WT Wembley, MD Tottenham, WT Tottenham, Pan London), GMP - EUROs 2028 return.xlsx, "
        "Merseyside Police.xlsx, Northumbria Police.xlsx, West Midlands Police.xlsx, South Wales Police.xlsx.",
        "Open each file once in Excel desktop, click **Enable Editing** if asked, then **File > Save** and close. "
        "(This makes Excel store the calculated values, exactly as a real return would.)",
        "Merseyside has one deliberate mistake (hours entered on a line with no officers) so you can show the data "
        "quality page working.",
    ])
    h2("Option B - make them yourself from the real templates")
    steps([
        "Make a folder on your desktop called **Dummy returns**.",
        "Open the Met template. **File > Save As** into that folder, name it **Metropolitan Police Service.xlsx**.",
        "On **MD Wembley**: in about 10 rows across different sections type officer numbers in the Officers column under "
        "Low, Medium, High and Super High for MD-2, MD-1, MD and MD+1, plus opportunity and chargeable hours where the "
        "cell is open (not hatched). Include at least one Force Supplied PSU Commander Inspector figure (e.g. 3) so the "
        "Sergeant and Constable lines fill themselves.",
        "Do the same, with different numbers, on **WT Wembley**, **MD Tottenham**, **WT Tottenham** and **Pan London** "
        "(about 5 rows each is enough). Save and close.",
        "Open the standard host-force template. Save As **Greater Manchester Police.xlsx**, fill about 10 rows on MD and "
        "5 on WT, save, close. Repeat for **Merseyside Police**, **Northumbria Police**, **West Midlands Police** and "
        "**South Wales Police**, changing the numbers each time.",
        "In one file, type hours on a line but leave its officers blank, so the data quality check has something to find.",
    ])
    check("You have 6 .xlsx files whose names contain the force name (or GMP / WMP / SWP / MPS), each opened and saved "
          "in Excel.")

    # ------------------------------------------------------------------ part 2
    h1("Part 2 - SharePoint folder (10 minutes)")
    para("This is where every real return will be saved too. The dataflow reads whatever is in this one folder.")
    steps([
        "Open the SharePoint site (or the Team) where the project's files will live. If you are in Teams: go to the "
        "channel, click **Files**, then **Open in SharePoint** (under the ... menu or the toolbar).",
        "In the left menu click **Documents**.",
        "Click **+ New > Folder**. Name it exactly **EURO2028 Returns** and click **Create**.",
        "Open the folder. Click **Upload > Files**, select **five** of the dummy returns (leave South Wales Police.xlsx "
        "out for now: you will add it live during the presentation) and click **Open**. Wait for the upload to finish.",
        "Copy the site address: look at the browser address bar. Copy only the part up to and including the site name, "
        "e.g. https://yourforce.sharepoint.com/sites/EURO2028Planning  (stop before /Shared Documents or /Forms). "
        "Paste it into Notepad - you need it in Part 4.",
        "Restrict the folder if needed: returns are OFFICIAL. Check who has access to the site (Settings cog > Site "
        "permissions).",
    ])
    para("No SharePoint site you can use tonight? Use your OneDrive: create the folder EURO2028 Returns in OneDrive, "
         "upload the files, and use your OneDrive address as the site address: https://yourforce-my.sharepoint.com/"
         "personal/firstname_surname_yourforce_pnn_police_uk (copy it from the address bar when OneDrive is open, up to "
         "the part after /personal/). Move to a team site before going live.", italic=True)
    check("The folder EURO2028 Returns shows five files, and the site address is in Notepad.")

    # ------------------------------------------------------------------ part 3
    h1("Part 3 - Create the lakehouse (5 minutes)")
    steps([
        "Go to **app.fabric.microsoft.com** and sign in.",
        f"In the left bar click **Workspaces** and open **{WS}**.",
        "Top left of the workspace, click **+ New item**.",
        "In the search box type **Lakehouse** and click the **Lakehouse** tile.",
        "Name: **LH_EURO28** (letters, numbers and underscores only - no spaces or hyphens). If you see a tick box "
        "called **Lakehouse schemas**, leave it as it is.",
        "Click **Create**. The lakehouse opens, with an empty **Tables** folder and an empty **Files** folder on the left.",
        "Go back to the workspace (click its name in the left bar). You will see LH_EURO28 and, under it, a "
        "**SQL analytics endpoint** with the same name. Fabric made that automatically - leave it.",
    ])
    check("LH_EURO28 is listed in the workspace.")

    # ------------------------------------------------------------------ part 4
    h1("Part 4 - Dataflow Gen2 (60-90 minutes)")
    para("The dataflow is Power Query in the browser. You will create 9 queries by pasting code, then tell 6 of them to "
         "write into the lakehouse. Names must be typed exactly as shown (lower case, underscores), because the queries "
         "refer to each other by name.")
    h2("4.1  Create the dataflow")
    steps([
        "In the workspace click **+ New item**, search **Dataflow Gen2**, click it.",
        "Name: **DF_EURO28_Returns**. If there is a tick box about Git integration / deployment pipelines, leave it "
        "ticked. Click **Create**.",
        "The Power Query editor opens: Queries list on the left, preview in the middle, Query settings on the right, "
        "and a **Data destination** box bottom right.",
    ])
    h2("4.2  Connect to SharePoint once (this saves your sign-in)")
    steps([
        "Click **Get data** (Home ribbon) > **More...**.",
        "In the search box type **SharePoint folder** and click it.",
        "Site URL: paste the address from Notepad.",
        "Connection: **Create new connection**. Authentication kind: **Organizational account**. Click **Sign in**, "
        "pick your work account.",
        "Click **Next**. You see a list of every file on the site. Click **Create** (or **Transform data**).",
        "A query called something like **Query** or **SharePoint folder** appears on the left. Leave it for now - "
        "in step 4.5 it becomes the Returns query.",
    ])
    h2("4.3  How to add each pasted query (you will do this 8 times)")
    steps([
        "Click **Get data** > **Blank query** (or Home > New source > Blank query).",
        "An **Advanced editor** window opens with a few lines of code. Select all of it (Ctrl+A) and delete it.",
        "Paste the query's code from Appendix A (copy from the first line after the heading to the last line). Click **OK**.",
        "On the right, under **Query settings > Properties > Name**, type the query's name exactly (or right-click the "
        "query on the left > **Rename**). Press Enter.",
        "For the two functions (fnTabInfo, fnReadTab) Power Query shows a box asking you to enter parameters and an "
        "**Invoke** button. Do NOT click Invoke. Just carry on.",
        "If you get it wrong: right-click the query > **Advanced editor**, fix it, **OK**.",
    ])
    h2("4.4  Create the queries in this order")
    table([["#", "Name (exact)", "What it is"],
           ["1", "dim_force", "The 6 host forces, their short names and how many data tabs each should have"],
           ["2", "fnTabInfo", "Function: works out Match Day / WT / Pan London and venue from a tab name"],
           ["3", "fnReadTab", "Function: reads one tab into rows"],
           ["4", "Returns", "The files in the SharePoint folder (made from the step 4.2 query - see 4.5)"],
           ["5", "returns_lines", "THE main table: every figure on every tab of every return"],
           ["6", "returns_files", "One row per file: force, tabs found, lines, used or not"],
           ["7", "data_quality", "Things to chase"],
           ["8", "dim_risk", "Low / Medium / High / Super High in order"],
           ["9", "dim_day", "MD-2 / MD-1 / MD / MD+1 / WT in order"]], [0.8, 3.4, 12])
    para("Create 1, 2 and 3 now with step 4.3, then do 4.5 before creating 5 to 9.", bold=True)
    h2("4.5  Turn the SharePoint query into 'Returns'")
    steps([
        "Right-click the query created in 4.2 > **Rename** > type **Returns**.",
        "Right-click it again > **Advanced editor**. Delete everything and paste query 4 (Returns) from Appendix A.",
        "Edit the two lines near the top: replace https://YOURTENANT.sharepoint.com/sites/YOURSITE with your site "
        "address from Notepad (keep the quote marks), and keep \"EURO2028 Returns\" unless you named the folder "
        "differently. Click **OK**.",
        "If a yellow bar says credentials are needed, click **Configure connection** and choose the connection you "
        "made in 4.2.",
    ])
    check("Returns shows 5 rows: one per uploaded file, a force column with the full force name (GMP file = Greater "
          "Manchester Police), matched_host_force = TRUE and used = TRUE. If it shows 0 rows, the site address or folder "
          "name is wrong.")
    para("Now create queries 5 to 9 with step 4.3.")
    check("Click returns_lines. After a few seconds you see rows with force, venue, tab, page, resource, rank, risk, "
          "day, officers ... The Met rows show venue Wembley, Tottenham and Pan London. Click returns_files: 5 rows, "
          "data_tab_count 5 for the Met, 2 for the others. Click data_quality: 'No return received yet' for South Wales "
          "and 'Hours entered but no officers' for Merseyside (if you used the pack).")
    h2("4.6  Switch off staging")
    steps([
        "Right-click each query in turn and look at **Enable staging**. If it has a tick, click it to remove the tick. "
        "Do this for all 9 (for some it is already off or greyed out - that is fine).",
        "Why: staging copies data to a hidden area first. You do not need it, and it slows the run down.",
    ])
    h2("4.7  Point six queries at the lakehouse")
    para("Do this for returns_lines, returns_files, data_quality, dim_force, dim_risk and dim_day. NOT for Returns, "
         "fnTabInfo or fnReadTab.")
    steps([
        "Click the query on the left (e.g. returns_lines).",
        "Bottom right, in **Data destination**, click **+** (or Home ribbon > **Add data destination**) > **Lakehouse**.",
        "Connection: it should pick your account automatically. Click **Next**.",
        "Choose **New table**. In the tree, open the workspace and click **LH_EURO28**.",
        "Table name: leave it as the query name (e.g. returns_lines). Click **Next**.",
        "Leave **Use automatic settings** switched ON (this replaces the table on every run). Click **Save settings**.",
        "A small lakehouse icon now shows next to the query and the destination box names LH_EURO28. Repeat for the "
        "other five.",
    ])
    h2("4.8  Save and run")
    steps([
        "Bottom right click **Save, run & close** (in some versions: **Publish**, or Home > **Save** then **Run**).",
        "You are back in the workspace. The dataflow shows a spinning icon. Wait (first run: 2-10 minutes).",
        "If it fails: hover the dataflow > **...** > **Recent runs** (or Refresh history) > click the failed run to see "
        "which query failed and why. See Troubleshooting at the end.",
    ])
    check("The dataflow's last run shows Succeeded.")

    # ------------------------------------------------------------------ part 5
    h1("Part 5 - Check the tables in the lakehouse (15 minutes)")
    steps([
        "Open **LH_EURO28**. Under **Tables** you should see 6 tables. If not, click **...** next to Tables > **Refresh**.",
        "Click **returns_lines**: a preview of the rows appears.",
        "Top right, click the drop-down that says **Lakehouse** and choose **SQL analytics endpoint**.",
        "Click **New SQL query** (ribbon). Paste the check below and click **Run**.",
    ])
    code(SQL_CHECK)
    steps([
        "Compare with the sheet **SQL check** in EXPECTED_results.xlsx (pack users). Every force / page should match "
        "exactly (South Wales will be missing until you upload it). If you made your own dummies, check one force by "
        "adding up a few cells in Excel.",
        "Switch back to **Lakehouse** with the same drop-down.",
    ])
    check("Figures match. This is the moment the data is officially 'in'.")

    # ------------------------------------------------------------------ part 6
    h1("Part 6 - Semantic model (30 minutes)")
    h2("6.1  Create it")
    steps([
        "In LH_EURO28, on the Home ribbon click **New semantic model**.",
        "Name: **SM_EURO28**. Workspace: leave as is.",
        "Tick all 6 tables: returns_lines, returns_files, data_quality, dim_force, dim_risk, dim_day. Click **Confirm**.",
        "The model opens in the browser (Model view: one box per table). This is a Direct Lake model: it reads the "
        "lakehouse tables directly, so every dataflow run updates it.",
        "If it does not open: workspace > SM_EURO28 > **Open data model** (or Open semantic model).",
    ])
    h2("6.2  Relationships (drag one column onto another)")
    table([["Drag from (many side)", "Drop onto (one side)"],
           ["returns_lines  force", "dim_force  force"],
           ["returns_lines  risk", "dim_risk  risk"],
           ["returns_lines  day", "dim_day  day"],
           ["returns_files  force", "dim_force  force"],
           ["data_quality  force", "dim_force  force"]], [8, 8])
    steps([
        "Drag the column from the first table and drop it on the column in the second.",
        "In the **New relationship** box check: Cardinality **Many to one (*:1)**, Cross-filter direction **Single**, "
        "**Make this relationship active** ticked. Click **Save** (or OK).",
        "Repeat for all five. If the box says 'many to many', you dropped it the wrong way round or on the wrong column: "
        "cancel and redo.",
    ])
    h2("6.3  Sort orders (so Low > Super High and MD-2 > MD+1 sort properly)")
    steps([
        "In the **Data** pane on the right, expand **dim_risk** and click the **risk** column.",
        "In **Properties** > **Advanced** > **Sort by column**, choose **risk_order**.",
        "Expand **dim_day**, click **day**, Sort by column **day_order**.",
        "Expand **dim_force**, click **force**, Sort by column **sort_order**.",
        "Right-click risk_order, day_order, sort_order and aliases > **Hide in report view**.",
    ])
    h2("6.4  Starter measures")
    steps([
        "In the Data pane click the **returns_lines** table name (so the measures live there).",
        "Home ribbon > **New measure**. The formula bar opens at the top.",
        "Replace the text with the first line below (whole line, e.g. Officers = SUM ( returns_lines[officers] )) and "
        "press **Enter**.",
        "With the new measure selected, in Properties set **Format** as shown in the right-hand column.",
        "Repeat for every measure in the list.",
    ])
    for name, expr, fmt in DAX:
        code(f"{name} = {expr}        [{fmt}]")
    para("Important: do not add up all four risk levels or all four days - they are alternative scenarios. Always "
         "filter one risk level (and usually one day), or put risk / day on the columns of a matrix.", bold=True)
    check("Model view shows the five relationship lines; 12 measures appear under returns_lines.")

    # ------------------------------------------------------------------ part 7
    h1("Part 7 - Starter report (45 minutes)")
    steps([
        "With SM_EURO28 open, click **New report** (Home ribbon; or workspace > SM_EURO28 > ... > **Create report** > "
        "**Start from scratch**).",
        "A blank report opens with Visualizations and Data panes on the right.",
        "**File > Save**, name **EURO 28 Resourcing Dashboard (DEV)**, click Save. Save again after each page.",
    ])
    h2("Page 1 - Returns")
    steps([
        "Rename the page tab at the bottom to **Returns** (double-click it).",
        "Card: click an empty area, Visualizations > **Card**, drag measure **Forces Returned** into Fields. Add a second "
        "card with **Host Forces**, a third with **Issues to Chase**.",
        "Table: Visualizations > **Table**. Drag from returns_files: force, file_name, file_modified, data_tabs, lines, "
        "officers, used.",
        "Second table: from data_quality: severity, force, tab, resource, rank, risk, day, issue.",
    ])
    check("Forces Returned = 5, Host Forces = 6, Issues to Chase = 2 (South Wales outstanding + the Merseyside mistake).")
    h2("Page 2 - Match Day")
    steps([
        "Click **+** at the bottom for a new page, rename it **Match Day**.",
        "Slicer: Visualizations > **Slicer**, field dim_risk[risk]. In Format > Slicer settings > Selection, switch on "
        "**Single select**. Choose **High**.",
        "Slicer: dim_day[day], single select, choose **MD**.",
        "Slicer: returns_lines[page] - select MD only (or use the Filters pane: drag page into 'Filters on this page' "
        "and tick MD).",
        "Cards: **MD Officers**, **PSUs**, **BDUs**, **Mutual Aid %**.",
        "Matrix: Visualizations > **Matrix**. Rows: dim_force[force], then returns_lines[venue]. Columns: "
        "returns_lines[supplied_by]. Values: **Officers**.",
        "Bar chart: Visualizations > **Clustered bar chart**. Y-axis returns_lines[resource], X-axis **Officers**. "
        "Sort by Officers descending (... on the visual > Sort axis).",
    ])
    check("With High + MD selected the MD Officers card matches 'MD Officers - High risk, Match Day only' in "
          "EXPECTED_results.xlsx minus South Wales (see the 'MD High by venue' sheet for each force).")
    h2("Page 3 - Wider Tournament")
    steps([
        "New page **Wider Tournament**. Filters pane: returns_lines[page] = WT and PL.",
        "Matrix: Rows dim_force[force], returns_lines[venue]. Columns dim_risk[risk]. Values **WT Daily Officers**.",
        "Cards: **WT Daily Officers**, **PSUs** (with a risk slicer set to one level).",
    ])
    para("Leave styling for later; tonight's aim is to prove the pipeline end to end.", italic=True)

    # ------------------------------------------------------------------ part 8
    h1("Part 8 - Show it live, and what to say tomorrow")
    h2("The live demo (2 minutes)")
    steps([
        "Show the template (Met version: five tabs; others: MD and WT).",
        "Show the Returns page: 5 of 6 returned, South Wales flagged as outstanding.",
        "Upload South Wales Police.xlsx into the SharePoint folder.",
        "In the workspace hover DF_EURO28_Returns > click the **Refresh now** icon (circular arrow). Wait for it to finish.",
        "Refresh the report (top bar **Refresh** icon). Forces Returned = 6, the outstanding flag disappears, South "
        "Wales figures appear.",
    ])
    para("Practise once tonight. If the refresh is slow, run it before the meeting and show the before/after with "
         "screenshots instead.", italic=True)
    h2("Talking points")
    bullets([
        "Template finalised and tested; forces fill in the normal form - no extra sheet for them, nothing for them to break.",
        "Returns go into one SharePoint folder; Fabric reads every tab of every return automatically - Met's two "
        "venues and Pan London included.",
        "Everything lands in the project lakehouse (LH_EURO28) as clean tables, so it can be joined to the national "
        "resourcing lakehouse via a OneLake shortcut, keyed on force name.",
        "Data quality is built in: missing returns, missing tabs, impossible hours and unrecognised files are listed "
        "automatically.",
        "Public Order counted as PSUs / BDUs from the Inspector line (3/9/63 = 3 PSUs), ready to cost per unit.",
        "Next: agree unit rates (force supplied PSU and BDU, mutual aid BDU) and hourly rates; add costs and the "
        "fixture calendar; agree force-name keys with the national dashboard; schedule the refresh; then promote "
        "DEV > TEST > PROD with a deployment pipeline.",
    ])

    # ------------------------------------------------------------------ next / troubleshooting
    h1("After tonight (next stages, for reference)")
    bullets([
        "Costs: a small rates table (hourly rates by rank and supply, daily rate per PSU / BDU, WT days per risk level) "
        "loaded into the lakehouse, then cost measures. The logic from the earlier build kit carries straight over.",
        "Fixture calendar: a fixtures table (date, venue, risk) to place Match Day figures on real dates.",
        "Scheduled refresh: workspace > DF_EURO28_Returns > ... > Settings > Refresh > schedule (e.g. 07:00 daily).",
        "National dashboard link: in LH_EURO28 > Tables > ... > New shortcut > Microsoft OneLake > pick your colleague's "
        "lakehouse table. Needs read access to his lakehouse and an agreed force list.",
    ])
    h1("Troubleshooting")
    table([["Symptom", "Fix"],
           ["Returns has 0 rows", "Site address wrong (must end at the site name) or folder name differs from "
                                  "FolderName. Check spelling and spaces."],
           ["'Credentials are required'", "Click Configure connection > choose your SharePoint connection > "
                                          "Organizational account > Sign in."],
           ["force shows a file name, matched_host_force = FALSE", "The file name has no recognisable force name. "
            "Rename the file, or add the short name to aliases in dim_force (separate with ;)."],
           ["A tab is missing in returns_files", "Its name does not start with MD / Match Day / WT / Wider Tournament "
            "and does not contain Pan London. Rename the tab in the return."],
           ["Sergeant / Constable lines show 0", "The file was not saved in Excel after the figures went in (formulas "
            "without stored values). Open in Excel desktop, Save, upload again."],
           ["Destination error about a column type", "Open the query, check the last step sets a type for every column "
            "(the code does this; it happens only if the code was changed)."],
           ["Tables not visible in the lakehouse", "Tables > ... > Refresh. Then check the dataflow run succeeded."],
           ["Report not updating after a run", "SM_EURO28 > Settings > Direct Lake / refresh: make sure 'Keep your "
            "Direct Lake data up to date' is on, or click Refresh on the model."],
           ["'Expression.Error: ... column ... not found'", "A query name or column name was typed differently. Names "
            "are case-sensitive: returns_lines, not Returns_Lines."]], [5.5, 11])

    # ------------------------------------------------------------------ appendix
    h1("Appendix A - The 9 queries (paste exactly)")
    para("Each block = one query. The heading gives the name to type and whether it gets a lakehouse destination.",
         italic=True)
    for n, name, kind, body in QUERIES:
        h2(f"{n}.  {name}   ({kind})")
        code(body.strip())
    h1("Appendix B - SQL check")
    code(SQL_CHECK)
    h1("Appendix C - Measures")
    for name, expr, fmt in DAX:
        code(f"{name} = {expr}")
    doc.save(path)


def write_txt(path):
    parts = ["EURO 2028 - Fabric Dataflow Gen2 queries, SQL check and measures\nOFFICIAL\n"
             "Paste each block into Get data > Blank query > Advanced editor. Name the query exactly as shown.\n"]
    for n, name, kind, body in QUERIES:
        parts.append(f"\n===== {n}. {name}   ({kind}) " + "=" * 30 + "\n" + body.strip() + "\n")
    parts.append("\n===== SQL CHECK (SQL analytics endpoint > New SQL query) " + "=" * 20 + "\n" + SQL_CHECK + "\n")
    parts.append("\n===== MEASURES (returns_lines > New measure, one line each) " + "=" * 20 + "\n")
    parts += [f"{n} = {e}\n" for n, e, _ in DAX]
    open(path, "w").write("".join(parts))


if __name__ == "__main__":
    build(sys.argv[1])
    if len(sys.argv) > 2:
        write_txt(sys.argv[2])
