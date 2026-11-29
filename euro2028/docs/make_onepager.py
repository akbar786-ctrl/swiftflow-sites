"""One-page note for management: first steps towards the EURO 2028 resourcing dashboard (Word)."""
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "EURO_2028_Dashboard_First_Steps_One_Pager.docx")
NAVY = RGBColor(0x1F, 0x38, 0x64)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:fill"), fill)
    tcPr.append(s)


def build(out=OUT):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Arial", Pt(9.5)
    st.paragraph_format.space_after = Pt(2)
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(1.2)
    sec.left_margin = sec.right_margin = Cm(1.6)
    for p_ in (sec.header.paragraphs[0], sec.footer.paragraphs[0]):
        p_.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_.add_run("OFFICIAL")
        r.bold, r.font.size, r.font.color.rgb = True, Pt(9), RGBColor(0x1F, 0x4E, 0x9A)

    def head(t):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        r = p.add_run(t)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(11), NAVY

    def para(t, bold_lead=None):
        p = doc.add_paragraph()
        if bold_lead:
            p.add_run(bold_lead).bold = True
        p.add_run(t)
        return p

    def bullets(items):
        for lead, t in items:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(1)
            if lead:
                p.add_run(lead).bold = True
            p.add_run(t)

    p = doc.add_paragraph()
    r = p.add_run("EURO 2028 Resourcing Dashboard – First Steps")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), NAVY
    p = doc.add_paragraph()
    r = p.add_run("NPoCC EURO 2028 Police Planning Team  |  Prepared by: [NAME]  |  Date: [DATE]  |  Version 0.1 (draft)")
    r.italic, r.font.size, r.font.color.rgb = True, Pt(8.5), RGBColor(0x59, 0x59, 0x59)

    head("Purpose")
    para("To set out how we will build the EURO 2028 resourcing and cost dashboard, and how it will work alongside the "
         "national resourcing dashboard (already largely complete, held in its own data lakehouse) so that the two "
         "share data rather than duplicate it.")

    head("Proposed approach")
    bullets([
        ("Our own lakehouse: ", "a EURO 2028 lakehouse in a dedicated workspace, owned by the EURO 2028 team. It holds "
                               "the force returns (collection template v3.0), the costing reference data and the "
                               "tables the dashboard reports from."),
        ("Share, don't copy: ", "each team keeps the master copy of the tables it owns. The other team reads them through "
                               "a link (in Microsoft Fabric, a OneLake 'shortcut'), so there is one version of each "
                               "figure and nothing to keep in sync."),
        ("Two-way: ", "we link to the EURO-related data in the national lakehouse; the national dashboard links to our "
                     "finished EURO 2028 tables (demand, officers and cost by force, date, risk level and resource)."),
        ("Common reference data: ", "both dashboards use the same force, rank, skill / resource and date lists, so "
                                   "figures line up and can be joined. Where a list already exists in the national "
                                   "lakehouse, we use it."),
        ("Layers: ", "raw returns as received → cleaned and checked → reporting tables. Only the reporting tables are "
                    "shared."),
    ])

    head("First steps")
    rows = [
        ("1", "Meet the national dashboard owner: confirm what EURO data the national lakehouse holds, what it needs from us, "
              "and which reference lists we can reuse.", "EURO team + national dashboard owner", "[wk 1]"),
        ("2", "Agree a short data agreement: shared tables, owners, column names and codes (force, rank, resource, "
              "date), refresh frequency and change control.", "Both teams", "[wk 2]"),
        ("3", "Request the Fabric workspace and lakehouse, licences / capacity and access groups; confirm OFFICIAL "
              "handling and any information-governance checks.", "EURO team / IT / Info Governance", "[wk 2–3]"),
        ("4", "Finalise the collection template (v3.0) and pilot it with one or two forces.", "EURO team", "[wk 3–4]"),
        ("5", "Build the load: returns saved to a set folder are picked up automatically into the lakehouse, with a "
              "data-quality check listing incomplete returns.", "EURO team", "[wk 4–6]"),
        ("6", "Build the costing tables (hourly rates, mutual aid PSU package, fixture risk calendar) and check them "
              "against the legacy costing workbook.", "EURO team", "[wk 5–7]"),
        ("7", "Set up the links both ways, build the dashboard and agree who can see what.", "Both teams",
         "[wk 7–8]"),
    ]
    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    for j, h in enumerate(["#", "Step", "Who", "When"]):
        c = t.rows[0].cells[j]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(9), RGBColor(0xFF, 0xFF, 0xFF)
        shade(c, "1F3864")
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = ""
            r = cells[j].paragraphs[0].add_run(v)
            r.font.size = Pt(8.5)
    t.autofit = False
    widths = [0.6, 11.6, 4.0, 1.6]
    grid = t._tbl.tblGrid
    for j, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths[j] * 567)))
    for row in t.rows:
        for j, w in enumerate(widths):
            row.cells[j].width = Cm(w)

    head("Decisions needed from management")
    bullets([
        (None, "Approval for a separate EURO 2028 workspace and lakehouse, and who owns it."),
        (None, "Agreement in principle to two-way sharing with the national dashboard."),
        (None, "Costing basis: hourly rates and inflation uplift; whether Opportunity Cost hours are costed or reported "
               "as hours; how In Stadium policing is costed."),
    ])

    head("Risks")
    bullets([
        ("Duplicate or conflicting figures ", "if both dashboards hold their own copy of EURO data – addressed by "
                                              "sharing links and one owner per table."),
        ("Template changes breaking the load ", "– addressed by fixed row IDs in the template and change control."),
        ("Incomplete returns ", "– addressed by in-form checks and a data-quality report before figures are used."),
    ])
    doc.save(out)
    return out


if __name__ == "__main__":
    print(build())
