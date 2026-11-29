"""
EURO 2028 Resource Collection Template - version 3.0 (from the national team's V2 file).

Everything in finish_v2.py (colours, Super High, hatching rules, validation) plus:

  * PSU Configurations tab: officers of each rank in ONE Level 2 PSU / Level 3 BDU, entered once.
    Status per unit type, red cells when PSUs are requested but the configuration is incomplete.
  * Public Order lines: force supplied PSU / BDU lines take the NUMBER of units plus hours PER OFFICER
    (day / In Stadium rules apply); mutual aid PSU / BDU lines take the number of units only (package).
  * The old per-tab configuration rows are retired: hatched, locked and hidden, never deleted - so the
    layout (and every row position Power BI reads) is unchanged.
  * Hidden 'Resource ID' and 'Line type' columns on every data tab. IDs are permanent keys
    (<tab>-<row in v3.0>, e.g. MD-033); never renumber them.
  * Missing-figure check: once any cell of a day is filled, the other open cells of that day turn red.
  * Your details block on the Guidance tab and named ranges for Power BI:
    Return_Force, Return_CompletedBy, Return_Email, Return_Phone, Return_Date, Return_Version,
    Template_Version, PSU_Config, MD_Data, WT_Data (and PL_Data in the MPS version).
  * Sheets protected without a password (Review > Unprotect Sheet to edit the template).

Usage: python3 build_v3.py <Resource_Collection_Template_V2.xlsx> <out dir>
"""
import os
import re
import sys
import zipfile

import openpyxl
from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import finish_v2 as F  # noqa: E402
import make_guidance as G  # noqa: E402
from finish_v2 import N, L, col_idx, rects, inject  # noqa: E402

VERSION = G.TEMPLATE_VERSION
HATCH = ("lightDown", "FFBFBFBF", "FFF2F2F2")
F.HATCH = HATCH
PSU_SHEET = "PSU Configurations"
UNIT_TYPES = ["Level 2 PSU", "Level 3 BDU"]

SPECS = {
    "Match Day Resource": dict(F.SHEETS["Match Day Resource"], code="MD", cfg=(7, 31), fs_units=(33, 40),
                               ma_units=(41, 48), po_head=32, id_cols=(69, 70), rank_col=7),
    "Wider Tournament Resource": dict(F.SHEETS["Wider Tournament Resource"], code="WT", cfg=(5, 18),
                                      fs_units=(20, 23), ma_units=(29, 32), po_head=19, id_cols=(21, 22), rank_col=6),
    "Pan London": dict(F.SHEETS["Pan London"], code="PL", cfg=(5, 18), fs_units=(20, 21), ma_units=(22, 23),
                       po_head=19, id_cols=(20, 21), rank_col=5),
}
PO_TEXT = ("Public Order / Public Safety  -  PSU / BDU lines: enter the NUMBER OF UNITS in Total Officers required "
           "and the hours PER OFFICER (unit make-up is on the PSU Configurations tab; mutual aid units: number only)")


# ------------------------------------------------------------------ row rules
def classify(name, spec, ws, psu_tab=True):
    """row -> dict(res, origin, rank, loc, hatch, line_type). psu_tab=False keeps the original layout (configuration
    rows in use at the top of each tab; PSU / BDU number lines take the number of units only)."""
    grid = F.label_grid(ws, spec["labels"], spec["rows"][0], spec["rows"][1])
    out = {}
    c0, c1 = spec["cfg"]
    for r, (overlay, loc, res, origin, rank) in grid.items():
        if not res or rank == "Rank":
            continue
        if len({overlay, loc, res, origin, rank} - {""}) == 1:      # section heading row
            continue
        days = range(spec["days"])
        if psu_tab and c0 <= r <= c1:                                 # retired per-tab PSU configuration
            out[r] = dict(res=res, origin=origin, rank=rank, loc=loc, line_type="RETIRED_PSU_CONFIG",
                          hatch={(d, m) for d in days for m in range(3)})
            continue
        rl, ol = res.lower(), origin.lower()
        hatch = set()
        if spec["days"] == 4:
            nonmd = bool(re.search(r"non-? ?match ?day", rl))
            mdonly = (not nonmd) and ("(match day" in rl or (r <= 48 and loc in F.MD_LOCS))
            for d in days:
                if (mdonly and d != 2) or (nonmd and d == 2):
                    hatch |= {(d, m) for m in range(3)}
        unit = rank in UNIT_TYPES
        ma = ol.startswith("mutual aid")
        in_stadium = loc == "In Stadium"
        insp = rank in ("Inspector", "Detective Inspector")
        for d in days:
            if unit and (ma or not psu_tab):
                hatch |= {(d, 1), (d, 2)}                              # number of units only
            elif in_stadium:
                hatch.add((d, 2))
            elif ma:
                hatch.add((d, 1))
            elif insp:
                hatch.add((d, 2))
        lt = ("PSU_UNITS_MA" if ma else "PSU_UNITS_FORCE") if unit else \
            ("PSU_CONFIG" if spec["cfg"][0] <= r <= spec["cfg"][1] else "OFFICER")
        out[r] = dict(res=res, origin=origin, rank=rank, loc=loc, hatch=hatch, line_type=lt)
    return out


# ------------------------------------------------------------------ sheet helpers
def hide_cols(sheet, cols):
    cols_el = sheet.root.find(N + "cols")
    if cols_el is None:
        cols_el = etree.Element(N + "cols")
        sheet.insert(cols_el)
    for c in cols:
        hit = None
        for el in cols_el.findall(N + "col"):
            if int(el.get("min")) <= c <= int(el.get("max")):
                hit = el
                break
        if hit is None:
            new = etree.Element(N + "col", min=str(c), max=str(c), width="12", hidden="1", customWidth="1")
            later = [e for e in cols_el if int(e.get("min")) > c]
            (later[0].addprevious(new) if later else cols_el.append(new))
            continue
        lo, hi = int(hit.get("min")), int(hit.get("max"))
        parts = [(lo, c - 1), (c, c), (c + 1, hi)]
        prev = hit
        for a, b in parts:
            if a > b:
                continue
            el = etree.Element(N + "col", dict(hit.attrib))
            el.set("min", str(a))
            el.set("max", str(b))
            if a == c:
                el.set("hidden", "1")
            prev.addnext(el)
            prev = el
        cols_el.remove(hit)


def protect(sheet):
    for old in sheet.root.findall(N + "sheetProtection"):
        sheet.root.remove(old)
    sheet.insert(etree.Element(N + "sheetProtection", sheet="1", objects="1", scenarios="1", formatColumns="0",
                               formatRows="1", autoFilter="0"))


def merged_top_left(ws, r, c):
    for m in ws.merged_cells.ranges:
        if m.min_row <= r <= m.max_row and m.min_col <= c <= m.max_col:
            return m.min_row, m.min_col
    return r, c


def missing_rules(sheet, spec, dxf, first_prio):
    """3 rules (officers, opportunity, chargeable): a blank OPEN cell turns red once another cell of that day is
    filled. Locked (hatched / retired) cells are skipped through CELL("protect")."""
    c0, c1 = spec["c0"], spec["c1"]
    r0, r1 = spec["rows"][0], spec["add"][1]
    for m in range(3):
        cells = {(r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1) if (c - c0) % 3 == m}
        rr = rects(cells)
        fc, fr = col_idx(rr[0].split(":")[0])
        me = f"{L(fc)}{fr}"
        a, b, c = (f"{L(fc - m + k)}{fr}" for k in range(3))
        others = {0: f"{b}:{c}", 1: f"{a},{c}", 2: f"{a}:{b}"}[m]
        sheet.add_cf(" ".join(rr), f'AND(ISBLANK({me}),COUNT({others})>0,CELL("protect",{me})=0)', dxf["missing"],
                     first_prio + m)


def process_sheet(name, spec, ws, sheet, st, dxf, psu_tab=True):
    c0, c1, days = spec["c0"], spec["c1"], spec["days"]
    per_risk = days * 3
    rows = classify(name, spec, ws, psu_tab)
    hatch_fill = st.add_fill(*HATCH)
    tint_fill = {}

    def tint(kind, m):
        if (kind, m) not in tint_fill:
            tint_fill[(kind, m)] = st.add_fill("solid", (F.HIGH_T if kind == "H" else F.SH_T)[m])
        return tint_fill[(kind, m)]

    risk_of = lambda c: (c - c0) // per_risk  # noqa: E731
    pos_of = lambda c: (((c - c0) % per_risk) // 3, (c - c0) % 3)  # noqa: E731
    # 0. input cells must be empty: the V2 file has stray total formulas inside the Super High input cells
    #    (Match Day rows 33-48) - clear anything in the data area
    cleared = 0
    for r in range(spec["rows"][0], spec["add"][1] + 1):
        for c in range(c0, c1 + 1):
            el = sheet.cells.get(f"{L(c)}{r}")
            if el is not None and len(el):
                for ch in list(el):
                    el.remove(ch)
                el.attrib.pop("t", None)
                cleared += 1
    spec["_cleared"] = cleared
    # 1. High orange / Super High red (same as finish_v2)
    max_row = max(sheet.rows) if sheet.rows else 0
    color_cols = [c for c in range(c0, c1 + 1) if risk_of(c) in (2, 3)]
    if spec["tot"]:
        color_cols += [c for c in range(spec["tot"][0], spec["tot"][1] + 1) if (c - spec["tot"][0]) // 3 in (2, 3)]
    for r in range(spec["head_rows"][0] - 3, max_row + 1):
        for c in color_cols:
            el = sheet.cells.get(f"{L(c)}{r}")
            if el is None or el.get("s") is None:
                continue
            s = int(el.get("s"))
            info = st.fill_rgb(s)
            if not info or info[0] != "solid":
                continue
            kind = "H" if (risk_of(c) == 2 if c <= c1 else (c - spec["tot"][0]) // 3 == 2) else "S"
            if info[1] in F.PINK or (name != "Match Day Resource" and info[1] == "FFEBF1FA" and
                                     r not in spec["head_rows"]):
                m = F.PINK.get(info[1], (c - c0) % 3)
                el.set("s", str(st.variant(s, fill_id=tint(kind, m))))
            elif r in spec["head_rows"] and info[1] in F.HEAD3:
                el.set("s", str(st.variant(s, fill_id=st.add_fill("solid", F.HEAD3[info[1]]))))
    if name != "Match Day Resource":
        for c in range(c0, c1 + 1):
            el = sheet.cells.get(f"{L(c)}{spec['head_rows'][0]}")
            if el is not None and el.get("s"):
                info = st.fill_rgb(int(el.get("s")))
                if info and info[1] in F.HEAD3 and risk_of(c) in (0, 1):
                    el.set("s", str(st.variant(int(el.get("s")), fill_id=st.add_fill("solid", F.HEAD3[info[1]]))))
    # 2. hatch + lock / unlock
    hatched = set()
    for r, info in rows.items():
        for c in range(c0, c1 + 1):
            el = sheet.cell(r, c)
            s = int(el.get("s", 0))
            if pos_of(c) in info["hatch"]:
                el.set("s", str(st.variant(s, fill_id=hatch_fill, locked=True)))
                hatched.add((r, c))
            else:
                el.set("s", str(st.variant(s, locked=False)))
    # 3. Additional Resources: unlocked labels + data, rules follow origin / rank
    a0, a1 = spec["add"]
    lab_res, lab_origin, lab_rank = spec["labels"][2], spec["labels"][3], spec["labels"][4]
    add_open = {1: set(), 2: set()}
    for r in range(a0, a1 + 1):
        for c in [lab_res, lab_origin, lab_rank] + list(range(c0, c1 + 1)):
            el = sheet.cell(r, c)
            el.set("s", str(st.variant(int(el.get("s", 0)), locked=False)))
            if c >= c0 and pos_of(c)[1] in (1, 2):
                add_open[pos_of(c)[1]].add((r, c))
    o, k = L(lab_origin), L(lab_rank)
    opp, chg = rects(add_open[1]), rects(add_open[2])
    ra = col_idx(opp[0].split(":")[0])[1]
    ma_rule = f'LEFT(${o}{ra},6)="Mutual"'
    insp_rule = f'AND(LEFT(${o}{ra},5)="Force",OR(${k}{ra}="Inspector",${k}{ra}="Detective Inspector"))'
    sheet.add_cf(" ".join(opp), ma_rule, dxf["hatch"], 1, stop=True)
    sheet.add_cf(" ".join(chg), insp_rule, dxf["hatch"], 2, stop=True)
    sheet.add_dv(" ".join(opp), f"NOT({ma_rule})", "Not required",
                 "Opportunity Cost is not required for Mutual Aid lines.")
    sheet.add_dv(" ".join(chg), f"NOT({insp_rule})", "Not required",
                 "Chargeable Hours are not required for Force Supplied Inspectors.")
    # 4. block entry in hatched cells
    hr = rects(hatched)
    for i in range(0, len(hr), 400):
        sheet.add_dv(" ".join(hr[i:i + 400]), "FALSE", "Not required",
                     "This cell is not required for this resource, rank or day. Please leave it blank.")
    # 5. missing figures
    missing_rules(sheet, spec, dxf, 3)
    if psu_tab:
        # 6. retire the old configuration block (rows kept, hidden)
        for r in range(spec["cfg"][0], spec["cfg"][1] + 1):
            sheet.cell(r, spec["labels"][0])
            sheet.rows[r].set("hidden", "1")
        # 7. Public Order heading text
        hr_, hc_ = merged_top_left(ws, spec["po_head"], spec["labels"][2])
        sheet.set_text(hr_, hc_, PO_TEXT)
        sheet.rows[hr_].set("ht", "33")
        sheet.rows[hr_].set("customHeight", "1")
    # 8. Resource ID / Line type (hidden)
    idc, ltc = spec["id_cols"]
    hdr = spec["head_rows"][0]
    sheet.set_text(hdr, idc, "Resource ID")
    sheet.set_text(hdr, ltc, "Line type")
    ids = {}
    for r, info in rows.items():
        ids[r] = (f"{spec['code']}-{r:03d}", info["line_type"])
    for r in range(a0, a1 + 1):
        ids[r] = (f"{spec['code']}-{r:03d}", "ADDITIONAL")
    for r, (rid, lt) in ids.items():
        sheet.set_text(r, idc, rid)
        sheet.set_text(r, ltc, lt)
    # 9. Match Day totals (BD:BO): one consistent formula per risk level and measure = sum of the 4 days
    if spec["tot"]:
        t0, t1 = spec["tot"]
        ref_style = {c: sheet.cells.get(f"{L(c)}57") for c in range(t0, t1 + 1)}
        for r in range(spec["rows"][0], a1 + 1):
            for t in range(t0, t1 + 1):
                el = sheet.cells.get(f"{L(t)}{r}")
                lt = ids.get(r, (None, None))[1]
                if lt is None or lt == "RETIRED_PSU_CONFIG":
                    if el is not None and len(el):
                        for ch in list(el):
                            el.remove(ch)
                        el.attrib.pop("t", None)
                    continue
                el = sheet.cell(r, t)
                for ch in list(el):
                    el.remove(ch)
                el.attrib.pop("t", None)
                if el.get("s") is None and ref_style[t] is not None and ref_style[t].get("s"):
                    el.set("s", ref_style[t].get("s"))
                risk, m = (t - t0) // 3, (t - t0) % 3
                cells = ",".join(f"{L(c0 + risk * per_risk + d * 3 + m)}{r}" for d in range(days))
                etree.SubElement(el, N + "f").text = f"SUM({cells})"
    hide_cols(sheet, [idc, ltc])
    protect(sheet)
    return rows, hatched, ids


# ------------------------------------------------------------------ new sheets (openpyxl -> injected)
def openpyxl_sheet_xml(files, wb):
    buf = os.path.join(HERE, "output", "_tmp_sheet.xlsx")
    wb.save(buf)
    gz = zipfile.ZipFile(buf)
    gfiles = {n: gz.read(n) for n in gz.namelist()}
    os.remove(buf)
    styles, off = inject.merge_styles(files["xl/styles.xml"].decode(), gfiles["xl/styles.xml"].decode())
    files["xl/styles.xml"] = styles.encode()
    sst = inject.shared_strings(gfiles.get("xl/sharedStrings.xml", b"<sst/>").decode())
    return inject.convert_sheet(gfiles["xl/worksheets/sheet1.xml"].decode(), sst, off).encode()


PSU_FIRST = 10          # first unit-type row on the PSU tab


def psu_sheet(met):
    wb = Workbook()
    ws = wb.active
    ws.title = PSU_SHEET
    ws.sheet_view.showGridLines = False
    thin = Side(style="thin", color="A6A6A6")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f = lambda size=11, bold=False, color="000000", italic=False: Font(name=G.FONT, size=size, bold=bold,  # noqa
                                                                         color=color, italic=italic)
    for col, w in zip("ABCDEFGHI", [2, 26, 14, 14, 14, 16, 18, 50, 12]):
        ws.column_dimensions[col].width = w
    ws.column_dimensions["I"].hidden = True
    ws.merge_cells("B1:H1")
    ws["B1"] = "EURO 2028 - PSU / Serial Configurations"
    ws["B1"].font = f(16, True, "FFFFFF")
    ws["B1"].alignment = Alignment(vertical="center")
    for c in range(2, 9):
        ws.cell(1, c).fill = PatternFill("solid", fgColor=G.NAVY)
    ws.row_dimensions[1].height = 34
    ws["H2"] = "OFFICIAL"
    ws["H2"].font = f(11, True, G.RED)
    ws["H2"].alignment = Alignment(horizontal="right")
    ws.merge_cells("B4:H4")
    ws["B4"] = "What to enter:"
    ws["B4"].font = f(12, True)
    for c in range(2, 9):
        ws.cell(4, c).fill = PatternFill("solid", fgColor=G.YELLOW)
    tabs = "Match Day, Wider Tournament and Pan London tabs" if met else "Match Day and Wider Tournament tabs"
    lines = [
        "Enter how many officers of each rank make up ONE of your force's units. You only enter this once - it "
        f"applies to every Public Order line on the {tabs}.",
        "On those Public Order lines, enter the NUMBER of units in 'Total Officers required' and the hours PER "
        "OFFICER. Officers are calculated as number of units x officers per unit.",
        "Example: a Level 2 PSU of 1 Inspector, 3 Sergeants and 21 Constables is entered as 1, 3 and 21. "
        "Mutual aid PSUs / BDUs you request are costed as a package - no configuration is needed for them.",
    ]
    for i, t in enumerate(lines, 5):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=8)
        c = ws.cell(i, 2, t)
        c.font = f(11)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 32
    hdr = PSU_FIRST - 1
    for j, h in enumerate(["Unit type", "Inspectors", "Sergeants", "Constables", "Officers per unit", "Status",
                           "Notes (optional)", "Units requested"], 2):
        c = ws.cell(hdr, j, h)
        c.font = f(11, True, "FFFFFF")
        c.fill = PatternFill("solid", fgColor=G.NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box
    ws.row_dimensions[hdr].height = 30
    md, wt, pl = (SPECS[n] for n in ("Match Day Resource", "Wider Tournament Resource", "Pan London"))

    def used(sheet, spec):
        a, b = spec["fs_units"]
        rk = L(spec["rank_col"])
        return (f"SUMPRODUCT(('{sheet}'!${rk}${a}:${rk}${b}=$B{{r}})*ISNUMBER('{sheet}'!${L(spec['c0'])}${a}:"
                f"${L(spec['c1'])}${b}))")
    parts = [used("Match Day Resource", md), used("Wider Tournament Resource", wt)] + \
        ([used("Pan London", pl)] if met else [])
    for i, unit in enumerate(UNIT_TYPES):
        r = PSU_FIRST + i
        ws.row_dimensions[r].height = 22
        vals = {2: unit, 6: f'=IF(COUNT(C{r}:E{r})=0,"",SUM(C{r}:E{r}))',
                7: f'=IF(AND(I{r}=0,COUNT(C{r}:E{r})=0),"Not requested",IF(COUNT(C{r}:E{r})<3,"Check - missing",'
                   f'"OK"))',
                9: "=" + "+".join(p.format(r=r) for p in parts)}
        for j in range(2, 10):
            c = ws.cell(r, j, vals.get(j))
            c.border = box
            c.font = f(11, j == 2)
            c.alignment = Alignment(horizontal="left" if j in (2, 8) else "center", vertical="center")
            if j in (3, 4, 5, 8):
                c.fill = PatternFill("solid", fgColor="FFFFFF")
                c.protection = Protection(locked=False)
            else:
                c.fill = PatternFill("solid", fgColor="E7E6E6" if j != 2 else "DDEBF7")
            if j in (3, 4, 5):
                c.number_format = "0"
    note = ws.cell(PSU_FIRST + 3, 2, "Status: 'Check - missing' means PSUs / BDUs of that type are entered on a data "
                                     "tab (or a figure is started here) but Inspectors, Sergeants and Constables are "
                                     "not all completed. Enter 0 for a rank the unit does not have.")
    ws.merge_cells(start_row=PSU_FIRST + 3, start_column=2, end_row=PSU_FIRST + 3, end_column=8)
    note.font = f(10, italic=True, color="404040")
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[PSU_FIRST + 3].height = 30
    ws.oddHeader.center.text = ws.oddFooter.center.text = "OFFICIAL"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return wb


def psu_rules(sheet, dxf):
    a, b = PSU_FIRST, PSU_FIRST + len(UNIT_TYPES) - 1
    sheet.add_cf(f"C{a}:E{b}", f"AND(ISBLANK(C{a}),OR($I{a}>0,COUNT($C{a}:$E{a})>0))", dxf["missing"], 1)
    sheet.add_cf(f"G{a}:G{b}", f'LEFT(G{a},5)="Check"', dxf["missing"], 2)
    sheet.add_cf(f"G{a}:G{b}", f'G{a}="OK"', dxf["ok"], 3)
    dvs = sheet.root.find(N + "dataValidations")
    if dvs is None:
        dvs = etree.Element(N + "dataValidations", count="0")
        sheet.insert(dvs)
    dv = etree.SubElement(dvs, N + "dataValidation", type="whole", operator="between", allowBlank="1",
                          showErrorMessage="1", errorTitle="Officers per unit",
                          error="Enter a whole number of officers in ONE unit (0 to 99).", sqref=f"C{a}:E{b}")
    etree.SubElement(dv, N + "formula1").text = "0"
    etree.SubElement(dv, N + "formula2").text = "99"
    dvs.set("count", str(len(dvs)))
    protect(sheet)


def guidance_rules(sheet):
    protect(sheet)


# ------------------------------------------------------------------ workbook plumbing
def add_sheet(files, name, xml, position):
    """Add a worksheet part and list it at `position` (0-based) in the tab order."""
    nums = [int(m) for m in re.findall(r"xl/worksheets/sheet(\d+)\.xml", " ".join(files))]
    part = f"xl/worksheets/sheet{max(nums) + 1}.xml"
    files[part] = xml
    rels = files["xl/_rels/workbook.xml.rels"].decode()
    rid = "rIdPSU1"
    rels = rels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
                                            f'officeDocument/2006/relationships/worksheet" Target="'
                                            f'{part.replace("xl/", "")}"/></Relationships>')
    files["xl/_rels/workbook.xml.rels"] = rels.encode()
    ct = files["[Content_Types].xml"].decode()
    ct = ct.replace("</Types>", f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-'
                                f'officedocument.spreadsheetml.worksheet+xml"/></Types>')
    files["[Content_Types].xml"] = ct.encode()
    wb = files["xl/workbook.xml"].decode()
    tags = re.findall(r"<sheet\b[^>]*/>", wb)
    sid = max(int(x) for x in re.findall(r'sheetId="(\d+)"', wb)) + 1
    new = f'<sheet name="{name}" sheetId="{sid}" r:id="{rid}"/>'
    wb = wb.replace(tags[position], new + tags[position]) if position < len(tags) else \
        wb.replace("</sheets>", new + "</sheets>")
    wb = re.sub(r'localSheetId="(\d+)"',
                lambda m: f'localSheetId="{int(m.group(1)) + 1 if int(m.group(1)) >= position else m.group(1)}"', wb)
    files["xl/workbook.xml"] = wb.encode()
    if "docProps/app.xml" in files:
        app = files["docProps/app.xml"].decode()
        app = re.sub(r'(<vt:vector size=")(\d+)(" baseType="lpstr">)',
                     lambda m: m.group(1) + str(int(m.group(2)) + 1) + m.group(3), app, count=1)
        app = re.sub(r"(<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>)(\d+)",
                     lambda m: m.group(1) + str(int(m.group(2)) + 1), app)
        app = app.replace("<vt:lpstr>Guidance</vt:lpstr>", f"<vt:lpstr>Guidance</vt:lpstr><vt:lpstr>{name}</vt:lpstr>", 1)
        files["docProps/app.xml"] = app.encode()
    return part


def add_names(files, names):
    wb = files["xl/workbook.xml"].decode()
    body = "".join(f'<definedName name="{n}">{v}</definedName>' for n, v in names.items())
    if "<definedNames>" in wb:
        wb = wb.replace("<definedNames>", "<definedNames>" + body, 1)
    else:
        wb = wb.replace("</sheets>", "</sheets><definedNames>" + body + "</definedNames>", 1)
    files["xl/workbook.xml"] = wb.encode()


def build(src, out, met, psu_tab=True, version=VERSION):
    z = zipfile.ZipFile(src)
    files = {n: z.read(n) for n in z.namelist()}
    wbr = openpyxl.load_workbook(src)
    gbuf = os.path.join(HERE, "output", "_g.xlsx")
    G.build(gbuf, met=met, psu_tab=psu_tab, version=version)
    gwb = openpyxl.load_workbook(gbuf)
    os.remove(gbuf)
    gpart = inject.sheet_part(files, "Guidance")
    files[gpart] = openpyxl_sheet_xml(files, gwb)
    psu_xml = openpyxl_sheet_xml(files, psu_sheet(met)) if psu_tab else None
    st = F.Styles(files["xl/styles.xml"])
    dxf = {"hatch": st.add_dxf(HATCH[0], HATCH[1], HATCH[2]),
           "missing": st.add_dxf("solid", "FFFFC7CE", font_color="FF9C0006", bold=True),
           "ok": st.add_dxf("solid", "FFC6EFCE", font_color="FF006100", bold=True)}
    summary = {}
    for name, spec in SPECS.items():
        if name == "Pan London" and not met:
            continue
        part = inject.sheet_part(files, name)
        sheet = F.Sheet(files[part])
        rows, hatched, ids = process_sheet(name, spec, wbr[name], sheet, st, dxf, psu_tab)
        summary[name] = dict(lines=len(rows), hatched=len(hatched), ids=len(ids))
        if name == "Match Day Resource":
            for i, (lab, color) in enumerate([("Low", "FF2E7D32"), ("Medium", "FFD4A017"), ("High", "FFBF5B04"),
                                             ("Super High", "FF8B0000")]):
                c = 56 + i * 3
                sheet.set_text(4, c, lab)
                el = sheet.cell(4, c)
                el.set("s", str(st.variant(int(el.get("s", 0)), fill_id=st.add_fill("solid", color))))
        files[part] = sheet.xml()
    gs = F.Sheet(files[gpart])
    guidance_rules(gs)
    files[gpart] = gs.xml()
    if psu_tab:
        ps = F.Sheet(psu_xml)
        psu_rules(ps, dxf)
        psu_xml = ps.xml()
    files["xl/styles.xml"] = st.xml()
    sst = files["xl/sharedStrings.xml"].decode()
    sst = sst.replace("requered", "required").replace("Catagories", "Categories")
    files["xl/sharedStrings.xml"] = sst.encode()
    if not met:
        F.remove_sheet(files, "Pan London")
    if psu_tab:
        add_sheet(files, PSU_SHEET, psu_xml, 1)
    F.drop_calc_chain(files)
    names = {n: f"Guidance!{ref}" for n, ref in G.RETURN_CELLS.items()}
    names["Template_Version"] = f'"{version}"'
    if psu_tab:
        names["PSU_Config"] = f"'{PSU_SHEET}'!$B${PSU_FIRST - 1}:$G${PSU_FIRST + len(UNIT_TYPES) - 1}"
    for name, spec in SPECS.items():
        if name == "Pan London" and not met:
            continue
        # anchored at A1: grid row N = Excel row N, grid column N = Excel column N (Power BI relies on this)
        names[f"{spec['code']}_Data"] = f"'{name}'!$A$1:${L(spec['id_cols'][1])}${spec['add'][1]}"
    add_names(files, names)
    wb = files["xl/workbook.xml"].decode()
    if "fullCalcOnLoad" not in wb:
        wb = re.sub(r"<calcPr([^>]*?)/>", r'<calcPr\1 fullCalcOnLoad="1"/>', wb)
    wb = re.sub(r'activeTab="\d+"', 'activeTab="0"', wb)
    files["xl/workbook.xml"] = wb.encode()
    for part in [p for p in files if re.match(r"xl/worksheets/sheet\d+\.xml$", p)]:
        files[part] = files[part].replace(b' tabSelected="1"', b"")
    gx = files[gpart].decode()
    files[gpart] = re.sub(r"<sheetView\b", '<sheetView tabSelected="1"', gx, count=1).encode()
    order = [n for n in z.namelist() if n in files] + [n for n in files if n not in z.namelist()]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in order:
            if n in z.namelist():
                zo.writestr(z.getinfo(n), files[n])
            else:
                zo.writestr(n, files[n])
    return summary


if __name__ == "__main__":
    src, out_dir = sys.argv[1], sys.argv[2]
    os.makedirs(out_dir, exist_ok=True)
    for met, fname in ((False, f"EURO_2028_Resource_Collection_Template_v{VERSION}_General.xlsx"),
                       (True, f"EURO_2028_Resource_Collection_Template_v{VERSION}_MPS_Pan_London.xlsx")):
        print(fname, build(src, os.path.join(out_dir, fname), met))
