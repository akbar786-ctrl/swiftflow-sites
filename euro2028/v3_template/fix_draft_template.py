"""
Fixes on the team's draft collection template (XML-level, everything else kept):
  * Mutual aid PSU / BDU lines hatched as mutual aid (Opportunity locked + blocked, Chargeable open incl. Inspectors):
    Match Day rows 46-60 and 64-72, Wider Tournament rows 24-39. Styles are copied, column by column, from a
    correct line of the same tab (Match Day row 77, Wider Tournament row 51), so tints and locks match.
  * Wider Tournament Armed Response ARVs: force supplied (rows 62-63) all open, mutual aid (64-65) as mutual aid.
  * 'Not required' validation (=FALSE) rebuilt from the hatching on every data tab, so it blocks exactly the
    hatched cells (it was also blocking the open Wider Tournament force supplied PSU cells, rows 7-22).
  * Red missing-figure rules and Additional Resources rules rebuilt cleanly on every data tab (the copies left by
    the remap were fragmented, pointed at the wrong cells or held #REF! errors); zeros shown in the data area.
  * Trailing space removed from the 'Wider Tournament Resource ' tab name.

Usage: python3 fix_draft_template.py <in.xlsx> <out.xlsx>
"""
import copy
import os
import re
import sys
import zipfile

from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import finish_v2 as F  # noqa: E402
from finish_v2 import N, inject  # noqa: E402

FIXES = {
    "Match Day Resource": dict(cols=(8, 55), rows=(8, 395),
                               copy={r: 77 for r in list(range(46, 61)) + list(range(64, 73))}),
    "Wider Tournament Resource ": dict(cols=(8, 19), rows=(7, 121),
                                      copy={**{r: 51 for r in list(range(24, 40)) + [64, 65]}, 62: 42, 63: 42}),
    "Pan London": dict(cols=(6, 17), rows=(6, 46), copy={}),
}
UNLOCK = {"Match Day Resource": [("H14", "H15")]}     # open input cells found locked (red rule skips locked cells)
RULES = {   # data box, Additional Resources rows, origin / rank columns
    "Match Day Resource": dict(cols=(8, 55), rows=(8, 395), add=(371, 395), origin="D", rank="G"),
    "Wider Tournament Resource ": dict(cols=(8, 19), rows=(7, 121), add=(97, 121), origin="D", rank="G"),
    "Pan London": dict(cols=(6, 17), rows=(6, 46), add=(37, 46), origin="D", rank="E"),
}


def expand(sqref):
    cells = set()
    for part in sqref.split():
        a, _, b = part.partition(":")
        c0, r0 = F.col_idx(a)
        c1, r1 = F.col_idx(b) if b else (c0, r0)
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                cells.add((r, c))
    return cells


def fix_sheet(xml, spec, hatched_fill_ids, styles_root):
    sh = F.Sheet(xml)
    c0, c1 = spec["cols"]
    r0, r1 = spec["rows"]
    targets = {(r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)}
    now_hatched = set()
    for r, ref in spec["copy"].items():
        for c in range(c0, c1 + 1):
            src = sh.cells.get(f"{F.L(c)}{ref}")
            s = src.get("s") if src is not None else None
            el = sh.cell(r, c)
            if s is not None:
                el.set("s", s)
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            el = sh.cells.get(f"{F.L(c)}{r}")
            if el is not None and el.get("s") is not None and int(el.get("s")) in hatched_fill_ids:
                now_hatched.add((r, c))
    # validation: drop targets from every '=FALSE' rule, then add one for the cells now hatched
    dvs = sh.root.find(N + "dataValidations")
    template = None
    for dv in list(dvs) if dvs is not None else []:
        f1 = dv.find(N + "formula1")
        if f1 is None or f1.text.strip().upper() != "FALSE":
            continue
        template = template if template is not None else copy.deepcopy(dv)
        keep = expand(dv.get("sqref")) - targets
        if keep:
            dv.set("sqref", " ".join(F.rects(keep)))
        else:
            dvs.remove(dv)
    if now_hatched:
        if template is None:
            sh.add_dv(" ".join(F.rects(now_hatched)), "FALSE", "Not required",
                      "This cell is not required for this resource, rank or day. Please leave it blank.")
        else:
            template.set("sqref", " ".join(F.rects(now_hatched)))
            dvs.append(template)
            dvs.set("count", str(len(dvs)))
    return sh.xml(), len(now_hatched)


def overlaps(sqref, box):
    (c0, c1), (r0, r1) = box
    return any(r0 <= r <= r1 and c0 <= c <= c1 for r, c in expand(sqref))


def rebuild_rules(xml, spec, dxf):
    """Replace the red missing-figure rules and the Additional Resources rules with one clean set, remove rules that
    hide zeros in the data area, remove broken (#REF!) validation, and show zeros on the sheet."""
    sh = F.Sheet(xml)
    box = (spec["cols"], spec["rows"])
    for cf in sh.root.findall(N + "conditionalFormatting"):
        drop = False
        for rule in cf.findall(N + "cfRule"):
            f = " ".join(x.text or "" for x in rule.findall(N + "formula"))
            if rule.get("type") == "expression" and ("ISBLANK(" in f or "LEFT(" in f or "#REF!" in f):
                drop = True
            if rule.get("type") == "cellIs" and f.strip() == "0" and overlaps(cf.get("sqref"), box):
                drop = True
        if drop:
            sh.root.remove(cf)
    dvs = sh.root.find(N + "dataValidations")
    if dvs is not None:
        for dv in list(dvs):
            f1 = dv.find(N + "formula1")
            if f1 is not None and ("#REF!" in (f1.text or "") or (f1.text or "").startswith("NOT(")):
                dvs.remove(dv)
        dvs.set("count", str(len(dvs)))
    for sv in sh.root.iter(N + "sheetView"):
        sv.attrib.pop("showZeros", None)
    (c0, c1), (r0, r1) = box
    a0, a1 = spec["add"]
    o, k = spec["origin"], spec["rank"]
    add = {m: {(r, c) for r in range(a0, a1 + 1) for c in range(c0, c1 + 1) if (c - c0) % 3 == m} for m in (1, 2)}
    ma = f'LEFT(${o}{a0},6)="Mutual"'
    insp = f'AND(LEFT(${o}{a0},5)="Force",OR(${k}{a0}="Inspector",${k}{a0}="Detective Inspector"))'
    sh.add_cf(" ".join(F.rects(add[1])), ma, dxf["hatch"], 1, stop=True)
    sh.add_cf(" ".join(F.rects(add[2])), insp, dxf["hatch"], 2, stop=True)
    sh.add_dv(" ".join(F.rects(add[1])), f"NOT({ma})", "Not required",
              "Opportunity Hours are not required for Mutual Aid lines.")
    sh.add_dv(" ".join(F.rects(add[2])), f"NOT({insp})", "Not required",
              "Chargeable Hours are not required for Force Supplied Inspectors.")
    for m in range(3):
        cells = {(r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1) if (c - c0) % 3 == m}
        first = c0 + m
        me = f"{F.L(first)}{r0}"
        a, b, c = (f"{F.L(c0 + j)}{r0}" for j in range(3))
        others = {0: f"{b}:{c}", 1: f"{a},{c}", 2: f"{a}:{b}"}[m]
        sh.add_cf(" ".join(F.rects(cells)), f'AND(ISBLANK({me}),COUNT({others})>0,CELL("protect",{me})=0)',
                  dxf["missing"], 3 + m)
    # keep the remaining (header) rules after ours
    nxt = 10
    for cf in sh.root.findall(N + "conditionalFormatting"):
        for rule in cf.findall(N + "cfRule"):
            if int(rule.get("priority", "0")) > 5:
                rule.set("priority", str(nxt))
                nxt += 1
    return sh.xml()


def main(src, out):
    z = zipfile.ZipFile(src)
    files = {n: z.read(n) for n in z.namelist()}
    st = F.Styles(files["xl/styles.xml"])
    hatched_ids = {i for i in range(len(st.xfs))
                   if (st.fill_rgb(i) or ("solid", None))[0] not in (None, "solid", "none")}
    hatch_xf = next(iter(sorted(hatched_ids)))
    pf = st.fills[int(st.xfs[hatch_xf].get("fillId"))].find(N + "patternFill")
    fg, bg = pf.find(N + "fgColor"), pf.find(N + "bgColor")
    dxf = {"hatch": st.add_dxf(pf.get("patternType"), fg.get("rgb", "FF808080") if fg is not None else "FF808080",
                               bg.get("rgb", "FFF2F2F2") if bg is not None else "FFF2F2F2"),
           "missing": st.add_dxf("solid", "FFFFC7CE", font_color="FF9C0006", bold=True)}
    files["xl/styles.xml"] = st.xml()
    for name, spec in FIXES.items():
        part = inject.sheet_part(files, name)
        files[part], n = fix_sheet(files[part], spec, hatched_ids, st)
        files[part] = rebuild_rules(files[part], RULES[name], dxf)
        if UNLOCK.get(name):
            sh = F.Sheet(files[part])
            for ref, like in UNLOCK[name]:
                c, r = F.col_idx(ref)
                el = sh.cell(r, c)                                  # may not exist yet (default style)
                el.set("s", sh.cells[like].get("s"))                # same column, open cell below
            files[part] = sh.xml()
            files["xl/styles.xml"] = st.xml()
        print(name, "hatched cells blocked:", n)
    # tab name without the trailing space
    old, new = "Wider Tournament Resource ", "Wider Tournament Resource"
    wb = files["xl/workbook.xml"].decode()
    wb = wb.replace(f'name="{old}"', f'name="{new}"').replace(f"'{old}'!", f"'{new}'!")
    files["xl/workbook.xml"] = wb.encode()
    if "docProps/app.xml" in files:
        files["docProps/app.xml"] = files["docProps/app.xml"].replace(f"<vt:lpstr>{old}</vt:lpstr>".encode(),
                                                                      f"<vt:lpstr>{new}</vt:lpstr>".encode())
    F.drop_calc_chain(files)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in z.namelist():
            if n in files:
                zo.writestr(z.getinfo(n), files[n])


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
