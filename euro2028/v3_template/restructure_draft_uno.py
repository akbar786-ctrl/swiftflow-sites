"""
Stage A of the team-template rebuild: structural edits done by LibreOffice itself (so merges, conditional formatting,
validation and drawings shift exactly as Excel would shift them).

  Match Day Resource
    * Public Order Protective Carrier Driver rows removed (force supplied and mutual aid, every location)
    * Additional Armed Policing folded into Armed Policing: duplicate ARV / CTSFO lines removed, the remaining
      force supplied lines moved under the force supplied block, mutual aid under mutual aid, sub-heading removed
    * 'Any Other' location renamed 'Any other Public Order requirement (not already outlined)'
  Wider Tournament Resource: carrier driver rows removed
  Both: Overlay column removed
  Guidance: Overlay row removed from the column definitions; colour-key row added for 'Fills in automatically'
  'Enter BDU-PSU Configurations' replaced by a hidden 'PSU BDU Configurations' tab, pre-filled 1/3/21 and 1/3/18

Run:  soffice --headless --invisible --accept="pipe,name=e28;urp;" &   then
      python3 restructure_draft_uno.py <in.xlsx> <out.xlsx>
"""
import os
import sys
import time

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.table.CellContentType import EMPTY

MD, WT = "Match Day Resource", "Wider Tournament Resource"
CFG = "PSU BDU Configurations"
OLD_CFG = "Enter BDU-PSU Configurations"
ANY_OTHER = "Any other Public Order requirement (not already outlined)"
RISKS = ["Low", "Medium", "High", "Super High"]
DAYS = ["Match Day -2", "Match Day -1", "Match Day", "Match Day +1"]
UNITS = [("Level 2 PSU", [("Inspector", 1), ("Sergeants", 3), ("Constables", 21)]),
         ("Level 3 BDU", [("Inspector", 1), ("Sergeants", 3), ("Constables", 18)])]
MD_LOCS = ["In Stadium", "Stadium Vicinity", "Town Centre", ANY_OTHER]
WT_LOCS = ["Wider Community", "Fan Zone"]


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def connect():
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            ctx = resolver.resolve("uno:pipe,name=e28;urp;StarOffice.ComponentContext")
            return ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        except Exception:
            time.sleep(1)
    raise SystemExit("LibreOffice not reachable")


def text(sh, col, row):          # 0-based col, 1-based row
    return sh.getCellByPosition(col, row - 1).getString().strip()


def find_rows(sh, col, pred, r0=1, r1=500):
    return [r for r in range(r0, r1 + 1) if pred(text(sh, col, r))]


def delete_rows(sh, rows):
    for r in sorted(set(rows), reverse=True):
        sh.getRows().removeByIndex(r - 1, 1)


def unmerge(sh, c0, r0, c1, r1):
    rng = sh.getCellRangeByPosition(c0, r0 - 1, c1, r1 - 1)
    for c in range(c0, c1 + 1):
        r = r0
        while r <= r1:
            cur = sh.createCursorByRange(sh.getCellRangeByPosition(c, r - 1, c, r - 1))
            cur.collapseToMergedArea()
            a = cur.getRangeAddress()
            if a.EndRow > a.StartRow or a.EndColumn > a.StartColumn:
                sh.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow).merge(False)
            r += 1
    return rng


def carrier_rows(sh, res_col):
    rows = []
    for r in range(1, 200):
        cur = sh.createCursorByRange(sh.getCellRangeByPosition(res_col, r - 1, res_col, r - 1))
        cur.collapseToMergedArea()
        top = cur.getRangeAddress().StartRow + 1
        if "Protective Carrier" in text(sh, res_col, top):
            rows.append(r)
    return rows


def armed_policing(sh):
    """columns (0-based) before Overlay removal: C overlay = 2, D origin = 3, E location = 4, F resource = 5"""
    head = find_rows(sh, 0, lambda v: v == "Armed Policing")[0]
    extra = find_rows(sh, 0, lambda v: v.startswith("Additional Armed Policing"))[0]
    nxt = find_rows(sh, 0, lambda v: v == "Disruptive Effects")[0]
    unmerge(sh, 2, head + 1, 4, nxt - 1)                 # overlay / origin / location across the whole section
    unmerge(sh, 0, extra + 1, 6, nxt - 1)                # everything in the extra block
    dup = [r for r in range(extra + 1, nxt) if text(sh, 5, r).startswith(("Armed Response Vehicle", "CTSFOs"))]
    delete_rows(sh, dup)
    nxt -= len(dup)
    ma_extra = next(x for x in range(extra + 1, nxt) if text(sh, 3, x).startswith("Mutual"))
    n_fs = ma_extra - (extra + 1)
    main_ma = next(r for r in range(head + 1, extra) if text(sh, 3, r).startswith("Mutual"))
    sh.getRows().insertByIndex(main_ma - 1, n_fs)        # room under the force supplied block
    src_first = extra + 1 + n_fs
    src = sh.getCellRangeByPosition(0, src_first - 1, 1023, src_first + n_fs - 2).getRangeAddress()
    sh.moveRange(sh.getCellByPosition(0, main_ma - 1).getCellAddress(), src)
    sh.getRows().removeByIndex(extra + n_fs - 1, 1 + n_fs)   # old sub-heading + emptied rows
    fs0, fs1 = head + 1, main_ma + n_fs - 1
    ma0 = fs1 + 1
    ma1 = find_rows(sh, 0, lambda v: v == "Disruptive Effects")[0] - 2
    loc = sh.getCellByPosition(4, fs0 - 1).getString() or "N/A"
    for c, a, b, v in ((3, fs0, fs1, "Force Supplied"), (3, ma0, ma1, "Mutual Aid Requested"), (4, fs0, ma1, loc)):
        for r in range(a, b + 1):
            sh.getCellByPosition(c, r - 1).setString("")
        sh.getCellRangeByPosition(c, a - 1, c, b - 1).merge(True)
        sh.getCellByPosition(c, a - 1).setString(v)
    return dict(moved_force_supplied=n_fs, duplicates_removed=len(dup), rows=(fs0, fs1, ma0, ma1))


def rename_any_other(sh, col):
    n = 0
    for r in range(1, 400):
        c = sh.getCellByPosition(col, r - 1)
        if c.getString().strip().lower().startswith("any other"):
            c.setString(ANY_OTHER)
            n += 1
    return n


def config_sheet(doc):
    sheets = doc.getSheets()
    pos = [sheets.getByIndex(i).getName() for i in range(sheets.getCount())].index(OLD_CFG)
    sheets.removeByName(OLD_CFG)
    sheets.insertNewByName(CFG, pos)
    sh = sheets.getByName(CFG)

    def put(c, r, v, bold=False):
        cell = sh.getCellByPosition(c, r - 1)
        if isinstance(v, (int, float)):
            cell.setValue(v)
        else:
            cell.setString(v)
        if bold:
            cell.setPropertyValue("CharWeight", 150.0)
    put(0, 1, "PSU / BDU configurations - officers in ONE unit (NPoCC use only; amend only on a force's request)", True)
    put(0, 2, "Match Day lines use columns E:T (risk level x day); Wider Tournament lines use columns E:H (risk level).")
    for j, h in enumerate(["Tab", "Deployment Location", "Unit", "Rank"]):
        put(j, 3, h, True)
        put(j, 30, h, True)
    for k, risk in enumerate(RISKS):
        for d, day in enumerate(DAYS):
            put(4 + k * 4 + d, 3, risk, True)
            put(4 + k * 4 + d, 4, day, True)
        put(4 + k, 30, risk, True)
    r = 5
    for loc in MD_LOCS:
        for unit, ranks in UNITS:
            for rank, n in ranks:
                for j, v in enumerate(["Match Day", loc, unit, rank]):
                    put(j, r, v)
                for c in range(16):
                    put(4 + c, r, n)
                r += 1
    r = 31
    for loc in WT_LOCS:
        for unit, ranks in UNITS:
            for rank, n in ranks:
                for j, v in enumerate(["Wider Tournament", loc, unit, rank]):
                    put(j, r, v)
                for c in range(4):
                    put(4 + c, r, n)
                r += 1
    sh.getColumns().getByIndex(1).setPropertyValue("Width", 6000)
    sh.getColumns().getByIndex(3).setPropertyValue("Width", 2800)
    sh.setPropertyValue("IsVisible", False)


def guidance(doc):
    g = doc.getSheets().getByName("Guidance")
    ov = find_rows(g, 1, lambda v: v == "Overlay", 30, 60)
    if ov:
        g.getRows().removeByIndex(ov[0] - 1, 1)
    key = find_rows(g, 2, lambda v: v.startswith("Not required"), 40, 70)[0]
    g.getRows().insertByIndex(key, 1)                                     # new row under 'Not required'
    src = g.getCellRangeByPosition(1, key - 2, 2, key - 2).getRangeAddress()   # copy formatting of 'Type here' row
    g.copyRange(g.getCellByPosition(1, key).getCellAddress(), src)
    g.getCellByPosition(1, key).setPropertyValue("CellBackColor", 0xE7E6E6)
    g.getCellByPosition(2, key).setString("Fills in automatically - calculated, no entry")


def main(src, out):
    desktop = connect()
    url = uno.systemPathToFileUrl(os.path.abspath(src))
    doc = desktop.loadComponentFromURL(url, "_blank", 0, (prop("Hidden", True),))
    sheets = doc.getSheets()
    md, wt = sheets.getByName(MD), sheets.getByName(WT)
    log = {}
    log["md_carrier"] = carrier_rows(md, 5)
    delete_rows(md, log["md_carrier"])
    log["armed"] = armed_policing(md)
    log["md_any_other"] = rename_any_other(md, 4)
    log["wt_carrier"] = carrier_rows(wt, 5)
    delete_rows(wt, log["wt_carrier"])
    for sh in (md, wt):
        assert sh.getCellByPosition(2, 2).getString().strip() == "Overlay", sh.getName()
        sh.getColumns().removeByIndex(2, 1)
    config_sheet(doc)
    guidance(doc)
    doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(out)), (prop("FilterName", "Calc MS Excel 2007 XML"),))
    doc.close(True)
    print(log)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
