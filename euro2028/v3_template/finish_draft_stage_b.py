"""
Stage B of the team-template rebuild (after restructure_draft_uno.py). XML-level, on the LibreOffice output:

  * Hatching restored from the pre-restructure file, line by line (lines matched by origin / location / resource /
    rank, so moved lines keep their own pattern) - LibreOffice drops pattern fills when it saves.
  * Rules enforced on top: Force Supplied Inspector and above - Chargeable hatched; Mutual Aid - Opportunity hatched;
    In Stadium - Opportunity hatched (Chargeable open for every rank and origin) and Match Day only.
  * PSU / BDU lines: Sergeants and Constables officer cells calculated from the Inspectors cell and the hidden
    'PSU BDU Configurations' tab (Level 2 PSU 1/3/21, Level 3 BDU 1/3/18), grey, locked and blocked.
  * Locks: hatched and calculated cells locked, every other data cell unlocked.
  * 'Not required' validation rebuilt to match the hatching exactly; red missing-figure rules and Additional Resources
    rules rebuilt for the new column positions; zeros shown.
  * Guidance text updated for the fixed-configuration method.

Usage: python3 finish_draft_stage_b.py <pre-restructure.xlsx> <stageA.xlsx> <out.xlsx>
"""
import os
import re
import sys
import zipfile
from collections import defaultdict

import openpyxl
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import finish_v2 as F  # noqa: E402
from finish_v2 import N, inject  # noqa: E402
from fix_draft_template import expand, rebuild_rules  # noqa: E402

CFG = "PSU BDU Configurations"
SENIOR = {"Inspector", "Chief Inspector", "Superintendent", "Chief Superintendent", "Assistant Chief Constable",
          "ACC", "Supt", "Ch Supt", "Detective Inspector", "Detective Chief Inspector", "Detective Superintendent"}
# tab: old label cols (origin, location, resource, rank), old first data col, new label cols, new first data col,
#      days per risk, first data row
TABS = {
    "Match Day Resource": dict(old=(4, 5, 6, 7), old_c0=8, new=(3, 4, 5, 6), new_c0=7, days=4, r0=8),
    "Wider Tournament Resource": dict(old=(4, 5, 6, 7), old_c0=8, new=(3, 4, 5, 6), new_c0=7, days=1, r0=7),
    "Pan London": dict(old=(4, 2, 3, 5), old_c0=6, new=(4, 2, 3, 5), new_c0=6, days=1, r0=6),
}
OLD_TAB = {}
MD_LOCS = ["In Stadium", "Stadium Vicinity", "Town Centre", "Any other"]
WT_LOCS = ["Wider Community", "Fan Zone"]


def norm(s):
    s = re.sub(r"\s+", " ", str(s or "").replace("\xa0", " ")).strip()
    return "Any other" if s.lower().startswith("any other") else s


def rows_of(ws, spec_cols, c0, ncols, r0, rmax):
    """ordered list of (key, row, labels, add_index) for data lines; key unique per line"""
    lab = F.label_grid(ws, list(spec_cols), r0, rmax)
    out, seen, add_i, in_add = [], defaultdict(int), 0, False
    for r in range(r0, rmax + 1):
        a = norm(ws.cell(r, 1).value)
        if a.startswith("Add Any Additional") or a == "Additional Resources":
            in_add = True
            continue
        origin, loc, res, rank = (norm(x) for x in lab[r])
        if in_add:
            out.append((("ADD", add_i), r, (origin, loc, res, rank)))
            add_i += 1
            continue
        if not res or len({origin, loc, res, rank} - {""}) == 1:
            continue
        k = (origin, loc, res, rank)
        out.append(((k, seen[k]), r, k))
        seen[k] += 1
    return out


def pattern(ws, r, c0, ncols):
    return [ws.cell(r, c).fill.patternType not in (None, "solid") for c in range(c0, c0 + ncols)]


def main(orig, stage, out):
    wo = openpyxl.load_workbook(orig)
    wn = openpyxl.load_workbook(stage)
    z = zipfile.ZipFile(stage)
    files = {n: z.read(n) for n in z.namelist()}
    st = F.Styles(files["xl/styles.xml"])
    # hatch fill from the original file
    hc = next(c for r in wo["Match Day Resource"].iter_rows(min_row=8, max_row=60, min_col=8, max_col=20) for c in r
              if c.fill.patternType not in (None, "solid"))
    hp, hfg, hbg = hc.fill.patternType, hc.fill.fgColor.rgb, hc.fill.bgColor.rgb
    hatch_fill = st.add_fill(hp, hfg if isinstance(hfg, str) else "FFBFBFBF", hbg if isinstance(hbg, str) else "FFF2F2F2")
    auto_fill = st.add_fill("solid", "FFDDEBF7")     # light blue = calculated
    dxf = {"hatch": st.add_dxf(hp, hfg if isinstance(hfg, str) else "FFBFBFBF",
                               hbg if isinstance(hbg, str) else "FFF2F2F2"),
           "missing": st.add_dxf("solid", "FFFFC7CE", font_color="FF9C0006", bold=True)}
    report = {}
    for tab, sp in TABS.items():
        days = sp["days"]
        ncols = 4 * days * 3
        o_ws, n_ws = wo[OLD_TAB.get(tab, tab)], wn[tab]
        old = {k: (r, lab) for k, r, lab in rows_of(o_ws, sp["old"], sp["old_c0"], ncols, sp["r0"], o_ws.max_row)}
        new = rows_of(n_ws, sp["new"], sp["new_c0"], ncols, sp["r0"], n_ws.max_row)
        part = inject.sheet_part(files, tab)
        sh = F.Sheet(files[part])
        c0 = sp["new_c0"]
        hatched, formula_cells, data_cells, added, unmatched = set(), set(), set(), 0, []
        psu = defaultdict(dict)                     # (origin, loc, unit) -> {rank: row}
        for key, r, (origin, loc, res, rank) in new:
            is_add = key[0] == "ADD"
            src = old.get(key)
            pat = pattern(o_ws, src[0], sp["old_c0"], ncols) if src else [False] * ncols
            if not src and not is_add:
                unmatched.append((r, res, rank))
            ma = origin.lower().startswith("mutual")
            stadium = loc == "In Stadium"
            unit = "L2" if "PSU" in res and ("Commander" in res or "Level 2" in res) else \
                ("L3" if "Level 3 Public Order" in res else None)
            if unit and not is_add and tab != "Pan London":      # Pan London keeps its own layout for now
                rk = "Inspector" if rank == "Inspector" else ("Sergeants" if rank.startswith("Serg") else "Constables")
                psu[(origin, loc, unit)][rk] = r
            for j in range(ncols):
                d, m = (j % (days * 3)) // 3, j % 3
                c = c0 + j
                h = pat[j]
                if not is_add:                                           # rules on top of the original pattern
                    rule = (m == 1 and (ma or stadium)) or \
                           (m == 2 and not ma and not stadium and rank in SENIOR) or \
                           (stadium and days == 4 and d != 2)
                    # open cells the rules say must be open (Force Supplied Opportunity, Mutual Aid Chargeable) where
                    # the officers cell for that day is open - corrects stray hatching in the source
                    day0 = (j // 3) * 3
                    must_open = not (stadium and days == 4 and d != 2) and not pat[day0] and (
                        (m == 1 and not ma and not stadium) or (m == 2 and ma))
                    if must_open and h and not rule and tab != "Pan London":
                        h = False
                        report.setdefault("opened", set()).add((tab, r, res, rank, "Opp" if m == 1 else "Chg"))
                    if rule and not h:
                        added += 1
                        report.setdefault("additions", set()).add((tab, r, res, rank, "Opp" if m == 1 else
                                                                   ("Chg" if m == 2 else "day")))
                    h = h or rule
                data_cells.add((r, c))
                if h:
                    hatched.add((r, c))
        # PSU / BDU: Sergeants and Constables officer cells calculated from Inspectors
        locs = MD_LOCS if days == 4 else WT_LOCS
        base0 = 5 if days == 4 else 31
        for (origin, loc, unit), rr in psu.items():
            if "Inspector" not in rr or loc not in locs:
                continue
            base = base0 + (locs.index(loc) * 2 + (0 if unit == "L2" else 1)) * 3
            for rk, off in (("Sergeants", 1), ("Constables", 2)):
                if rk not in rr:
                    continue
                for k in range(4):
                    for d in range(days):
                        c = c0 + k * days * 3 + d * 3
                        if (rr[rk], c) in hatched:
                            continue
                        cfg_col = F.L(5 + k * 4 + d) if days == 4 else F.L(5 + k)
                        ins = f"{F.L(c)}{rr['Inspector']}"
                        cfg = f"'{CFG}'!${cfg_col}$"
                        el = sh.cell(rr[rk], c)
                        for ch in list(el):
                            el.remove(ch)
                        el.attrib.pop("t", None)
                        etree.SubElement(el, N + "f").text = \
                            f'IF(ISNUMBER({ins}),IFERROR({ins}/{cfg}{base}*{cfg}{base + off},""),"")'
                        formula_cells.add((rr[rk], c))
        # styles: hatch / calculated / open
        for (r, c) in data_cells:
            el = sh.cell(r, c)
            s = int(el.get("s", 0))
            if (r, c) in formula_cells:
                el.set("s", str(st.variant(s, fill_id=auto_fill, locked=True)))
            elif (r, c) in hatched:
                el.set("s", str(st.variant(s, fill_id=hatch_fill, locked=True)))
            else:
                base_s = s
                info = st.fill_rgb(s)
                if info and info[0] == "solid" and (r, c) not in hatched and src_was_flat(info):
                    pass
                el.set("s", str(st.variant(base_s, locked=False)))
        # validation: one '=FALSE' rule for hatched cells, one for calculated cells
        dvs = sh.root.find(N + "dataValidations")
        if dvs is not None:
            for dv in list(dvs):
                f1 = dv.find(N + "formula1")
                if f1 is not None and (f1.text or "").strip().upper() == "FALSE":
                    dvs.remove(dv)
        sh.add_dv(" ".join(F.rects(hatched)), "FALSE", "Not required",
                  "This cell is not required for this resource, rank or day. Please leave it blank.")
        if formula_cells:
            sh.add_dv(" ".join(F.rects(formula_cells)), "FALSE", "Calculated automatically",
                      "Sergeants and Constables are calculated from the number of Inspectors entered for this PSU / "
                      "BDU. Enter the number of Inspectors (one per PSU / BDU) on the line above.")
        files[part] = sh.xml()
        add_rows = [r for key, r, _ in new if key[0] == "ADD"]
        rmax = max(r for _, r, _ in new)
        rules_spec = dict(cols=(c0, c0 + ncols - 1), rows=(sp["r0"], rmax), add=(min(add_rows), max(add_rows)),
                          origin=F.L(sp["new"][0]), rank=F.L(sp["new"][3]))
        files[part] = rebuild_rules(files[part], rules_spec, dxf)
        report[tab] = dict(lines=len(new), hatched=len(hatched), calculated=len(formula_cells), rule_additions=added,
                           unmatched=unmatched, additional=(min(add_rows), max(add_rows)))
    # colour-key swatch for calculated cells
    gpart = inject.sheet_part(files, "Guidance")
    gs = F.Sheet(files[gpart])
    sst = inject.shared_strings(files["xl/sharedStrings.xml"].decode()) if "xl/sharedStrings.xml" in files else []
    for ref, el in list(gs.cells.items()):
        v = el.find(N + "v")
        txt = sst[int(v.text)] if el.get("t") == "s" and v is not None else ""
        for start, fid in (("Fills in automatically", auto_fill), ("Not required", hatch_fill)):
            if txt.startswith(start):
                c, r = F.col_idx(ref)
                sw = gs.cell(r, c - 1)
                sw.set("s", str(st.variant(int(sw.get("s", 0)), fill_id=fid)))
    files[gpart] = gs.xml()
    files["xl/styles.xml"] = st.xml()
    guidance(files)
    F.drop_calc_chain(files)
    wb = files["xl/workbook.xml"].decode()
    if "fullCalcOnLoad" not in wb:
        wb = re.sub(r"<calcPr([^>]*?)/>", r'<calcPr\1 fullCalcOnLoad="1"/>', wb)
        if "<calcPr" not in wb:
            wb = wb.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
    files["xl/workbook.xml"] = wb.encode()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in z.namelist():
            zo.writestr(z.getinfo(n), files[n])
    return report


def src_was_flat(info):
    return True


GUIDANCE_BY_LABEL = {
    # column B label -> (new B label or None, column C text, column D text or None)
    "PSU / BDU configurations (Enter BDU-PSU Configurations tab)": (
        "PSU / BDU lines (Public Order)",
        "Each PSU / BDU uses a fixed configuration: a Level 2 PSU is 1 PSU Commander (Inspector), 3 Sergeants and 21 "
        "Constables; a Level 3 BDU is 1 Inspector, 3 Sergeants and 18 Constables. On the PSU / BDU lines of the Match "
        "Day and Wider Tournament tabs, enter only the number of Inspectors - one per PSU / BDU you require. The "
        "Sergeants and Constables are calculated for you (light blue cells): for example, 3 Inspectors for a Level 2 PSU "
        "line gives 3 / 9 / 63. Then enter the Opportunity Hours and Chargeable Hours per officer on each line "
        "(Inspector, Sergeants and Constables), as these can differ by rank. If your force needs a different "
        "configuration, contact the team with the reason - it will be changed for you.", None),
    "Match Day only and Non-Match Day resources": (
        None,
        "Resources marked (Match Day) or (Match Day Only) should be completed in the Match Day columns only. "
        "Resources marked (Non-Match Day) should be completed in the Match Day -2, Match Day -1 and Match Day +1 "
        "columns only. In Stadium lines are Match Day only. Stadium Vicinity, Town Centre and Any other Public Order "
        "requirement lines can be completed for every day. Any columns that do not apply are hatched and do not "
        "require data entry.", None),
    "Locked cells": (
        None,
        "Grey hatched cells do not require completion: Chargeable Hours for Force Supplied Inspectors and above; "
        "Opportunity Hours for all Mutual Aid Requested lines; and Opportunity Hours for all In Stadium lines (In "
        "Stadium resources are costed on Chargeable Hours only, for every rank and origin). Light blue cells on the "
        "PSU / BDU lines (Sergeants and Constables officer numbers) are calculated automatically and cannot be "
        "typed in.", None),
    "Deployment Location": (
        None,
        "The location at which the resource is deployed. Options on the Match Day tab are In Stadium, Stadium "
        "Vicinity, Town Centre and Any other Public Order requirement (not already outlined). On the Wider "
        "Tournament tab: Wider Community and Fan Zone.", None),
    "Total Officers required": (
        None,
        "The number of officers required for that day. On PSU / BDU lines, enter the number of Inspectors only (one "
        "per PSU / BDU); Sergeants and Constables are calculated from the fixed configuration.",
        "ESSENTIAL - whole number (PSU / BDU lines: Inspectors only)"),
    "Enter BDU-PSU Configurations": (
        "PSU / BDU configuration",
        "Fixed make-up of ONE unit: Level 2 PSU 1 Inspector / 3 Sergeants / 21 Constables; Level 3 BDU 1 / 3 / 18. "
        "Held by the NPoCC team.",
        "Pre-set - contact the team with a reason to change it"),
}
GUIDANCE_BY_TEXT = {
    "1. Complete the Enter BDU-PSU Configurations tab first": "1. Complete the Match Day Resource, Wider Tournament "
                                                             "Resource and Pan London tabs.",
    "[  ]  Enter BDU-PSU Configurations tab completed": "[  ]  PSU / BDU lines: the number of Inspectors entered for "
                                                       "each PSU / BDU required, with hours for the Inspector, "
                                                       "Sergeants and Constables lines.",
}


def guidance(files):
    part = inject.sheet_part(files, "Guidance")
    sh = F.Sheet(files[part])
    sst = inject.shared_strings(files["xl/sharedStrings.xml"].decode()) if "xl/sharedStrings.xml" in files else []

    def value(el):
        if el is None:
            return ""
        if el.get("t") == "s":
            v = el.find(N + "v")
            return sst[int(v.text)] if v is not None else ""
        t = el.find(f"{N}is/{N}t")
        return t.text if t is not None else ""
    done = []
    for ref, el in list(sh.cells.items()):
        c, r = F.col_idx(ref)
        v = re.sub(r"\s+", " ", value(el)).strip()
        if c == 2 and v in GUIDANCE_BY_LABEL:
            lab, ctext, dtext = GUIDANCE_BY_LABEL[v]
            if lab:
                sh.set_text(r, 2, lab)
            sh.set_text(r, 3, ctext)
            if dtext:
                sh.set_text(r, 4, dtext)
            done.append(v)
        for start, new in GUIDANCE_BY_TEXT.items():
            if v.startswith(re.sub(r"\s+", " ", start)):
                sh.set_text(r, c, new)
                done.append(start)
    files[part] = sh.xml()
    missing = set(GUIDANCE_BY_LABEL) | set(GUIDANCE_BY_TEXT)
    print("guidance updated:", len(done), "not found:", sorted(missing - set(done)))


if __name__ == "__main__":
    for k, v in main(*sys.argv[1:4]).items():
        print(k, v)
