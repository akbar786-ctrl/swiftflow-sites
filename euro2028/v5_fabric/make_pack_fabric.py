"""Dummy returns for the six host forces (Met with MD/WT Wembley, MD/WT Tottenham and Pan London) plus expected
results for checking the Fabric load. Usage: python3 make_pack_fabric.py <final template.xlsx> <out dir>
The returns are built from the team's template and stay outside the repository. All figures are synthetic.
"""
import os
import random
import sys
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "v4_powerbi"))
from make_pack import SPEC, RISKS, DAYS, lines_of, blocked, rank_norm  # noqa: E402

MD0, WT0, PL0 = "Match Day Resource", "Wider Tournament Resources ", "Pan London"
# file name, force (as dim_force), seed, scale, tab layout
FORCES = [
    ("Metropolitan Police Service.xlsx", "Metropolitan Police Service", 1, 2.0, "met"),
    ("GMP - EUROs 2028 return.xlsx", "Greater Manchester Police", 2, 1.4, "template"),
    ("Merseyside Police.xlsx", "Merseyside Police", 3, 1.0, "template"),
    ("Northumbria Police.xlsx", "Northumbria Police", 4, 1.0, "short"),
    ("West Midlands Police.xlsx", "West Midlands Police", 5, 1.3, "short"),
    ("South Wales Police.xlsx", "South Wales Police", 6, 1.2, "short"),
]
DEFAULT_VENUE = {"Metropolitan Police Service": "Wembley / Tottenham", "Greater Manchester Police": "Manchester",
                 "Merseyside Police": "Everton Stadium", "Northumbria Police": "St James' Park",
                 "West Midlands Police": "Villa Park", "South Wales Police": "Cardiff"}


def tab_info(name):
    n = name.strip()
    low = n.lower()
    page = "PL" if "pan london" in low else "MD" if low.startswith(("match day", "md")) else \
        "WT" if low.startswith(("wider tournament", "wt")) else None
    prefixes = ["match day resources", "match day resource", "match day", "wider tournament resources",
                "wider tournament resource", "wider tournament", "md", "wt"]
    p = next((x for x in prefixes if low.startswith(x)), "")
    rest = n[len(p):].strip(" -_()")
    return page, ("Pan London" if page == "PL" else rest)


def fill_sheet(ws, page, rnd, scale, bad_line=False):
    sp = SPEC[page]
    lines = lines_of(ws, page)
    ins = {}
    for ln in lines:
        ln["unit"] = "BDU" if "Level 3 Public Order" in ln["resource"] else \
            "PSU" if ("PSU Commander" in ln["resource"] or "Level 2 PSU" in ln["resource"]) else None
    first_plain = True
    for ln in lines:
        r, ma = ln["row"], ln["origin"].startswith("Mutual")
        if ln["unit"] is None and rnd.random() > 0.35:
            continue
        if ln["unit"] and ln["rank"] == "Inspector" and rnd.random() > 0.6:
            ins[(ln["origin"], ln["location"], ln["unit"])] = None
            continue
        for k in range(4):
            for d in range(sp["days"]):
                c = sp["first"] + k * sp["days"] * 3 + d * 3
                oc = ws.cell(r, c)
                if oc.fill.patternType not in (None, "solid"):
                    continue
                if ln["unit"]:
                    key = (ln["origin"], ln["location"], ln["unit"])
                    if ln["rank"] == "Inspector":
                        if ins.get(key, {}) is None:
                            continue
                        ins.setdefault(key, {})[(k, d)] = max(1, round((1 + k) * scale * (0.5 if ma else 1)))
                        n = ins[key][(k, d)]
                    else:
                        base = ins.get(key)
                        if not base or (k, d) not in base:
                            continue
                        n = base[(k, d)] * (3 if rank_norm(ln["rank"]) == "Sergeant" else (21 if ln["unit"] == "PSU" else 18))
                    oc.value = n
                else:
                    if isinstance(oc.value, str) and oc.value.startswith("="):
                        continue
                    oc.value = max(1, round(rnd.randint(1, 6) * scale * (1 + 0.3 * k)))
                    if bad_line and first_plain:          # deliberate data-quality issue: hours, no officers
                        oc.value, first_plain = None, False
                for m, hrs in ((1, 8 if sp["days"] == 1 or d != 2 else 10), (2, 11 if ma else rnd.choice([0, 2, 3, 4]))):
                    hc = ws.cell(r, c + m)
                    if not blocked(hc):
                        hc.value = hrs


def build_return(template, out, seed, scale, layout, bad_line):
    rnd = random.Random(seed)
    wb = openpyxl.load_workbook(template)
    md, wt, pl = wb[MD0], wb[WT0], wb[PL0]
    if layout == "met":
        md.title, wt.title = "MD Wembley", "WT Wembley"
        md2, wt2 = wb.copy_worksheet(md), wb.copy_worksheet(wt)
        md2.title, wt2.title = "MD Tottenham", "WT Tottenham"
        order = ["Guidance", "MD Wembley", "WT Wembley", "MD Tottenham", "WT Tottenham", "Pan London"]
        rest = [s for s in wb._sheets if s.title not in order]
        wb._sheets = [wb[t] for t in order] + rest
    else:
        wb.remove(pl)
        if layout == "short":
            md.title, wt.title = "MD", "WT"
    for ws in wb.worksheets:
        page, _ = tab_info(ws.title)
        if page:
            fill_sheet(ws, page, rnd, scale, bad_line and page == "MD")
    wb.active = 0
    wb.save(out)


def read_lines(path, force):
    wb = openpyxl.load_workbook(path)
    out = []
    for ws in wb.worksheets:
        page, venue = tab_info(ws.title)
        if not page:
            continue
        sp = SPEC[page]
        for ln in lines_of(ws, page):
            agg = defaultdict(lambda: [0.0, 0.0, 0.0])
            for j in range(sp["days"] * 12):
                v = ws.cell(ln["row"], sp["first"] + j).value
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    continue
                key = (RISKS[j // (sp["days"] * 3)], DAYS[(j % 12) // 3] if sp["days"] == 4 else "WT")
                agg[key][j % 3] += v
            for (risk, day), (o, op, ch) in agg.items():
                res = ln["resource"]
                unit = "BDU" if "Level 3 Public Order" in res else \
                    "PSU" if ("PSU Commander" in res or "Level 2 PSU" in res) else None
                out.append(dict(force=force, page=page, tab=ws.title.strip(), venue=venue or DEFAULT_VENUE[force],
                                risk=risk, day=day, officers=o, opp=op, chg=ch, unit=unit,
                                units=o if unit and rank_norm(ln["rank"]) == "Inspector" else 0))
    return out


def main(template, out):
    rdir = os.path.join(out, "Dummy returns")
    os.makedirs(rdir, exist_ok=True)
    for f in os.listdir(rdir):
        os.remove(os.path.join(rdir, f))
    allrows = []
    for fname, force, seed, scale, layout in FORCES:
        p = os.path.join(rdir, fname)
        build_return(template, p, seed, scale, layout, bad_line=(force == "Merseyside Police"))
        allrows += read_lines(p, force)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SQL check"
    ws.append(["force", "page", "line_rows", "officers", "units"])
    agg = defaultdict(lambda: [0, 0, 0])
    for x in allrows:
        a = agg[(x["force"], x["page"])]
        a[0] += 1
        a[1] += x["officers"]
        a[2] += x["units"]
    for (f, pg), a in sorted(agg.items()):
        ws.append([f, pg] + a)
    ws.append([])
    ws.append(["TOTAL", "", sum(a[0] for a in agg.values()), sum(a[1] for a in agg.values()),
               sum(a[2] for a in agg.values())])
    for c, w in zip("ABCDE", (32, 8, 12, 12, 10)):
        ws.column_dimensions[c].width = w
    s = wb.create_sheet("Cards")
    md = [x for x in allrows if x["page"] == "MD"]
    hi = [x for x in md if x["risk"] == "High" and x["day"] == "MD"]
    cards = [("Host Forces", 6), ("Forces Returned (all 6 uploaded)", 6),
             ("MD Officers - High risk, Match Day only", sum(x["officers"] for x in hi)),
             ("PSUs - High risk, Match Day only", sum(x["units"] for x in hi if x["unit"] == "PSU")),
             ("BDUs - High risk, Match Day only", sum(x["units"] for x in hi if x["unit"] == "BDU")),
             ("Issues to Chase (all 6 uploaded; 1 planted in Merseyside)", 1),
             ("Issues to Chase (South Wales not uploaded yet)", 2)]
    s.append(["Measure (with filter)", "Expected"])
    for k, v in cards:
        s.append([k, v])
    s.column_dimensions["A"].width = 44
    s2 = wb.create_sheet("MD High by venue")
    s2.append(["force", "venue", "MD Officers (High, MD)", "PSUs", "BDUs"])
    v = defaultdict(lambda: [0, 0, 0])
    for x in hi:
        a = v[(x["force"], x["venue"])]
        a[0] += x["officers"]
        a[1] += x["units"] if x["unit"] == "PSU" else 0
        a[2] += x["units"] if x["unit"] == "BDU" else 0
    for (f, ven), a in sorted(v.items()):
        s2.append([f, ven] + a)
    s2.column_dimensions["A"].width = 32
    s2.column_dimensions["B"].width = 22
    path = os.path.join(out, "EXPECTED_results.xlsx")
    wb.save(path)
    return allrows, agg, cards


if __name__ == "__main__":
    rows, agg, cards = main(sys.argv[1], sys.argv[2])
    for k, a in sorted(agg.items()):
        print(k, a)
    print(cards)
