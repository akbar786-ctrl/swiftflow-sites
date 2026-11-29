"""
EURO 2028 dashboard kit for the ORIGINAL template layout (PSU / Serial configurations and Public Order on the same
tab). Builds, from the national team's V2 template:

  output/EURO_2028_Resource_Collection_Template_v2.1_General.xlsx / _MPS_Pan_London.xlsx   (Power BI ready)
  output/EURO_2028_PBI_Reference.xlsx       row map, column map, rates, package, WT days, fixtures (dummy)
  output/samples/Sample Force A..D.xlsx      dummy returns (synthetic - no real force data)
  output/EXPECTED_results.xlsx               the figures Power BI must show for the dummy data (Python mirror)
  output/EURO_2028_PBI_Build_Guide.txt       step by step, with every query and measure
  output/EURO_2028_PBI_Dummy_Data_Pack.zip   everything above in one file

Usage: python3 make_all.py <Resource_Collection_Template_V2.xlsx>
"""
import datetime as dt
import os
import random
import re
import shutil
import sys
import zipfile
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "v3_template"))
import build_v3 as B  # noqa: E402
import finish_v2 as F  # noqa: E402
from powerquery import DAX, QUERIES  # noqa: E402

OUT = os.path.join(HERE, "output")
VERSION = "2.1"
TEMPLATES = {False: f"EURO_2028_Resource_Collection_Template_v{VERSION}_General.xlsx",
             True: f"EURO_2028_Resource_Collection_Template_v{VERSION}_MPS_Pan_London.xlsx"}
PAGES = {"MD": "Match Day Resource", "WT": "Wider Tournament Resource", "PL": "Pan London"}
RISKS = ["Low", "Medium", "High", "Super High"]
DAYS = ["MD-2", "MD-1", "MD", "MD+1"]
MEASURES = ["Number", "Opportunity", "Chargeable"]
RANK_NORM = {"Sergeants": "Sergeant", "Constables": "Constable", "Detective Sergeants": "Detective Sergeant",
             "Detective Constables": "Detective Constable", "Assistant Chief Constable": "ACC", "Supt": "Superintendent"}
LOC_CODE = {"In Stadium": "IS", "Stadium Vicinity": "SV", "Town Centre": "TC", "Wider Community": "WC", "Fan Zone": "FZ"}
WT_DAYS = {"Low": 7, "Medium": 11, "High": 11, "Super High": 3}         # original workbook (national assumption)
MA_PACKAGE = 35716.1613354                                                # original workbook Baseline Costs, June 2028


def norm_rank(x):
    t = re.sub(r"\s+", " ", str(x or "").replace("\xa0", " ")).strip()
    return RANK_NORM.get(t, t)


# ------------------------------------------------------------------ 1. templates
def build_templates(src):
    os.makedirs(OUT, exist_ok=True)
    for met, fn in TEMPLATES.items():
        B.build(src, os.path.join(OUT, fn), met, psu_tab=False, version=VERSION)
    for f in os.listdir(os.path.join(HERE, "..", "v3_template", "output")):
        if f.startswith("_"):
            os.remove(os.path.join(HERE, "..", "v3_template", "output", f))


# ------------------------------------------------------------------ 2. row map / column map
def row_map(src):
    wb = openpyxl.load_workbook(src)
    out = []
    for code, name in PAGES.items():
        spec = B.SPECS[name]
        ws = wb[name]
        rows = B.classify(name, spec, ws, psu_tab=False)
        grid = F.label_grid(ws, spec["labels"], spec["rows"][0] - 2, spec["add"][1])
        section = ""
        sections = {}
        for r in range(spec["rows"][0] - 2, spec["add"][1] + 1):
            vals = grid[r]
            if r not in rows and len(set(vals) - {""}) == 1 and "Rank" not in vals:
                section = (set(vals) - {""}).pop()
            sections[r] = section
        for r, info in sorted(rows.items()):
            lt = {"PSU_CONFIG": "PSU config", "PSU_UNITS_FORCE": "PSU count", "PSU_UNITS_MA": "MA PSU count",
                  "OFFICER": "Officer"}[info["line_type"]]
            supplied = "Mutual aid" if info["origin"].lower().startswith("mutual") else "Force supplied"
            rank = norm_rank(info["rank"])
            nonmd = bool(re.search(r"non-? ?match ?day", info["res"].lower()))
            group = ""
            if lt in ("PSU config", "PSU count", "MA PSU count"):
                lvl = "L2" if ("Level 2" in (info["res"] if lt == "PSU config" else rank)) else "L3"
                loc = "NONMD" if nonmd else LOC_CODE.get(info["loc"], "WC")   # Pan London units (no location) -> WC
                group = f"{code}-{lvl}-{loc}"
            if code == "MD":
                off = {d for d in range(4) if (d, 0) in info["hatch"]}
                rule = "MDONLY" if off == {0, 1, 3} else ("NONMD" if off == {2} else "STD")
            else:
                rule = "WT"
            rate_sup = supplied
            if lt == "PSU config" and info["loc"] == "In Stadium" and rank == "Inspector":
                rate_sup = "Mutual aid"       # old workbook: In Stadium PSU Inspectors at the mutual aid Inspector rate
            out.append(dict(Page=code, **{"Excel row": r, "Resource ID": f"{code}-{r:03d}", "Section": sections[r],
                                          "Location": info["loc"], "Resource": info["res"], "Supplied by": supplied,
                                          "Line type": lt, "Rank": rank, "Read from sheet": "No", "PSU group": group,
                                          "Day rule": rule, "Rate supplied by": rate_sup,
                                          "Rate rank": "" if lt in ("PSU count", "MA PSU count") else rank}))
        for r in range(spec["add"][0], spec["add"][1] + 1):
            out.append(dict(Page=code, **{"Excel row": r, "Resource ID": f"{code}-{r:03d}",
                                          "Section": "Additional Resources", "Location": "", "Resource": "Additional resource",
                                          "Supplied by": "", "Line type": "Additional", "Rank": "", "Read from sheet": "Yes",
                                          "PSU group": "", "Day rule": "STD" if code == "MD" else "WT",
                                          "Rate supplied by": "", "Rate rank": ""}))
    return out


def col_map():
    out = []
    for code, name in PAGES.items():
        spec = B.SPECS[name]
        per = spec["days"] * 3
        for c in range(spec["c0"], spec["c1"] + 1):
            k = c - spec["c0"]
            out.append({"Page": code, "Column number": c, "Column": F.L(c), "Risk": RISKS[k // per],
                        "Day": DAYS[(k % per) // 3] if spec["days"] == 4 else "WT", "Measure": MEASURES[k % 3]})
    return out


def rates():
    wb = openpyxl.load_workbook(os.path.join(HERE, "..", "v1_powerbi", "output", "EURO_2028_Power_BI_Reference.xlsx"))
    ws = wb["Rates"]
    out = []
    for r in ws.iter_rows(min_row=5, values_only=True):
        if r[0] and r[1]:
            out.append({"Supplied by": {"Force supplied": "Force supplied", "Mutual aid": "Mutual aid"}[r[0]],
                        "Rank": r[1], "Hourly rate": r[2], "Basis": r[3] or "Original workbook, June 2028"})
    return out


FIXTURES = [  # dummy fixture list - illustrative only
    ("Group match 1", dt.date(2028, 6, 10), "Low", "Sample Force A"),
    ("Group match 2", dt.date(2028, 6, 16), "Medium", "Sample Force A"),
    ("Round of 16", dt.date(2028, 6, 27), "High", "Sample Force A"),
    ("Group match 3", dt.date(2028, 6, 11), "Medium", "Sample Force B"),
    ("Group match 4", dt.date(2028, 6, 13), "Medium", "Sample Force B"),
    ("Quarter final", dt.date(2028, 7, 1), "Super High", "Sample Force B"),
    ("Group match 5", dt.date(2028, 6, 12), "Low", "Sample Force C"),
    ("Group match 6", dt.date(2028, 6, 20), "Medium", "Sample Force C"),
    ("Group match 7", dt.date(2028, 6, 14), "High", "Sample Force D"),
    ("Group match 8", dt.date(2028, 6, 18), "Super High", "Sample Force D"),
    ("Round of 16 (2)", dt.date(2028, 6, 28), "High", "Sample Force D"),
    ("Semi final", dt.date(2028, 7, 5), "Super High", "Sample Force D"),
]


def write_table(wb, title, name, rows, cols, note, yellow=()):
    ws = wb.create_sheet(title)
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "OFFICIAL - " + note
    ws["A2"].font = Font(italic=True, color="C00000")
    for j, c in enumerate(cols, 1):
        ws.cell(4, j, c).font = Font(bold=True)
        ws.column_dimensions[F.L(j)].width = max(12, min(45, len(c) + 4))
    for i, row in enumerate(rows, 5):
        for j, c in enumerate(cols, 1):
            cell = ws.cell(i, j, row.get(c))
            if c in yellow:
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
            if isinstance(row.get(c), dt.date):
                cell.number_format = "dd/mm/yyyy"
    t = Table(displayName=name, ref=f"A4:{F.L(len(cols))}{4 + max(1, len(rows))}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "A5"
    return ws


def build_reference(rm, cm, rt, path, fixtures):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(wb, "RowMap", "tblRowMap", rm, list(rm[0].keys()),
                "what each Excel row of the template is. Do not edit unless the template changes. PSU group of the Pan "
                "London unit lines is an assumption (Wider Community configuration).", yellow=("PSU group",))
    write_table(wb, "ColMap", "tblColMap", cm, list(cm[0].keys()), "what each data column is.")
    write_table(wb, "Rates", "tblRates", rt, ["Supplied by", "Rank", "Hourly rate", "Basis"],
                "hourly rates, June 2028, from the original costing workbook (Baseline Costs). Edit yellow cells.",
                yellow=("Hourly rate",))
    write_table(wb, "Settings", "tblSettings",
                [{"Key": "MA_PSU_PACKAGE", "Setting": "Mutual aid PSU / BDU package - cost per unit per day",
                  "Value": MA_PACKAGE}], ["Key", "Setting", "Value"], "single values.", yellow=("Value",))
    write_table(wb, "WT days", "tblWTDays", [{"Risk": k, "Days": v} for k, v in WT_DAYS.items()], ["Risk", "Days"],
                "days of the tournament at each risk level (original workbook assumption).", yellow=("Days",))
    write_table(wb, "Fixtures", "tblFixtures",
                [{"Fixture": f, "Date": d, "Risk": r, "Force": fo} for f, d, r, fo in fixtures],
                ["Fixture", "Date", "Risk", "Force"],
                "one line per fixture per force. Force = file name of the return. DUMMY fixtures for testing.",
                yellow=("Fixture", "Date", "Risk", "Force"))
    wb.save(path)


# ------------------------------------------------------------------ 3. dummy returns
FORCES = [("Sample Force A", False, 11, 1.0), ("Sample Force B", False, 22, 1.4), ("Sample Force C", False, 33, 0.7),
          ("Sample Force D", True, 44, 1.8)]
RISK_F = [1.0, 1.3, 1.7, 2.2]
BASE = {"Inspector": (1, 2), "Chief Inspector": (1, 1), "Sergeant": (1, 4), "Constable": (2, 12),
        "Detective Inspector": (1, 1), "Detective Sergeant": (1, 3), "Detective Constable": (2, 6)}
PER_PSU = {"L2": {"Inspector": 1, "Sergeant": 3, "Constable": 21}, "L3": {"Inspector": 1, "Sergeant": 2, "Constable": 12}}


def make_samples(rm, folder):
    os.makedirs(folder, exist_ok=True)
    by_page = defaultdict(list)
    for r in rm:
        by_page[r["Page"]].append(r)
    src_rows = {}
    for code, name in PAGES.items():
        src_rows[code] = B.classify(name, B.SPECS[name], TEMPLATE_WB[name], psu_tab=False)
    for force, met, seed, scale in FORCES:
        rnd = random.Random(seed)
        wb = openpyxl.load_workbook(os.path.join(OUT, TEMPLATES[met]))
        g = wb["Guidance"]
        g["C5"], g["C6"], g["C9"], g["C10"] = force, "Dummy data - test only", dt.date(2028, 1, 15), 1
        for code, name in PAGES.items():
            if code == "PL" and not met:
                continue
            ws = wb[name]
            spec = B.SPECS[name]
            rows = src_rows[code]
            used_groups = set()
            for r, info in rows.items():
                lt = info["line_type"]
                if lt == "PSU_UNITS_FORCE" and rnd.random() < 0.75:
                    used_groups.add(r)
            for r, info in sorted(rows.items()):
                lt, rank = info["line_type"], norm_rank(info["rank"])
                ma = info["origin"].lower().startswith("mutual")
                if lt == "OFFICER" and rnd.random() > 0.35:
                    continue
                if lt == "PSU_UNITS_FORCE" and r not in used_groups:
                    continue
                if lt == "PSU_UNITS_MA" and rnd.random() > 0.5:
                    continue
                lo, hi = BASE.get(rank, (1, 3))
                base = rnd.randint(lo, hi) * scale
                for k in range(4):
                    for d in range(spec["days"]):
                        col0 = spec["c0"] + k * spec["days"] * 3 + d * 3
                        if (d, 0) in info["hatch"]:
                            continue
                        if lt == "PSU_CONFIG":
                            lvl = "L2" if "Level 2" in info["res"] else "L3"
                            ws.cell(r, col0, PER_PSU[lvl].get(rank, 1))
                        elif lt == "PSU_UNITS_FORCE":
                            ws.cell(r, col0, max(1, round((1 + k) * scale)))
                        elif lt == "PSU_UNITS_MA":
                            ws.cell(r, col0, max(1, round(k * scale * 0.6)) if k else 1)
                        else:
                            dayf = 1.0 if (spec["days"] == 1 or d == 2) else 0.6
                            ws.cell(r, col0, max(1, round(base * RISK_F[k] * dayf)))
                        if (d, 1) not in info["hatch"]:
                            ws.cell(r, col0 + 1, 10 if d == 2 or spec["days"] == 1 else 8)
                        if (d, 2) not in info["hatch"]:
                            ws.cell(r, col0 + 2, (11 if ma else rnd.choice([2, 3, 4])) if lt != "PSU_CONFIG" else 3)
            # additional resources
            a0 = spec["add"][0]
            lab = spec["labels"]
            if code == "MD" and force == "Sample Force A":
                ws.cell(a0, lab[2], "Drone Operator")
                ws.cell(a0, lab[3], "Force Supplied")
                ws.cell(a0, lab[4], "Constable")
                for k in range(4):
                    c = spec["c0"] + k * 12 + 2 * 3
                    ws.cell(a0, c, 2 + k)
                    ws.cell(a0, c + 1, 10)
                    ws.cell(a0, c + 2, 2)
            if code == "MD" and force == "Sample Force C":      # deliberate data-quality issue: rank missing
                ws.cell(a0, lab[2], "Ambulance liaison officer")
                ws.cell(a0, lab[3], "Force Supplied")
                c = spec["c0"] + 2 * 3
                ws.cell(a0, c, 1)
                ws.cell(a0, c + 1, 10)
                ws.cell(a0, c + 2, 2)
        wb.save(os.path.join(folder, f"{force}.xlsx"))


# ------------------------------------------------------------------ 4. Python mirror of the Power Query logic
def read_lines(path, rm, cm):
    wb = openpyxl.load_workbook(path, data_only=True)
    rmp = defaultdict(dict)
    for r in rm:
        rmp[r["Page"]][r["Excel row"]] = r
    out = []
    force = os.path.splitext(os.path.basename(path))[0]
    for code, name in PAGES.items():
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        lab = {"MD": (5, 6, 7), "WT": (4, 5, 6), "PL": (3, 4, 5)}[code]
        cols = [c for c in cm if c["Page"] == code]
        for row, meta in rmp[code].items():
            agg = defaultdict(lambda: {"Number": 0, "Opportunity": 0, "Chargeable": 0})
            for c in cols:
                v = ws.cell(row, c["Column number"]).value
                if isinstance(v, (int, float)) and v != 0:
                    agg[(c["Risk"], c["Day"])][c["Measure"]] += v
            res, org, rk = (ws.cell(row, x).value for x in lab)
            for (risk, day), m in agg.items():
                out.append(dict(meta, Force=force, **{"Source file": os.path.basename(path), "Sheet resource": res,
                                                      "Sheet origin": org, "Sheet rank": rk, "Risk": risk, "Day": day},
                                **m))
    return out


def ctext(x):
    return re.sub(r"\s+", " ", str(x).replace("\xa0", " ")).strip() if x is not None else ""


def build_fact(lines, rt):
    rate = {(r["Supplied by"], r["Rank"]): r["Hourly rate"] for r in rt}
    out = []

    def finish(d):
        d["Cost (legacy basis)"] = d["Chargeable cost"] + d["Mutual aid PSU cost"]
        d["Cost (agreed basis)"] = d["Cost (legacy basis)"] + (d["Opportunity cost"] if d["Location"] == "In Stadium" else 0)
        out.append(d)
    for ln in lines:
        lt = ln["Line type"]
        if lt in ("Officer", "Additional"):
            yes = ln["Read from sheet"] == "Yes"
            rank = norm_rank(ln["Sheet rank"]) if yes else norm_rank(ln["Rank"])
            sup = ("Mutual aid" if ctext(ln["Sheet origin"]).lower().startswith("mutual") else "Force supplied") if yes \
                else ln["Supplied by"]
            res = ctext(ln["Sheet resource"]) if yes and ctext(ln["Sheet resource"]) else ln["Resource"]
            rsup = sup if yes else ln["Rate supplied by"]
            rrank = rank if (yes or not ln["Rate rank"]) else ln["Rate rank"]
            h = rate.get((rsup, rrank), 0)
            d = dict(ln, Rank=rank, **{"Supplied by": sup}, Resource=res, Officers=ln["Number"],
                     **{"PSUs / Serials": 0, "Hourly rate": h,
                        "Opportunity hours total": ln["Number"] * ln["Opportunity"],
                        "Chargeable hours total": ln["Number"] * ln["Chargeable"], "Mutual aid PSU cost": 0})
            d["Chargeable cost"] = d["Chargeable hours total"] * h
            d["Opportunity cost"] = d["Opportunity hours total"] * h
            finish(d)
        elif lt in ("PSU count", "MA PSU count"):
            finish(dict(ln, **{"Line type": "PSU units", "Officers": 0, "PSUs / Serials": ln["Number"], "Hourly rate": 0,
                               "Opportunity hours total": 0, "Chargeable hours total": 0, "Chargeable cost": 0,
                               "Opportunity cost": 0,
                               "Mutual aid PSU cost": ln["Number"] * MA_PACKAGE if lt == "MA PSU count" else 0}))
    cfg = defaultdict(list)
    for ln in lines:
        if ln["Line type"] == "PSU config":
            cfg[(ln["Source file"], ln["Page"], ln["PSU group"], ln["Risk"], ln["Day"])].append(ln)
    for ln in lines:
        if ln["Line type"] != "PSU count":
            continue
        for c in cfg.get((ln["Source file"], ln["Page"], ln["PSU group"], ln["Risk"], ln["Day"]), []):
            h = rate.get((c["Rate supplied by"], c["Rate rank"]), 0)
            off = ln["Number"] * c["Number"]
            d = dict(ln, **{"Line type": "PSU officers", "Rank": norm_rank(c["Rank"]), "Officers": off,
                            "PSUs / Serials": 0, "Hourly rate": h, "Opportunity hours total": off * c["Opportunity"],
                            "Chargeable hours total": off * c["Chargeable"], "Mutual aid PSU cost": 0})
            d["Chargeable cost"] = d["Chargeable hours total"] * h
            d["Opportunity cost"] = d["Opportunity hours total"] * h
            finish(d)
    return out


def calendar(md_fact, fixtures):
    off = {"MD-2": -2, "MD-1": -1, "MD": 0, "MD+1": 1}
    rules = {"STD": ["MD", "MD-1", "MD-2", "MD+1"], "NONMD": ["MD-1", "MD-2", "MD+1"], "MDONLY": ["MD"]}
    cand = defaultdict(list)
    for fx, date, risk, force in fixtures:
        for day, o in off.items():
            for rule, order in rules.items():
                if day in order:
                    cand[(force, date + dt.timedelta(days=o), risk, rule)].append((order.index(day), day, fx))
    best = defaultdict(list)
    for (force, date, risk, rule), lst in cand.items():
        day = sorted(lst)[0][1]
        best[(force, risk, day, rule)].append((date, ", ".join(sorted({x[2] for x in lst}))))
    out = []
    for f in md_fact:
        for date, fx in best.get((f["Force"], f["Risk"], f["Day"], f["Day rule"]), []):
            out.append(dict(f, **{"Calendar date": date, "Fixtures": fx}))
    return out


def expected(sample_dir, rm, cm, rt, path):
    lines = []
    for fn in sorted(os.listdir(sample_dir)):
        lines += read_lines(os.path.join(sample_dir, fn), rm, cm)
    md = build_fact([x for x in lines if x["Page"] == "MD"], rt)
    wt = build_fact([x for x in lines if x["Page"] != "MD"], rt)
    for d in wt:
        n = WT_DAYS[d["Risk"]]
        d["Cost legacy (tournament)"] = d["Cost (legacy basis)"] * n
        d["Cost agreed (tournament)"] = d["Cost (agreed basis)"] * n
        d["Officer days (tournament)"] = d["Officers"] * n
    cal = calendar(md, FIXTURES)
    issues = []
    for x in lines:
        if x["Line type"] == "Additional" and not (ctext(x["Sheet resource"]) and ctext(x["Sheet origin"]) and
                                                   ctext(x["Sheet rank"])):
            issues.append((x["Force"], x["Page"], x["Excel row"], f"Additional resource figures but resource / origin / "
                                                                  f"rank blank ({x['Risk']} {x['Day']})"))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Read me"
    ws["A1"] = "EXPECTED Power BI results for the dummy returns (Sample Force A-D) - OFFICIAL, synthetic data"
    ws["A1"].font = Font(bold=True)
    notes = ["Build the report with the Sample Force files in the returns folder and the reference file in this pack.",
             "Each sheet lists what a Table / Matrix visual must show. Every number should match (allow rounding of pence).",
             f"Data Quality: {len(issues)} issue(s) expected - Sample Force C has an Additional Resources line without a rank.",
             "Sample Force D uses the MPS template (with Pan London); A-C use the General template."]
    for i, t in enumerate(notes, 3):
        ws.cell(i, 1, t)

    def sheet(title, head, rows):
        s = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            s.cell(1, j, h).font = Font(bold=True)
            s.column_dimensions[F.L(j)].width = 24
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                c = s.cell(i, j, v)
                if isinstance(v, float):
                    c.number_format = "#,##0.00"
    agg = defaultdict(lambda: defaultdict(float))
    for d in md:
        a = agg[(d["Force"], d["Risk"])]
        for k in ("Officers", "PSUs / Serials", "Chargeable cost", "Opportunity cost", "Mutual aid PSU cost",
                  "Cost (legacy basis)", "Cost (agreed basis)"):
            a[k] += d[k]
    order = {r: i for i, r in enumerate(RISKS)}
    sheet("Match Day by force & risk", ["Force", "Risk", "MD Officer Deployments", "MD PSUs Serials", "MD Chargeable Cost",
                                        "MD Opportunity Cost", "MD Mutual Aid PSU Cost", "MD Cost (Legacy Basis)",
                                        "MD Cost (Agreed Basis)"],
          [[f, r] + [round(v[k], 2) for k in ("Officers", "PSUs / Serials", "Chargeable cost", "Opportunity cost",
                                               "Mutual aid PSU cost", "Cost (legacy basis)", "Cost (agreed basis)")]
           for (f, r), v in sorted(agg.items(), key=lambda x: (x[0][0], order[x[0][1]]))])
    w = defaultdict(lambda: defaultdict(float))
    for d in wt:
        a = w[(d["Force"], d["Risk"])]
        for k in ("Officers", "Officer days (tournament)", "Cost legacy (tournament)", "Cost agreed (tournament)"):
            a[k] += d[k]
    sheet("Wider Tournament", ["Force", "Risk", "WT Daily Officers", "WT Officer Days (Tournament)",
                               "WT Cost (Legacy Basis)", "WT Cost (Agreed Basis)"],
          [[f, r] + [round(v[k], 2) for k in ("Officers", "Officer days (tournament)", "Cost legacy (tournament)",
                                               "Cost agreed (tournament)")]
           for (f, r), v in sorted(w.items(), key=lambda x: (x[0][0], order[x[0][1]]))])
    c = defaultdict(lambda: defaultdict(float))
    for d in cal:
        a = c[(d["Force"], d["Calendar date"])]
        a["Officers"] += d["Officers"]
        a["Legacy"] += d["Cost (legacy basis)"]
        a["Agreed"] += d["Cost (agreed basis)"]
    sheet("Calendar by force & date", ["Force", "Date", "Calendar Officer Deployments", "Calendar Cost (Legacy Basis)",
                                       "Calendar Cost (Agreed Basis)"],
          [[f, d, round(v["Officers"], 2), round(v["Legacy"], 2), round(v["Agreed"], 2)] for (f, d), v in sorted(c.items())])
    tot = {"Forces Returned": len({d["Force"] for d in md}),
           "Calendar Cost (Legacy Basis)": round(sum(d["Cost (legacy basis)"] for d in cal), 2),
           "Calendar Cost (Agreed Basis)": round(sum(d["Cost (agreed basis)"] for d in cal), 2),
           "WT Cost (Legacy Basis)": round(sum(d["Cost legacy (tournament)"] for d in wt), 2),
           "WT Cost (Agreed Basis)": round(sum(d["Cost agreed (tournament)"] for d in wt), 2),
           "Issues to Chase": len(issues)}
    tot["Tournament Cost (Legacy Basis)"] = round(tot["Calendar Cost (Legacy Basis)"] + tot["WT Cost (Legacy Basis)"], 2)
    tot["Tournament Cost (Agreed Basis)"] = round(tot["Calendar Cost (Agreed Basis)"] + tot["WT Cost (Agreed Basis)"], 2)
    sheet("Cards", ["Measure", "Expected value"], [[k, v] for k, v in tot.items()])
    sheet("Data Quality", ["Force", "Page", "Excel row", "Issue"], issues)
    wb.save(path)
    return tot, len(md), len(wt), len(cal)


# ------------------------------------------------------------------ 5. guide
GUIDE_HEAD = """EURO 2028 - POWER BI DASHBOARD FROM THE COLLECTION TEMPLATE (original layout, v2.1)      OFFICIAL
Step-by-step guide, with dummy data to build and test on
==========================================================================================

WHAT YOU GET (EURO_2028_PBI_Dummy_Data_Pack.zip)
  Templates/   EURO_2028_Resource_Collection_Template_v2.1_General.xlsx and _MPS_Pan_London.xlsx
               The original layout (PSU / Serial configurations at the top of each tab, Public Order below),
               plus hidden named ranges MD_Data / WT_Data / PL_Data that Power BI reads, hidden Resource IDs,
               a 'Your details' block, red missing-figure cells and the agreed hatching. Send these to forces.
  Returns/     Sample Force A, B, C (General) and Sample Force D (MPS, with Pan London) - DUMMY data.
  EURO_2028_PBI_Reference.xlsx   row map, column map, hourly rates, mutual aid package, WT days, dummy fixtures.
  EXPECTED_results.xlsx          the numbers your report must show for the dummy returns.

HOW IT WORKS (no master table to build by hand)
  Power Query opens every return in the Returns folder, reads the three tabs through their named ranges, and uses
  the ROW MAP ("row 41 = Mutual aid Level 2 PSUs, In Stadium, Match Day only") and COLUMN MAP ("column Z = Medium,
  Match Day, Total officers") to turn each grid into one long table: force x line x risk x day.
  Then it costs it with the old workbook's rules:
    * Officer lines: officers = Total Officers; hours are per officer.
    * PSU / BDU lines: force supplied officers = number of units x officers per unit from the PSU / Serial
      configuration rows of the same location, level, risk and day, using the configuration rows' hours.
      Mutual aid units = units x package per unit per day (GBP 35,716.16).
    * Chargeable cost = officers x Chargeable Hours x hourly rate (Rates table: by Force supplied / Mutual aid and
      rank; Force supplied Inspector and above = 0; In Stadium PSU Inspectors at the mutual aid Inspector rate).
    * Opportunity cost = officers x Opportunity Cost hours x the same rate - shown separately.
    * Legacy basis = chargeable cost + mutual aid package (the old workbook).
      Agreed basis = legacy basis + opportunity cost of In Stadium lines (In Stadium is costed on opportunity cost).
    * Fixture calendar: MD-2 .. MD+1 placed around each fixture date; where two fixture days fall on one date for a
      force at one risk level, ONE is used (Match Day > MD-1 > MD-2 > MD+1), as the old workbook did.
    * Wider Tournament and Pan London: a typical day x days at that risk level (7 / 11 / 11 / 3).

------------------------------------------------------------------------------------------
PART A - SET UP (10 minutes)
------------------------------------------------------------------------------------------
  1. Unzip the pack to C:\\EURO2028\\ so you have C:\\EURO2028\\Returns\\ (the four Sample Force files) and
     C:\\EURO2028\\EURO_2028_PBI_Reference.xlsx. Keep the reference file OUT of the Returns folder.
  2. Open Power BI Desktop > Home > Transform data (the Power Query Editor opens).

------------------------------------------------------------------------------------------
PART B - CREATE THE QUERIES (45-60 minutes)
------------------------------------------------------------------------------------------
  3. For EACH query at the end of this file, in order:
       a. Home > New Source > Blank Query
       b. Home > Advanced Editor > delete everything > paste the query text (the lines between the ===== headers)
          > Done
       c. Query Settings pane (right) > Name = the name in the ===== line (exactly, e.g. fnReadSheet).
       d. If it says "do not load" or "function": right-click the query > untick "Enable load".
     Early queries may show errors until the later ones exist - carry on.
  4. If your files are not in C:\\EURO2028\\: Home > Manage Parameters > change ReturnsFolder / ReferenceFile.
  5. Click MD_Fact: one row per force / line / risk / day with officers and costs. Then Home > Close & Apply.

------------------------------------------------------------------------------------------
PART C - MODEL (15 minutes)
------------------------------------------------------------------------------------------
  6. Model view - drag to create these relationships (many-to-one, single direction):
       MD_Fact[Force] -> DimForce[Force]        MD_Fact[Risk] -> DimRisk[Risk]       MD_Fact[Day] -> DimDay[Day]
       WT_Fact[Force] -> DimForce[Force]        WT_Fact[Risk] -> DimRisk[Risk]
       Calendar_Fact[Force] -> DimForce[Force]  Calendar_Fact[Risk] -> DimRisk[Risk]
       Calendar_Fact[Day] -> DimDay[Day]        Calendar_Fact[Calendar date] -> DimDate[Date]
  7. Sorting: select DimRisk[Risk] > Column tools > Sort by column > Risk order. DimDay[Day] and DimDay[Day name]
     > Sort by column > Day order.
  8. Measures: Home > Enter data > name the table "Measures" > Load. Select it > New measure > paste ONE line from the
     DAX section > Enter. Repeat for each. Format the cost measures: Measure tools > Currency (GBP), 0 decimals.

------------------------------------------------------------------------------------------
PART D - CHECK IT AGAINST EXPECTED_results.xlsx (10 minutes)
------------------------------------------------------------------------------------------
  9. Table visual: DimForce[Force], DimRisk[Risk], MD Officer Deployments, MD PSUs Serials, MD Chargeable Cost,
     MD Opportunity Cost, MD Mutual Aid PSU Cost, MD Cost (Legacy Basis), MD Cost (Agreed Basis)
     = sheet "Match Day by force & risk".
 10. Cards (Forces Returned, Calendar / WT / Tournament costs, Issues to Chase) = sheet "Cards".
 11. Open the DataQuality table: one expected issue (Sample Force C - Additional Resources line with no rank).

------------------------------------------------------------------------------------------
PART E - THE DASHBOARD PAGES
------------------------------------------------------------------------------------------
 12. OVERVIEW
       Cards: Forces Returned, Tournament Cost (Agreed Basis), Tournament Cost (Legacy Basis),
              Tournament Opportunity Cost, Issues to Chase.
       Stacked bar: Y = DimForce[Force]; X = Calendar Cost (Agreed Basis) and WT Cost (Agreed Basis).
       Column chart: X = DimRisk[Risk]; Y = MD Officer Deployments.
 13. MATCH DAY (what ONE fixture needs)
       Slicers: DimRisk[Risk] (single select), DimForce[Force], MD_Fact[Supplied by], MD_Fact[Rank], MD_Fact[Section].
       Cards: MD Officer Deployments, MD Peak Day Officers, MD PSUs Serials, MD Cost (Agreed Basis), MD Mutual Aid Share.
       Clustered column: X = DimDay[Day name]; Y = MD Officer Deployments; Legend = MD_Fact[Supplied by].
       Bar: Y = MD_Fact[Section]; X = MD Officer Deployments.
       Matrix: rows DimForce[Force]; columns DimRisk[Risk]; values MD Cost (Agreed Basis).
 14. FIXTURE CALENDAR
       Stacked column: X = DimDate[Date]; Y = Calendar Officer Deployments; Legend = DimForce[Force].
       Line: X = DimDate[Date]; Y = Calendar Cost (Agreed Basis).
       Matrix: rows DimForce[Force]; columns DimDate[Day label]; values Calendar Officer Deployments.
       Tooltip field: Calendar_Fact[Fixtures].
 15. WIDER TOURNAMENT (and Pan London)
       Slicer: WT_Fact[Page] (WT / PL).  Cards: WT Officer Days (Tournament), WT Cost (Agreed Basis).
       Stacked bar: Y = DimForce[Force]; X = WT Cost (Agreed Basis); Legend = DimRisk[Risk].
       Matrix: rows DimForce[Force]; columns DimRisk[Risk]; values WT Daily Officers.
 16. RESOURCE BREAKDOWN
       Matrix: rows MD_Fact[Section] > MD_Fact[Resource] > MD_Fact[Rank]; columns DimRisk[Risk];
       values MD Officer Deployments, MD Cost (Agreed Basis).  Slicers: Supplied by, Line type, Location.
 17. DATA QUALITY: Table visual of DataQuality (Force, Page, Excel row, Issue).

------------------------------------------------------------------------------------------
PART F - GOING LIVE
------------------------------------------------------------------------------------------
 18. Replace the dummy fixtures in the reference file with the real fixture list (Force = return file name).
 19. Empty the Returns folder, save each force's return there as "<Force name>.xlsx", Home > Refresh.
 20. Check the Data Quality page, chase forces, refresh again.
 Later (Fabric): the same queries run as a Dataflow Gen2 writing MD_Fact / WT_Fact / Calendar_Fact to the lakehouse.

TO CONFIRM (business rules carried over or assumed - change the reference file, not the queries)
  * Hourly rates and the GBP 35,716.16 package are the old workbook's June 2028 values.
  * Force supplied Inspector and above at GBP 0; In Stadium PSU Inspectors at the mutual aid Inspector rate.
  * Additional Resources lines are costed at the rank and origin the force chooses (the old workbook used the
    mutual aid Sergeant rate for every additional line).
  * Pan London PSU / BDU lines have no location: they use the Wider Community configuration (RowMap 'PSU group').
  * Agreed basis adds In Stadium opportunity cost - confirm this is the intended costing.
==========================================================================================
"""


def write_guide(path):
    parts = [GUIDE_HEAD]
    for fn, name, kind, body in QUERIES:
        parts.append(f"\n===== QUERY: {name}   ({kind}) " + "=" * max(4, 70 - len(name) - len(kind)) + "\n")
        parts.append(body.strip() + "\n")
    parts.append("\n===== DAX MEASURES " + "=" * 60 + "\n" + DAX)
    open(path, "w").write("".join(parts))


# ------------------------------------------------------------------ main
TEMPLATE_WB = None


def main(src):
    global TEMPLATE_WB
    build_templates(src)
    TEMPLATE_WB = openpyxl.load_workbook(src)
    rm, cm, rt = row_map(src), col_map(), rates()
    ref = os.path.join(OUT, "EURO_2028_PBI_Reference.xlsx")
    build_reference(rm, cm, rt, ref, FIXTURES)
    sdir = os.path.join(OUT, "samples")
    if os.path.isdir(sdir):
        shutil.rmtree(sdir)
    make_samples(rm, sdir)
    tot, n_md, n_wt, n_cal = expected(sdir, rm, cm, rt, os.path.join(OUT, "EXPECTED_results.xlsx"))
    os.makedirs(os.path.join(HERE, "powerbi"), exist_ok=True)
    for fn, name, kind, body in QUERIES:
        open(os.path.join(HERE, "powerbi", f"{fn}.pq"), "w").write(body.strip() + "\n")
    open(os.path.join(HERE, "powerbi", "measures.dax"), "w").write(DAX)
    guide = os.path.join(OUT, "EURO_2028_PBI_Build_Guide.txt")
    write_guide(guide)
    pack = os.path.join(OUT, "EURO_2028_PBI_Dummy_Data_Pack.zip")
    with zipfile.ZipFile(pack, "w", zipfile.ZIP_DEFLATED) as z:
        for fn in TEMPLATES.values():
            z.write(os.path.join(OUT, fn), f"Templates/{fn}")
        for fn in sorted(os.listdir(sdir)):
            z.write(os.path.join(sdir, fn), f"Returns/{fn}")
        for fn in ("EURO_2028_PBI_Reference.xlsx", "EXPECTED_results.xlsx", "EURO_2028_PBI_Build_Guide.txt"):
            z.write(os.path.join(OUT, fn), fn)
        for fn in sorted(os.listdir(os.path.join(HERE, "powerbi"))):
            z.write(os.path.join(HERE, "powerbi", fn), f"PowerQuery/{fn}")
    print("row map", len(rm), "col map", len(cm), "rates", len(rt))
    print("facts MD", n_md, "WT", n_wt, "calendar", n_cal)
    for k, v in tot.items():
        print(f"  {k}: {v:,}")


if __name__ == "__main__":
    main(sys.argv[1])
