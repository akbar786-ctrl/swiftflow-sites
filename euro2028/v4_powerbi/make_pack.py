"""
Builds the Power BI starter pack for the final collection template:
  Reference file (rates, unit rates, WT days, dummy fixtures), four dummy returns, expected results (a Python
  mirror of the Power Query logic), the queries as text, and a Word step-by-step guide.

Usage: python3 make_pack.py <final template.xlsx> <out dir>
The dummy returns are built from the team's template and stay outside the repository.
"""
import datetime as dt
import os
import random
import re
import sys
import zipfile
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from queries import DAX, QUERIES  # noqa: E402

RISKS = ["Low", "Medium", "High", "Super High"]
DAYS = ["MD-2", "MD-1", "MD", "MD+1"]
SPEC = {"MD": dict(labels=(3, 4, 5, 6), first=7, days=4), "WT": dict(labels=(3, 4, 5, 6), first=7, days=1),
        "PL": dict(labels=(1, None, 2, 3), first=4, days=1)}
WT_DAYS = {"Low": 7, "Medium": 11, "High": 11, "Super High": 3}
UNIT_RATE = 35716.1613354
FORCES = [("Sample Force A", 11, 1.0, False), ("Sample Force B", 22, 1.5, False), ("Sample Force C", 33, 0.7, False),
          ("Sample Force D", 44, 2.0, True)]
FIXTURES = [("Group match 1", dt.date(2028, 6, 10), "Low", "Sample Force A", ""),
            ("Group match 2", dt.date(2028, 6, 16), "Medium", "Sample Force A", ""),
            ("Round of 16", dt.date(2028, 6, 27), "High", "Sample Force A", ""),
            ("Group match 3", dt.date(2028, 6, 11), "Medium", "Sample Force B", ""),
            ("Group match 4", dt.date(2028, 6, 13), "Medium", "Sample Force B", ""),
            ("Quarter final", dt.date(2028, 7, 1), "Super High", "Sample Force B", ""),
            ("Group match 5", dt.date(2028, 6, 12), "Low", "Sample Force C", ""),
            ("Group match 6", dt.date(2028, 6, 14), "High", "Sample Force D", ""),
            ("Semi final", dt.date(2028, 7, 5), "Super High", "Sample Force D", "")]


def page_of(name):
    n = name.strip()
    return "MD" if n.startswith("Match Day") else "WT" if n.startswith("Wider Tournament") else \
        "PL" if n.startswith("Pan London") else None


def txt(x):
    return "" if x is None else str(x).replace("\n", " ").strip()


def rank_norm(r):
    t = r.strip()
    return "Sergeant" if t in ("Sergeants", "Segeant", "Seargant") else "Constable" if t == "Constables" else \
        "Assistant Chief Constable" if t == "ACC" else t


def lines_of(ws, page):
    """Mirror of fnReadTab: returns list of dict(line, origin, location, resource, rank, cells{col: cell})."""
    sp = SPEC[page]
    out, last = [], {"o": None, "l": None, "r": None}
    for r in range(1, ws.max_row + 1):
        o = ws.cell(r, sp["labels"][0]).value
        loc = "N/A" if sp["labels"][1] is None else ws.cell(r, sp["labels"][1]).value
        res = ws.cell(r, sp["labels"][2]).value
        rk = ws.cell(r, sp["labels"][3]).value
        last["o"] = o if o is not None else last["o"]
        last["l"] = loc if loc is not None else last["l"]
        last["r"] = res if res is not None else last["r"]
        o, loc, res, rk = txt(last["o"]), txt(last["l"]), txt(last["r"]), txt(rk)
        if not rk or rk == "Rank" or not (o.startswith("Force") or o.startswith("Mutual")):
            continue
        out.append(dict(row=r, origin=o, location=loc, resource=res, rank=rk))
    return out


def blocked(cell):
    return cell.fill.patternType not in (None, "solid") or (isinstance(cell.value, str) and cell.value.startswith("="))


def fill_return(template, out, force, seed, scale, with_pl):
    rnd = random.Random(seed)
    wb = openpyxl.load_workbook(template)
    for ws in wb.worksheets:
        page = page_of(ws.title)
        if not page or (page == "PL" and not with_pl):
            continue
        sp = SPEC[page]
        lines = lines_of(ws, page)
        ins = {}                                        # (origin, location, resource) -> inspector row (units)
        for ln in lines:
            unit = "BDU" if "Level 3 Public Order" in ln["resource"] else \
                "PSU" if ("PSU Commander" in ln["resource"] or "Level 2 PSU" in ln["resource"]) else None
            ln["unit"] = unit
        for ln in lines:
            r = ln["row"]
            ma = ln["origin"].startswith("Mutual")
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
                            n = max(1, round((1 + k) * scale * (0.5 if ma else 1)))
                            ins.setdefault(key, {})
                            if ins[key] is None:
                                continue
                            ins[key][(k, d)] = n
                        else:
                            base = ins.get(key)
                            if not base or (k, d) not in base:
                                continue
                            per = 3 if rank_norm(ln["rank"]) == "Sergeant" else (21 if ln["unit"] == "PSU" else 18)
                            n = base[(k, d)] * per
                        oc.value = n                     # (in a real return Excel calculates S/C from Inspectors)
                    else:
                        if isinstance(oc.value, str) and oc.value.startswith("="):
                            continue
                        oc.value = max(1, round(rnd.randint(1, 6) * scale * (1 + 0.3 * k)))
                    for m, hrs in ((1, 8 if sp["days"] == 1 or d != 2 else 10), (2, 11 if ma else rnd.choice([0, 2, 3, 4]))):
                        hc = ws.cell(r, c + m)
                        if not blocked(hc):
                            hc.value = hrs
    wb.save(out)


def read_lines(path):
    wb = openpyxl.load_workbook(path)
    force = os.path.splitext(os.path.basename(path))[0]
    out = []
    for ws in wb.worksheets:
        page = page_of(ws.title)
        if not page:
            continue
        sp = SPEC[page]
        venue = ws.title.strip().split(" - ", 1)[1].strip() if " - " in ws.title.strip() else ""
        for ln in lines_of(ws, page):
            agg = defaultdict(lambda: {"Officers": None, "Opportunity": None, "Chargeable": None})
            for j in range(sp["days"] * 12):
                v = ws.cell(ln["row"], sp["first"] + j).value
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    continue
                key = (RISKS[j // (sp["days"] * 3)], DAYS[(j % 12) // 3] if sp["days"] == 4 else "WT")
                meas = ["Officers", "Opportunity", "Chargeable"][j % 3]
                agg[key][meas] = (agg[key][meas] or 0) + v
            for (risk, day), m in agg.items():
                out.append(dict(ln, Force=force, Page=page, Venue=venue, Tab=ws.title.strip(), Risk=risk, Day=day,
                                **{k: v or 0 for k, v in m.items()}))
    return out


def cost(lines, rates, unit_rates):
    out = []
    for ln in lines:
        sup = "Mutual aid" if ln["origin"].startswith("Mutual") else "Force supplied"
        rank = rank_norm(ln["rank"])
        res = ln["resource"]
        unit = "BDU" if "Level 3 Public Order" in res else "PSU" if ("PSU Commander" in res or "Level 2 PSU" in res) else None
        units = ln["Officers"] if unit and rank == "Inspector" else 0
        h = rates.get((sup, rank), 0)
        ur = unit_rates.get((sup, unit), 0)
        ch = ln["Officers"] * ln["Chargeable"] * h if unit is None else 0
        op = ln["Officers"] * ln["Opportunity"] * h if unit is None else 0
        uc = units * ur
        leg = ch + uc
        out.append(dict(ln, Supplied=sup, Rank=rank, Unit=unit, Units=units, ch=ch, op=op, uc=uc, legacy=leg,
                        agreed=leg + (op if ln["location"] == "In Stadium" else 0)))
    return out


def calendar(md):
    pri = {"MD": (0, 1), "MD-1": (-1, 2), "MD-2": (-2, 3), "MD+1": (1, 4)}
    best = {}
    for fx, date, risk, force, venue in FIXTURES:
        for day, (off, p) in pri.items():
            key = (force, venue, date + dt.timedelta(days=off), risk)
            if key not in best or p < best[key][0]:
                best[key] = (p, day)
    out = []
    for (force, venue, date, risk), (_, day) in best.items():
        for f in md:
            if f["Force"] == force and f["Risk"] == risk and f["Day"] == day and \
                    (f["Venue"] == "" or venue == "" or venue in f["Venue"] or f["Venue"] in venue):
                out.append(dict(f, date=date))
    return out


def table_sheet(wb, title, name, head, rows, note, yellow=()):
    ws = wb.create_sheet(title)
    ws["A1"], ws["A2"] = title, "OFFICIAL - " + note
    ws["A1"].font, ws["A2"].font = Font(bold=True, size=13), Font(italic=True, color="C00000")
    for j, h in enumerate(head, 1):
        ws.cell(4, j, h).font = Font(bold=True)
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = max(14, len(h) + 4)
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if head[j - 1] in yellow:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
            if isinstance(v, dt.date):
                c.number_format = "dd/mm/yyyy"
    t = Table(displayName=name, ref=f"A4:{openpyxl.utils.get_column_letter(len(head))}{4 + max(1, len(rows))}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)


def reference(path):
    wb0 = openpyxl.load_workbook(os.path.join(HERE, "..", "v1_powerbi", "output", "EURO_2028_Power_BI_Reference.xlsx"))
    rates = []
    for r in wb0["Rates"].iter_rows(min_row=5, values_only=True):
        if r[0] and r[1]:
            rk = "Assistant Chief Constable" if r[1] == "ACC" else r[1]
            rates.append((r[0], rk, r[2], r[3] or "Original costing workbook, June 2028"))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    table_sheet(wb, "Rates", "tblRates", ["Supplied by", "Rank", "Hourly rate", "Basis"], rates,
                "hourly rates, June 2028, from the original costing workbook. Edit the yellow cells.", ("Hourly rate",))
    table_sheet(wb, "Unit rates", "tblUnitRates", ["Supplied by", "Unit", "Daily rate", "Basis"],
                [(s, u, UNIT_RATE, "PLACEHOLDER - old mutual aid PSU package; confirm" if not (s == "Mutual aid" and u == "PSU")
                  else "Original costing workbook (mutual aid PSU package)")
                 for s in ("Force supplied", "Mutual aid") for u in ("PSU", "BDU")],
                "cost per PSU / BDU per day. Only the mutual aid PSU figure comes from the old workbook - confirm the rest.",
                ("Daily rate",))
    table_sheet(wb, "WT days", "tblWTDays", ["Risk", "Days"], list(WT_DAYS.items()),
                "tournament days at each risk level (original workbook assumption).", ("Days",))
    table_sheet(wb, "Fixtures", "tblFixtures", ["Fixture", "Date", "Risk", "Force", "Venue"],
                [(f, d, r, fo, v) for f, d, r, fo, v in FIXTURES],
                "one row per fixture per force. Force = return file name. DUMMY fixtures - replace with the real list.",
                ("Fixture", "Date", "Risk", "Force", "Venue"))
    wb.save(path)
    return {(s, r): h for s, r, h, _ in rates}, {(s, u): UNIT_RATE for s in ("Force supplied", "Mutual aid")
                                                  for u in ("PSU", "BDU")}


def expected(returns_dir, rates, unit_rates, path):
    lines = []
    for f in sorted(os.listdir(returns_dir)):
        lines += read_lines(os.path.join(returns_dir, f))
    md = cost([x for x in lines if x["Page"] == "MD"], rates, unit_rates)
    wt = cost([x for x in lines if x["Page"] != "MD"], rates, unit_rates)
    cal = calendar(md)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cards"
    ws.append(["Measure", "Expected value"])
    cards = [("Forces Returned", len({x["Force"] for x in md})),
             ("MD Officer Deployments", sum(x["Officers"] for x in md)),
             ("MD PSU BDU Units", sum(x["Units"] for x in md)),
             ("MD Cost (Legacy)", sum(x["legacy"] for x in md)),
             ("MD Cost (Agreed)", sum(x["agreed"] for x in md)),
             ("Calendar Cost (Legacy)", sum(x["legacy"] for x in cal)),
             ("WT Cost (Legacy)", sum(x["legacy"] * WT_DAYS[x["Risk"]] for x in wt)),
             ("WT Cost (Agreed)", sum(x["agreed"] * WT_DAYS[x["Risk"]] for x in wt))]
    cards.append(("Tournament Cost (Legacy)", cards[5][1] + cards[6][1]))
    for k, v in cards:
        ws.append([k, round(v, 2)])
    s = wb.create_sheet("Match Day by force & risk")
    s.append(["Force", "Risk", "MD Officer Deployments", "MD PSU BDU Units", "MD Unit Cost", "MD Chargeable Cost",
              "MD Cost (Legacy)", "MD Cost (Agreed)"])
    agg = defaultdict(lambda: [0] * 6)
    for x in md:
        a = agg[(x["Force"], x["Risk"])]
        for i, k in enumerate(("Officers", "Units", "uc", "ch", "legacy", "agreed")):
            a[i] += x[k]
    for (f, r), a in sorted(agg.items(), key=lambda z: (z[0][0], RISKS.index(z[0][1]))):
        s.append([f, r] + [round(v, 2) for v in a])
    for c in "ABCDEFGH":
        s.column_dimensions[c].width = 22
    ws.column_dimensions["A"].width = 28
    wb.save(path)
    return dict(cards), len(md), len(wt), len(cal)


def write_queries(path):
    parts = ["EURO 2028 - Power Query and DAX (paste each block into a Blank Query; names exactly as shown)\n"
             "OFFICIAL\n"]
    for n, name, kind, body in QUERIES:
        parts.append(f"\n===== {n}  {name}   ({kind}) " + "=" * 40 + "\n" + body.strip() + "\n")
    parts.append("\n===== DAX MEASURES (Measures table > New measure > paste one line) " + "=" * 20 + "\n" + DAX)
    open(path, "w").write("".join(parts))


def main(template, out):
    os.makedirs(out, exist_ok=True)
    rdir = os.path.join(out, "Returns")
    os.makedirs(rdir, exist_ok=True)
    for f in os.listdir(rdir):
        os.remove(os.path.join(rdir, f))
    for force, seed, scale, pl in FORCES:
        fill_return(template, os.path.join(rdir, f"{force}.xlsx"), force, seed, scale, pl)
    rates, unit_rates = reference(os.path.join(out, "EURO_2028_Reference.xlsx"))
    cards, n_md, n_wt, n_cal = expected(rdir, rates, unit_rates, os.path.join(out, "EXPECTED_results.xlsx"))
    write_queries(os.path.join(out, "EURO_2028_PowerQuery_and_DAX.txt"))
    import make_guide
    make_guide.build(os.path.join(out, "EURO_2028_Power_BI_Build_Guide.docx"))
    with zipfile.ZipFile(os.path.join(out, "EURO_2028_Power_BI_Pack.zip"), "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(os.listdir(rdir)):
            z.write(os.path.join(rdir, f), f"Returns/{f}")
        for f in ("EURO_2028_Reference.xlsx", "EXPECTED_results.xlsx", "EURO_2028_PowerQuery_and_DAX.txt",
                  "EURO_2028_Power_BI_Build_Guide.docx"):
            z.write(os.path.join(out, f), f)
    print("lines MD", n_md, "WT/PL", n_wt, "calendar", n_cal)
    for k, v in cards.items():
        print(f"  {k}: {v:,.2f}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
