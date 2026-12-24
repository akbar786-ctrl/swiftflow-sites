"""Builds the Power BI theme and page backgrounds for the EURO 2028 report.

Palette from the colleague's design guide. Page canvas 1280 x 720 (Power BI 16:9);
images drawn at 2x for sharpness. Layout coordinates are listed in LAYOUT.md so
visuals can be placed exactly (Format > General > Properties > Size/Position).
Run: python3 euro2028/v5_fabric/report_assets/make_assets.py
"""
import json
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent
S = 2  # scale
W, H = 1280, 720

PRIMARY, SECONDARY, TEAL = "#012A6E", "#011A46", "#0B7489"
PANEL_BORDER, CANVAS = "#C6D9EA", "#EEF3F9"
GOOD, GOOD_BG, BAD, BAD_BG = "#477F4E", "#C9DFC6", "#C51D1B", "#EBAEAB"
WATCH, WATCH_BG, TOURN, NODATA = "#E57311", "#F8D3B2", "#803E9D", "#80899F"

FB = "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
FR = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
font = lambda size, bold=True: ImageFont.truetype(FB if bold else FR, size * S)

HEADER = (0, 0, W, 64)
FILTERS_Y = (72, 116)
STRIP = (16, 122, W - 16, 146)
KPI_Y = (154, 246)
FOOTER = (0, 698, W, H)

def r(box):
    return tuple(v * S for v in box)

def panel(d, box, title=None):
    d.rounded_rectangle(r(box), radius=8 * S, fill="white", outline=PANEL_BORDER, width=S)
    if title:
        x0, y0, x1, _ = box
        d.rounded_rectangle(r((x0, y0, x0 + 12 + len(title) * 7.6, y0 + 24)), radius=6 * S, fill=PRIMARY)
        d.text(((x0 + 10) * S, (y0 + 5) * S), title, font=font(11), fill="white")

def page(name, title, subtitle, kpis, sections, filters, badge=True):
    img = Image.new("RGB", (W * S, H * S), CANVAS)
    d = ImageDraw.Draw(img)
    # header band with teal accent
    d.rectangle(r(HEADER), fill=PRIMARY)
    d.polygon([((W * 0.16) * S, 0), ((W * 0.30) * S, 0), ((W * 0.22) * S, 64 * S), ((W * 0.08) * S, 64 * S)], fill=SECONDARY)
    d.rectangle(r((0, 62, W, 64)), fill=TEAL)
    tw = d.textlength(title, font=font(24))
    d.text(((W * S - tw) / 2, 10 * S), title, font=font(24), fill="white")
    sw = d.textlength(subtitle, font=font(12, False))
    d.text(((W * S - sw) / 2, 40 * S), subtitle, font=font(12, False), fill="#DCE6F2")
    # filter slots
    n = len(filters)
    gap, x = 10, 16
    reset_w = 120
    slots = []
    slot_w = (W - 32 - reset_w - gap * n) / n
    for label in filters:
        box = (x, FILTERS_Y[0], x + slot_w, FILTERS_Y[1])
        slots.append((label, box))
        d.rounded_rectangle(r(box), radius=6 * S, fill="white", outline=PANEL_BORDER, width=S)
        d.text(((x + 10) * S, (FILTERS_Y[0] + 4) * S), label.upper(), font=font(8), fill=PRIMARY)
        x += slot_w + gap
    d.rounded_rectangle(r((W - 16 - reset_w, FILTERS_Y[0] + 4, W - 16, FILTERS_Y[1] - 4)), radius=6 * S, fill=PRIMARY)
    rw = d.textlength("RESET FILTERS", font=font(10)) / S
    d.text(((W - 16 - reset_w / 2 - rw / 2) * S, (FILTERS_Y[0] + 15) * S), "RESET FILTERS", font=font(10), fill="white")
    # status strip + provisional badge
    d.rounded_rectangle(r(STRIP), radius=6 * S, fill=PRIMARY)
    bw = 0
    if badge:
        txt = "PROVISIONAL RISK: PLANNING ASSUMPTIONS"
        bw = d.textlength(txt, font=font(9)) / S + 20
        d.rounded_rectangle(r((STRIP[2] - 6 - bw, STRIP[1] + 4, STRIP[2] - 6, STRIP[3] - 4)), radius=4 * S, fill=WATCH)
        d.text(((STRIP[2] - 6 - bw + 10) * S, (STRIP[1] + 7) * S), txt, font=font(9), fill="white")
    # KPI tiles
    k = len(kpis)
    kw = (W - 32 - gap * (k - 1)) / k
    x = 16
    tiles = []
    for colour in kpis:
        tiles.append((x, KPI_Y[0], x + kw, KPI_Y[1]))
        d.rounded_rectangle(r((x, KPI_Y[0], x + kw, KPI_Y[1])), radius=8 * S, fill="white", outline=PANEL_BORDER, width=S)
        d.rectangle(r((x + 1, KPI_Y[0] + 8, x + 5, KPI_Y[1] - 8)), fill=colour)
        x += kw + gap
    for box, t in sections:
        panel(d, box, t)
    # footer
    d.rectangle(r(FOOTER), fill=PRIMARY)
    fw = d.textlength("OFFICIAL", font=font(11))
    d.text(((W * S - fw) / 2, 703 * S), "OFFICIAL", font=font(11), fill="white")
    d.text((16 * S, 704 * S), "EURO 2028 Demand and Resourcing  |  NPoCC", font=font(9, False), fill="#DCE6F2")
    img.save(OUT / f"bg_{name}.png", optimize=True)
    return dict(slots=slots, reset=(W - 16 - reset_w, FILTERS_Y[0] + 4, W - 16, FILTERS_Y[1] - 4),
                strip=(STRIP[0] + 8, STRIP[1], STRIP[2] - 12 - bw, STRIP[3]), tiles=tiles, sections=sections)

TOP = (254, 476)
BOT = (484, 690)
STD_FILTERS = ["Dates", "Host force", "Risk scenario", "Page (MD / WT / PL)", "Resource"]
PAGES = [
    ("resources", "RESOURCES", "Officer demand by day, function and risk level",
     [PRIMARY, TEAL, TOURN, SECONDARY],
     [((16, TOP[0], 836, TOP[1]), "DAILY DEPLOYMENT BY RISK LEVEL"),
      ((846, TOP[0], 1264, TOP[1]), "OFFICERS BY RESOURCE"),
      ((16, BOT[0], 336, BOT[1]), "DAYS AT EACH RISK LEVEL"),
      ((346, BOT[0], 1264, BOT[1]), "DEPLOYMENT SHEET")], STD_FILTERS),
    ("costs", "COSTS", "Host force overtime and mutual aid costs (provisional)",
     [PRIMARY, TEAL, TOURN, SECONDARY],
     [((16, TOP[0], 836, TOP[1]), "DAILY COST BY SUPPLY TYPE"),
      ((846, TOP[0], 1264, TOP[1]), "COST BY RESOURCE"),
      ((16, BOT[0], 336, BOT[1]), "COST BY FORCE"),
      ((346, BOT[0], 1264, BOT[1]), "COST SHEET")], STD_FILTERS),
    ("returns", "RETURNS", "Which forces have returned, when and what",
     [PRIMARY, GOOD, WATCH, NODATA],
     [((16, TOP[0], 636, BOT[1]), "RETURNS BY FORCE"),
      ((646, TOP[0], 1264, TOP[1]), "OFFICERS BY FORCE AND PAGE"),
      ((646, BOT[0], 1264, BOT[1]), "FILES RECEIVED")], ["Host force", "Page (MD / WT / PL)", "File"], False),
    ("data_quality", "DATA QUALITY", "Checks on returned data before it is relied on",
     [BAD, WATCH, PRIMARY, NODATA],
     [((16, TOP[0], 636, TOP[1]), "ISSUES BY CHECK"),
      ((646, TOP[0], 1264, TOP[1]), "ISSUES BY FORCE"),
      ((16, BOT[0], 1264, BOT[1]), "ISSUE LIST")], ["Host force", "Check", "Severity"], False),
]

def pos(b, pad_top=0, inset=0):
    x0, y0, x1, y1 = b
    return f"X {round(x0 + inset)}, Y {round(y0 + pad_top + inset)}, W {round(x1 - x0 - 2 * inset)}, H {round(y1 - y0 - pad_top - 2 * inset)}"

lines = ["# Report layout (canvas 1280 x 720)", "",
         "Place each visual at these values: select visual > Format > General > Properties > Size and Position.",
         "Generated by make_assets.py; re-run it if the layout changes.", ""]
for p in PAGES:
    L = page(*p)
    lines += [f"## {p[1].title()} (background bg_{p[0]}.png)", ""]
    for label, b in L["slots"]:
        lines.append(f"- Slicer **{label}**: {pos((b[0], b[1] + 14, b[2], b[3]), inset=2)}")
    lines.append(f"- Reset button (transparent, over the drawn button): {pos(L['reset'])}")
    lines.append(f"- Status line card (left part of the blue strip): {pos(L['strip'])}")
    for i, t in enumerate(L["tiles"], 1):
        lines.append(f"- KPI card {i}: {pos((t[0] + 8, t[1], t[2], t[3]), inset=4)}")
    for b, t in L["sections"]:
        lines.append(f"- **{t.title()}**: {pos(b, pad_top=26, inset=6)}")
    lines.append("")
(OUT / "LAYOUT.md").write_text("\n".join(lines))

theme = {
    "name": "NPoCC EURO 2028",
    "dataColors": [PRIMARY, TEAL, TOURN, GOOD, WATCH, BAD, NODATA, SECONDARY,
                   "#4F6FA8", "#5FA9B8", "#B48AC6", "#8DB592"],
    "foreground": SECONDARY, "foregroundNeutralSecondary": "#4A5670",
    "background": "#FFFFFF", "backgroundLight": CANVAS, "backgroundNeutral": PANEL_BORDER,
    "tableAccent": PRIMARY,
    "good": GOOD, "neutral": WATCH, "bad": BAD,
    "maximum": PRIMARY, "center": PANEL_BORDER, "minimum": "#FFFFFF",
    "textClasses": {
        "callout": {"fontSize": 26, "fontFace": "Segoe UI Semibold", "color": PRIMARY},
        "title": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": PRIMARY},
        "header": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": PRIMARY},
        "label": {"fontSize": 10, "fontFace": "Segoe UI", "color": SECONDARY},
    },
    "visualStyles": {
        "*": {"*": {
            "background": [{"show": False}],
            "border": [{"show": False}],
            "dropShadow": [{"show": False}],
            "title": [{"show": False, "fontColor": {"solid": {"color": PRIMARY}}}],
        }},
        "page": {"*": {
            "background": [{"transparency": 0}],
            "outspace": [{"color": {"solid": {"color": CANVAS}}}],
        }},
        "slicer": {"*": {
            "background": [{"show": False}],
            "header": [{"show": False}],
            "items": [{"fontColor": {"solid": {"color": SECONDARY}}}],
        }},
        "tableEx": {"*": {
            "columnHeaders": [{"backColor": {"solid": {"color": PRIMARY}}, "fontColor": {"solid": {"color": "#FFFFFF"}}}],
            "values": [{"backColorPrimary": {"solid": {"color": "#FFFFFF"}},
                        "backColorSecondary": {"solid": {"color": CANVAS}}}],
        }},
    },
}
(OUT / "NPoCC_EURO2028_theme.json").write_text(json.dumps(theme, indent=2))
print("ok")
