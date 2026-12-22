# EURO 2028: remaining code (from 22 Dec)

Copy each block into the dataflow DF_EURO2028_Returns: Get data > Blank query > Advanced editor > paste > rename.
Every query: **Enable staging unticked**. Destination only where stated. No real figures are in this file.

---

## B12a. Fixtures.xlsx: new tab WTRiskDays

| risk | days | status |
|---|---|---|
| Low | 7 | Confirmed |
| Medium | 11 | Confirmed |
| High | 11 | Confirmed |
| Super High | 3 | Confirmed |

## B12b. ref_wt_risk_days (no destination)
Check: 4 rows, days add up to 32.
```
let
    Src = fnSheet("Fixtures.xlsx", "WTRiskDays"),
    Typed = Table.TransformColumnTypes(Src, {{"risk", type text}, {"days", Int64.Type}, {"status", type text}}),
    Clean = Table.TransformColumns(Typed, {{"risk", Text.Trim, type text}})
in
    Clean
```

## B12c. wt_lines (no destination). Delete wt_daily first if it exists.
Check: As planned rows show days 7/11/11/3 by risk; High rows show days 32; page shows WT and PL.
```
let
    // Wider tournament (WT) and Pan London (PL): old-template method = daily requirement at each risk x days at that risk.
    // "As planned" uses the WTRiskDays split; a fixed scenario puts every WT day at that one risk.
    RiskDays = Table.SelectColumns(ref_wt_risk_days, {"risk", "days"}),
    TotalDays = List.Sum(RiskDays[days]),
    AsPlanned = Table.AddColumn(Table.AddColumn(RiskDays, "scenario", each "As planned", type text), "scenario_order", each 0, Int64.Type),
    Fixed = Table.AddColumn(Table.AddColumn(Table.AddColumn(dim_risk, "scenario", each [risk], type text),
        "scenario_order", each [risk_order], Int64.Type), "days", each TotalDays, Int64.Type),
    ScenRisk = Table.Combine({AsPlanned, Table.SelectColumns(Fixed, {"risk", "days", "scenario", "scenario_order"})}),
    WtLines = Table.SelectRows(returns_lines, each ([page] = "WT" or [page] = "PL") and [officers] <> null and [officers] > 0),
    Joined = Table.NestedJoin(ScenRisk, {"risk"}, WtLines, {"risk"}, "L", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "L", {"venue", "force", "tab", "line_no", "page", "origin", "supplied_by",
        "location", "resource", "rank", "unit", "units", "officers", "opportunity_hours", "chargeable_hours"}),
    Extra = Table.AddColumn(Table.AddColumn(Expanded, "day", each "WT", type text), "windows", each 1, Int64.Type),
    Totals = Table.AddColumn(Table.AddColumn(Table.AddColumn(Extra,
        "officer_days", each [officers] * [days], type number),
        "opportunity_hours_total", each [officers] * ([opportunity_hours] ?? 0) * [days], type number),
        "chargeable_hours_total", each [officers] * ([chargeable_hours] ?? 0) * [days], type number),
    Typed = Table.TransformColumnTypes(Totals, {
        {"venue", type text}, {"force", type text}, {"tab", type text}, {"line_no", Int64.Type}, {"page", type text},
        {"origin", type text}, {"supplied_by", type text}, {"location", type text}, {"resource", type text},
        {"rank", type text}, {"unit", type text}, {"units", type number}, {"officers", type number},
        {"opportunity_hours", type number}, {"chargeable_hours", type number}})
in
    Typed
```

---

## B13-pre. fnRateRank (function, no destination, staging off). Added 22 Dec after Check 2.
Maps return rank wording (Detective Constables, Supt, ...) to rate-card ranks. Test: fnRateRank("Detective Sergeants") = Sergeant.
```
(rank as nullable text) as nullable text =>
let
    // Maps the rank wording used in returns to the rank used on the rate cards.
    // Detective ranks are paid as the matching uniform rank.
    r = if rank = null then "" else Text.Lower(Text.Trim(rank)),
    Map = {
        {{"constable", "constables", "pc", "pcs", "detective constable", "detective constables", "dc", "dcs"}, "Constable"},
        {{"sergeant", "sergeants", "sgt", "ps", "detective sergeant", "detective sergeants", "ds"}, "Sergeant"},
        {{"inspector", "inspectors", "insp", "detective inspector", "detective inspectors", "di"}, "Inspector"},
        {{"chief inspector", "chief inspectors", "ci", "detective chief inspector", "dci"}, "Chief Inspector"},
        {{"superintendent", "superintendents", "supt", "detective superintendent", "det supt"}, "Superintendent"},
        {{"chief superintendent", "chief superintendents", "ch supt", "chief supt", "csupt", "c supt", "detective chief superintendent"}, "Chief Superintendent"}
    },
    Hit = List.First(List.Select(Map, each List.Contains(_{0}, r)), null)
in
    if rank = null then null else if Hit = null then Text.Trim(rank) else Hit{1}
```

## B13a. daily_lines (destination: LH_EURO2028, new table **daily_lines**, Replace)
The main fact table: every line, every date (MD) or WT risk block, every scenario, with cost.
- Force supplied = chargeable hours x host overtime rate (uplifted by pay award).
- Mutual aid = officer-days x working-day hours x national Grade 2 rate x (1 + 5% admin) (uplifted). Travel days are in ma_travel.
- cost_status shows anything not costed (e.g. South Wales "Awaiting host rate").

Check: no error banner; cost_status shows "Costed" for most rows; scenario has 5 values.
```
let
    // One row per line per date (match day) or per WT risk block, for every risk scenario, with cost.
    Admin = Number.From(ref_settings{[setting = "ma_admin_pct"]}[value]),
    WorkHours = ref_ma_days{[day_type = "Working"]}[hours],
    // Rates uplifted by pay awards to the costing date
    HostR = Table.AddColumn(ref_host_rates, "rate_2028", each
        if [overtime_hourly] = null then null else [overtime_hourly] * fnPayFactor([rate_valid_from]), type nullable number),
    MaR = Table.AddColumn(ref_ma_rates, "rate_2028", each
        if [overtime_hourly] = null then null else [overtime_hourly] * fnPayFactor([rate_valid_from]), type nullable number),
    Md = Table.AddColumn(Table.AddColumn(md_daily, "days", each 1, Int64.Type), "officer_days", each [officers], type number),
    All0 = Table.Combine({Md, wt_lines}),
    All = Table.AddColumn(All0, "rate_rank", each fnRateRank([rank]), type text),
    J1 = Table.NestedJoin(All, {"force", "rate_rank"}, Table.SelectColumns(HostR, {"force", "rank", "rate_2028"}), {"force", "rank"}, "H", JoinKind.LeftOuter),
    E1 = Table.ExpandTableColumn(J1, "H", {"rate_2028"}, {"host_rate"}),
    J2 = Table.NestedJoin(E1, {"rate_rank"}, Table.SelectColumns(MaR, {"rank", "rate_2028"}), {"rank"}, "M", JoinKind.LeftOuter),
    E2 = Table.ExpandTableColumn(J2, "M", {"rate_2028"}, {"ma_rate"}),
    // Force supplied: chargeable (extra) hours x host overtime rate.
    // Mutual aid: officer-days x working-day hours x national graded rate x (1 + admin). Travel days are in ma_travel.
    Rate = Table.AddColumn(E2, "hourly_rate", each if [supplied_by] = "Mutual aid" then [ma_rate] else [host_rate], type nullable number),
    Hours = Table.AddColumn(Rate, "costed_hours", each
        if [supplied_by] = "Mutual aid" then [officer_days] * WorkHours else ([chargeable_hours_total] ?? 0), type number),
    Cost = Table.AddColumn(Hours, "cost", each
        if [hourly_rate] = null then null
        else [costed_hours] * [hourly_rate] * (if [supplied_by] = "Mutual aid" then 1 + Admin else 1), type nullable number),
    Status = Table.AddColumn(Cost, "cost_status", each
        if [hourly_rate] <> null then "Costed"
        else if [supplied_by] = "Mutual aid" then "No mutual aid rate for rank"
        else "Awaiting host rate", type text),
    Group = Table.AddColumn(Status, "rank_group", each
        if List.Contains({"Constable", "Sergeant"}, [rate_rank]) then "Constable/Sergeant" else "Inspector and above", type text),
    Out = Table.SelectColumns(Group, {"scenario", "scenario_order", "date", "venue", "force", "page", "day", "risk",
        "match_date", "stage", "fixture", "windows", "days", "tab", "line_no", "origin", "supplied_by", "location",
        "resource", "rank", "rate_rank", "rank_group", "unit", "units", "officers", "officer_days", "opportunity_hours",
        "chargeable_hours", "opportunity_hours_total", "chargeable_hours_total", "costed_hours", "hourly_rate", "cost", "cost_status"}),
    Typed = Table.TransformColumnTypes(Out, {
        {"scenario", type text}, {"scenario_order", Int64.Type}, {"date", type date}, {"venue", type text},
        {"force", type text}, {"page", type text}, {"day", type text}, {"risk", type text}, {"match_date", type date},
        {"stage", type text}, {"fixture", type text}, {"windows", Int64.Type}, {"days", Int64.Type}, {"tab", type text},
        {"line_no", Int64.Type}, {"origin", type text}, {"supplied_by", type text}, {"location", type text},
        {"resource", type text}, {"rank", type text}, {"rate_rank", type text}, {"rank_group", type text}, {"unit", type text},
        {"units", type number}, {"officers", type number}, {"officer_days", type number},
        {"opportunity_hours", type number}, {"chargeable_hours", type number}, {"opportunity_hours_total", type number},
        {"chargeable_hours_total", type number}, {"costed_hours", type number}, {"hourly_rate", type number},
        {"cost", type number}, {"cost_status", type text}})
in
    Typed
```

## B13b. dim_scenario (destination: new table **dim_scenario**, Replace)
Check: 5 rows.
```
#table(type table [scenario = text, scenario_order = Int64.Type, description = text], {
    {"As planned", 0, "Each match at its planned or stage-default risk; WT at 7 Low / 11 Medium / 11 High / 3 Super High days"},
    {"Low", 1, "Every match and WT day at Low"},
    {"Medium", 2, "Every match and WT day at Medium"},
    {"High", 3, "Every match and WT day at High"},
    {"Super High", 4, "Every match and WT day at Super High"}})
```

## B14. ma_travel (destination: new table **ma_travel**, Replace)
Mutual aid travel-in / travel-out days, per scenario, host force and rank, priced at 8 hours each.
Check: no error banner; page shows MD and WT; travel_cost filled for ranks with a mutual aid rate.
```
let
    // Mutual aid travel days. Match days: from each host force's daily mutual aid count by rank,
    // travel in = rise from the day before, travel out = fall to the day after (a zero day = go home and come back).
    // WT: everyone travels in once and out once (peak WT mutual aid by rank).
    Admin = Number.From(ref_settings{[setting = "ma_admin_pct"]}[value]),
    InHours = ref_ma_days{[day_type = "Travel in"]}[hours],
    OutHours = ref_ma_days{[day_type = "Travel out"]}[hours],
    MaR = Table.AddColumn(ref_ma_rates, "rate_2028", each
        if [overtime_hourly] = null then null else [overtime_hourly] * fnPayFactor([rate_valid_from]), type nullable number),
    Dates = List.Sort(dim_date[date]),
    MdMA = Table.SelectRows(md_daily, each [supplied_by] = "Mutual aid"),
    Daily = Table.Group(MdMA, {"scenario", "scenario_order", "force", "rank", "date"}, {{"officers", each List.Sum([officers]), type number}}),
    Groups = Table.Group(Daily, {"scenario", "scenario_order", "force", "rank"}, {{"T", each _, type table}}),
    PerDate = Table.AddColumn(Groups, "Rows", (g) =>
        let
            Counts = List.Transform(Dates, (d) => List.Sum(Table.SelectRows(g[T], each [date] = d)[officers]) ?? 0),
            Prev = {0} & List.RemoveLastN(Counts, 1),
            Next = List.Skip(Counts, 1) & {0},
            Ins = List.Transform(List.Zip({Counts, Prev}), each List.Max({_{0} - _{1}, 0})),
            Outs = List.Transform(List.Zip({Counts, Next}), each List.Max({_{0} - _{1}, 0}))
        in
            Table.FromColumns({Dates, Counts, Ins, Outs},
                type table [date = date, ma_officers = number, travel_in = number, travel_out = number])),
    MdRows = Table.ExpandTableColumn(Table.RemoveColumns(PerDate, {"T"}), "Rows", {"date", "ma_officers", "travel_in", "travel_out"}),
    MdKeep = Table.SelectRows(MdRows, each [travel_in] > 0 or [travel_out] > 0),
    MdPage = Table.AddColumn(MdKeep, "page", each "MD", type text),
    WtMA = Table.SelectRows(wt_lines, each [supplied_by] = "Mutual aid"),
    WtByRisk = Table.Group(WtMA, {"scenario", "scenario_order", "force", "rank", "risk"}, {{"officers", each List.Sum([officers]), type number}}),
    WtPeak = Table.Group(WtByRisk, {"scenario", "scenario_order", "force", "rank"}, {{"ma_officers", each List.Max([officers]), type number}}),
    WtRows = Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(WtPeak,
        "date", each null, type nullable date),
        "travel_in", each [ma_officers], type number),
        "travel_out", each [ma_officers], type number),
        "page", each "WT", type text),
    All0 = Table.Combine({MdPage, WtRows}),
    All = Table.AddColumn(All0, "rate_rank", each fnRateRank([rank]), type text),
    J = Table.NestedJoin(All, {"rate_rank"}, Table.SelectColumns(MaR, {"rank", "rate_2028"}), {"rank"}, "M", JoinKind.LeftOuter),
    E = Table.ExpandTableColumn(J, "M", {"rate_2028"}, {"hourly_rate"}),
    Hrs = Table.AddColumn(E, "travel_hours", each [travel_in] * InHours + [travel_out] * OutHours, type number),
    Cost = Table.AddColumn(Hrs, "travel_cost", each
        if [hourly_rate] = null then null else [travel_hours] * [hourly_rate] * (1 + Admin), type nullable number),
    Typed = Table.TransformColumnTypes(Cost, {
        {"scenario", type text}, {"scenario_order", Int64.Type}, {"force", type text}, {"rank", type text}, {"rate_rank", type text},
        {"date", type date}, {"ma_officers", type number}, {"travel_in", type number}, {"travel_out", type number},
        {"page", type text}, {"hourly_rate", type number}, {"travel_hours", type number}, {"travel_cost", type number}})
in
    Typed
```

## B15. Publish and check
1. Save, run & close. Wait for the green tick. (If the run is slow, tick Enable staging on **md_daily** only and run again.)
2. Lakehouse should show: daily_lines, dim_scenario, ma_travel (plus the 8 existing tables).
3. SQL endpoint > New SQL query > paste and run each:

```sql
-- 1. Totals by scenario and page
SELECT scenario, page, COUNT(*) AS line_rows, SUM(officer_days) AS officer_days, ROUND(SUM(cost), 0) AS cost
FROM daily_lines
GROUP BY scenario, page
ORDER BY scenario, page;

-- 2. What is not costed yet (As planned)
SELECT force, supplied_by, rank, cost_status, COUNT(*) AS line_rows, SUM(officer_days) AS officer_days
FROM daily_lines
WHERE scenario = 'As planned' AND cost_status <> 'Costed'
GROUP BY force, supplied_by, rank, cost_status
ORDER BY force, rank;

-- 3. Cross-check: Merseyside on its first match day (11/06, no overlap). The two numbers must match.
SELECT
  (SELECT SUM(officers) FROM daily_lines
   WHERE scenario = 'As planned' AND force = 'Merseyside Police' AND date = '2028-06-11') AS daily_lines_officers,
  (SELECT SUM(officers) FROM returns_lines
   WHERE force = 'Merseyside Police' AND page = 'MD' AND day = 'MD' AND risk = 'Medium' AND officers > 0) AS returns_officers;

-- 4. Mutual aid travel by scenario
SELECT scenario, page, SUM(travel_in) AS travel_in, SUM(travel_out) AS travel_out, ROUND(SUM(travel_cost), 0) AS travel_cost
FROM ma_travel
GROUP BY scenario, page
ORDER BY scenario, page;
```
Expected: query 3 returns two equal numbers. Query 2 lists only South Wales / ranks without rates.

---

## C. Semantic model SM_EURO2028 (web, Editing mode)

**C1. Add tables:** Edit tables > tick daily_lines, ma_travel, dim_scenario, dim_date, fixtures > Confirm.

**C2. Relationships** (all many-to-one, single direction, dimension on the "one" side):
- daily_lines[scenario] -> dim_scenario[scenario]
- daily_lines[date] -> dim_date[date]
- daily_lines[force] -> dim_force[force]
- daily_lines[risk] -> dim_risk[risk]
- daily_lines[day] -> dim_day[day]
- ma_travel[scenario] -> dim_scenario[scenario]
- ma_travel[date] -> dim_date[date]
- ma_travel[force] -> dim_force[force]
- fixtures[match_date] -> dim_date[date]
- fixtures[force] -> dim_force[force]
- data_quality[day] -> dim_day[day]   (colleague's suggestion, via shared dimension)
- data_quality[risk] -> dim_risk[risk]

**C3. Sort by:** dim_scenario[scenario] by scenario_order; dim_date[date_label] and day_name by date / weekday_no.

**C4. Formats:** dim_date[date] and fixtures[match_date] format **dd/mm/yyyy**. Cost measures **£#,0**. Officer measures **#,0**.

**C5. Measures** (put them on daily_lines; one New measure each):
```
Scenario Selected = SELECTEDVALUE ( dim_scenario[scenario], "As planned" )

Officer Days =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( daily_lines[officer_days] ), dim_scenario[scenario] = s )

Match Day Officers =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( daily_lines[officers] ), dim_scenario[scenario] = s, daily_lines[page] = "MD" )

Peak Daily Officers = MAXX ( VALUES ( dim_date[date] ), [Match Day Officers] )

Mutual Aid Officer Days = CALCULATE ( [Officer Days], daily_lines[supplied_by] = "Mutual aid" )

Peak Daily Mutual Aid = MAXX ( VALUES ( dim_date[date] ), CALCULATE ( [Match Day Officers], daily_lines[supplied_by] = "Mutual aid" ) )

Peak PSUs =
VAR s = [Scenario Selected]
RETURN MAXX ( VALUES ( dim_date[date] ),
    CALCULATE ( SUM ( daily_lines[units] ), dim_scenario[scenario] = s, daily_lines[page] = "MD", daily_lines[unit] = "PSU" ) )

Peak BDUs =
VAR s = [Scenario Selected]
RETURN MAXX ( VALUES ( dim_date[date] ),
    CALCULATE ( SUM ( daily_lines[units] ), dim_scenario[scenario] = s, daily_lines[page] = "MD", daily_lines[unit] = "BDU" ) )

Core (Low) = CALCULATE ( SUM ( daily_lines[officers] ), dim_scenario[scenario] = "Low", daily_lines[page] = "MD" )

Medium Uplift = CALCULATE ( SUM ( daily_lines[officers] ), dim_scenario[scenario] = "Medium", daily_lines[page] = "MD" ) - [Core (Low)]

High Uplift =
CALCULATE ( SUM ( daily_lines[officers] ), dim_scenario[scenario] = "High", daily_lines[page] = "MD" )
    - CALCULATE ( SUM ( daily_lines[officers] ), dim_scenario[scenario] = "Medium", daily_lines[page] = "MD" )

Host Overtime Cost =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( daily_lines[cost] ), dim_scenario[scenario] = s, daily_lines[supplied_by] = "Force supplied" )

Host OT Cost Insp and Above = CALCULATE ( [Host Overtime Cost], daily_lines[rank_group] = "Inspector and above" )

Mutual Aid Working Cost =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( daily_lines[cost] ), dim_scenario[scenario] = s, daily_lines[supplied_by] = "Mutual aid" )

Mutual Aid Travel Cost =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( ma_travel[travel_cost] ), dim_scenario[scenario] = s )

Mutual Aid Travel Days =
VAR s = [Scenario Selected]
RETURN CALCULATE ( SUM ( ma_travel[travel_in] ) + SUM ( ma_travel[travel_out] ), dim_scenario[scenario] = s )

Total Cost = [Host Overtime Cost] + [Mutual Aid Working Cost] + [Mutual Aid Travel Cost]

Uncosted Rows =
VAR s = [Scenario Selected]
RETURN CALCULATE ( COUNTROWS ( daily_lines ), dim_scenario[scenario] = s, daily_lines[cost_status] <> "Costed" )

Match Days = CALCULATE ( COUNTROWS ( dim_date ), dim_date[is_match_day] = TRUE () )

Budget = 0
```
Notes: Budget is a placeholder until management gives the figure. WT rows have no date, so they appear in totals
for "Whole period" and drop out when specific dates are picked.

---

## D/E. No more code
Report pages (Returns, Data quality, Resources, Costs), theme, banner, app, refresh and the South Wales demo upload
are all clicks; steps will be given one at a time.
