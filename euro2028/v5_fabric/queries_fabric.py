"""Dataflow Gen2 (Power Query M), SQL check and starter DAX for the EURO 2028 Fabric build (Dec 2026).

Source: forces' returns saved in one SharePoint folder. Output: lakehouse tables with lakehouse-friendly names.
Tabs are recognised by name, so the Met's 'MD Wembley', 'WT Tottenham', 'Pan London' and other forces' 'MD' / 'WT' /
'Match Day Resource' / 'Wider Tournament Resources' all work. The venue is the text after MD / WT in the tab name.
"""

QUERIES = [
    ("1", "dim_force", "destination: new table dim_force", r'''
// The six host forces. 'aliases' = words that identify the force in a return's FILE NAME (separate with ;).
// expected_data_tabs = Match Day / Wider Tournament / Pan London tabs the force's template has.
#table(
    type table [force = text, short_name = text, main_venue = text, expected_data_tabs = Int64.Type, aliases = text, sort_order = Int64.Type],
    {
        {"Metropolitan Police Service", "MPS", "Wembley / Tottenham", 5, "Metropolitan;MPS;Met Police;MET", 1},
        {"Greater Manchester Police", "GMP", "Manchester", 2, "Greater Manchester;GMP", 2},
        {"Merseyside Police", "Merseyside", "Everton Stadium", 2, "Merseyside", 3},
        {"Northumbria Police", "Northumbria", "St James' Park", 2, "Northumbria", 4},
        {"West Midlands Police", "WMP", "Villa Park", 2, "West Midlands;WMP", 5},
        {"South Wales Police", "SWP", "Cardiff", 2, "South Wales;SWP", 6}
    })
'''),
    ("2", "fnTabInfo", "function - no destination", r'''
// Tab name -> [page, venue].  page: MD, WT, PL or null (not a data tab).
(TabName as text) as record =>
let
    n = Text.Trim(TabName),
    l = Text.Lower(n),
    page = if Text.Contains(l, "pan london") then "PL"
        else if Text.StartsWith(l, "match day") or Text.StartsWith(l, "md") then "MD"
        else if Text.StartsWith(l, "wider tournament") or Text.StartsWith(l, "wt") then "WT"
        else null,
    prefixes = {"match day resources", "match day resource", "match day", "wider tournament resources",
        "wider tournament resource", "wider tournament", "md", "wt"},
    p = List.First(List.Select(prefixes, each Text.StartsWith(l, _)), ""),
    rest = Text.Trim(Text.Middle(n, Text.Length(p)), {" ", "-", "_", "(", ")"})
in
    [page = page, venue = if page = "PL" then "Pan London" else rest]
'''),
    ("3", "fnReadTab", "function - no destination", r'''
// One tab of one return -> one row per line x risk x day with Officers, Opportunity and Chargeable.
// Page: "MD" (Match Day), "WT" (Wider Tournament) or "PL" (Pan London).
(GridIn as table, Page as text) as table =>
let
    // cells showing #VALUE! / #REF! in a return are read as blank instead of stopping the load
    Grid = Table.ReplaceErrorValues(GridIn, List.Transform(Table.ColumnNames(GridIn), each {_, null})),
    Base = Record.Field([
        MD = [Labels = {3, 4, 5, 6}, First = 7, Days = 4, RankAt = 6],
        WT = [Labels = {3, 4, 5, 6}, First = 7, Days = 1, RankAt = 6],
        PL = [Labels = {1, null, 2, 3}, First = 4, Days = 1, RankAt = 3]], Page),
    // safety: find the column headed "Rank" and shift every position if the sheet does not start at column A
    RankCol = List.First(List.Select(Table.ColumnNames(Grid), (c) => List.Contains(List.Transform(
        List.FirstN(Table.Column(Grid, c), 15), each try Text.Trim(Text.From(_)) otherwise ""), "Rank")), null),
    Shift = if RankCol = null then 0 else Number.From(Text.AfterDelimiter(RankCol, "Column")) - Base[RankAt],
    Col = (n) => if n = null then null else "Column" & Text.From(n + Shift),
    Spec = [Labels = List.Transform(Base[Labels], Col), First = Base[First] + Shift, Days = Base[Days]],
    DataCols = List.Transform({Spec[First] .. Spec[First] + Spec[Days] * 12 - 1}, each "Column" & Text.From(_)),
    Indexed = Table.AddIndexColumn(Grid, "Line", 1, 1, Int64.Type),
    Lab = Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(Indexed,
        "Origin", each try Record.Field(_, Spec[Labels]{0}) otherwise null),
        "Location", each if Spec[Labels]{1} = null then "N/A" else try Record.Field(_, Spec[Labels]{1}) otherwise null),
        "Resource", each try Record.Field(_, Spec[Labels]{2}) otherwise null),
        "Rank", each try Record.Field(_, Spec[Labels]{3}) otherwise null),
    Kept = Table.SelectColumns(Lab, {"Line", "Origin", "Location", "Resource", "Rank"} & DataCols, MissingField.UseNull),
    NoErr = Table.ReplaceErrorValues(Kept, List.Transform(Table.ColumnNames(Kept), each {_, null})),
    Filled = Table.FillDown(NoErr, {"Origin", "Location", "Resource"}),
    Clean = Table.TransformColumns(Filled, {{"Origin", Txt}, {"Location", Txt}, {"Resource", Txt}, {"Rank", Txt}}),
    Lines = Table.SelectRows(Clean, each [Rank] <> "" and [Rank] <> "Rank"
        and (Text.StartsWith([Origin], "Force") or Text.StartsWith([Origin], "Mutual"))),
    Long = Table.UnpivotOtherColumns(Lines, {"Line", "Origin", "Location", "Resource", "Rank"}, "Col", "Raw"),
    Num = Table.SelectRows(Table.AddColumn(Long, "Value", each try Number.From([Raw]) otherwise null), each [Value] <> null),
    Off = Table.AddColumn(Num, "Offset", each Number.From(Text.AfterDelimiter([Col], "Column")) - Spec[First], Int64.Type),
    Risk = Table.AddColumn(Off, "Risk", each {"Low", "Medium", "High", "Super High"}{Number.IntegerDivide([Offset], Spec[Days] * 3)}, type text),
    Day = Table.AddColumn(Risk, "Day", each if Spec[Days] = 4
        then {"MD-2", "MD-1", "MD", "MD+1"}{Number.IntegerDivide(Number.Mod([Offset], 12), 3)} else "WT", type text),
    Meas = Table.AddColumn(Day, "Measure", each {"Officers", "Opportunity", "Chargeable"}{Number.Mod([Offset], 3)}, type text),
    Sum = (t as table, m as text) => List.Sum(Table.SelectRows(t, (r) => r[Measure] = m)[Value]) ?? 0,
    Wide = Table.Group(Meas, {"Line", "Origin", "Location", "Resource", "Rank", "Risk", "Day"}, {
        {"Officers", each Sum(_, "Officers"), type number},
        {"Opportunity", each Sum(_, "Opportunity"), type number},
        {"Chargeable", each Sum(_, "Chargeable"), type number}}),
    Txt = (x) => if x = null then "" else Text.Trim(Text.Replace(Text.From(x), "#(lf)", " "))
in
    Table.AddColumn(Wide, "Page", each Page, type text)
'''),
    ("4", "Returns", "no destination", r'''
// EDIT THE TWO LINES BELOW: your SharePoint site address and the name of the folder holding the returns.
let
    SiteUrl = "https://YOURTENANT.sharepoint.com/sites/YOURSITE",
    FolderName = "EURO2028 Returns",
    Files = SharePoint.Files(SiteUrl, [ApiVersion = 15]),
    InFolder = Table.SelectRows(Files, each Text.EndsWith(Text.TrimEnd([Folder Path], "/"), "/" & FolderName)
        and Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    // which host force is this file? (first force whose alias appears in the file name; else the file name itself)
    Named = Table.AddColumn(InFolder, "force", (f) =>
        let hits = Table.SelectRows(dim_force, (r) => List.AnyTrue(List.Transform(Text.Split(r[aliases], ";"),
                each Text.Trim(_) <> "" and Text.Contains(Text.Lower(f[Name]), Text.Lower(Text.Trim(_))))))
        in if Table.IsEmpty(hits) then Text.BeforeDelimiter(f[Name], ".", {0, RelativePosition.FromEnd}) else hits{0}[force],
        type text),
    Matched = Table.AddColumn(Named, "matched_host_force", each List.Contains(dim_force[force], [force]), type logical),
    // if a force has sent more than one file, only the newest is used
    Latest = Table.AddColumn(Matched, "used", (f) =>
        f[Date modified] = List.Max(Table.SelectRows(Matched, each [force] = f[force])[Date modified]), type logical)
in
    Table.SelectColumns(Latest, {"force", "Name", "Date modified", "matched_host_force", "used", "Content"})
'''),
    ("5", "returns_lines", "destination: new table returns_lines", r'''
// Every line of every used return: force x tab x line x risk x day, with officers and hours.
let
    Used = Table.SelectRows(Returns, each [used]),
    PerFile = Table.AddColumn(Used, "Rows", (f) =>
        let
            Book = Excel.Workbook(f[Content], null, true),
            Sheets = Table.SelectRows(Book, each [Kind] = "Sheet"),
            Info = Table.AddColumn(Sheets, "Info", each fnTabInfo([Name])),
            Data = Table.SelectRows(Info, each [Info][page] <> null),
            Default = List.First(Table.SelectRows(dim_force, each [force] = f[force])[main_venue], ""),
            Read = Table.AddColumn(Data, "R", (s) =>
                let t = fnReadTab(s[Data], s[Info][page]) in
                Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(t,
                    "venue", each if s[Info][venue] = "" then Default else s[Info][venue], type text),
                    "tab", each Text.Trim(s[Name]), type text),
                    "force", each f[force], type text),
                    "file_name", each f[Name], type text),
                    "file_modified", each DateTime.From(f[Date modified]), type datetime))
        in
            Table.Combine(Read[R])),
    All = Table.Combine(PerFile[Rows]),
    Rk = (r as text) as text => let t = Text.Trim(r) in
        if List.Contains({"Sergeants", "Segeant", "Seargant", "Sgt"}, t) then "Sergeant"
        else if List.Contains({"Constables", "PC", "PCs"}, t) then "Constable"
        else if t = "ACC" then "Assistant Chief Constable" else t,
    A1 = Table.AddColumn(All, "rank_clean", each Rk([Rank]), type text),
    A2 = Table.AddColumn(A1, "supplied_by", each if Text.StartsWith([Origin], "Mutual") then "Mutual aid" else "Force supplied", type text),
    A3 = Table.AddColumn(A2, "unit", each
        if Text.Contains([Resource], "Level 3 Public Order") then "BDU"
        else if Text.Contains([Resource], "PSU Commander") or Text.Contains([Resource], "Level 2 PSU") then "PSU"
        else null, type nullable text),
    // number of PSUs / BDUs = officers on the Inspector line of a PSU / BDU block (e.g. 3/9/63 = 3 PSUs)
    A4 = Table.AddColumn(A3, "units", each if [unit] <> null and [rank_clean] = "Inspector" then [Officers] else 0, type number),
    A5 = Table.AddColumn(A4, "opportunity_hours_total", each [Officers] * [Opportunity], type number),
    A6 = Table.AddColumn(A5, "chargeable_hours_total", each [Officers] * [Chargeable], type number),
    A7 = Table.AddColumn(A6, "page_name", each Record.Field([MD = "Match Day", WT = "Wider Tournament", PL = "Pan London"], [Page]), type text),
    A8 = Table.AddColumn(A7, "loaded_at", each DateTimeZone.RemoveZone(DateTimeZone.UtcNow()), type datetime),
    Ren = Table.RenameColumns(A8, {{"Line", "line_no"}, {"Origin", "origin"}, {"Location", "location"},
        {"Resource", "resource"}, {"Rank", "rank_as_entered"}, {"rank_clean", "rank"}, {"Risk", "risk"}, {"Day", "day"},
        {"Officers", "officers"}, {"Opportunity", "opportunity_hours"}, {"Chargeable", "chargeable_hours"}, {"Page", "page"}}),
    Out = Table.SelectColumns(Ren, {"force", "venue", "tab", "page", "page_name", "line_no", "origin", "supplied_by",
        "location", "resource", "rank", "rank_as_entered", "unit", "risk", "day", "officers", "opportunity_hours",
        "chargeable_hours", "units", "opportunity_hours_total", "chargeable_hours_total", "file_name", "file_modified", "loaded_at"})
in
    Table.TransformColumnTypes(Out, {{"line_no", Int64.Type}, {"officers", type number}, {"opportunity_hours", type number},
        {"chargeable_hours", type number}, {"units", type number}})
'''),
    ("6", "returns_files", "destination: new table returns_files", r'''
// One row per file in the folder: which force, which tabs were found, how many lines, whether it was used.
let
    Tabs = Table.AddColumn(Returns, "data_tabs", each
        let names = List.Transform(Table.SelectRows(Excel.Workbook([Content], null, true), each [Kind] = "Sheet")[Name], Text.Trim)
        in Text.Combine(List.Select(names, each fnTabInfo(_)[page] <> null), "; "), type text),
    Count = Table.AddColumn(Tabs, "data_tab_count", each if [data_tabs] = "" then 0 else List.Count(Text.Split([data_tabs], "; ")), Int64.Type),
    Expected = Table.AddColumn(Count, "expected_data_tabs", (f) =>
        List.First(Table.SelectRows(dim_force, each [force] = f[force])[expected_data_tabs], null), type nullable number),
    Sums = Table.Group(returns_lines, {"file_name"}, {{"lines", each Table.RowCount(_), Int64.Type},
        {"officers", each List.Sum([officers]), type number}}),
    J = Table.NestedJoin(Expected, {"Name"}, Sums, {"file_name"}, "S", JoinKind.LeftOuter),
    X = Table.ExpandTableColumn(J, "S", {"lines", "officers"}),
    Z = Table.TransformColumns(X, {{"lines", each _ ?? 0, Int64.Type}, {"officers", each _ ?? 0, type number}}),
    R = Table.RenameColumns(Table.RemoveColumns(Z, {"Content"}), {{"Name", "file_name"}, {"Date modified", "file_modified"}}),
    T = Table.TransformColumnTypes(R, {{"file_modified", type datetime}, {"expected_data_tabs", Int64.Type}})
in
    Table.AddColumn(T, "loaded_at", each DateTimeZone.RemoveZone(DateTimeZone.UtcNow()), type datetime)
'''),
    ("7", "data_quality", "destination: new table data_quality", r'''
// Things to chase. severity "Check" = needs action; "Info" = for awareness. No rows = clean.
let
    L = returns_lines,
    I1 = Table.AddColumn(L, "issue", each
        if [officers] < 0 or [opportunity_hours] < 0 or [chargeable_hours] < 0 then "Negative number"
        else if [officers] = 0 and ([opportunity_hours] > 0 or [chargeable_hours] > 0) then "Hours entered but no officers"
        else if [opportunity_hours] > 24 or [chargeable_hours] > 24 then "More than 24 hours per officer"
        else if [officers] <> Number.Round([officers]) then "Officers not a whole number"
        else null),
    FromLines = Table.SelectRows(I1, each [issue] <> null),
    F = returns_files,
    F1 = Table.AddColumn(F, "issue", each
        if not [matched_host_force] then "File name does not identify a host force"
        else if not [used] then "Older copy ignored"
        else if [expected_data_tabs] <> null and [data_tab_count] < [expected_data_tabs] then "Missing data tabs - found: " & [data_tabs]
        else if [lines] = 0 then "Return has no figures entered"
        else null),
    FromFiles = Table.SelectRows(F1, each [issue] <> null),
    Received = List.Distinct(Table.SelectRows(F, each [used])[force]),
    Missing = List.Select(dim_force[force], each not List.Contains(Received, _)),
    NoReturn = Table.FromColumns({Missing, List.Repeat({"No return received yet"}, List.Count(Missing))}, {"force", "issue"}),
    All = Table.Combine({FromLines, FromFiles, NoReturn}),
    Sev = Table.AddColumn(All, "severity", each if [issue] = "Older copy ignored" then "Info" else "Check"),
    Out = Table.SelectColumns(Sev, {"severity", "force", "file_name", "tab", "line_no", "resource", "rank", "risk", "day", "issue"}, MissingField.UseNull)
in
    Table.TransformColumnTypes(Out, {{"severity", type text}, {"force", type text}, {"file_name", type text}, {"tab", type text},
        {"line_no", Int64.Type}, {"resource", type text}, {"rank", type text}, {"risk", type text}, {"day", type text}, {"issue", type text}})
'''),
    ("8", "dim_risk", "destination: new table dim_risk", r'''
#table(type table [risk = text, risk_order = Int64.Type], {{"Low", 1}, {"Medium", 2}, {"High", 3}, {"Super High", 4}})
'''),
    ("9", "dim_day", "destination: new table dim_day", r'''
#table(type table [day = text, day_name = text, day_order = Int64.Type], {{"MD-2", "Match Day -2", 1},
    {"MD-1", "Match Day -1", 2}, {"MD", "Match Day", 3}, {"MD+1", "Match Day +1", 4}, {"WT", "Tournament day", 5}})
'''),
]

SQL_CHECK = r'''SELECT force, page, COUNT(*) AS line_rows, SUM(officers) AS officers, SUM(units) AS units
FROM returns_lines
GROUP BY force, page
ORDER BY force, page;'''

DAX = [
    ("Total Officers", "SUM ( returns_lines[officers] )", "Whole number"),
    ("MD Officers", 'CALCULATE ( [Total Officers], returns_lines[page] = "MD" )', "Whole number"),
    ("WT Daily Officers", 'CALCULATE ( [Total Officers], returns_lines[page] IN { "WT", "PL" } )', "Whole number"),
    ("PSUs", 'CALCULATE ( SUM ( returns_lines[units] ), returns_lines[unit] = "PSU" )', "Whole number"),
    ("BDUs", 'CALCULATE ( SUM ( returns_lines[units] ), returns_lines[unit] = "BDU" )', "Whole number"),
    ("Mutual Aid Officers", 'CALCULATE ( [Total Officers], returns_lines[supplied_by] = "Mutual aid" )', "Whole number"),
    ("Mutual Aid %", "DIVIDE ( [Mutual Aid Officers], [Total Officers] )", "Percentage"),
    ("Chargeable Hours", "SUM ( returns_lines[chargeable_hours_total] )", "Whole number"),
    ("Opportunity Hours", "SUM ( returns_lines[opportunity_hours_total] )", "Whole number"),
    ("Host Forces", "COUNTROWS ( dim_force )", "Whole number"),
    ("Forces Returned", "CALCULATE ( DISTINCTCOUNT ( returns_files[force] ), returns_files[used] = TRUE (), "
                        "returns_files[matched_host_force] = TRUE () ) + 0", "Whole number"),
    ("Issues to Chase", 'CALCULATE ( COUNTROWS ( data_quality ), data_quality[severity] = "Check" ) + 0', "Whole number"),
]

# Stage 2/3 reference queries (Dec 17). SiteUrl placeholder: use the real site address in Fabric.
REFERENCE_QUERIES = [
    ("10", "Reference", "no destination", r'''
let
    Files = SharePoint.Files("https://YOURTENANT.sharepoint.com/sites/YOURSITE", [ApiVersion = 15]),
    Ref = Table.SelectRows(Files, each Text.EndsWith(Text.TrimEnd([Folder Path], "/"), "/Reference"))
in
    Ref
'''),
    ("11", "fnSheet", "function - no destination", r'''
(FileName as text, SheetName as text) as table =>
let
    Book = Excel.Workbook(Reference{[Name = FileName]}[Content], true, true),
    Data = Book{[Item = SheetName, Kind = "Sheet"]}[Data],
    Rows = Table.SelectRows(Data, each List.NonNullCount(Record.FieldValues(_)) > 0),
    // drop empty unnamed columns (ColumnN) left by old formatting; keep named columns even if blank
    Keep = List.Select(Table.ColumnNames(Rows), each not (Text.StartsWith(_, "Column") and List.NonNullCount(Table.Column(Rows, _)) = 0))
in
    Table.SelectColumns(Rows, Keep)
'''),
]


# Stage 2: rate reference queries (no destination, staging off). Figures live in SharePoint Rates.xlsx only.
RATE_QUERIES = [
    ("12", "ref_host_rates", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "HostRates"),
    Typed = Table.TransformColumnTypes(Src, {
        {"force", type text}, {"rank", type text},
        {"overtime_hourly", type number}, {"annual_employment_cost", type number},
        {"rate_valid_from", type date}, {"status", type text}}),
    Clean = Table.TransformColumns(Typed, {
        {"force", Text.Trim, type text}, {"rank", Text.Trim, type text}})
in
    Clean
'''),
    ("13", "ref_ma_rates", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "MutualAidRates"),
    Typed = Table.TransformColumnTypes(Src, {
        {"rank", type text}, {"overtime_hourly", type number},
        {"rate_valid_from", type date}, {"status", type text}}),
    Clean = Table.TransformColumns(Typed, {{"rank", Text.Trim, type text}})
in
    Clean
'''),
    ("14", "ref_unit_makeup", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "UnitMakeup"),
    Typed = Table.TransformColumnTypes(Src, {
        {"unit", type text}, {"rank", type text}, {"officers", Int64.Type}}),
    Clean = Table.TransformColumns(Typed, {
        {"unit", Text.Trim, type text}, {"rank", Text.Trim, type text}})
in
    Clean
'''),
    ("15", "ref_ma_days", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "MutualAidDays"),
    Typed = Table.TransformColumnTypes(Src, {
        {"day_type", type text}, {"hours", type number}, {"status", type text}}),
    Clean = Table.TransformColumns(Typed, {{"day_type", Text.Trim, type text}})
in
    Clean
'''),
    ("16", "ref_pay_award", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "PayAward"),
    Typed = Table.TransformColumnTypes(Src, {
        {"pay_year", type text}, {"effective_from", type date},
        {"award_pct", type number}, {"status", type text}})
in
    Typed
'''),
    ("17", "ref_settings", "no destination", r'''
let
    Src = fnSheet("Rates.xlsx", "Settings"),
    Clean = Table.TransformColumns(Src, {{"setting", Text.Trim, type text}})
in
    Clean
'''),
    ("18", "fnPayFactor", "function - no destination", r'''
(valid_from as nullable date) as nullable number =>
let
    CostingDate = Date.From(ref_settings{[setting = "costing_date"]}[value]),
    Awards = Table.SelectRows(ref_pay_award, each [award_pct] <> null
        and [effective_from] > valid_from and [effective_from] <= CostingDate),
    Factor = List.Accumulate(Awards[award_pct], 1, (state, pct) => state * (1 + pct))
in
    if valid_from = null then null else Factor
'''),
]


# Stage 3: fixtures (Fixtures.xlsx in the Reference folder). Risk = planned_risk if filled, else the stage default.
FIXTURE_QUERIES = [
    ("19", "ref_stage_defaults", "no destination", r'''
let
    Src = fnSheet("Fixtures.xlsx", "StageDefaults"),
    Typed = Table.TransformColumnTypes(Src, {{"stage", type text}, {"default_risk", type text}}),
    Clean = Table.TransformColumns(Typed, {{"stage", Text.Trim, type text}, {"default_risk", Text.Trim, type text}})
in
    Clean
'''),
    ("20", "ref_fixtures", "destination: new table fixtures (replace)", r'''
let
    Src = fnSheet("Fixtures.xlsx", "Fixtures"),
    Typed = Table.TransformColumnTypes(Src, {
        {"match_date", type date}, {"venue", type text}, {"stage", type text},
        {"fixture", type text}, {"planned_risk", type text}}),
    Clean = Table.TransformColumns(Typed, {
        {"venue", Text.Trim, type text}, {"stage", Text.Trim, type text}, {"fixture", Text.Trim, type text},
        {"planned_risk", each if _ = null or Text.Trim(_) = "" then null else Text.Trim(_), type nullable text}}),
    // Venue -> host force. Venue names match the returns (tab names / dim_force main_venue).
    VenueForce = #table(type table [venue = text, force = text], {
        {"Wembley", "Metropolitan Police Service"}, {"Tottenham", "Metropolitan Police Service"},
        {"Manchester", "Greater Manchester Police"}, {"Everton Stadium", "Merseyside Police"},
        {"St James' Park", "Northumbria Police"}, {"Villa Park", "West Midlands Police"},
        {"Cardiff", "South Wales Police"}}),
    WithForce = Table.AddColumn(Clean, "force",
        each List.First(Table.SelectRows(VenueForce, (v) => v[venue] = [venue])[force], null), type nullable text),
    WithDefault = Table.AddColumn(WithForce, "default_risk",
        each List.First(Table.SelectRows(ref_stage_defaults, (s) => s[stage] = [stage])[default_risk], null), type nullable text),
    WithRisk = Table.AddColumn(WithDefault, "risk",
        each if [planned_risk] <> null then [planned_risk] else [default_risk], type nullable text),
    Sorted = Table.Sort(WithRisk, {{"match_date", Order.Ascending}, {"venue", Order.Ascending}})
in
    Sorted
'''),
]

CALENDAR_QUERIES = [
    ("21", "dim_date", "destination: new table dim_date (replace)", r'''
let
    First = List.Min(ref_fixtures[match_date]),
    Last = List.Max(ref_fixtures[match_date]),
    Start = Date.AddDays(First, -2),
    Dates = List.Dates(Start, Duration.Days(Last - Start) + 2, #duration(1, 0, 0, 0)),
    Base = Table.FromColumns({Dates}, type table [date = date]),
    RiskOrder = (r as nullable text) => List.First(Table.SelectRows(dim_risk, each [risk] = r)[risk_order], null),
    WithRows = Table.AddColumn(Base, "Rows", each Table.SelectRows(ref_fixtures, (f) => f[match_date] = [date])),
    Cols = Table.AddColumn(WithRows, "Info", each [
        day_name = Date.ToText([date], [Format = "dddd", Culture = "en-GB"]),
        day_short = Date.ToText([date], [Format = "ddd", Culture = "en-GB"]),
        date_label = Date.ToText([date], [Format = "ddd dd MMM", Culture = "en-GB"]),
        weekday_no = Date.DayOfWeek([date], Day.Monday) + 1,
        tournament_day = Duration.Days([date] - First) + 1,
        matches = Table.RowCount([Rows]),
        is_match_day = Table.RowCount([Rows]) > 0,
        stages = if Table.RowCount([Rows]) = 0 then null else Text.Combine(List.Distinct([Rows][stage]), ", "),
        day_risk_order = List.Max(List.Transform([Rows][risk], RiskOrder)),
        day_risk = List.First(Table.SelectRows(dim_risk, (k) => k[risk_order] = List.Max(List.Transform([Rows][risk], RiskOrder)))[risk], null)
    ]),
    Expanded = Table.ExpandRecordColumn(Table.RemoveColumns(Cols, {"Rows"}), "Info",
        {"day_name", "day_short", "date_label", "weekday_no", "tournament_day", "matches", "is_match_day", "stages", "day_risk_order", "day_risk"}),
    Typed = Table.TransformColumnTypes(Expanded, {
        {"day_name", type text}, {"day_short", type text}, {"date_label", type text},
        {"weekday_no", Int64.Type}, {"tournament_day", Int64.Type}, {"matches", Int64.Type},
        {"is_match_day", type logical}, {"stages", type text}, {"day_risk_order", Int64.Type}, {"day_risk", type text}})
in
    Typed
'''),
]

# Stage 3: daily plan. Each fixture -> MD-2, MD-1, MD, MD+1 dates. Overlapping windows at a venue are resolved later
# (default rule: larger requirement per line per day).
PLAN_QUERIES = [
    ("22", "md_plan", "no destination", r'''
let
    Offsets = #table(type table [day = text, offset = Int64.Type],
        {{"MD-2", -2}, {"MD-1", -1}, {"MD", 0}, {"MD+1", 1}}),
    Fix = Table.SelectColumns(ref_fixtures, {"match_date", "venue", "force", "stage", "fixture", "risk"}),
    WithOff = Table.AddColumn(Fix, "Off", each Offsets),
    Expanded = Table.ExpandTableColumn(WithOff, "Off", {"day", "offset"}),
    WithDate = Table.AddColumn(Expanded, "date", each Date.AddDays([match_date], [offset]), type date),
    Renamed = Table.RenameColumns(WithDate, {{"risk", "planned_risk"}}),
    Out = Table.SelectColumns(Renamed, {"date", "venue", "force", "day", "match_date", "stage", "fixture", "planned_risk"}),
    Typed = Table.TransformColumnTypes(Out, {{"day", type text}, {"planned_risk", type text}}),
    Sorted = Table.Sort(Typed, {{"date", Order.Ascending}, {"venue", Order.Ascending}, {"match_date", Order.Ascending}})
in
    Sorted
'''),
    ("23", "md_daily", "no destination (feeds daily_lines)", r'''
let
    // Risk scenarios for the dashboard toggle. "As planned" = each fixture's own risk.
    Scenarios = #table(type table [scenario = text, scenario_order = Int64.Type, fixed_risk = nullable text], {
        {"As planned", 0, null}, {"Low", 1, "Low"}, {"Medium", 2, "Medium"}, {"High", 3, "High"}, {"Super High", 4, "Super High"}}),
    PlanX = Table.ExpandTableColumn(Table.AddColumn(md_plan, "S", each Scenarios), "S", {"scenario", "scenario_order", "fixed_risk"}),
    Plan = Table.AddColumn(PlanX, "risk", each if [fixed_risk] = null then [planned_risk] else [fixed_risk], type text),
    // A force with one stadium: all its MD tabs belong to that stadium. The Met: the venue comes from the tab name.
    VenuesByForce = Table.Group(ref_fixtures, {"force"}, {{"venues", each List.Distinct([venue])}}),
    OneVenue = (f as text, v as text) as text =>
        let vs = List.First(Table.SelectRows(VenuesByForce, each [force] = f)[venues], {}) in
        if List.Count(vs) = 1 then vs{0} else v,
    MdLines = Table.SelectRows(returns_lines, each [page] = "MD" and [officers] <> null and [officers] > 0),
    Lines = Table.AddColumn(MdLines, "fixture_venue", each OneVenue([force], [venue]), type text),
    Joined = Table.NestedJoin(Plan, {"force", "venue", "day", "risk"}, Lines, {"force", "fixture_venue", "day", "risk"}, "L", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "L", {"tab", "line_no", "origin", "supplied_by", "location", "resource",
        "rank", "unit", "units", "officers", "opportunity_hours", "chargeable_hours"}),
    // Overlapping match windows at a venue: keep the larger requirement for each line on each date.
    Grouped = Table.Group(Expanded, {"scenario", "scenario_order", "date", "venue", "force", "tab", "line_no"}, {
        {"windows", each Table.RowCount(_), Int64.Type},
        {"Pick", each Table.Max(_, "officers"), type record}}),
    Picked = Table.ExpandRecordColumn(Grouped, "Pick", {"day", "match_date", "stage", "fixture", "risk", "origin",
        "supplied_by", "location", "resource", "rank", "unit", "units", "officers", "opportunity_hours", "chargeable_hours"}),
    Totals = Table.AddColumn(Table.AddColumn(Picked,
        "opportunity_hours_total", each [officers] * ([opportunity_hours] ?? 0), type number),
        "chargeable_hours_total", each [officers] * ([chargeable_hours] ?? 0), type number),
    WithPage = Table.AddColumn(Totals, "page", each "MD", type text),
    Typed = Table.TransformColumnTypes(WithPage, {
        {"day", type text}, {"match_date", type date}, {"stage", type text}, {"fixture", type text}, {"risk", type text},
        {"origin", type text}, {"supplied_by", type text}, {"location", type text}, {"resource", type text},
        {"rank", type text}, {"unit", type text}, {"units", type number}, {"officers", type number},
        {"opportunity_hours", type number}, {"chargeable_hours", type number}})
in
    Typed
'''),
    ("24", "ref_wt_risk_days", "no destination", r'''
let
    Src = fnSheet("Fixtures.xlsx", "WTRiskDays"),
    Typed = Table.TransformColumnTypes(Src, {{"risk", type text}, {"days", Int64.Type}, {"status", type text}}),
    Clean = Table.TransformColumns(Typed, {{"risk", Text.Trim, type text}})
in
    Clean
'''),
    ("25", "wt_lines", "no destination (feeds daily_lines)", r'''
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
'''),
    ("26", "daily_lines", "destination: new table daily_lines (replace)", r'''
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
'''),
    ("27", "dim_scenario", "destination: new table dim_scenario (replace)", r'''
#table(type table [scenario = text, scenario_order = Int64.Type, description = text], {
    {"As planned", 0, "Each match at its planned or stage-default risk; WT at 7 Low / 11 Medium / 11 High / 3 Super High days"},
    {"Low", 1, "Every match and WT day at Low"},
    {"Medium", 2, "Every match and WT day at Medium"},
    {"High", 3, "Every match and WT day at High"},
    {"Super High", 4, "Every match and WT day at Super High"}})
'''),
    ("28", "ma_travel", "destination: new table ma_travel (replace)", r'''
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
'''),
    ("29", "fnRateRank", "function, no destination (used by daily_lines and ma_travel)", r'''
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
'''),
]
