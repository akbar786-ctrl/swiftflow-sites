"""Power Query (M) and DAX for the EURO 2028 dashboard - final collection template (Dec 2026).

The queries read each force's return directly: the labels on the sheet (origin, location, resource, rank) say what
each line is, and the column position says risk level, day and measure. No row map is needed, so small layout edits
(rows added within a section) do not break the load.
"""

QUERIES = [
    ("01", "ReturnsFolder", "parameter", r'''
"C:\EURO2028\Returns\" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
'''),
    ("02", "ReferenceFile", "parameter", r'''
"C:\EURO2028\EURO_2028_Reference.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
'''),
    ("03", "fnRef", "function", r'''
(TableName as text) as table =>
let
    Book = Excel.Workbook(File.Contents(ReferenceFile), null, true),
    Found = Table.SelectRows(Book, each [Kind] = "Table" and [Item] = TableName)
in
    if Table.IsEmpty(Found) then error Error.Record("Reference table missing", TableName) else Found{0}[Data]
'''),
    ("04", "Ref_Rates", "do not load", r'''
Table.SelectRows(Table.TransformColumnTypes(fnRef("tblRates"),
    {{"Supplied by", type text}, {"Rank", type text}, {"Hourly rate", type number}}), each [Rank] <> null)
'''),
    ("05", "Ref_UnitRates", "do not load", r'''
Table.SelectRows(Table.TransformColumnTypes(fnRef("tblUnitRates"),
    {{"Supplied by", type text}, {"Unit", type text}, {"Daily rate", type number}}), each [Unit] <> null)
'''),
    ("06", "Ref_WTDays", "do not load", r'''
Table.SelectRows(Table.TransformColumnTypes(fnRef("tblWTDays"), {{"Risk", type text}, {"Days", type number}}),
    each [Risk] <> null)
'''),
    ("07", "Ref_Fixtures", "do not load", r'''
let
    T = Table.SelectRows(fnRef("tblFixtures"), each [Date] <> null and [Force] <> null and [Risk] <> null)
in
    Table.TransformColumns(T, {{"Fixture", each Text.From(_ ?? ""), type text}, {"Date", Date.From, type date},
        {"Venue", each Text.Trim(Text.From(_ ?? "")), type text}, {"Risk", each Text.Trim(Text.From(_)), type text},
        {"Force", each Text.Trim(Text.From(_)), type text}})
'''),
    ("08", "fnReadTab", "function", r'''
// One tab of one return -> one row per line x risk x day with Officers, Opportunity and Chargeable.
// Page: "MD" (Match Day), "WT" (Wider Tournament) or "PL" (Pan London).
(Grid as table, Page as text) as table =>
let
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
    Filled = Table.FillDown(Kept, {"Origin", "Location", "Resource"}),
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
    Slim = Table.SelectColumns(Meas, {"Line", "Origin", "Location", "Resource", "Rank", "Risk", "Day", "Measure", "Value"}),
    Wide = Table.Pivot(Slim, {"Officers", "Opportunity", "Chargeable"}, "Measure", "Value", List.Sum),
    Zeros = Table.TransformColumns(Wide, {{"Officers", each _ ?? 0, type number},
        {"Opportunity", each _ ?? 0, type number}, {"Chargeable", each _ ?? 0, type number}}),
    Txt = (x) => if x = null then "" else Text.Trim(Text.Replace(Text.From(x), "#(lf)", " "))
in
    Table.AddColumn(Zeros, "Page", each Page, type text)
'''),
    ("09", "Returns", "do not load", r'''
// Every .xlsx in the returns folder; the file name (without .xlsx) is the force.
let
    Files = Table.SelectRows(Folder.Files(ReturnsFolder),
        each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    Force = Table.AddColumn(Files, "Force", each Text.Trim(Text.BeforeDelimiter([Name], ".", {0, RelativePosition.FromEnd})), type text)
in
    Table.SelectColumns(Force, {"Force", "Name", "Content"})
'''),
    ("10", "Lines", "do not load", r'''
// Reads every data tab of every return. Tabs are found by name: "Match Day Resource", "Wider Tournament ...",
// "Pan London"; a venue after " - " in the tab name (e.g. "Match Day Resource - Wembley") is kept as Venue.
let
    PerFile = Table.AddColumn(Returns, "Tabs", (f) =>
        let
            Book = Excel.Workbook(f[Content], null, true),
            Sheets = Table.SelectRows(Book, each [Kind] = "Sheet"),
            Typed = Table.AddColumn(Sheets, "Page", each
                let n = Text.Trim([Name]) in
                if Text.StartsWith(n, "Match Day") then "MD"
                else if Text.StartsWith(n, "Wider Tournament") then "WT"
                else if Text.StartsWith(n, "Pan London") then "PL" else null),
            Data = Table.SelectRows(Typed, each [Page] <> null),
            Read = Table.AddColumn(Data, "Rows", (s) =>
                let
                    t = fnReadTab(s[Data], s[Page]),
                    v = Text.Trim(Text.AfterDelimiter(Text.Trim(s[Name]), " - "))
                in
                    Table.AddColumn(Table.AddColumn(Table.AddColumn(t, "Venue", each v, type text),
                        "Tab", each Text.Trim(s[Name]), type text), "Force", each f[Force], type text))
        in
            Table.Combine(Read[Rows])),
    All = Table.Combine(PerFile[Tabs])
in
    Table.Buffer(All)
'''),
    ("11", "fnCost", "function", r'''
// Lines -> costed lines.
//   Public Order (PSU Commander / Level 2 PSU Officer = PSU, Level 3 Public Order = BDU): number of units = officers on
//   the Inspector line; cost = units x daily unit rate. Sergeant / Constable lines count officers, cost 0 (in the unit).
//   Everything else: chargeable cost = officers x chargeable hours x hourly rate; opportunity cost likewise.
//   Cost (legacy)  = chargeable cost + unit cost.   Cost (agreed) = legacy + opportunity cost on In Stadium lines.
(L as table) as table =>
let
    Rk = (r as text) as text => let t = Text.Trim(r) in
        if List.Contains({"Sergeants", "Segeant", "Seargant"}, t) then "Sergeant"
        else if t = "Constables" then "Constable" else if t = "ACC" then "Assistant Chief Constable" else t,
    A1 = Table.AddColumn(L, "Supplied by", each if Text.StartsWith([Origin], "Mutual") then "Mutual aid" else "Force supplied", type text),
    A2 = Table.TransformColumns(A1, {{"Rank", Rk, type text}}),
    A3 = Table.AddColumn(A2, "Unit", each
        if Text.Contains([Resource], "Level 3 Public Order") then "BDU"
        else if Text.Contains([Resource], "PSU Commander") or Text.Contains([Resource], "Level 2 PSU") then "PSU" else null, type nullable text),
    A4 = Table.AddColumn(A3, "Units", each if [Unit] <> null and [Rank] = "Inspector" then [Officers] else 0, type number),
    J1 = Table.NestedJoin(A4, {"Supplied by", "Rank"}, Ref_Rates, {"Supplied by", "Rank"}, "R", JoinKind.LeftOuter),
    A5 = Table.AddColumn(J1, "Hourly rate", each if Table.IsEmpty([R]) then 0 else [R]{0}[Hourly rate], type number),
    J2 = Table.NestedJoin(Table.RemoveColumns(A5, {"R"}), {"Supplied by", "Unit"}, Ref_UnitRates, {"Supplied by", "Unit"}, "U", JoinKind.LeftOuter),
    A6 = Table.AddColumn(J2, "Unit rate", each if Table.IsEmpty([U]) then 0 else [U]{0}[Daily rate], type number),
    A7 = Table.AddColumn(Table.RemoveColumns(A6, {"U"}), "Chargeable cost", each if [Unit] = null then [Officers] * [Chargeable] * [Hourly rate] else 0, type number),
    A8 = Table.AddColumn(A7, "Opportunity cost", each if [Unit] = null then [Officers] * [Opportunity] * [Hourly rate] else 0, type number),
    A9 = Table.AddColumn(A8, "Unit cost", each [Units] * [Unit rate], type number),
    B1 = Table.AddColumn(A9, "Cost (legacy)", each [Chargeable cost] + [Unit cost], type number),
    B2 = Table.AddColumn(B1, "Cost (agreed)", each [#"Cost (legacy)"] + (if [Location] = "In Stadium" then [Opportunity cost] else 0), type number),
    B3 = Table.AddColumn(B2, "Chargeable hours total", each [Officers] * [Chargeable], type number),
    B4 = Table.AddColumn(B3, "Opportunity hours total", each [Officers] * [Opportunity], type number)
in
    B4
'''),
    ("12", "MD_Fact", "LOAD", r'''
// Match Day: what ONE fixture needs, per force / line / risk / day.
fnCost(Table.SelectRows(Lines, each [Page] = "MD"))
'''),
    ("13", "WT_Fact", "LOAD", r'''
// Wider Tournament and Pan London: a typical day, and the tournament total (x days at each risk level).
let
    Daily = fnCost(Table.SelectRows(Lines, each [Page] <> "MD")),
    J = Table.NestedJoin(Daily, {"Risk"}, Ref_WTDays, {"Risk"}, "D", JoinKind.LeftOuter),
    Days = Table.AddColumn(J, "Days at risk level", each if Table.IsEmpty([D]) then 0 else [D]{0}[Days], type number),
    T1 = Table.AddColumn(Table.RemoveColumns(Days, {"D"}), "Officer days (tournament)", each [Officers] * [Days at risk level], type number),
    T2 = Table.AddColumn(T1, "Units days (tournament)", each [Units] * [Days at risk level], type number),
    T3 = Table.AddColumn(T2, "Cost legacy (tournament)", each [#"Cost (legacy)"] * [Days at risk level], type number),
    T4 = Table.AddColumn(T3, "Cost agreed (tournament)", each [#"Cost (agreed)"] * [Days at risk level], type number)
in
    T4
'''),
    ("14", "Calendar_Fact", "LOAD", r'''
// Match Day figures placed on real dates from the fixture list (Force = return file name; Venue blank = any tab).
// Where two fixtures' days fall on one date for a force at one risk level, ONE day is used: MD > MD-1 > MD-2 > MD+1.
let
    Offsets = #table(type table [Day = text, Offset = number, Priority = number],
        {{"MD", 0, 1}, {"MD-1", -1, 2}, {"MD-2", -2, 3}, {"MD+1", 1, 4}}),
    F1 = Table.ExpandTableColumn(Table.AddColumn(Ref_Fixtures, "O", each Offsets), "O", {"Day", "Offset", "Priority"}),
    F2 = Table.AddColumn(F1, "Calendar date", each Date.AddDays([Date], [Offset]), type date),
    Best = Table.Group(F2, {"Force", "Venue", "Calendar date", "Risk"}, {
        {"Day", each Table.Sort(_, {{"Priority", Order.Ascending}}){0}[Day], type text},
        {"Fixtures", each Text.Combine(List.Distinct([Fixture]), ", "), type text}}),
    J = Table.NestedJoin(MD_Fact, {"Force", "Risk", "Day"}, Best, {"Force", "Risk", "Day"}, "C", JoinKind.Inner),
    X = Table.ExpandTableColumn(J, "C", {"Venue", "Calendar date", "Fixtures"}, {"Fixture venue", "Calendar date", "Fixtures"})
in
    Table.SelectRows(X, each [Venue] = "" or [Fixture venue] = "" or Text.Contains([Venue], [Fixture venue]) or Text.Contains([Fixture venue], [Venue]))
'''),
    ("15", "DataQuality", "LOAD", r'''
// Things to chase before trusting the figures. Empty = clean.
let
    L = Lines,
    I1 = Table.AddColumn(L, "Issue", each
        if [Officers] = 0 and ([Opportunity] > 0 or [Chargeable] > 0) then "Hours entered but no officers"
        else if [Opportunity] > 24 or [Chargeable] > 24 then "More than 24 hours per officer"
        else if [Officers] <> Number.Round([Officers]) then "Officers not a whole number"
        else null, type nullable text),
    I2 = Table.SelectRows(I1, each [Issue] <> null),
    Out = Table.SelectColumns(I2, {"Force", "Tab", "Line", "Resource", "Rank", "Risk", "Day", "Issue"}),
    Known = List.Distinct(Lines[Force]),
    Missing = Table.FromRecords(List.Transform(List.Select(List.Distinct(Ref_Fixtures[Force]), each not List.Contains(Known, _)),
        each [Force = _, Tab = "Fixtures", Line = null, Resource = "", Rank = "", Risk = "", Day = "",
              Issue = "Force on the fixture list has no return (name must match the file name)"]))
in
    Table.Combine({Out, Missing})
'''),
    ("16", "DimRisk", "LOAD", r'''
#table(type table [Risk = text, #"Risk order" = Int64.Type], {{"Low", 1}, {"Medium", 2}, {"High", 3}, {"Super High", 4}})
'''),
    ("17", "DimDay", "LOAD", r'''
#table(type table [Day = text, #"Day name" = text, #"Day order" = Int64.Type], {{"MD-2", "Match Day -2", 1},
    {"MD-1", "Match Day -1", 2}, {"MD", "Match Day", 3}, {"MD+1", "Match Day +1", 4}, {"WT", "Tournament day", 5}})
'''),
    ("18", "DimForce", "LOAD", r'''
Table.Sort(Table.FromList(List.Distinct(Returns[Force] & Ref_Fixtures[Force]), Splitter.SplitByNothing(),
    type table [Force = text]), {{"Force", Order.Ascending}})
'''),
    ("19", "DimDate", "LOAD", r'''
let
    T = Table.FromList(List.Dates(#date(2028, 6, 1), 61, #duration(1, 0, 0, 0)), Splitter.SplitByNothing(), type table [Date = date])
in
    Table.AddColumn(T, "Day label", each Date.ToText([Date], "ddd dd MMM"), type text)
'''),
]

DAX = r'''MD Officer Deployments = SUM ( MD_Fact[Officers] )
MD PSU BDU Units = SUM ( MD_Fact[Units] )
MD PSUs = CALCULATE ( [MD PSU BDU Units], MD_Fact[Unit] = "PSU" )
MD BDUs = CALCULATE ( [MD PSU BDU Units], MD_Fact[Unit] = "BDU" )
MD Unit Cost = SUM ( MD_Fact[Unit cost] )
MD Chargeable Cost = SUM ( MD_Fact[Chargeable cost] )
MD Opportunity Cost = SUM ( MD_Fact[Opportunity cost] )
MD Cost (Legacy) = SUM ( MD_Fact[Cost (legacy)] )
MD Cost (Agreed) = SUM ( MD_Fact[Cost (agreed)] )
MD Mutual Aid Share = DIVIDE ( CALCULATE ( [MD Officer Deployments], MD_Fact[Supplied by] = "Mutual aid" ), [MD Officer Deployments] )
Calendar Officers = SUM ( Calendar_Fact[Officers] )
Calendar Units = SUM ( Calendar_Fact[Units] )
Calendar Cost (Legacy) = SUM ( Calendar_Fact[Cost (legacy)] )
Calendar Cost (Agreed) = SUM ( Calendar_Fact[Cost (agreed)] )
WT Daily Officers = SUM ( WT_Fact[Officers] )
WT Officer Days = SUM ( WT_Fact[Officer days (tournament)] )
WT Cost (Legacy) = SUM ( WT_Fact[Cost legacy (tournament)] )
WT Cost (Agreed) = SUM ( WT_Fact[Cost agreed (tournament)] )
Tournament Cost (Legacy) = [Calendar Cost (Legacy)] + [WT Cost (Legacy)]
Tournament Cost (Agreed) = [Calendar Cost (Agreed)] + [WT Cost (Agreed)]
Forces Returned = DISTINCTCOUNT ( MD_Fact[Force] )
Issues to Chase = COUNTROWS ( DataQuality ) + 0
'''
