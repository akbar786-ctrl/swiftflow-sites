"""Power Query (M) queries and DAX measures for the EURO 2028 dashboard - original template layout (v2.1).
Kept as text here; make_all.py writes them to powerbi/*.pq, measures.dax and the step-by-step guide."""

QUERIES = [
    ("01_ReturnsFolder", "ReturnsFolder", "parameter", r'''
// Folder holding the forces' completed templates. Save each return as "<Force name>.xlsx" - the file name is the force.
"C:\EURO2028\Returns\" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
'''),
    ("02_ReferenceFile", "ReferenceFile", "parameter", r'''
// Full path of EURO_2028_PBI_Reference.xlsx (keep it OUTSIDE the returns folder).
"C:\EURO2028\EURO_2028_PBI_Reference.xlsx" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
'''),
    ("03_fnRefTable", "fnRefTable", "function - do not load", r'''
// Returns one named table from the reference workbook.
(TableName as text) as table =>
let
    Book = Excel.Workbook(File.Contents(ReferenceFile), null, true),
    Found = Table.SelectRows(Book, each [Kind] = "Table" and [Item] = TableName)
in
    if Table.RowCount(Found) = 0 then error Error.Record("Reference table missing", TableName) else Found{0}[Data]
'''),
    ("04a_Ref_RowMap", "Ref_RowMap", "do not load", r'''
// What every Excel row of the template is (one table for all three tabs; Page = MD, WT or PL).
Table.TransformColumnTypes(Table.SelectRows(fnRefTable("tblRowMap"), each [Excel row] <> null), {
    {"Page", type text}, {"Excel row", Int64.Type}, {"Resource ID", type text}, {"Section", type text},
    {"Location", type text}, {"Resource", type text}, {"Supplied by", type text}, {"Line type", type text},
    {"Rank", type text}, {"Read from sheet", type text}, {"PSU group", type text}, {"Day rule", type text},
    {"Rate supplied by", type text}, {"Rate rank", type text}})
'''),
    ("04b_Ref_ColMap", "Ref_ColMap", "do not load", r'''
// What every data column is: risk level, day and measure (Number, Opportunity, Chargeable).
Table.TransformColumnTypes(Table.SelectRows(fnRefTable("tblColMap"), each [Column number] <> null), {
    {"Page", type text}, {"Column number", Int64.Type}, {"Column", type text}, {"Risk", type text},
    {"Day", type text}, {"Measure", type text}})
'''),
    ("04c_Ref_Rates", "Ref_Rates", "do not load", r'''
Table.SelectRows(Table.TransformColumnTypes(fnRefTable("tblRates"), {
    {"Supplied by", type text}, {"Rank", type text}, {"Hourly rate", type number}}), each [Rank] <> null)
'''),
    ("04d_Ref_PSUPackage", "Ref_PSUPackage", "do not load", r'''
// A single number: mutual aid PSU / BDU cost per unit per day.
let
    T = Table.TransformColumnTypes(fnRefTable("tblSettings"), {{"Key", type text}, {"Value", type number}})
in
    T{[Key = "MA_PSU_PACKAGE"]}[Value]
'''),
    ("04e_Ref_WTDays", "Ref_WTDays", "do not load", r'''
Table.SelectRows(Table.TransformColumnTypes(fnRefTable("tblWTDays"), {{"Risk", type text}, {"Days", type number}}),
    each [Risk] <> null)
'''),
    ("04f_Ref_Fixtures", "Ref_Fixtures", "do not load", r'''
let
    T = Table.SelectRows(fnRefTable("tblFixtures"), each [Date] <> null and [Risk] <> null and [Force] <> null)
in
    Table.TransformColumns(T, {
        {"Fixture", each if _ = null then "" else Text.From(_), type text},
        {"Date", each Date.From(_), type date},
        {"Risk", each Text.Trim(Text.From(_)), type text},
        {"Force", each Text.Trim(Text.From(_)), type text}})
'''),
    ("05_fnReadSheet", "fnReadSheet", "function - do not load", r'''
// Reads one tab of one return through its named range (MD_Data, WT_Data or PL_Data - anchored at A1, so grid row N is
// Excel row N and ColumnN is Excel column N). Returns one row per Excel row x risk x day with Number, Opportunity and
// Chargeable, the resource / origin / rank typed on the sheet, and the row-map description of the row.
(Content as binary, Page as text) as table =>
let
    Book = Excel.Workbook(Content, false, true),
    Found = Table.SelectRows(Book, each [Kind] = "DefinedName" and [Name] = Page & "_Data"),
    Grid = if Table.RowCount(Found) = 0
        then error Error.Record("Not the EURO 2028 template", "Named range " & Page & "_Data not found")
        else Found{0}[Data],
    RowMap = Table.SelectRows(Ref_RowMap, each [Page] = Page),
    ColMap = Table.SelectRows(Ref_ColMap, each [Page] = Page),
    Labels = Record.Field([MD = {5, 6, 7}, WT = {4, 5, 6}, PL = {3, 4, 5}], Page),
    LabelNames = List.Transform(Labels, each "Column" & Text.From(_)),
    Indexed = Table.AddIndexColumn(Grid, "Excel row", 1, 1, Int64.Type),
    MappedRows = List.Buffer(RowMap[Excel row]),
    OnlyMapped = Table.SelectRows(Indexed, each List.Contains(MappedRows, [Excel row])),
    NumCols = List.Transform(ColMap[Column number], each "Column" & Text.From(_)),
    Kept = Table.SelectColumns(OnlyMapped, {"Excel row"} & LabelNames & NumCols, MissingField.UseNull),
    Named = Table.RenameColumns(Kept, List.Zip({LabelNames, {"Sheet resource", "Sheet origin", "Sheet rank"}})),
    Long = Table.UnpivotOtherColumns(Named, {"Excel row", "Sheet resource", "Sheet origin", "Sheet rank"}, "Col", "Raw"),
    Num = Table.AddColumn(Long, "Value", each try Number.From([Raw]) otherwise null, type nullable number),
    NonZero = Table.SelectRows(Num, each [Value] <> null and [Value] <> 0),
    ColNo = Table.AddColumn(NonZero, "Column number", each Number.From(Text.AfterDelimiter([Col], "Column")), Int64.Type),
    WithCol = Table.NestedJoin(ColNo, {"Column number"}, ColMap, {"Column number"}, "CM", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(WithCol, "CM", {"Risk", "Day", "Measure"}),
    Slim = Table.SelectColumns(Expanded,
        {"Excel row", "Sheet resource", "Sheet origin", "Sheet rank", "Risk", "Day", "Measure", "Value"}),
    Wide = Table.Pivot(Slim, {"Number", "Opportunity", "Chargeable"}, "Measure", "Value", List.Sum),
    Zeros = Table.TransformColumns(Wide, {{"Number", each _ ?? 0, type number},
        {"Opportunity", each _ ?? 0, type number}, {"Chargeable", each _ ?? 0, type number}}),
    WithMap = Table.NestedJoin(Zeros, {"Excel row"}, RowMap, {"Excel row"}, "Map", JoinKind.LeftOuter),
    Result = Table.ExpandTableColumn(WithMap, "Map", List.RemoveItems(Table.ColumnNames(RowMap), {"Excel row"}))
in
    Result
'''),
    ("06_Returns", "Returns", "do not load", r'''
// Every .xlsx in ReturnsFolder; Force = file name without ".xlsx".
let
    Files = Folder.Files(ReturnsFolder),
    Xlsx = Table.SelectRows(Files, each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    WithForce = Table.AddColumn(Xlsx, "Force",
        each Text.Trim(Text.BeforeDelimiter([Name], ".", {0, RelativePosition.FromEnd})), type text)
in
    Table.SelectColumns(WithForce, {"Force", "Name", "Content"})
'''),
    ("07_Lines", "Lines", "do not load", r'''
// Every return, every tab it has (Pan London only in the MPS version): one row per Excel row x risk x day.
let
    Pages = {"MD", "WT", "PL"},
    PerFile = Table.AddColumn(Returns, "Read", (f) => List.RemoveNulls(List.Transform(Pages, (p) =>
        try Table.AddColumn(Table.AddColumn(fnReadSheet(f[Content], p), "Force", each f[Force], type text),
            "Source file", each f[Name], type text) otherwise null))),
    All = List.Combine(PerFile[Read])
in
    if List.IsEmpty(All) then error Error.Record("No returns", "No readable EURO 2028 templates in " & ReturnsFolder)
    else Table.Buffer(Table.Combine(All))
'''),
    ("08_fnBuildFact", "fnBuildFact", "function - do not load", r'''
// Lines -> costed fact table.
//   Officer / Additional lines: Officers = Number; hours totals = Number x hours per officer
//   PSU count (force supplied): units; officers = units x officers per PSU from the PSU / Serial configuration rows
//                               of the same group, risk and day, with the configuration rows' hours
//   MA PSU count: units x mutual aid package per unit per day
//   Chargeable cost = officers x chargeable hours x hourly rate;  Opportunity cost = officers x opportunity hours x rate
//   Cost (legacy basis) = chargeable cost + mutual aid package (the old costing workbook)
//   Cost (agreed basis) = legacy basis + opportunity cost on In Stadium lines (In Stadium is costed on opportunity cost)
(Lines as table) as table =>
let
    CText = (x as any) as text => if x = null then "" else Text.Trim(Text.Replace(Text.From(x), "#(00A0)", " ")),
    NormRank = (x as any) as text =>
        let
            t = CText(x),
            m = [Sergeants = "Sergeant", Constables = "Constable", #"Detective Sergeants" = "Detective Sergeant",
                 #"Detective Constables" = "Detective Constable", #"Assistant Chief Constable" = "ACC",
                 Supt = "Superintendent"]
        in
            Record.FieldOrDefault(m, t, t),
    Supplier = (x as any) as text => if Text.StartsWith(Text.Lower(CText(x)), "mutual") then "Mutual aid" else "Force supplied",
    AddRate = (t as table, supCol as text, rankCol as text) as table =>
        let
            J = Table.NestedJoin(t, {supCol, rankCol}, Ref_Rates, {"Supplied by", "Rank"}, "R", JoinKind.LeftOuter),
            A = Table.AddColumn(J, "Hourly rate", each if Table.RowCount([R]) > 0 then [R]{0}[Hourly rate] else 0, type number)
        in
            Table.RemoveColumns(A, {"R"}),
    Cols = {"Force", "Source file", "Page", "Excel row", "Resource ID", "Section", "Location", "Resource", "Supplied by",
            "Line type", "Rank", "Risk", "Day", "Day rule", "Officers", "PSUs / Serials", "Hourly rate",
            "Opportunity hours total", "Chargeable hours total", "Chargeable cost", "Opportunity cost",
            "Mutual aid PSU cost", "Cost (legacy basis)", "Cost (agreed basis)"},
    Finish = (t as table) as table =>
        let
            L1 = Table.AddColumn(t, "Cost (legacy basis)", each [Chargeable cost] + [Mutual aid PSU cost], type number),
            L2 = Table.AddColumn(L1, "Cost (agreed basis)",
                each [#"Cost (legacy basis)"] + (if [Location] = "In Stadium" then [Opportunity cost] else 0), type number)
        in
            Table.SelectColumns(L2, Cols),
    // ---- officer and additional lines
    Off0 = Table.SelectRows(Lines, each [Line type] = "Officer" or [Line type] = "Additional"),
    Off1 = Table.AddColumn(Off0, "Rank used", each if [Read from sheet] = "Yes" then NormRank([Sheet rank]) else NormRank([Rank]), type text),
    Off2 = Table.AddColumn(Off1, "Supplied used", each if [Read from sheet] = "Yes" then Supplier([Sheet origin]) else [Supplied by], type text),
    Off3 = Table.AddColumn(Off2, "Resource used",
        each if [Read from sheet] = "Yes" and CText([Sheet resource]) <> "" then CText([Sheet resource]) else [Resource], type text),
    Off4 = Table.AddColumn(Off3, "Rate supplied used", each if [Read from sheet] = "Yes" then [Supplied used] else [Rate supplied by], type text),
    Off5 = Table.AddColumn(Off4, "Rate rank used",
        each if [Read from sheet] = "Yes" or ([Rate rank] ?? "") = "" then [Rank used] else [Rate rank], type text),
    Off6 = AddRate(Off5, "Rate supplied used", "Rate rank used"),
    Off7 = Table.AddColumn(Off6, "Officers", each [Number], type number),
    Off8 = Table.AddColumn(Off7, "PSUs / Serials", each 0, type number),
    Off9 = Table.AddColumn(Off8, "Opportunity hours total", each [Number] * [Opportunity], type number),
    Off10 = Table.AddColumn(Off9, "Chargeable hours total", each [Number] * [Chargeable], type number),
    Off11 = Table.AddColumn(Off10, "Chargeable cost", each [#"Chargeable hours total"] * [Hourly rate], type number),
    Off12 = Table.AddColumn(Off11, "Opportunity cost", each [#"Opportunity hours total"] * [Hourly rate], type number),
    Off13 = Table.AddColumn(Off12, "Mutual aid PSU cost", each 0, type number),
    Off14 = Table.RenameColumns(Table.RemoveColumns(Off13, {"Rank", "Resource", "Supplied by"}),
        {{"Rank used", "Rank"}, {"Resource used", "Resource"}, {"Supplied used", "Supplied by"}}),
    OffOut = Finish(Off14),
    // ---- PSU / BDU unit lines (force supplied and mutual aid)
    Cnt0 = Table.SelectRows(Lines, each [Line type] = "PSU count" or [Line type] = "MA PSU count"),
    U1 = Table.AddColumn(Cnt0, "Officers", each 0, type number),
    U2 = Table.AddColumn(U1, "PSUs / Serials", each [Number], type number),
    U3 = Table.AddColumn(U2, "Hourly rate", each 0, type number),
    U4 = Table.AddColumn(U3, "Opportunity hours total", each 0, type number),
    U5 = Table.AddColumn(U4, "Chargeable hours total", each 0, type number),
    U6 = Table.AddColumn(U5, "Chargeable cost", each 0, type number),
    U7 = Table.AddColumn(U6, "Opportunity cost", each 0, type number),
    U8 = Table.AddColumn(U7, "Mutual aid PSU cost", each if [Line type] = "MA PSU count" then [Number] * Ref_PSUPackage else 0, type number),
    U9 = Table.TransformColumns(U8, {{"Line type", each "PSU units", type text}}),
    UnitsOut = Finish(U9),
    // ---- force supplied PSU officers = units x officers per PSU (configuration rows of the same group / risk / day)
    Cfg = Table.SelectColumns(Table.SelectRows(Lines, each [Line type] = "PSU config"),
        {"Source file", "Page", "PSU group", "Risk", "Day", "Rank", "Number", "Opportunity", "Chargeable",
         "Rate supplied by", "Rate rank"}),
    FS0 = Table.RemoveColumns(Table.SelectRows(Cnt0, each [Line type] = "PSU count"), {"Rank", "Rate supplied by", "Rate rank"}),
    FS1 = Table.NestedJoin(FS0, {"Source file", "Page", "PSU group", "Risk", "Day"},
        Cfg, {"Source file", "Page", "PSU group", "Risk", "Day"}, "Cfg", JoinKind.Inner),
    FS2 = Table.ExpandTableColumn(FS1, "Cfg", {"Rank", "Number", "Opportunity", "Chargeable", "Rate supplied by", "Rate rank"},
        {"Cfg rank", "Per PSU", "Cfg opportunity", "Cfg chargeable", "Rate supplied by", "Rate rank"}),
    FS3 = Table.AddColumn(FS2, "Rank", each NormRank([Cfg rank]), type text),
    FS4 = AddRate(FS3, "Rate supplied by", "Rate rank"),
    FS5 = Table.TransformColumns(Table.AddColumn(FS4, "Officers", each [Number] * [Per PSU], type number),
        {{"Line type", each "PSU officers", type text}}),
    FS6 = Table.AddColumn(FS5, "PSUs / Serials", each 0, type number),
    FS7 = Table.AddColumn(FS6, "Opportunity hours total", each [Officers] * [Cfg opportunity], type number),
    FS8 = Table.AddColumn(FS7, "Chargeable hours total", each [Officers] * [Cfg chargeable], type number),
    FS9 = Table.AddColumn(FS8, "Chargeable cost", each [#"Chargeable hours total"] * [Hourly rate], type number),
    FS10 = Table.AddColumn(FS9, "Opportunity cost", each [#"Opportunity hours total"] * [Hourly rate], type number),
    FS11 = Table.AddColumn(FS10, "Mutual aid PSU cost", each 0, type number),
    FSOut = Finish(FS11),
    All = Table.Combine({OffOut, UnitsOut, FSOut})
in
    Table.TransformColumnTypes(All, {{"Force", type text}, {"Source file", type text}, {"Page", type text},
        {"Excel row", Int64.Type}, {"Resource ID", type text}, {"Section", type text}, {"Location", type text},
        {"Resource", type text}, {"Supplied by", type text}, {"Line type", type text}, {"Rank", type text},
        {"Risk", type text}, {"Day", type text}, {"Day rule", type text}})
'''),
    ("09_MD_Fact", "MD_Fact", "LOAD", r'''
// Match Day: what ONE fixture needs at each risk level, per force / line / risk / day.
fnBuildFact(Table.SelectRows(Lines, each [Page] = "MD"))
'''),
    ("10_WT_Fact", "WT_Fact", "LOAD", r'''
// Wider Tournament and Pan London: a typical day per force / line / risk, and tournament totals
// (typical day x days at that risk level, Ref_WTDays).
let
    Daily = fnBuildFact(Table.SelectRows(Lines, each [Page] <> "MD")),
    J = Table.NestedJoin(Daily, {"Risk"}, Ref_WTDays, {"Risk"}, "D", JoinKind.LeftOuter),
    Days = Table.AddColumn(J, "Days at risk level", each if Table.RowCount([D]) > 0 then [D]{0}[Days] else 0, type number),
    NoD = Table.RemoveColumns(Days, {"D"}),
    T1 = Table.AddColumn(NoD, "Officer days (tournament)", each [Officers] * [Days at risk level], type number),
    T2 = Table.AddColumn(T1, "PSU days (tournament)", each [#"PSUs / Serials"] * [Days at risk level], type number),
    T3 = Table.AddColumn(T2, "Cost legacy (tournament)", each [#"Cost (legacy basis)"] * [Days at risk level], type number),
    T4 = Table.AddColumn(T3, "Cost agreed (tournament)", each [#"Cost (agreed basis)"] * [Days at risk level], type number),
    T5 = Table.AddColumn(T4, "Opportunity cost (tournament)", each [Opportunity cost] * [Days at risk level], type number)
in
    T5
'''),
    ("11_Calendar_Fact", "Calendar_Fact", "LOAD", r'''
// MD_Fact placed on real dates from the fixture list. On each date, for each force and risk level, ONE day of the
// fixture cycle is used (the old workbook's rule):
//   ordinary lines  Match Day > MD-1 > MD-2 > MD+1;  non-matchday lines  MD-1 > MD-2 > MD+1;  match-day-only lines  MD
let
    Offsets = #table(type table [Day = text, Offset = number], {{"MD-2", -2}, {"MD-1", -1}, {"MD", 0}, {"MD+1", 1}}),
    Rules = #table(type table [#"Day rule" = text, Day = text, Priority = number], {
        {"STD", "MD", 1}, {"STD", "MD-1", 2}, {"STD", "MD-2", 3}, {"STD", "MD+1", 4},
        {"NONMD", "MD-1", 1}, {"NONMD", "MD-2", 2}, {"NONMD", "MD+1", 3},
        {"MDONLY", "MD", 1}}),
    WithOff = Table.ExpandTableColumn(Table.AddColumn(Ref_Fixtures, "O", each Offsets), "O", {"Day", "Offset"}),
    Dated = Table.AddColumn(WithOff, "Calendar date", each Date.AddDays([Date], [Offset]), type date),
    WithRules = Table.NestedJoin(Dated, {"Day"}, Rules, {"Day"}, "R", JoinKind.Inner),
    Exp = Table.ExpandTableColumn(WithRules, "R", {"Day rule", "Priority"}),
    Best = Table.Group(Exp, {"Force", "Calendar date", "Risk", "Day rule"}, {
        {"Day", each Table.Sort(_, {{"Priority", Order.Ascending}}){0}[Day], type text},
        {"Fixtures", each Text.Combine(List.Sort(List.Distinct([Fixture])), ", "), type text}}),
    Joined = Table.NestedJoin(MD_Fact, {"Force", "Risk", "Day", "Day rule"}, Best, {"Force", "Risk", "Day", "Day rule"},
        "Cal", JoinKind.Inner)
in
    Table.ExpandTableColumn(Joined, "Cal", {"Calendar date", "Fixtures"})
'''),
    ("12_DataQuality", "DataQuality", "LOAD", r'''
// Things to chase with forces before trusting the figures (empty = clean).
let
    Issue = (force as text, file as text, page as text, row as any, issue as text) as record =>
        [Force = force, #"Source file" = file, Page = page, #"Excel row" = row, Issue = issue],
    CText = (x as any) as text => if x = null then "" else Text.Trim(Text.From(x)),
    Checked = Table.AddColumn(Returns, "Problem", each
        let
            Book = try Excel.Workbook([Content], false, true) otherwise null,
            Names = if Book = null then {} else Table.SelectRows(Book, each [Kind] = "DefinedName")[Name],
            Grid = if List.Contains(Names, "MD_Data")
                then Table.SelectRows(Book, each [Kind] = "DefinedName" and [Name] = "MD_Data"){0}[Data] else null
        in
            if Book = null then "File could not be opened as Excel"
            else if not List.Contains(Names, "MD_Data") or not List.Contains(Names, "WT_Data")
                then "Not the EURO 2028 Power BI template (named ranges MD_Data / WT_Data missing)"
            else if CText(Grid{2}[Column8]) <> "Low" or CText(Grid{2}[Column44]) <> "Super High"
                then "Layout changed: Match Day Resource row 3 should read Low ... Super High"
            else null),
    FileIssues = List.Transform(Table.ToRecords(Table.SelectRows(Checked, each [Problem] <> null)),
        each Issue([Force], [Name], "-", null, [Problem])),
    LineIssues = Table.SelectRows(Table.AddColumn(Lines, "Issue", each
        if [Line type] = "Additional" and (CText([Sheet resource]) = "" or CText([Sheet origin]) = "" or CText([Sheet rank]) = "")
            then "Additional resource figures entered but the resource, origin or rank is blank"
        else if [Line type] <> "PSU config" and [Number] = 0 and ([Opportunity] > 0 or [Chargeable] > 0)
            then "Hours entered but no number of officers"
        else if [Opportunity] > 24 or [Chargeable] > 24 then "More than 24 hours per officer"
        else null, type nullable text), each [Issue] <> null),
    LineRecords = List.Transform(Table.ToRecords(LineIssues),
        each Issue([Force], [Source file], [Page], [Excel row], [Issue] & " (" & [Risk] & " " & [Day] & ")")),
    Facts = Table.Combine({MD_Fact, Table.SelectColumns(WT_Fact, Table.ColumnNames(MD_Fact))}),
    Units = Table.SelectRows(Facts, each [Line type] = "PSU units" and [#"Supplied by"] = "Force supplied"),
    PSUOfficers = Table.Buffer(Table.SelectRows(Facts, each [Line type] = "PSU officers")),
    NoConfig = Table.SelectRows(Units, (u) => Table.IsEmpty(Table.SelectRows(PSUOfficers, each [Source file] = u[Source file]
        and [Page] = u[Page] and [Excel row] = u[Excel row] and [Risk] = u[Risk] and [Day] = u[Day]))),
    NoConfigRecords = List.Transform(Table.ToRecords(NoConfig), each Issue([Force], [Source file], [Page], [Excel row],
        "PSUs / BDUs entered but the PSU / Serial configuration (officers per unit) is blank (" & [Risk] & " " & [Day] & ")")),
    Known = List.Distinct(MD_Fact[Force]),
    FixtureRecords = List.Transform(List.Select(List.Distinct(Ref_Fixtures[Force]), each not List.Contains(Known, _)),
        each Issue(_, "Reference data", "Fixtures", null, "Force on the fixture list has no Match Day figures - check the name matches the file name"))
in
    Table.FromRecords(FileIssues & LineRecords & NoConfigRecords & FixtureRecords,
        type table [Force = nullable text, #"Source file" = nullable text, Page = nullable text,
            #"Excel row" = nullable number, Issue = text])
'''),
    ("13a_DimRisk", "DimRisk", "LOAD", r'''
#table(type table [Risk = text, #"Risk order" = Int64.Type], {{"Low", 1}, {"Medium", 2}, {"High", 3}, {"Super High", 4}})
'''),
    ("13b_DimDay", "DimDay", "LOAD", r'''
#table(type table [Day = text, #"Day name" = text, #"Day order" = Int64.Type],
    {{"MD-2", "Match Day -2", 1}, {"MD-1", "Match Day -1", 2}, {"MD", "Match Day", 3}, {"MD+1", "Match Day +1", 4},
     {"WT", "Tournament day", 5}})
'''),
    ("13c_DimForce", "DimForce", "LOAD", r'''
let
    Names = List.Select(List.Distinct(List.Combine({Returns[Force], Ref_Fixtures[Force]})), each _ <> null and _ <> "")
in
    Table.Sort(Table.FromList(Names, Splitter.SplitByNothing(), type table [Force = text]), {{"Force", Order.Ascending}})
'''),
    ("13d_DimDate", "DimDate", "LOAD", r'''
// June and July 2028
let
    T = Table.FromList(List.Dates(#date(2028, 6, 1), 61, #duration(1, 0, 0, 0)), Splitter.SplitByNothing(), type table [Date = date]),
    D = Table.AddColumn(T, "Day label", each Date.ToText([Date], "ddd dd MMM"), type text)
in
    Table.AddColumn(D, "Week starting", each Date.StartOfWeek([Date], Day.Monday), type date)
'''),
]

DAX = r'''// EURO 2028 - DAX measures. Home > Enter data > table "Measures" > Load; then select the Measures table >
// New measure > paste ONE line > Enter. Format the £ measures as Currency, 0 decimals.
// "Officer deployments" = officers x days (one officer on duty for 3 days counts 3).
// Legacy basis = chargeable cost + mutual aid PSU package (the old costing workbook).
// Agreed basis = legacy basis + opportunity cost of In Stadium lines.

// ---------- Match Day: ONE fixture at each risk level
MD Officer Deployments = SUM ( MD_Fact[Officers] )
MD PSUs Serials = SUM ( MD_Fact[PSUs / Serials] )
MD Peak Day Officers = MAXX ( VALUES ( MD_Fact[Day] ), CALCULATE ( SUM ( MD_Fact[Officers] ) ) )
MD Chargeable Hours = SUM ( MD_Fact[Chargeable hours total] )
MD Opportunity Hours = SUM ( MD_Fact[Opportunity hours total] )
MD Chargeable Cost = SUM ( MD_Fact[Chargeable cost] )
MD Opportunity Cost = SUM ( MD_Fact[Opportunity cost] )
MD Mutual Aid PSU Cost = SUM ( MD_Fact[Mutual aid PSU cost] )
MD Cost (Legacy Basis) = SUM ( MD_Fact[Cost (legacy basis)] )
MD Cost (Agreed Basis) = SUM ( MD_Fact[Cost (agreed basis)] )
MD Mutual Aid Share = DIVIDE ( CALCULATE ( [MD Officer Deployments], MD_Fact[Supplied by] = "Mutual aid" ), [MD Officer Deployments] )

// ---------- Match Day on real dates (needs the fixture list)
Calendar Officer Deployments = SUM ( Calendar_Fact[Officers] )
Calendar PSUs Serials = SUM ( Calendar_Fact[PSUs / Serials] )
Calendar Cost (Legacy Basis) = SUM ( Calendar_Fact[Cost (legacy basis)] )
Calendar Cost (Agreed Basis) = SUM ( Calendar_Fact[Cost (agreed basis)] )
Calendar Opportunity Cost = SUM ( Calendar_Fact[Opportunity cost] )
Calendar Peak Day Officers = MAXX ( VALUES ( DimDate[Date] ), [Calendar Officer Deployments] )

// ---------- Wider Tournament and Pan London
WT Daily Officers = SUM ( WT_Fact[Officers] )
WT Daily Cost (Legacy Basis) = SUM ( WT_Fact[Cost (legacy basis)] )
WT Officer Days (Tournament) = SUM ( WT_Fact[Officer days (tournament)] )
WT Cost (Legacy Basis) = SUM ( WT_Fact[Cost legacy (tournament)] )
WT Cost (Agreed Basis) = SUM ( WT_Fact[Cost agreed (tournament)] )
WT Opportunity Cost = SUM ( WT_Fact[Opportunity cost (tournament)] )

// ---------- Whole tournament and checks
Tournament Cost (Legacy Basis) = [Calendar Cost (Legacy Basis)] + [WT Cost (Legacy Basis)]
Tournament Cost (Agreed Basis) = [Calendar Cost (Agreed Basis)] + [WT Cost (Agreed Basis)]
Tournament Opportunity Cost = [Calendar Opportunity Cost] + [WT Opportunity Cost]
Forces Returned = DISTINCTCOUNT ( MD_Fact[Force] )
Issues to Chase = COUNTROWS ( DataQuality ) + 0
'''
