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
