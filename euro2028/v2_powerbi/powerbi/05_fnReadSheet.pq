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
