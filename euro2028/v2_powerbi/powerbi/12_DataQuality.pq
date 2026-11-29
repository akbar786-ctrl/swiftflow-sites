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
