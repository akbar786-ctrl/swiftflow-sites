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
