// What every Excel row of the template is (one table for all three tabs; Page = MD, WT or PL).
Table.TransformColumnTypes(Table.SelectRows(fnRefTable("tblRowMap"), each [Excel row] <> null), {
    {"Page", type text}, {"Excel row", Int64.Type}, {"Resource ID", type text}, {"Section", type text},
    {"Location", type text}, {"Resource", type text}, {"Supplied by", type text}, {"Line type", type text},
    {"Rank", type text}, {"Read from sheet", type text}, {"PSU group", type text}, {"Day rule", type text},
    {"Rate supplied by", type text}, {"Rate rank", type text}})
