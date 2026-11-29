// What every data column is: risk level, day and measure (Number, Opportunity, Chargeable).
Table.TransformColumnTypes(Table.SelectRows(fnRefTable("tblColMap"), each [Column number] <> null), {
    {"Page", type text}, {"Column number", Int64.Type}, {"Column", type text}, {"Risk", type text},
    {"Day", type text}, {"Measure", type text}})
