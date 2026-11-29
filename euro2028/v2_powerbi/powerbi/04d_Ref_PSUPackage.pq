// A single number: mutual aid PSU / BDU cost per unit per day.
let
    T = Table.TransformColumnTypes(fnRefTable("tblSettings"), {{"Key", type text}, {"Value", type number}})
in
    T{[Key = "MA_PSU_PACKAGE"]}[Value]
