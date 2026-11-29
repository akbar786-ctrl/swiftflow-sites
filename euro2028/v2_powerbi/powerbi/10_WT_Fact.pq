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
