let
    S = Table.SelectColumns(Camions_PQ, {"Semaine", "Lundi"}),
    D = Table.Distinct(S, {"Semaine"}),
    R = Table.Sort(D, {{"Lundi", Order.Ascending}})
in
    R