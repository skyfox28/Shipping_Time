let
    S = Table.Buffer(Table.SelectColumns(Camions_PQ, {"Transporteur"})),
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Transporteur")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Transporteur"}),
    R = Table.TransformColumnTypes(T, {{"Transporteur", type text}})
in
    R