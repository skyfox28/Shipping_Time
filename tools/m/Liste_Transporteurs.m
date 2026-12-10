let
    S = Camions_PQ,
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Transporteur")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Transporteur"}),
    R = Table.TransformColumnTypes(T, {{"Transporteur", type text}})
in
    R