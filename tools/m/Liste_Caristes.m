let
    S = Table.Buffer(Table.SelectColumns(Camions_PQ, {"Cariste"})),
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Cariste")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Cariste"}),
    R = Table.TransformColumnTypes(T, {{"Cariste", type text}})
in
    R