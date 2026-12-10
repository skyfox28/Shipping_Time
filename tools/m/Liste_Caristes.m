let
    S = Camions_PQ,
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Cariste")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Cariste"}),
    R = Table.TransformColumnTypes(T, {{"Cariste", type text}})
in
    R