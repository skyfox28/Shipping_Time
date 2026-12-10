let
    S = Table.Buffer(Table.SelectColumns(Camions_PQ, {"Heure créneau"})),
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Heure créneau")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Heure"}),
    R = Table.TransformColumnTypes(T, {{"Heure", Int64.Type}})
in
    R