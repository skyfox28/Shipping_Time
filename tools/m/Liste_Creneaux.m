let
    S = Camions_PQ,
    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "Heure créneau")))),
    T = Table.FromList(V, Splitter.SplitByNothing(), {"Heure"}),
    R = Table.TransformColumnTypes(T, {{"Heure", Int64.Type}})
in
    R