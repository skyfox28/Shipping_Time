let
    TxtId = (v as any) as text =>
        if v = null then "" else if v is number then Number.ToText(v, "0") else Text.Trim(Text.From(v)),
    Z0 = Table.Buffer(ZM19_DATA),
    Codes = Table.Buffer(Codes_Palettes),
    Trs = Table.Buffer(Table.FromColumns({List.Distinct(List.Transform(Table.Column(VTTK_DATA, "Nº du transport"), TxtId))}, {"KTr"})),
    Livs = Table.Buffer(Table.FromColumns({List.Distinct(List.Transform(Table.Column(LIKP_DATA, "Livraison"), TxtId))}, {"KLiv"})),
    J1 = Table.Join(Z0, "N° transport", Trs, "KTr", JoinKind.LeftOuter),
    J2 = Table.Join(J1, "Livraison", Livs, "KLiv", JoinKind.LeftOuter),
    J3 = Table.Join(J2, "Code palette", Codes, "CodeTxt", JoinKind.LeftOuter),
    A = Table.AddColumn(J3, "Rattachée", each if [KTr] <> null or [KLiv] <> null then "Oui" else "Non", type text),
    B = Table.AddColumn(A, "Code connu", each if [CodeTxt] <> null then "Oui" else "Non", type text),
    C = Table.AddColumn(B, "NbPal", each if [Pal] = null then 1 else [Pal], type number),
    G = Table.Group(C, {"Code palette", "Code connu", "Rattachée"}, {
            {"Nb UM", each Table.RowCount(_), Int64.Type},
            {"Palettes", each List.Sum([NbPal]), type number},
            {"Première date", each List.Min([Date]), type nullable date},
            {"Dernière date", each List.Max([Date]), type nullable date}}),
    R = Table.Sort(G, {{"Rattachée", Order.Descending}, {"Nb UM", Order.Descending}})
in
    R