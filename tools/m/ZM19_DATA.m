let
    Chemin = "P:\Distribution\LOG_MTX3\Répertoires_nominatifs\Galaad Poivey\Tool_Box\Shipping_Loading\ZM19\ZM19_DATA.xls",
    Brut = Csv.Document(File.Contents(Chemin), [Delimiter = "#(tab)", Columns = 20, Encoding = 1200, QuoteStyle = QuoteStyle.None]),
    Txt = (v as any) as text => if v = null then "" else Text.Trim(Text.From(v)),
    Tete = List.Transform(Table.ToRows(Table.FirstN(Brut, 300)), (r) => List.Transform(r, Txt)),
    PosEnt = List.PositionOf(List.Transform(Tete, (r) => List.Contains(r, "Document") and List.Contains(r, "Exp")), true),
    Ent = Tete{PosEnt},
    ColDe = (nom as text) as text => "Column" & Text.From(List.PositionOf(Ent, nom) + 1),
    Sel = Table.SelectColumns(Table.Skip(Brut, PosEnt + 1),
            {ColDe("Uté stckage"), ColDe("Typ Pal"), ColDe("Document"), ColDe("Exp"), ColDe("Date")}),
    Ren = Table.RenameColumns(Sel, {{ColDe("Uté stckage"), "UM"}, {ColDe("Typ Pal"), "Code palette"},
            {ColDe("Document"), "Livraison"}, {ColDe("Exp"), "N° transport"}, {ColDe("Date"), "DateTxt"}}),
    Nettoye = Table.TransformColumns(Ren, {{"UM", Txt, type text}, {"Code palette", Txt, type text},
            {"Livraison", Txt, type text}, {"N° transport", Txt, type text}, {"DateTxt", Txt, type text}}),
    Utiles = Table.SelectRows(Nettoye, each [Livraison] <> "" and Text.Select([Livraison], {"0".."9"}) = [Livraison]),
    D = Table.AddColumn(Utiles, "Date", each try #date(Number.From(Text.End([DateTxt], 4)),
            Number.From(Text.Middle([DateTxt], 3, 2)), Number.From(Text.Start([DateTxt], 2))) otherwise null, type nullable date),
    S = Table.SelectColumns(D, {"UM", "Code palette", "Livraison", "N° transport", "Date"}),
    U = Table.Distinct(S, {"UM", "Livraison"})
in
    U