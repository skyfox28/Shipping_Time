let
    Src = Excel.CurrentWorkbook(){[Name = "CodesPalettes"]}[Content],
    T = Table.SelectRows(Src, each [Code] <> null and Text.Trim(Text.From([Code])) <> ""),
    C = Table.AddColumn(T, "CodeTxt", each
            if [Code] is number then Text.PadStart(Number.ToText([Code], "0"), 5, "0") else Text.Trim(Text.From([Code])), type text),
    P = Table.AddColumn(C, "Pal", each try Number.From([#"Nb palettes"]) otherwise 1, type number),
    S = Table.SelectColumns(P, {"CodeTxt", "Pal"}),
    D = Table.Distinct(S, {"CodeTxt"})
in
    D