let
    ToDT = (d as any, t as any, zeroIsNull as logical) as any =>
        let
            dd = try Date.From(d) otherwise null,
            tt = try Time.From(t) otherwise null
        in
            if dd = null or tt = null then null
            else if zeroIsNull and tt = #time(0, 0, 0) then null
            else dd & tt,
    Shift6 = (raw as any, prev as any) as any =>
        if raw = null or prev = null then raw
        else
            let m = Duration.TotalMinutes(prev - raw)
            in if m >= 330 and m <= 390 then raw + #duration(0, 6, 0, 0) else raw,
    Mode = (l as list) as any =>
        let
            v = List.RemoveNulls(l),
            d = List.Distinct(v),
            c = List.Transform(d, (x) => {x, List.Count(List.Select(v, (y) => y = x))}),
            s = List.Sort(c, (a, b) => if a{1} <> b{1} then Value.Compare(b{1}, a{1}) else Value.Compare(a{0}, b{0}))
        in
            if List.IsEmpty(s) then null else s{0}{0},
    KeyOf = (itin as any, start as any) as text =>
        Text.From(itin) & "|" & DateTime.ToText(start, "yyyy-MM-dd HH:mm"),

    TxtId = (v as any) as text =>
        if v = null then "" else if v is number then Number.ToText(v, "0") else Text.Trim(Text.From(v)),

    // sources lues une seule fois (mémoire tampon)
    Likp = Table.Buffer(LIKP_DATA),
    Vttk = Table.Buffer(VTTK_DATA),
    Codes = Table.Buffer(Codes_Palettes),
    CodesRec = Record.FromList(Codes[Pal], Codes[CodeTxt]),

    // ---- ZM19 : une ligne par unité de manutention -> nombre de palettes (table CodesPalettes)
    Z2 = Table.Buffer(Table.AddColumn(Table.SelectColumns(ZM19_DATA, {"Code palette", "Livraison", "N° transport"}),
            "Pal", each Record.FieldOrDefault(CodesRec, [#"Code palette"], 1), type number)),
    ZLv = Table.Group(Z2, {"Livraison"}, {{"ZPalL", each List.Sum([Pal]), type number}}),
    ZLv2 = Table.Buffer(Table.RenameColumns(ZLv, {{"Livraison", "ZLiv"}})),
    ZTr = Table.Group(Z2, {"N° transport"}, {{"ZPalT", each List.Sum([Pal]), type number}}),
    ZTr2 = Table.Buffer(Table.RenameColumns(ZTr, {{"N° transport", "ZTr"}})),

    // ---- LIKP : une ligne par livraison -> une ligne par camion
    L1 = Table.AddColumn(Likp, "PlanStart", each ToDT([#"Date de chargement"], [#"Heure chargement"], false)),
    L2 = Table.AddColumn(L1, "SM", each ToDT([#"Date réelle MS"], [#"Heure sortie march."], true)),
    L3 = Table.SelectRows(L2, each [PlanStart] <> null and [#"Itinéraire"] <> null),
    L4 = Table.AddColumn(L3, "Clé", each KeyOf([#"Itinéraire"], [PlanStart]), type text),
    L5 = Table.AddColumn(L4, "LivTxt", each TxtId([Livraison]), type text),
    L6 = Table.Join(L5, "LivTxt", ZLv2, "ZLiv", JoinKind.LeftOuter),
    LG = Table.Group(L6, {"Clé"}, {
        {"L_Transporteur", each List.First([#"Itinéraire"]), type text},
        {"L_PlanStart", each List.First([PlanStart]), type datetime},
        {"Nb livraisons", each Table.RowCount(_), Int64.Type},
        {"Nb colis", each List.Sum(List.RemoveNulls([#"Nombre de colis"])), Int64.Type},
        {"Sortie marchandise", each List.Max(List.RemoveNulls([SM])), type nullable datetime},
        {"Cariste", each Mode([#"Modifié par"]), type nullable text},
        {"PalL", each List.Sum(List.RemoveNulls([ZPalL])), type nullable number}}),

    // ---- VTTK : une ligne par bon de chargement -> une ligne par camion
    V1 = Table.AddColumn(Vttk, "PlanStart", each ToDT([#"Date planif. enreg."], [#"HrePlanifDébutCharg."], false)),
    V2 = Table.AddColumn(V1, "PlanEnd0", each ToDT([#"Date planif. enreg."], [#"HrePlanif. FinCharg."], true)),
    V3 = Table.AddColumn(V2, "PlanEnd", each
            if [PlanEnd0] = null or [PlanStart] = null then null
            else if [PlanEnd0] < [PlanStart] then [PlanEnd0] + #duration(1, 0, 0, 0)
            else [PlanEnd0]),
    V4 = Table.AddColumn(V3, "Deb", each ToDT([#"Début réel charg."], [#"HreRéelleDébutCharg."], true)),
    V5 = Table.AddColumn(V4, "Fin0", each ToDT([#"Début réel charg."], [#"HreRéelle fin charg."], true)),
    V6 = Table.AddColumn(V5, "Fin", each
            if [Fin0] = null or [Deb] = null then [Fin0]
            else if Duration.TotalMinutes([Deb] - [Fin0]) > 720 then [Fin0] + #duration(1, 0, 0, 0)
            else [Fin0]),
    V7 = Table.AddColumn(V6, "MO", each Shift6(ToDT([#"DateRéelleMiseOeuvre"], [#"H.RéelleMiseEnOeuvre"], true), [Fin])),
    V8 = Table.AddColumn(V7, "TR", each Shift6(ToDT([#"Début réel transport"], [#"HreRéelleDébutTransp"], true), [MO])),
    V9 = Table.SelectRows(V8, each [PlanStart] <> null and [#"Itinéraire transport"] <> null),
    V10 = Table.AddColumn(V9, "VClé", each KeyOf([#"Itinéraire transport"], [PlanStart]), type text),
    V11 = Table.AddColumn(V10, "TrTxt", each TxtId([#"Nº du transport"]), type text),
    V12 = Table.Join(V11, "TrTxt", ZTr2, "ZTr", JoinKind.LeftOuter),
    VG = Table.Group(V12, {"VClé"}, {
        {"V_Transporteur", each List.First([#"Itinéraire transport"]), type text},
        {"V_PlanStart", each List.First([PlanStart]), type datetime},
        {"Nb bons VTTK", each Table.RowCount(_), Int64.Type},
        {"N° transports", each Text.Combine(List.Transform(List.Sort(List.RemoveNulls([#"Nº du transport"])), Text.From), ", "), type text},
        {"Fin prévue VTTK", each List.Max(List.RemoveNulls([PlanEnd])), type nullable datetime},
        {"Début réel", each List.Min(List.RemoveNulls([Deb])), type nullable datetime},
        {"Fin réelle", each List.Max(List.RemoveNulls([Fin])), type nullable datetime},
        {"Début transport", each List.Max(List.RemoveNulls([TR])), type nullable datetime},
        {"PalV", each List.Sum(List.RemoveNulls(Table.Distinct(_, {"TrTxt"})[ZPalT])), type nullable number}}),

    // ---- rapprochement LIKP / VTTK
    J = Table.Join(LG, "Clé", VG, "VClé", JoinKind.FullOuter),
    C1 = Table.AddColumn(J, "Key", each if [#"Clé"] <> null then [#"Clé"] else [#"VClé"], type text),
    C2 = Table.AddColumn(C1, "Transporteur", each if [L_Transporteur] <> null then [L_Transporteur] else [V_Transporteur], type text),
    C3 = Table.AddColumn(C2, "Début prévu", each if [L_PlanStart] <> null then [L_PlanStart] else [V_PlanStart], type datetime),
    C4 = Table.AddColumn(C3, "Date", each Date.From([#"Début prévu"]), type date),
    C5a = Table.AddColumn(C4, "Lundi", each Date.StartOfWeek([Date], Day.Monday), type date),
    C5 = Table.AddColumn(C5a, "Semaine", each
            let th = Date.AddDays([Lundi], 3), w = Number.RoundDown((Date.DayOfYear(th) - 1) / 7) + 1
            in Text.From(Date.Year(th)) & "-S" & Text.PadStart(Text.From(w), 2, "0"), type text),
    C6 = Table.AddColumn(C5, "Heure créneau", each Time.Hour([#"Début prévu"]), Int64.Type),
    C7 = Table.AddColumn(C6, "Créneau", each
            Text.PadStart(Text.From(Time.Hour([#"Début prévu"])), 2, "0") & "h"
            & Text.PadStart(Text.From(Time.Minute([#"Début prévu"])), 2, "0"), type text),
    C8 = Table.AddColumn(C7, "Source", each
            if [#"Clé"] <> null and [#"VClé"] <> null then "LIKP + VTTK"
            else if [#"Clé"] <> null then "LIKP seul" else "VTTK seul", type text),
    C9 = Table.TransformColumns(C8, {
            {"Nb livraisons", each if _ = null then 0 else _, Int64.Type},
            {"Nb bons VTTK", each if _ = null then 0 else _, Int64.Type},
            {"Nb colis", each if _ = null then 0 else _, Int64.Type}}),
    C10 = Table.AddColumn(C9, "Palettes", each
            if [PalV] = null then [PalL] else if [PalL] = null then [PalV] else List.Max({[PalV], [PalL]}),
            type nullable number),
    Sel = Table.SelectColumns(C10, {"Key", "Date", "Semaine", "Lundi", "Transporteur", "Créneau", "Heure créneau",
            "Début prévu", "Fin prévue VTTK", "Début réel", "Fin réelle", "Début transport", "Sortie marchandise",
            "Cariste", "Nb livraisons", "Nb bons VTTK", "Nb colis", "N° transports", "Source", "Palettes"}),
    Ren = Table.RenameColumns(Sel, {{"Key", "Clé"}}),
    Sorted = Table.Sort(Ren, {{"Début prévu", Order.Ascending}, {"Transporteur", Order.Ascending}})
in
    Sorted