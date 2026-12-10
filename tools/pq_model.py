"""Power Query model of the workbook: M code + an identical pandas implementation.

The M code is what Excel runs on "Actualiser tout". The pandas version computes
the same tables so that the workbook can be shipped with its query tables
already filled (and so that both can be cross-checked).
"""
import datetime as dt
from pathlib import Path

import pandas as pd

# ------------------------------------------------------------------ M code
M_CAMIONS = r'''let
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
    Sorted'''


def m_list(col, out, typ):
    return (f'let\n    S = Table.Buffer(Table.SelectColumns(Camions_PQ, {{"{col}"}})),\n    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "{col}")))),\n'
            f'    T = Table.FromList(V, Splitter.SplitByNothing(), {{"{out}"}}),\n'
            f'    R = Table.TransformColumnTypes(T, {{{{"{out}", {typ}}}}})\nin\n    R')


M_SEMAINES = '''let
    S = Table.SelectColumns(Camions_PQ, {"Semaine", "Lundi"}),
    D = Table.Distinct(S, {"Semaine"}),
    R = Table.Sort(D, {{"Lundi", Order.Ascending}})
in
    R'''

ZM19_PATH = r"P:\Distribution\LOG_MTX3\Répertoires_nominatifs\Galaad Poivey\Tool_Box\Shipping_Loading\ZM19\ZM19_DATA.xls"

# SAP "feuille de calcul" export: UTF-16 text, tab separated, report header lines before the column titles.
M_ZM19 = r'''let
    Chemin = "%s",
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
    U''' % ZM19_PATH

# loaded summary (small): ZM19 lines by code support, attached or not to a LIKP / VTTK truck
M_ZM19_SYNTH = r'''let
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
    R'''
ZM19_SYNTH_COLS = ["Code palette", "Code connu", "Rattachée", "Nb UM", "Palettes", "Première date", "Dernière date"]


# connection-only query: the editable table CodesPalettes (sheet Codes_Palettes)
M_CODES = r'''let
    Src = Excel.CurrentWorkbook(){[Name = "CodesPalettes"]}[Content],
    T = Table.SelectRows(Src, each [Code] <> null and Text.Trim(Text.From([Code])) <> ""),
    C = Table.AddColumn(T, "CodeTxt", each
            if [Code] is number then Text.PadStart(Number.ToText([Code], "0"), 5, "0") else Text.Trim(Text.From([Code])), type text),
    P = Table.AddColumn(C, "Pal", each try Number.From([#"Nb palettes"]) otherwise 1, type number),
    S = Table.SelectColumns(P, {"CodeTxt", "Pal"}),
    D = Table.Distinct(S, {"CodeTxt"})
in
    D'''

ZM19_COLS = ["UM", "Code palette", "Livraison", "N° transport", "Date"]

# Codes des supports (liste fournie par le site). 06991 : « Sans support » = 0 pour 2530/2550.
CODES_PALETTES = [  # code, description, palettes, site / commentaire
    ("FE025", "Palette Europe", 1, "2530/2550"), ("FE050", "2 Palettes Europe", 2, "2530/2550"),
    ("FE075", "3 Palettes Europe", 3, "2530/2550"), ("FE100", "4 Palettes Europe", 4, "2530/2550"),
    ("FE125", "5 Palettes Europe", 5, "2530/2550"), ("FE150", "6 Palettes Europe", 6, "2530/2550"),
    ("FE175", "7 Palettes Europe", 7, "2530/2550"), ("FE200", "8 Palettes Europe", 8, "2530/2550"),
    ("FH017", "Demi palette", 1, "2530/2550"), ("FA000", "Sans support", 0, "2530/2550"),
    ("06991", "Sans support / carton only", 0, "2530/2550 (2540 PC1 : 1)"),
    ("FP025", "Palette perdue / lost", 0, "2530/2550 - not used"), ("FP032", "Palette perdue / lost", 0, "2530/2550 - not used"),
    ("FE032", "Palette Europe alternative", 1, "2530/2550 - not used"),
    ("06988", "Demi palette", 1, "2540 PC1"), ("06990", "Sans support", 1, "2540 PC1"),
    ("06992", "Bac Delaize", 0, "2540 PC1"), ("00187", "1 Palette Europe", 1, "2540 PC1"),
    ("94550", "2 Palettes Europe", 2, "2540"), ("94551", "3 Palettes Europe", 3, "2540"),
    ("94552", "4 Palettes Europe", 4, "2540"), ("94554", "5 Palettes Europe", 5, "2540"),
    ("94555", "6 Palettes Europe", 6, "2540"), ("94697", "7 Palettes Europe", 7, "2540"),
    ("94698", "8 Palettes Europe", 8, "2540"),
    ("95389", "1/2 Palette LPR", 1, "2540 QC2"), ("95390", "1/4 Palette LPR", 1, "2540 QC2"),
    ("95382", "1 Palette LPR 80x120", 1, "2540 QC2"), ("95383", "2 Palettes LPR 80x120", 2, "2540 QC2"),
    ("95384", "3 Palettes LPR 80x120", 3, "2540 QC2"), ("95385", "4 Palettes LPR 80x120", 4, "2540 QC2"),
    ("95386", "5 Palettes LPR 80x120", 5, "2540 QC2"), ("95387", "6 Palettes LPR 80x120", 6, "2540 QC2"),
    ("95397", "7 Palettes LPR 80x120", 7, "2540 QC2"), ("95388", "8 Palettes LPR 80x120", 8, "2540 QC2"),
    ("01177", "1/2 Palette LPR", 1, "2540 PC1"), ("01179", "1/4 Palette LPR", 1, "2540 PC1"),
    ("01180", "1 Palette LPR 80x120", 1, "2540 PC1"), ("01181", "2 Palettes LPR 80x120", 2, "2540 PC1"),
    ("01182", "3 Palettes LPR 80x120", 3, "2540 PC1"), ("01183", "4 Palettes LPR 80x120", 4, "2540 PC1"),
    ("01184", "5 Palettes LPR 80x120", 5, "2540 PC1"), ("01185", "6 Palettes LPR 80x120", 6, "2540 PC1"),
    ("01186", "7 Palettes LPR 80x120", 7, "2540 PC1"), ("01187", "8 Palettes LPR 80x120", 8, "2540 PC1"),
]

# name -> (M, columns, Fill type codes: 3 Int64, 6 text, 7 datetime, 9 date)
QUERIES = {
    "Liste_Caristes": (m_list("Cariste", "Cariste", "type text"), ["Cariste"], [6]),
    "Liste_Transporteurs": (m_list("Transporteur", "Transporteur", "type text"), ["Transporteur"], [6]),
    "Liste_Creneaux": (m_list("Heure créneau", "Heure", "Int64.Type"), ["Heure"], [3]),
    "Liste_Semaines": (M_SEMAINES, ["Semaine", "Lundi"], [6, 9]),
}

CAMIONS_TYPES = [6, 9, 6, 9, 6, 6, 3, 7, 7, 7, 7, 7, 7, 6, 3, 3, 3, 6, 6, 5]
CAMIONS_COLS = ["Clé", "Date", "Semaine", "Lundi", "Transporteur", "Créneau", "Heure créneau", "Début prévu",
                "Fin prévue VTTK", "Début réel", "Fin réelle", "Début transport", "Sortie marchandise",
                "Cariste", "Nb livraisons", "Nb bons VTTK", "Nb colis", "N° transports", "Source", "Palettes"]


# ------------------------------------------------------------------ pandas mirror
def _dt(d, t, zero_is_null):
    if d is None or t is None or pd.isna(d) or pd.isna(t):
        return None
    if isinstance(t, dt.datetime):
        t = t.time()
    if zero_is_null and t == dt.time(0, 0, 0):
        return None
    return dt.datetime.combine(pd.Timestamp(d).date(), t)


def _shift6(raw, prev):
    if raw is None or prev is None:
        return raw
    m = (prev - raw).total_seconds() / 60
    return raw + dt.timedelta(hours=6) if 330 <= m <= 390 else raw


def _mode(values):
    v = [x for x in values if x is not None and not (isinstance(x, float) and pd.isna(x))]
    if not v:
        return None
    counts = {}
    for x in v:
        counts[x] = counts.get(x, 0) + 1
    return sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]


def _key(itin, start):
    return f"{itin}|{start:%Y-%m-%d %H:%M}"


def _max(xs):
    xs = [x for x in xs if x is not None]
    return max(xs) if xs else None


def _min(xs):
    xs = [x for x in xs if x is not None]
    return min(xs) if xs else None


def _id(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, (int, float)):
        return str(int(v))
    return str(v).strip()


def zm19(path) -> pd.DataFrame:
    """Same parsing as M_ZM19."""
    raw = Path(path).read_bytes().decode("utf-16")
    lines = [[c.strip() for c in ln.split("\t")] for ln in raw.splitlines()]
    pos = next(i for i, r in enumerate(lines) if "Document" in r and "Exp" in r)
    h = lines[pos]
    ix = {k: (h.index(k) if k in h else -1) for k in ["Uté stckage", "Typ Pal", "Document", "Exp", "Date", "Nom 1"]}

    def val(r, k):
        i = ix[k]
        return r[i] if 0 <= i < len(r) else ""
    rows, seen = [], set()
    for r in lines[pos + 1:]:
        d = val(r, "Document")
        if not d or not d.isdigit():
            continue
        um = val(r, "Uté stckage")
        if (um, d) in seen:
            continue
        seen.add((um, d))
        try:
            dd = dt.datetime.strptime(val(r, "Date"), "%d.%m.%Y").date()
        except ValueError:
            dd = None
        rows.append([um, val(r, "Typ Pal"), d, val(r, "Exp"), dd])
    return pd.DataFrame(rows, columns=ZM19_COLS)


def camions(likp: pd.DataFrame, vttk: pd.DataFrame, zm: pd.DataFrame = None) -> pd.DataFrame:
    codes = {c: n for c, _d, n, _s in CODES_PALETTES}
    palL, palT = {}, {}
    if zm is not None:
        for r in zm.to_dict("records"):
            n = codes.get(r["Code palette"], 1)
            palL[r["Livraison"]] = palL.get(r["Livraison"], 0) + n
            palT[r["N° transport"]] = palT.get(r["N° transport"], 0) + n
    L = {}
    for r in likp.to_dict("records"):
        ps = _dt(r["Date de chargement"], r["Heure chargement"], False)
        if ps is None or pd.isna(r["Itinéraire"]):
            continue
        k = _key(r["Itinéraire"], ps)
        g = L.setdefault(k, {"tr": r["Itinéraire"], "ps": ps, "n": 0, "colis": 0, "sm": [], "car": [], "pal": []})
        g["pal"].append(palL.get(_id(r["Livraison"])))
        g["n"] += 1
        g["colis"] += 0 if pd.isna(r["Nombre de colis"]) else int(r["Nombre de colis"])
        g["sm"].append(_dt(r["Date réelle MS"], r["Heure sortie march."], True))
        g["car"].append(None if pd.isna(r["Modifié par"]) else r["Modifié par"])
    V = {}
    for r in vttk.to_dict("records"):
        ps = _dt(r["Date planif. enreg."], r["HrePlanifDébutCharg."], False)
        if ps is None or pd.isna(r["Itinéraire transport"]):
            continue
        pe = _dt(r["Date planif. enreg."], r["HrePlanif. FinCharg."], True)
        if pe is not None and pe < ps:
            pe += dt.timedelta(days=1)
        deb = _dt(r["Début réel charg."], r["HreRéelleDébutCharg."], True)
        fin = _dt(r["Début réel charg."], r["HreRéelle fin charg."], True)
        if fin is not None and deb is not None and (deb - fin).total_seconds() / 60 > 720:
            fin += dt.timedelta(days=1)
        mo = _shift6(_dt(r["DateRéelleMiseOeuvre"], r["H.RéelleMiseEnOeuvre"], True), fin)
        tr = _shift6(_dt(r["Début réel transport"], r["HreRéelleDébutTransp"], True), mo)
        k = _key(r["Itinéraire transport"], ps)
        g = V.setdefault(k, {"tr": r["Itinéraire transport"], "ps": ps, "n": 0, "nos": [], "pe": [], "deb": [],
                             "fin": [], "trs": [], "pal": {}})
        g["pal"][_id(r["Nº du transport"])] = palT.get(_id(r["Nº du transport"]))
        g["n"] += 1
        g["nos"].append(r["Nº du transport"])
        g["pe"].append(pe)
        g["deb"].append(deb)
        g["fin"].append(fin)
        g["trs"].append(tr)
    rows = []
    for k in list(L) + [k for k in V if k not in L]:
        l, v = L.get(k), V.get(k)
        ps = l["ps"] if l else v["ps"]
        d = ps.date()
        rows.append({
            "Clé": k, "Date": d, "Semaine": "%d-S%02d" % d.isocalendar()[:2],
            "Lundi": d - dt.timedelta(days=d.weekday()),
            "Transporteur": l["tr"] if l else v["tr"], "Créneau": f"{ps.hour:02d}h{ps.minute:02d}",
            "Heure créneau": ps.hour, "Début prévu": ps,
            "Fin prévue VTTK": _max(v["pe"]) if v else None,
            "Début réel": _min(v["deb"]) if v else None,
            "Fin réelle": _max(v["fin"]) if v else None,
            "Début transport": _max(v["trs"]) if v else None,
            "Sortie marchandise": _max(l["sm"]) if l else None,
            "Cariste": _mode(l["car"]) if l else None,
            "Nb livraisons": l["n"] if l else 0, "Nb bons VTTK": v["n"] if v else 0,
            "Nb colis": l["colis"] if l else 0,
            "N° transports": ", ".join(str(int(x)) for x in sorted(x for x in v["nos"] if not pd.isna(x))) if v else None,
            "Source": "LIKP + VTTK" if (l and v) else ("LIKP seul" if l else "VTTK seul"),
            "Palettes": _pal(l, v),
        })
    df = pd.DataFrame(rows, columns=CAMIONS_COLS)
    return df.sort_values(["Début prévu", "Transporteur"], kind="stable").reset_index(drop=True)


def _sum(xs):
    xs = [x for x in xs if x is not None]
    return sum(xs) if xs else None


def _pal(l, v):
    a = _sum(v["pal"].values()) if v else None
    b = _sum(l["pal"]) if l else None
    if a is None:
        return b
    if b is None:
        return a
    return max(a, b)


def zm19_synth(zm, likp, vttk):
    codes = {c: n for c, _d, n, _s in CODES_PALETTES}
    trs = {_id(x) for x in vttk["Nº du transport"]}
    livs = {_id(x) for x in likp["Livraison"]}
    g = {}
    for r in zm.to_dict("records"):
        k = (r["Code palette"], "Oui" if r["Code palette"] in codes else "Non",
             "Oui" if (r["N° transport"] in trs or r["Livraison"] in livs) else "Non")
        e = g.setdefault(k, [0, 0, None, None])
        e[0] += 1
        e[1] += codes.get(r["Code palette"], 1)
        d = r["Date"]
        if d is not None:
            e[2] = d if e[2] is None else min(e[2], d)
            e[3] = d if e[3] is None else max(e[3], d)
    rows = [list(k) + v for k, v in g.items()]
    rows.sort(key=lambda x: (x[2] != "Oui", -x[3]))
    return pd.DataFrame(rows, columns=ZM19_SYNTH_COLS)


def lists(cam: pd.DataFrame):
    sem = cam[["Semaine", "Lundi"]].drop_duplicates("Semaine").sort_values("Lundi")
    return {
        "Liste_Caristes": [[x] for x in sorted(cam["Cariste"].dropna().unique().tolist())],
        "Liste_Transporteurs": [[x] for x in sorted(cam["Transporteur"].dropna().unique().tolist())],
        "Liste_Creneaux": [[int(x)] for x in sorted(cam["Heure créneau"].dropna().unique())],
        "Liste_Semaines": sem.values.tolist(),
    }
