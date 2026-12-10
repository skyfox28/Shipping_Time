"""Power Query model of the workbook: M code + an identical pandas implementation.

The M code is what Excel runs on "Actualiser tout". The pandas version computes
the same tables so that the workbook can be shipped with its query tables
already filled (and so that both can be cross-checked).
"""
import datetime as dt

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

    // ---- LIKP : une ligne par livraison -> une ligne par camion
    L1 = Table.AddColumn(LIKP_DATA, "PlanStart", each ToDT([#"Date de chargement"], [#"Heure chargement"], false)),
    L2 = Table.AddColumn(L1, "SM", each ToDT([#"Date réelle MS"], [#"Heure sortie march."], true)),
    L3 = Table.SelectRows(L2, each [PlanStart] <> null and [#"Itinéraire"] <> null),
    L4 = Table.AddColumn(L3, "Clé", each KeyOf([#"Itinéraire"], [PlanStart]), type text),
    LG = Table.Group(L4, {"Clé"}, {
        {"L_Transporteur", each List.First([#"Itinéraire"]), type text},
        {"L_PlanStart", each List.First([PlanStart]), type datetime},
        {"Nb livraisons", each Table.RowCount(_), Int64.Type},
        {"Nb colis", each List.Sum(List.RemoveNulls([#"Nombre de colis"])), Int64.Type},
        {"Sortie marchandise", each List.Max(List.RemoveNulls([SM])), type nullable datetime},
        {"Cariste", each Mode([#"Modifié par"]), type nullable text}}),

    // ---- VTTK : une ligne par bon de chargement -> une ligne par camion
    V1 = Table.AddColumn(VTTK_DATA, "PlanStart", each ToDT([#"Date planif. enreg."], [#"HrePlanifDébutCharg."], false)),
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
    VG = Table.Group(V10, {"VClé"}, {
        {"V_Transporteur", each List.First([#"Itinéraire transport"]), type text},
        {"V_PlanStart", each List.First([PlanStart]), type datetime},
        {"Nb bons VTTK", each Table.RowCount(_), Int64.Type},
        {"N° transports", each Text.Combine(List.Transform(List.Sort(List.RemoveNulls([#"Nº du transport"])), Text.From), ", "), type text},
        {"Fin prévue VTTK", each List.Max(List.RemoveNulls([PlanEnd])), type nullable datetime},
        {"Début réel", each List.Min(List.RemoveNulls([Deb])), type nullable datetime},
        {"Fin réelle", each List.Max(List.RemoveNulls([Fin])), type nullable datetime},
        {"Début transport", each List.Max(List.RemoveNulls([TR])), type nullable datetime}}),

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
    Sel = Table.SelectColumns(C9, {"Key", "Date", "Semaine", "Lundi", "Transporteur", "Créneau", "Heure créneau",
            "Début prévu", "Fin prévue VTTK", "Début réel", "Fin réelle", "Début transport", "Sortie marchandise",
            "Cariste", "Nb livraisons", "Nb bons VTTK", "Nb colis", "N° transports", "Source"}),
    Ren = Table.RenameColumns(Sel, {{"Key", "Clé"}}),
    Sorted = Table.Sort(Ren, {{"Début prévu", Order.Ascending}, {"Transporteur", Order.Ascending}})
in
    Sorted'''


def m_list(col, out, typ):
    return (f'let\n    S = Camions_PQ,\n    V = List.Sort(List.Distinct(List.RemoveNulls(Table.Column(S, "{col}")))),\n'
            f'    T = Table.FromList(V, Splitter.SplitByNothing(), {{"{out}"}}),\n'
            f'    R = Table.TransformColumnTypes(T, {{{{"{out}", {typ}}}}})\nin\n    R')


M_SEMAINES = '''let
    S = Table.SelectColumns(Camions_PQ, {"Semaine", "Lundi"}),
    D = Table.Distinct(S, {"Semaine"}),
    R = Table.Sort(D, {{"Lundi", Order.Ascending}})
in
    R'''

# name -> (M, columns, Fill type codes: 3 Int64, 6 text, 7 datetime, 9 date)
QUERIES = {
    "Liste_Caristes": (m_list("Cariste", "Cariste", "type text"), ["Cariste"], [6]),
    "Liste_Transporteurs": (m_list("Transporteur", "Transporteur", "type text"), ["Transporteur"], [6]),
    "Liste_Creneaux": (m_list("Heure créneau", "Heure", "Int64.Type"), ["Heure"], [3]),
    "Liste_Semaines": (M_SEMAINES, ["Semaine", "Lundi"], [6, 9]),
}

CAMIONS_TYPES = [6, 9, 6, 9, 6, 6, 3, 7, 7, 7, 7, 7, 7, 6, 3, 3, 3, 6, 6]
CAMIONS_COLS = ["Clé", "Date", "Semaine", "Lundi", "Transporteur", "Créneau", "Heure créneau", "Début prévu",
                "Fin prévue VTTK", "Début réel", "Fin réelle", "Début transport", "Sortie marchandise",
                "Cariste", "Nb livraisons", "Nb bons VTTK", "Nb colis", "N° transports", "Source"]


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


def camions(likp: pd.DataFrame, vttk: pd.DataFrame) -> pd.DataFrame:
    L = {}
    for r in likp.to_dict("records"):
        ps = _dt(r["Date de chargement"], r["Heure chargement"], False)
        if ps is None or pd.isna(r["Itinéraire"]):
            continue
        k = _key(r["Itinéraire"], ps)
        g = L.setdefault(k, {"tr": r["Itinéraire"], "ps": ps, "n": 0, "colis": 0, "sm": [], "car": []})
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
                             "fin": [], "trs": []})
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
        })
    df = pd.DataFrame(rows, columns=CAMIONS_COLS)
    return df.sort_values(["Début prévu", "Transporteur"], kind="stable").reset_index(drop=True)


def lists(cam: pd.DataFrame):
    sem = cam[["Semaine", "Lundi"]].drop_duplicates("Semaine").sort_values("Lundi")
    return {
        "Liste_Caristes": [[x] for x in sorted(cam["Cariste"].dropna().unique().tolist())],
        "Liste_Transporteurs": [[x] for x in sorted(cam["Transporteur"].dropna().unique().tolist())],
        "Liste_Creneaux": [[int(x)] for x in sorted(cam["Heure créneau"].dropna().unique())],
        "Liste_Semaines": sem.values.tolist(),
    }
