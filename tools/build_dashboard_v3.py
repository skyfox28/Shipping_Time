"""Shipping Loading dashboard, version 3 (Power Query based).

Usage:
    python tools/build_dashboard_v3.py <source.xlsx> <output.xlsx> [ZM19_DATA.xls]

<source.xlsx> is the workbook that holds the LIKP_DATA / VTTK_DATA Power Query
tables (Excel's own file, with the DataMashup). The output keeps those two
queries and their sheets, the Exclusions sheet, and rebuilds everything else:

  * Power Query `Camions_PQ`: one row per truck, full date + time, computed from
    LIKP_DATA and VTTK_DATA (M code in pq_model.py), loaded to sheet Camions
    (table TblCamions, query columns only) with formula columns on its right
    that depend on Paramètres;
  * list queries (créneaux, semaines, caristes, transporteurs) loaded to the
    stats sheets, whose formula columns follow the slicers (SUBTOTAL);
  * Paramètres (slot length, tolerance, valid measure range, objectives);
  * hidden _Calc sheet (indicators and chart data) and the Dashboard.

The query tables are shipped already filled (computed by pq_model.camions,
which mirrors the M code); Excel refreshes them on open (refreshOnLoad).
"""
import base64
import datetime as dt
import io
import re
import shutil
import struct
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, unescape

import pandas as pd
from openpyxl.utils import get_column_letter as col

sys.path.insert(0, str(Path(__file__).parent))
import dashboard_v2 as V2  # noqa: E402
import pq_model as PQ  # noqa: E402

StyleBook, Sheet, WS_NS = V2.StyleBook, V2.Sheet, V2.WS_NS
BG, CARD, CARD2, LINE, TXT, TXT2, BLUE = V2.BG, V2.CARD, V2.CARD2, V2.LINE, V2.TXT, V2.TXT2, V2.BLUE
GOOD, WARN, CRIT = V2.GOOD, V2.WARN, V2.CRIT
ORANGE = "FFE76624"
GREY = "FF9CA3AF"
DUR, SMIN, PCT, INT = V2.DUR, V2.SMIN, V2.PCT, V2.INT
MIN = '0" min"'
SMIN2 = '+0" min";-0" min";0" min"'
DATE = "dd/mm/yyyy"
DTM = "dd/mm/yy hh:mm"
BLACK = "FF111827"

NCR = 14   # slot rows on the dashboard
NW = 12    # weeks in the trend
NK = 10    # top caristes / transporteurs
NH = 15    # top trucks hors créneau
NDEC = 8   # top transporteurs with shifted loadings
# pallet (UM) bands: (label, lower bound) -- a truck holds ~33 pallets on the floor, 66 double-stacked;
# above that, orders with one pallet per article (multi-UM: many scans for few floor spaces)
PAL_BANDS = [("1 à 10", 0), ("11 à 20", 10.5), ("21 à 33", 20.5), ("34 à 66", 33.5), ("67 et +", 66.5)]
PAL_EDGES = "{" + ",".join(str(lo) for _, lo in PAL_BANDS) + "}"
ND = 25    # days in the daily chart
WEEKDAYS = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi"]

EPOCH = dt.datetime(1899, 12, 30)

# sheet order: (name, part, state)
SHEETS = [
    ("Dashboard", "sheet1.xml", None),
    ("Hors_créneau", "sheet15.xml", None),
    ("À_vérifier", "sheet16.xml", None),
    ("Décalés", "sheet17.xml", None),
    ("Mode_emploi", "sheet11.xml", None),
    ("Paramètres", "sheet7.xml", None),
    ("Camions", "sheet2.xml", None),
    ("CreneauStats", "sheet3.xml", None),
    ("SemaineStats", "sheet4.xml", None),
    ("CaristeStats", "sheet5.xml", None),
    ("TransporteurStats", "sheet6.xml", None),
    ("Exclusions", "sheet8.xml", None),
    ("Codes_Palettes", "sheet13.xml", None),
    ("LIKP_DATA", "sheet9.xml", None),
    ("VTTK_DATA", "sheet10.xml", None),
    ("ZM19_Synthese", "sheet14.xml", None),
    ("_Calc", "sheet12.xml", "hidden"),
]
IDX = {n: i for i, (n, _, _) in enumerate(SHEETS)}

PARAMS = [  # name, label, value, unit, explanation, number format
    ("Param_DureeCreneau", "Durée d'un créneau", 120, "min",
     "Si le bon VTTK n'a pas d'heure de fin.", "0"),
    ("Param_Tolerance", "Tolérance de dépassement", 20, "min",
     "Fin de chargement jusqu'à X min après le créneau : compté comme respecté.", "0"),
    ("Param_TCMin", "Temps de chargement minimum valide", 2, "min",
     "En dessous : saisie à vérifier, hors moyennes.", "0"),
    ("Param_TCMax", "Temps de chargement maximum valide", 180, "min",
     "Au-dessus : saisie à vérifier (oubli de clôture), hors moyennes.", "0"),
    ("Param_EcartMax", "Écart max. début réel / heure prévue", 12, "h",
     "Au-delà : « chargé un autre jour », hors respect des créneaux.", "0"),
    ("Param_SeuilTC", "Seuil « chargement rapide »", 45, "min",
     "Pour l'indicateur « chargements rapides ».", "0"),
    ("Param_ObjRespect", "Objectif respect du créneau", 0.85, "%",
     "Vert si atteint.", "0%"),
    ("Param_SeuilRespect", "Seuil d'alerte respect du créneau", 0.70, "%",
     "Orange entre le seuil et l'objectif, rouge en dessous.", "0%"),
    ("Param_ObjTC", "Objectif temps moyen de chargement", 35, "min",
     "Vert si atteint, orange jusqu'à +25 %, rouge au-delà.", "0"),
    ("Param_ObjPct45", "Objectif % chargements rapides", 0.85, "%",
     "Vert si atteint, orange jusqu'à −15 points, rouge en dessous.", "0%"),
    ("Param_EcartAttendu", "Écart toléré vs temps attendu", 15, "min",
     "Au-delà de X min au-dessus du temps attendu : « plus long que normal ».", "0"),
    ("Param_UMMulti", "Seuil commande multi-UM", 66, "palettes",
     "Au-delà : commande à une palette par article (Cholet, CSF Nîmes…).", "0"),
]


# ================================================================ helpers
def serial(x):
    if x is None or (not isinstance(x, str) and pd.isna(x)):
        return None
    if isinstance(x, dt.datetime):
        return (x - EPOCH).total_seconds() / 86400
    if isinstance(x, dt.date):
        return (dt.datetime.combine(x, dt.time()) - EPOCH).days
    return x


def this(t, c):
    return f"{t}[[#This Row],[{c}]]"


def ref(t, c):
    return f"{t}[{c}]" if re.fullmatch(r"[\w ]+", c) else f"{t}[{c}]"


CAM = "TblCamions"


def C(c):
    return f"{CAM}[{c}]"


BASE = f"{C('Visible')},1,{C('Exclu')},0"


def date_txt(x):
    return f'TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")&"/"&YEAR({x})'


def dm(x):
    return f'TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")'


def add_dxfs(sb, colors):
    """Append font-colour dxfs; returns {color: dxfId}."""
    out = {}
    for c in colors:
        out[c] = sb._append("dxfs", f'<dxf><font><b/><color rgb="{c}"/></font></dxf>')
    return out


# ================================================================ query tables
# The Power Query tables hold the query output only (exactly like the tables
# Excel creates itself). The calculation columns sit right of each table as
# ordinary formulas pre-filled down to CAP rows. Formulas are written with
# table-like references (Tbl[[#This Row],[Col]] / Tbl[Col]); resolve() turns
# them into INDEX(col,ROW()) / whole-column references, which survive the
# cells Excel inserts when a query table grows.
CAP = {"TblCamions": 5000, "TblCreneaux": 40, "TblSemaines": 260, "TblCaristes": 150, "TblTransporteurs": 150, "TblZM19S": 300}
PSEUDO = {}   # table -> (sheet, {column: letter}, last row)

THIS_RE = re.compile(r"(Tbl\w+)\[\[#This Row\],\[([^\]]+)\]\]")
COL_RE = re.compile(r"(Tbl\w+)\[(?:\[)?([^\[\]]+)\]?\]")


def resolve(formula, row):
    def this_(m):
        t, c = m.group(1), m.group(2)
        _sh, cols, _last = PSEUDO[t]
        return f"INDEX(${cols[c]}:${cols[c]},ROW())"

    def col_(m):
        t, c = m.group(1), m.group(2)
        sh, cols, last = PSEUDO[t]
        return f"{sh}!${cols[c]}:${cols[c]}"
    f = THIS_RE.sub(this_, formula)
    return COL_RE.sub(col_, f)


def resolve_sheet_xml(xml):
    def cell(m):
        row = int(m.group(1))
        return re.sub(r"<f>(.*?)</f>", lambda g: "<f>" + escape(resolve(unescape(g.group(1)), row)) + "</f>",
                      m.group(0), flags=re.S)
    xml = re.sub(r'<c r="[A-Z]+(\d+)"[^>]*(?<!/)>.*?</c>', cell, xml, flags=re.S)
    return re.sub(r"<formula>(.*?)</formula>", lambda g: "<formula>" + escape(resolve(unescape(g.group(1)), 1))
                  + "</formula>", xml, flags=re.S)


def uid():
    return "{" + str(uuid.uuid4()).upper() + "}"


def query_table_parts(tmp, sb, *, part, sheet, tname, data, calc, styles, widths, tab, hstyle, cstyle, **_):
    """Worksheet whose columns A.. receive the Power Query table (created in Excel by the installation
    macro; shipped here as plain cached values) and, after one empty column, the calculation columns."""
    names, rows = data
    nd = len(names)
    cap = CAP[tname] + 1
    cmap = {n: col(j) for j, n in enumerate(names, 1)}
    cmap.update({n: col(nd + 1 + j) for j, (n, _f) in enumerate(calc, 1)})
    PSEUDO[tname] = (sheet, cmap, cap)
    sh = Sheet()
    for n in names:
        sh.set(f"{cmap[n]}1", n, hstyle)
    for n, _f in calc:
        sh.set(f"{cmap[n]}1", n, cstyle)
    for i, r in enumerate(rows, 2):
        for j, n in enumerate(names, 1):
            v = serial(r[j - 1])
            sh.set(f"{col(j)}{i}", v if v is not None else None, styles.get(n))
    for i in range(2, cap + 1):
        for n, f in calc:
            sh.set(f"{cmap[n]}{i}", f"={f[1:]}" if f.startswith("!") else f'=IF(INDEX($A:$A,ROW())="","",{f})',
                   styles.get(n))
    allc = names + ["_sep"] + [n for n, _ in calc]
    cols = "".join(f'<col min="{j}" max="{j}" width="{2 if n == "_sep" else widths.get(n, 14)}" customWidth="1"'
                   + (f' style="{styles[n]}"' if n in styles else "") + "/>" for j, n in enumerate(allc, 1))
    sv = ('<sheetView zoomScale="90" zoomScaleNormal="90" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
          'activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>')
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<worksheet {WS_NS}><sheetPr><tabColor rgb="{tab}"/></sheetPr><dimension ref="A1:{col(len(allc))}{cap}"/>'
           f'<sheetViews>{sv}</sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>{cols}</cols>'
           f'<sheetData>{sh.rows_xml()}</sheetData>'
           '<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>'
           '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>')
    (tmp / "xl" / "worksheets" / part).write_text(xml, encoding="utf-8")
    return f"A1:{col(nd)}{max(len(rows) + 1, 2)}"


# ================================================================ sheets
def table_styles(sb):
    k = {}
    k["head"] = sb.xf(10, True, color="FFFFFFFF", fill="FF1F4E79", halign="center", wrap=True)
    for name, fmt in [("txt", "General"), ("date", DATE), ("dtm", DTM), ("int", "0"), ("min", MIN),
                      ("smin", SMIN2), ("pct", PCT), ("flag", "0"), ("min1", '0.0" min"'), ("dec1", "0.0")]:
        k[name] = sb.xf(10, color=BLACK, fmt=fmt, halign=None if name == "txt" else "center")
    k["chead"] = sb.xf(10, True, color="FFFFFFFF", fill="FF6B7280", halign="center", wrap=True)
    k["grey"] = sb.xf(9, color="FF9CA3AF", fmt="0.00000", halign="center")
    return k


def camions_sheet(tmp, sb, cam):
    T = CAM
    r = lambda c: this(T, c)  # noqa: E731
    calc = [
        ("Fin créneau", f'IF(ISNUMBER({r("Fin prévue VTTK")}),{r("Fin prévue VTTK")},{r("Début prévu")}+Param_DureeCreneau/1440)'),
        ("TC (min)", f'IF(AND(ISNUMBER({r("Début réel")}),ISNUMBER({r("Fin réelle")})),'
                     f'ROUND(({r("Fin réelle")}-{r("Début réel")})*1440,0),"")'),
        ("Mesure valide", f'IF({r("TC (min)")}="","",IF(AND({r("TC (min)")}>=Param_TCMin,{r("TC (min)")}<=Param_TCMax),1,0))'),
        ("Démarrage (min)", f'IF(ISNUMBER({r("Début réel")}),ROUND(({r("Début réel")}-{r("Début prévu")})*1440,0),"")'),
        ("Écart OK", f'IF({r("Démarrage (min)")}="","",IF(ABS({r("Démarrage (min)")})<=Param_EcartMax*60,1,0))'),
        ("Dépassement (min)", f'IF(ISNUMBER({r("Fin réelle")}),ROUND(({r("Fin réelle")}-{r("Fin créneau")})*1440,0),"")'),
        ("Fin vers sortie (min)", f'IF(AND(ISNUMBER({r("Fin réelle")}),ISNUMBER({r("Sortie marchandise")})),'
                                  f'ROUND(({r("Sortie marchandise")}-{r("Fin réelle")})*1440,0),"")'),
        ("Process (min)", f'IF(AND(ISNUMBER({r("Début réel")}),ISNUMBER({r("Sortie marchandise")})),'
                          f'ROUND(({r("Sortie marchandise")}-{r("Début réel")})*1440,0),"")'),
        ("Min / palette", f'IF(AND({r("Mesure valide")}=1,N({r("Palettes")})>0),ROUND({r("TC (min)")}/{r("Palettes")},1),"")'),
        ("Analyse pal.", f'IF(AND({r("Visible")}=1,{r("Exclu")}=0,{r("Mesure valide")}=1,N({r("Palettes")})>0),1,0)'),
        ("Pal. (graph)", f'!IF(N({r("Analyse pal.")})=1,{r("Palettes")},NA())'),
        ("TC (graph)", f'!IF(N({r("Analyse pal.")})=1,{r("TC (min)")},NA())'),
        ("Tranche pal.", f'IF(N({r("Palettes")})>0,MATCH({r("Palettes")},{PAL_EDGES},1),"")'),
        ("TC attendu (min)", f'IF({r("Tranche pal.")}="","",IF(ISNUMBER(INDEX(_Calc!$BR$2:$BR${1 + len(PAL_BANDS)},'
                             f'{r("Tranche pal.")})),INDEX(_Calc!$BR$2:$BR${1 + len(PAL_BANDS)},{r("Tranche pal.")}),""))'),
        ("Écart attendu (min)", f'IF(OR({r("Mesure valide")}<>1,{r("TC attendu (min)")}=""),"",'
                                f'{r("TC (min)")}-{r("TC attendu (min)")})'),
        ("Plus long que normal", f'IF({r("Écart attendu (min)")}="","",IF({r("Écart attendu (min)")}>Param_EcartAttendu,1,0))'),
        ("Profil UM", f'IF(N({r("Palettes")})=0,"",IF({r("Palettes")}>Param_UMMulti,"Multi-UM","Standard"))'),
        ("Simultanés", f'IF(OR({r("Mesure valide")}<>1,{r("Exclu")}=1),"",COUNTIFS({C("Début réel")},"<"&{r("Fin réelle")},'
                       f'{C("Fin réelle")},">"&{r("Début réel")},{C("Mesure valide")},1,{C("Exclu")},0)-1)'),
        ("Jour sem.", f'IF(ISNUMBER({r("Date")}),WEEKDAY({r("Date")},2),"")'),
        ("Exclu", f'IF(COUNTIF(Exclusions_Input[ExclKey],{r("Transporteur")}&"|"&ROUND(MOD({r("Début prévu")},1)*86400,0))>0,1,0)'),
        ("Statut créneau", f'IF({r("Exclu")}=1,"Exclu",IF(NOT(ISNUMBER({r("Fin réelle")})),"Non réalisé",'
                           f'IF(OR({r("Écart OK")}=0,N({r("TC (min)")})>Param_TCMax),"À vérifier",IF({r("Dépassement (min)")}<=0,"Dans le créneau",'
                           f'IF({r("Dépassement (min)")}<=Param_Tolerance,"Dépassement toléré","Hors créneau")))))'),
        ("Type dépassement", f'IF({r("Statut créneau")}<>"Hors créneau","",IF({r("Démarrage (min)")}="","Non déterminée",'
                  f'IF({r("Démarrage (min)")}>=IF({r("TC (min)")}="",0,{r("TC (min)")}-IF(N({r("TC attendu (min)")})>0,'
                  f'{r("TC attendu (min)")},Param_ObjTC)),'
                  f'"Début tardif","Chargement long")))'),
        ("Statut données", f'IF({r("Exclu")}=1,"Exclu",IF({r("Nb bons VTTK")}=0,"Sans bon VTTK",'
                           f'IF({r("Nb livraisons")}=0,"Sans livraison LIKP",IF(NOT(ISNUMBER({r("Fin réelle")})),'
                           f'"Chargement non saisi",IF({r("Écart OK")}=0,"Chargé un autre jour",'
                           f'IF({r("Mesure valide")}=0,"Durée à vérifier",IF(AND({r("Fin vers sortie (min)")}<>"",'
                           f'N({r("Fin vers sortie (min)")})<-5),"Sortie march. avant fin","OK")))))))'),
        ("Rang hors", f'IF(AND({r("Visible")}=1,{r("Statut créneau")}="Hors créneau"),'
                      f'{r("Dépassement (min)")}+ROW()/100000,"")'),
        ("Rang vérif", f'IF(AND({r("Visible")}=1,{r("Statut données")}<>"OK",{r("Statut données")}<>"Exclu"),ROW(),"")'),
        ("Rang hors date", f'IF(AND({r("Visible")}=1,{r("Statut créneau")}="Hors créneau"),ROW(),"")'),
        ("Jour chargé", f'IF(ISNUMBER({r("Début réel")}),INT({r("Début réel")}),"")'),
        ("Décalage (j)", f'IF({r("Jour chargé")}="","",{r("Jour chargé")}-INT({r("Début prévu")}))'),
        ("Décalé", f'IF(OR({r("Exclu")}=1,INT({r("Début prévu")})>INT(K_DataMax)),"",IF(AND(NOT(ISNUMBER({r("Début réel")})),'
                   f'NOT(ISNUMBER({r("Fin réelle")}))),"Non chargé",IF(AND({r("Écart OK")}=0,N({r("Décalage (j)")})<>0),'
                   f'IF({r("Décalage (j)")}>0,"Chargé plus tard","Chargé plus tôt"),"")))'),
        ("Rang décalé", f'IF(AND({r("Visible")}=1,{r("Décalé")}<>""),ROW(),"")'),
        ("Visible", f'SUBTOTAL(103,{r("Clé")})'),  # row hidden by a slicer -> 0
    ]
    k = table_styles(sb)
    st = {"Date": k["date"], "Lundi": k["date"], "Heure créneau": k["int"], "Début prévu": k["dtm"],
          "Fin prévue VTTK": k["dtm"], "Début réel": k["dtm"], "Fin réelle": k["dtm"], "Début transport": k["dtm"],
          "Sortie marchandise": k["dtm"], "Nb livraisons": k["int"], "Nb bons VTTK": k["int"], "Nb colis": k["int"],
          "Fin créneau": k["dtm"], "TC (min)": k["min"], "Mesure valide": k["flag"], "Démarrage (min)": k["smin"],
          "Écart OK": k["flag"], "Dépassement (min)": k["smin"], "Fin vers sortie (min)": k["smin"],
          "Process (min)": k["min"], "Exclu": k["flag"], "Rang hors": k["grey"], "Visible": k["flag"],
          "Semaine": k["txt"], "Créneau": k["txt"], "Palettes": k["int"], "Min / palette": k["min1"],
          "Analyse pal.": k["flag"], "Pal. (graph)": k["grey"], "TC (graph)": k["grey"],
          "Tranche pal.": k["int"], "TC attendu (min)": k["min"], "Écart attendu (min)": k["smin"],
          "Plus long que normal": k["flag"], "Simultanés": k["int"], "Jour sem.": k["int"], "Rang vérif": k["grey"], "Rang hors date": k["grey"],
          "Jour chargé": k["date"], "Décalage (j)": k["int"], "Rang décalé": k["grey"]}
    w = {"Clé": 24, "Date": 11, "Semaine": 10, "Lundi": 11, "Transporteur": 13, "Créneau": 9, "Heure créneau": 8,
         "Début prévu": 15, "Fin prévue VTTK": 15, "Début réel": 15, "Fin réelle": 15, "Début transport": 15,
         "Sortie marchandise": 15, "Cariste": 12, "Nb livraisons": 9, "Nb bons VTTK": 9, "Nb colis": 8,
         "N° transports": 24, "Source": 12, "Fin créneau": 15, "TC (min)": 9, "Mesure valide": 8,
         "Démarrage (min)": 11, "Écart OK": 7, "Dépassement (min)": 11, "Fin vers sortie (min)": 11,
         "Process (min)": 9, "Exclu": 6, "Statut créneau": 18, "Type dépassement": 16, "Statut données": 22, "Rang hors": 8,
         "Visible": 7, "Palettes": 9, "Min / palette": 9,
         "TC attendu (min)": 9, "Écart attendu (min)": 9, "Plus long que normal": 9, "Profil UM": 10, "Simultanés": 9, "Jour chargé": 11, "Décalage (j)": 9, "Décalé": 15}
    rows = cam[PQ.CAMIONS_COLS].astype(object).where(cam[PQ.CAMIONS_COLS].notna(), None).values.tolist()
    return query_table_parts(tmp, sb, part="sheet2.xml", sheet="Camions", table_no=10, table_id=10, tname=CAM, qt_no=3, conn_id=3,
                             qname="Camions_PQ", data=(PQ.CAMIONS_COLS, rows), calc=calc, styles=st, widths=w,
                             tab="FF338CED", hstyle=k["head"], cstyle=k["chead"])


def creneau_sheet(tmp, sb, values):
    T = "TblCreneaux"
    r = lambda c: this(T, c)  # noqa: E731
    by = f'{C("Heure créneau")},{r("Heure")},{BASE}'
    calc = [
        ("Créneau", f'TEXT({r("Heure")},"00")&"h"'),
        ("Camions", f"COUNTIFS({by})"),
        ("Dans le créneau", f'COUNTIFS({by},{C("Statut créneau")},"Dans le créneau")'),
        ("Toléré", f'COUNTIFS({by},{C("Statut créneau")},"Dépassement toléré")'),
        ("Hors créneau", f'COUNTIFS({by},{C("Statut créneau")},"Hors créneau")'),
        ("% respect", f'IF({r("Dans le créneau")}+{r("Toléré")}+{r("Hors créneau")}=0,"",'
                      f'({r("Dans le créneau")}+{r("Toléré")})/({r("Dans le créneau")}+{r("Toléré")}+{r("Hors créneau")}))'),
        ("TC moyen (min)", f'IFERROR(AVERAGEIFS({C("TC (min)")},{by},{C("Mesure valide")},1),"")'),
        ("Démarrage moyen (min)", f'IFERROR(AVERAGEIFS({C("Démarrage (min)")},{by},{C("Écart OK")},1),"")'),
        ("Début tardif", f'COUNTIFS({by},{C("Type dépassement")},"Début tardif")'),
        ("Chargement long", f'COUNTIFS({by},{C("Type dépassement")},"Chargement long")'),
        ("Type dominant", f'IF({r("Hors créneau")}=0,"—",IF({r("Début tardif")}>={r("Chargement long")},'
                            f'"Début tardif","Chargement long"))'),
        ("Palettes", f'SUMIFS({C("Palettes")},{by})'),
        ("Pal. / camion", f'IFERROR(AVERAGEIFS({C("Palettes")},{by},{C("Palettes")},">0"),"")'),
        ("Min / palette", f'IFERROR(SUMIFS({C("TC (min)")},{by},{C("Mesure valide")},1,{C("Palettes")},">0")'
                          f'/SUMIFS({C("Palettes")},{by},{C("Mesure valide")},1,{C("Palettes")},">0"),"")'),
        ("TC attendu (min)", f'IFERROR(AVERAGEIFS({C("TC attendu (min)")},{by},{C("Écart attendu (min)")},">-100000"),"")'),
        ("Écart vs attendu (min)", f'IFERROR(AVERAGEIFS({C("Écart attendu (min)")},{by}),"")'),
        ("% plus long", f'IFERROR(COUNTIFS({by},{C("Plus long que normal")},1)/COUNTIFS({by},{C("Plus long que normal")},">=0"),"")'),
        ("Ordre", f'IF({r("Camions")}>0,{r("Heure")},"")'),
    ]
    k = table_styles(sb)
    st = {"Heure": k["int"], "Créneau": k["txt"], "Camions": k["int"], "Dans le créneau": k["int"], "Toléré": k["int"],
          "Hors créneau": k["int"], "% respect": k["pct"], "TC moyen (min)": k["min"],
          "Démarrage moyen (min)": k["smin"], "Début tardif": k["int"], "Chargement long": k["int"],
          "Ordre": k["int"], "Palettes": k["int"], "Pal. / camion": k["dec1"], "Min / palette": k["min1"],
          "TC attendu (min)": k["min"], "Écart vs attendu (min)": k["smin"], "% plus long": k["pct"]}
    w = {"Type dominant": 18, "Démarrage moyen (min)": 13}
    return query_table_parts(tmp, sb, part="sheet3.xml", sheet="CreneauStats", table_no=11, table_id=11, tname=T, qt_no=4, conn_id=4,
                             qname="Liste_Creneaux", data=(["Heure"], values), calc=calc, styles=st, widths=w,
                             tab="FF0AAC23", hstyle=k["head"], cstyle=k["chead"])


def semaine_sheet(tmp, sb, values):
    T = "TblSemaines"
    r = lambda c: this(T, c)  # noqa: E731
    by = f'{C("Semaine")},{r("Semaine")},{BASE}'
    calc = [
        ("Camions", f'COUNTIFS({by},{C("Fin réelle")},">0")'),
        ("Dans le créneau", f'COUNTIFS({by},{C("Statut créneau")},"Dans le créneau")'),
        ("Toléré", f'COUNTIFS({by},{C("Statut créneau")},"Dépassement toléré")'),
        ("Hors créneau", f'COUNTIFS({by},{C("Statut créneau")},"Hors créneau")'),
        ("% respect", f'IF({r("Dans le créneau")}+{r("Toléré")}+{r("Hors créneau")}=0,"",'
                      f'({r("Dans le créneau")}+{r("Toléré")})/({r("Dans le créneau")}+{r("Toléré")}+{r("Hors créneau")}))'),
        ("TC moyen (min)", f'IFERROR(AVERAGEIFS({C("TC (min)")},{by},{C("Mesure valide")},1),"")'),
        ("% < seuil", f'IFERROR(COUNTIFS({by},{C("Mesure valide")},1,{C("TC (min)")},"<"&Param_SeuilTC)'
                      f'/COUNTIFS({by},{C("Mesure valide")},1),"")'),
        ("Démarrage moyen (min)", f'IFERROR(AVERAGEIFS({C("Démarrage (min)")},{by},{C("Écart OK")},1),"")'),
        ("Palettes", f'SUMIFS({C("Palettes")},{by})'),
        ("Pal. / camion", f'IFERROR(AVERAGEIFS({C("Palettes")},{by},{C("Palettes")},">0"),"")'),
        ("Min / palette", f'IFERROR(SUMIFS({C("TC (min)")},{by},{C("Mesure valide")},1,{C("Palettes")},">0")'
                          f'/SUMIFS({C("Palettes")},{by},{C("Mesure valide")},1,{C("Palettes")},">0"),"")'),
        ("TC attendu (min)", f'IFERROR(AVERAGEIFS({C("TC attendu (min)")},{by},{C("Écart attendu (min)")},">-100000"),"")'),
        ("Écart vs attendu (min)", f'IFERROR(AVERAGEIFS({C("Écart attendu (min)")},{by}),"")'),
        ("% plus long", f'IFERROR(COUNTIFS({by},{C("Plus long que normal")},1)/COUNTIFS({by},{C("Plus long que normal")},">=0"),"")'),
        ("Ordre", f'IF({r("Camions")}>0,{r("Lundi")},"")'),
    ]
    k = table_styles(sb)
    st = {"Semaine": k["txt"], "Lundi": k["date"], "Camions": k["int"], "Dans le créneau": k["int"], "Toléré": k["int"],
          "Hors créneau": k["int"], "% respect": k["pct"], "TC moyen (min)": k["min"], "% < seuil": k["pct"],
          "Démarrage moyen (min)": k["smin"], "Ordre": k["date"], "Palettes": k["int"], "Pal. / camion": k["dec1"], "Min / palette": k["min1"],
          "TC attendu (min)": k["min"], "Écart vs attendu (min)": k["smin"], "% plus long": k["pct"]}
    return query_table_parts(tmp, sb, part="sheet4.xml", sheet="SemaineStats", table_no=12, table_id=12, tname=T, qt_no=5, conn_id=5,
                             qname="Liste_Semaines", data=(["Semaine", "Lundi"], values), calc=calc, styles=st,
                             widths={"Démarrage moyen (min)": 13}, tab="FF0AAC23", hstyle=k["head"], cstyle=k["chead"])


def people_sheet(tmp, sb, values, *, who, T, part, sheet, table_no, qt_no, conn_id, qname):
    r = lambda c: this(T, c)  # noqa: E731
    by = f'{C(who)},{r(who)},{BASE}'
    calc = [
        ("Camions", f'COUNTIFS({by},{C("Fin réelle")},">0")'),
        ("TC moyen (min)", f'IFERROR(AVERAGEIFS({C("TC (min)")},{by},{C("Mesure valide")},1),"")'),
        ("% < seuil", f'IFERROR(COUNTIFS({by},{C("Mesure valide")},1,{C("TC (min)")},"<"&Param_SeuilTC)'
                      f'/COUNTIFS({by},{C("Mesure valide")},1),"")'),
        ("Démarrage moyen (min)", f'IFERROR(AVERAGEIFS({C("Démarrage (min)")},{by},{C("Écart OK")},1),"")'),
        ("Hors créneau", f'COUNTIFS({by},{C("Statut créneau")},"Hors créneau")'),
        ("% respect", f'IFERROR(1-{r("Hors créneau")}/(COUNTIFS({by},{C("Statut créneau")},"Dans le créneau")'
                      f'+COUNTIFS({by},{C("Statut créneau")},"Dépassement toléré")+{r("Hors créneau")}),"")'),
        ("Mesures à vérifier", f'COUNTIFS({by},{C("Mesure valide")},0)'),
        ("Palettes", f'SUMIFS({C("Palettes")},{by})'),
        ("Pal. / camion", f'IFERROR(AVERAGEIFS({C("Palettes")},{by},{C("Palettes")},">0"),"")'),
        ("Min / palette", f'IFERROR(SUMIFS({C("TC (min)")},{by},{C("Mesure valide")},1,{C("Palettes")},">0")'
                          f'/SUMIFS({C("Palettes")},{by},{C("Mesure valide")},1,{C("Palettes")},">0"),"")'),
        ("TC attendu (min)", f'IFERROR(AVERAGEIFS({C("TC attendu (min)")},{by},{C("Écart attendu (min)")},">-100000"),"")'),
        ("Écart vs attendu (min)", f'IFERROR(AVERAGEIFS({C("Écart attendu (min)")},{by}),"")'),
        ("% plus long", f'IFERROR(COUNTIFS({by},{C("Plus long que normal")},1)/COUNTIFS({by},{C("Plus long que normal")},">=0"),"")'),
        ("Plus tard", f'COUNTIFS({by},{C("Décalé")},"Chargé plus tard")'),
        ("Plus tôt", f'COUNTIFS({by},{C("Décalé")},"Chargé plus tôt")'),
        ("Non chargés", f'COUNTIFS({by},{C("Décalé")},"Non chargé")'),
        ("Décalés", f'{r("Plus tard")}+{r("Plus tôt")}+{r("Non chargés")}'),
        ("Rang décalés", f'IF({r("Décalés")}>0,{r("Décalés")}+(10000-ROW())/100000,"")'),
        ("Rang", f'IF({r("Camions")}>0,{r("Camions")}+(10000-ROW())/100000,"")'),
    ]
    k = table_styles(sb)
    st = {who: k["txt"], "Camions": k["int"], "TC moyen (min)": k["min"], "% < seuil": k["pct"],
          "Démarrage moyen (min)": k["smin"], "Hors créneau": k["int"], "% respect": k["pct"],
          "Mesures à vérifier": k["int"], "Rang": k["grey"], "Plus tard": k["int"], "Plus tôt": k["int"],
          "Non chargés": k["int"], "Décalés": k["int"], "Rang décalés": k["grey"], "Palettes": k["int"], "Pal. / camion": k["dec1"], "Min / palette": k["min1"],
          "TC attendu (min)": k["min"], "Écart vs attendu (min)": k["smin"], "% plus long": k["pct"]}
    return query_table_parts(tmp, sb, part=part, sheet=sheet, table_no=table_no, table_id=table_no, tname=T, qt_no=qt_no,
                             conn_id=conn_id, qname=qname, data=([who], values), calc=calc, styles=st,
                             widths={who: 16, "Démarrage moyen (min)": 13, "Mesures à vérifier": 11},
                             tab="FF6A4CE2", hstyle=k["head"], cstyle=k["chead"])


def zm19_sheet(tmp, sb, synth):
    """Small summary of ZM19 (the raw lines stay in the connection-only query ZM19_DATA)."""
    k = table_styles(sb)
    st = {"Première date": k["date"], "Dernière date": k["date"], "Nb UM": k["int"], "Palettes": k["int"]}
    w = {"Code palette": 12, "Code connu": 10, "Rattachée": 10, "Nb UM": 10, "Palettes": 10, "Première date": 12,
         "Dernière date": 12}
    rows = synth[PQ.ZM19_SYNTH_COLS].astype(object).where(synth[PQ.ZM19_SYNTH_COLS].notna(), None).values.tolist()
    return query_table_parts(tmp, sb, part="sheet14.xml", sheet="ZM19_Synthese", tname="TblZM19S",
                             data=(PQ.ZM19_SYNTH_COLS, rows), calc=[], styles=st, widths=w, tab="FFE76624",
                             hstyle=k["head"], cstyle=k["chead"])


def codes_sheet(tmp, sb):
    """Editable table CodesPalettes (read by the Power Query Codes_Palettes)."""
    sh = Sheet()
    t = sb.xf(16, True, color="FF1F4E79")
    s_ = sb.xf(10, italic=True, color="FF6B7280")
    h = sb.xf(10, True, color="FFFFFFFF", fill="FF1F4E79", halign="center", wrap=True)
    code = sb.xf(10, True, color=BLACK, fill="FFFEF3C7", halign="center", fmt="@")
    txt = sb.xf(10, color=BLACK)
    num = sb.xf(10, True, color=BLACK, fill="FFFEF3C7", halign="center", fmt="0")
    cnt = sb.xf(10, color="FF6B7280", halign="center", fmt="0")
    sh.set("B2", "Codes supports (ZM19) → nombre de palettes", t)
    sh.set("B3", "Une ligne ZM19 = une unité de manutention. Son code support (Typ Pal) donne le nombre de palettes "
                 "ci-dessous (ex. FE025 = 1 palette Europe, FE050 = 2, FA000 = sans support = 0). Code absent de la "
                 "liste = 1 palette. Ajoutez / corrigez les lignes jaunes puis Données > Actualiser tout.", s_)
    hdr = ["Code", "Description", "Nb palettes", "Site / commentaire", "UM dans ZM19"]
    for j, x in enumerate(hdr):
        sh.set(f"{col(2 + j)}5", x, h)
    n = len(PQ.CODES_PALETTES)
    for i, (c, d, nb, site) in enumerate(PQ.CODES_PALETTES, 6):
        sh.set(f"B{i}", c, code)
        sh.set(f"C{i}", d, txt)
        sh.set(f"D{i}", nb, num)
        sh.set(f"E{i}", site, txt)
        sh.set(f"F{i}", "=SUMPRODUCT((ZM19_Synthese!$A$2:$A$300=CodesPalettes[[#This Row],[Code]])*(ZM19_Synthese!$C$2:$C$300=\"Oui\"),ZM19_Synthese!$D$2:$D$300)", cnt)
    last = 5 + n
    sh.set(f"H5", "UM au code inconnu", h)
    sh.set(f"H6", "=K_ZInc", sb.xf(14, True, color="FFDC3C3D", halign="center", fmt="0"))
    sh.set(f"H7", "comptées 1 palette chacune — ajoutez leur code dans le tableau", sb.xf(9, italic=True,
                                                                                         color="FF6B7280", wrap=True))
    sh.set("H9", "UM ignorées", h)
    sh.set("H10", "=K_ZHors", sb.xf(14, True, color="FF6B7280", halign="center", fmt="0"))
    sh.set("H11", "livraison et transport absents des fichiers LIKP / VTTK : pas comptées", sb.xf(9, italic=True,
                                                                                               color="FF6B7280", wrap=True))
    sh.heights[11] = 40
    sh.set("H13", "Période ZM19", h)
    sh.set("H14", '=IF(ISNUMBER(K_ZD1),' + date_txt("K_ZD1") + '&" → "&' + date_txt("K_ZD2") + ',"—")',
           sb.xf(10, True, color=BLACK, halign="center"))
    sh.heights[3] = 44
    sh.heights[7] = 40
    tail = '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
    xml = V2.simple_sheet_xml(sh, "FFE76624", {1: 2, 2: 10, 3: 30, 4: 11, 5: 24, 6: 12, 7: 3, 8: 22},
                              freeze_row=False, extra_tail=tail)
    (tmp / "xl" / "worksheets" / "sheet13.xml").write_text(xml, encoding="utf-8")
    (tmp / "xl" / "worksheets" / "_rels" / "sheet13.xml.rels").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/'
        '2006/relationships/table" Target="../tables/table6.xml"/></Relationships>', encoding="utf-8")
    cols = "".join(f'<tableColumn id="{j}" name="{escape(x)}"/>' for j, x in enumerate(hdr, 1))
    (tmp / "xl" / "tables" / "table6.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/'
        f'spreadsheetml/2006/main" id="20" name="CodesPalettes" displayName="CodesPalettes" ref="B5:F{last}" '
        f'totalsRowShown="0"><autoFilter ref="B5:F{last}"/><tableColumns count="{len(hdr)}">{cols}</tableColumns>'
        '<tableStyleInfo name="TableStyleLight9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" '
        'showColumnStripes="0"/></table>', encoding="utf-8")


DETAIL_HR = 11   # header row of the detail sheets (slicers above, rows 5-9)
DETAIL_SHEETS = ["Hors_créneau", "À_vérifier", "Décalés"]
ACTIONS = [  # Statut données -> what to correct in SAP
    ("Sans bon VTTK", "Aucun bon de chargement VTTK pour cet itinéraire / horaire : créer ou corriger le bon (heure planifiée)."),
    ("Sans livraison LIKP", "Bon VTTK sans livraison LIKP au même horaire : vérifier la date / heure de chargement des livraisons."),
    ("Chargement non saisi", "Début ou fin de chargement réel non saisi dans VTTK : compléter les heures."),
    ("Chargé un autre jour", "Début réel à plus de 12 h de l'heure prévue : vérifier la date de début réel (ou replanifier)."),
    ("Durée à vérifier", "Temps de chargement < 2 min ou > 3 h : corriger l'heure de début ou de fin de chargement."),
    ("Sortie march. avant fin", "Sortie marchandise LIKP avant la fin de chargement VTTK : vérifier les heures saisies."),
]


def detail_sheet(tmp, sb, *, part, title, intro, rank, n, cols, tab, count_formula, cf=None, row_h=None):
    """List of trucks (one per row) taken from TblCamions with LARGE(rank) - follows the slicers."""
    sh = Sheet()
    t = sb.xf(16, True, color="FF1F4E79")
    sub = sb.xf(10, italic=True, color="FF6B7280")
    cnt = sb.xf(12, True, color="FFDC3C3D")
    h = sb.xf(10, True, color="FFFFFFFF", fill="FF1F4E79", halign="center", valign="center", wrap=True)
    bd = {"bottom": ("thin", "FFE5E7EB")}
    sh.set("B1", title, t)
    sh.set("B2", intro, sub)
    sh.set("B3", count_formula, cnt)
    sh.set(f"{col(len(cols))}1", '=HYPERLINK("#Dashboard!A1","← Retour au Dashboard")',
           sb.xf(10, True, color="FF338CED", halign="right"))
    sh.set("B4", "Les segments suivent ceux du Dashboard. Les flèches des titres de colonnes filtrent aussi la liste.", sb.xf(9, italic=True, color="FF9CA3AF"))
    for r in range(5, 10):
        sh.heights[r] = 21
    HR = DETAIL_HR
    for j, (hd, _f, _fmt, _w, _al) in enumerate(cols):
        sh.set(f"{col(2 + j)}{HR}", hd, h)
    styles = {}
    for r in range(HR + 1, HR + 1 + n):
        k = r - HR
        sh.set(f"A{r}", f'=IFERROR(LARGE({C(rank)},{k}),"")', sb.xf(8, color="FFFFFFFF"))
        if row_h:
            sh.heights[r] = row_h
        for j, (hd, f, fmt, _w, al) in enumerate(cols):
            key = (fmt, al)
            if key not in styles:
                styles[key] = (sb.xf(9, color=BLACK, fmt=fmt, wrap=True, border=bd) if al == "wrap"
                               else sb.xf(10, color=BLACK, fmt=fmt, halign=al, border=bd))
            body = f.replace("ROWREF", f"$A{r}").replace("ROWNUM", str(r))
            sh.set(f"{col(2 + j)}{r}", f'=IF($A{r}="","",{body})', styles[key])
    widths = {1: 3}
    widths.update({2 + j: w for j, (_h, _f, _fmt, w, _al) in enumerate(cols)})
    sh.heights[1] = 26
    sh.heights[HR] = 30
    last = col(1 + len(cols))
    cf_xml = ""
    if cf:
        prio = 1
        for sqref_col, rules in cf:
            c_ = col(2 + sqref_col)
            cf_xml += f'<conditionalFormatting sqref="{c_}{HR + 1}:{c_}{HR + n}">'
            for f, dxf in rules:
                cf_xml += (f'<cfRule type="expression" dxfId="{dxf}" priority="{prio}" stopIfTrue="1">'
                           f'<formula>{escape(f.replace("X", f"{c_}{HR + 1}"))}</formula></cfRule>')
                prio += 1
            cf_xml += "</conditionalFormatting>"
    xml = V2.simple_sheet_xml(sh, tab, widths, freeze_row=False, gridlines=False, autofilter=f"B{HR}:{last}{HR + n}",
                              extra_tail=cf_xml + '<pageMargins left="0.25" right="0.25" top="0.4" bottom="0.4" '
                              'header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" '
                              'fitToHeight="0"/>')
    xml = xml.replace(f'<tabColor rgb="{tab}"/></sheetPr>', f'<tabColor rgb="{tab}"/><pageSetUpPr fitToPage="1"/></sheetPr>', 1)
    xml = xml.replace('workbookViewId="0">', f'workbookViewId="0"><pane ySplit="{HR}" topLeftCell="A{HR + 1}" '
                      f'activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B{HR + 1}" '
                      f'sqref="B{HR + 1}"/>', 1)
    (tmp / "xl" / "worksheets" / part).write_text(xml, encoding="utf-8")
    return f"$B${HR}:${last}${HR + n}"


def detail_sheets(tmp, sb, dx):
    I = lambda c: f"INDEX({C(c)},ROWREF)"  # noqa: E731
    Tx = lambda c: f'{I(c)}&""'  # noqa: E731  text: empty cell -> "" (not 0)
    Nu = lambda c: f'IF(ISNUMBER({I(c)}),{I(c)},"")'  # noqa: E731
    back = '=HYPERLINK("#Dashboard!A1","← Retour au Dashboard")'
    hors_cols = [
        ("Date", I("Date"), DATE, 11, "center"), ("Créneau", Tx("Créneau"), "General", 8, "center"),
        ("Transporteur", Tx("Transporteur"), "General", 13, None), ("Cariste", Tx("Cariste"), "General", 12, None),
        ("Fin créneau", Nu("Fin créneau"), "hh:mm", 9, "center"), ("Début réel", Nu("Début réel"), "hh:mm", 9, "center"),
        ("Fin réelle", Nu("Fin réelle"), "hh:mm", 9, "center"),
        ("Dépassement", f'{I("Dépassement (min)")}/1440', DUR, 13, "center"),
        ("Retard au démarrage", Nu("Démarrage (min)"), SMIN2, 11, "center"),
        ("Temps de chargement", f'IF({I("TC (min)")}="","",{I("TC (min)")}/1440)', DUR, 11, "center"),
        ("Temps attendu", f'IF(N({I("TC attendu (min)")})=0,"",{I("TC attendu (min)")}/1440)', DUR, 10, "center"),
        ("Palettes", f'IF({I("Palettes")}="","",{I("Palettes")})', "0", 9, "center"),
        ("Type dépassement", Tx("Type dépassement"), "General", 17, None), ("N° transports", Tx("N° transports"), "General", 26, None),
    ]
    detail_sheet(tmp, sb, part="sheet15.xml", title="Camions hors créneau — détail",
                 intro="Chargement fini plus de 20 min après la fin du créneau. Du plus récent au plus ancien.",
                 rank="Rang hors date", n=400, cols=hors_cols, tab="FFDC3C3D",
                 count_formula='=K_Hors&" camions hors créneau dans la sélection  ·  début tardif : "&K_DT&'
                               '"  ·  chargement long : "&K_CL',
                 cf=[(12, [('X="Début tardif"', dx["FFF4A26B"]), ('X="Chargement long"', dx["FF93C5FD"])])])
    act = '""'
    for lab, a in reversed(ACTIONS):
        act = f'IF(STATUT="{lab}","{a}",{act})'
    verif_cols = [
        ("Date", I("Date"), DATE, 11, "center"), ("Créneau", Tx("Créneau"), "General", 8, "center"),
        ("Transporteur", Tx("Transporteur"), "General", 13, None), ("Cariste", Tx("Cariste"), "General", 12, None),
        ("Problème", Tx("Statut données"), "General", 20, None),
        ("Action à mener dans SAP", act.replace("STATUT", "$F" + "ROWNUM"), "General", 58, "wrap"),
        ("Début réel", Nu("Début réel"), DTM, 14, "center"), ("Fin réelle", Nu("Fin réelle"), DTM, 14, "center"),
        ("Temps de chargement (min)", Nu("TC (min)"), "0", 11, "center"),
        ("Livraisons LIKP", I("Nb livraisons"), "0", 9, "center"), ("Bons VTTK", I("Nb bons VTTK"), "0", 9, "center"),
        ("N° transports", Tx("N° transports"), "General", 26, None),
    ]
    detail_sheet(tmp, sb, part="sheet16.xml", title="Saisies à vérifier — détail par camion",
                 intro="Saisies SAP incomplètes ou incohérentes, avec l'action à faire. Du plus récent au plus ancien.",
                 rank="Rang vérif", n=600, cols=verif_cols, tab="FFFBB315",
                 count_formula='=K_Verif&" camions à vérifier dans la sélection"',
                 cf=[(4, [('X<>""', dx["FFDC3C3D"])])], row_h=26)
    dec_cols = [
        ("Date prévue", I("Date"), DATE, 11, "center"), ("Créneau", Tx("Créneau"), "General", 8, "center"),
        ("Transporteur", Tx("Transporteur"), "General", 13, None),
        ("Situation", Tx("Décalé"), "General", 16, None),
        ("Décalage", f'IF(ISNUMBER({I("Décalage (j)")}),{I("Décalage (j)")},"")', '+0" j";-0" j";0" j"', 9, "center"),
        ("Début prévu", Nu("Début prévu"), DTM, 14, "center"), ("Début réel", Nu("Début réel"), DTM, 14, "center"),
        ("Fin réelle", Nu("Fin réelle"), DTM, 14, "center"), ("Cariste", Tx("Cariste"), "General", 12, None),
        ("Livraisons LIKP", I("Nb livraisons"), "0", 9, "center"), ("Bons VTTK", I("Nb bons VTTK"), "0", 9, "center"),
        ("N° transports", Tx("N° transports"), "General", 26, None),
    ]
    detail_sheet(tmp, sb, part="sheet17.xml", title="Camions chargés un autre jour ou pas chargés",
                 intro="Prévus un jour et chargés un autre (plus de 12 h d'écart), ou jamais chargés. Du plus récent au "
                       "plus ancien.",
                 rank="Rang décalé", n=300, cols=dec_cols, tab="FFE76624",
                 count_formula='=K_Dec&" chargés un autre jour ("&K_DTard&" plus tard, "&K_DTot&" plus tôt)  ·  "&K_NonCh'
                               '&" non chargés"',
                 cf=[(3, [('X="Non chargé"', dx["FFDC3C3D"]), ('X="Chargé plus tard"', dx["FFF4A26B"]),
                          ('X="Chargé plus tôt"', dx["FF93C5FD"])])])
    return back


def params_sheet(tmp, sb):
    sh = Sheet()
    t = sb.xf(16, True, color="FF1F4E79")
    s = sb.xf(10, italic=True, color="FF6B7280")
    h = sb.xf(10, True, color="FFFFFFFF", fill="FF1F4E79", halign="left", indent=1)
    lab = sb.xf(10, True, color=BLACK, indent=1, border={"bottom": ("thin", "FFE5E7EB")})
    unit = sb.xf(10, color="FF6B7280", halign="center", border={"bottom": ("thin", "FFE5E7EB")})
    expl = sb.xf(9, color="FF374151", wrap=True, border={"bottom": ("thin", "FFE5E7EB")})
    sh.set("B2", "Paramètres du tableau de bord", t)
    sh.set("B3", "Modifiez uniquement les cellules jaunes : tout le classeur se recalcule immédiatement "
                 "(pas besoin d'actualiser les requêtes).", s)
    for c, v in zip("BCDE", ["Paramètre", "Valeur", "Unité", "Utilisation"]):
        sh.set(f"{c}5", v, h)
    names = {}
    for i, (n, label, val, u, e, fmt) in enumerate(PARAMS):
        rr = 6 + i
        sh.set(f"B{rr}", label, lab)
        sh.set(f"C{rr}", val, sb.xf(11, True, color="FF1F2937", fill="FFFEF3C7", halign="center", fmt=fmt,
                                    border={"bottom": ("thin", "FFE5E7EB"), "left": ("thin", "FFF59E0B"),
                                            "right": ("thin", "FFF59E0B"), "top": ("thin", "FFF59E0B")}))
        sh.set(f"D{rr}", u, unit)
        sh.set(f"E{rr}", e, expl)
        sh.heights[rr] = 30
        names[n] = f"'Paramètres'!$C${rr}"
    sh.heights[2] = 26
    xml = V2.simple_sheet_xml(sh, "FFF59E0B", {1: 2, 2: 38, 3: 12, 4: 8, 5: 90}, freeze_row=False, gridlines=False)
    (tmp / "xl" / "worksheets" / "sheet7.xml").write_text(xml, encoding="utf-8")
    return names


GUIDE = [
    ("Shipping Loading — mode d'emploi", "t"),
    ("À quoi sert ce fichier", "h"),
    ("Suivre les chargements : respect des créneaux, temps de chargement, nombre de palettes, et repérer les saisies SAP "
     "à corriger.", ""),
    ("Installation (une seule fois)", "h"),
    ("1. Ouvrir le fichier et cliquer sur « Activer le contenu ».", ""),
    ("2. Alt+F11, puis Insertion > Module.", ""),
    ("3. Coller tout le texte de Installation_requetes.txt, puis F5.", ""),
    ("4. Au message « Installation terminée », enregistrer (Ctrl+S) et répondre Oui pour garder le format .xlsx.", ""),
    ("Mettre à jour", "h"),
    ("1. Déposer les exports SAP dans les dossiers LIKP, VTTK et ZM19 de Shipping_Loading, avec les mêmes noms de "
     "fichiers (ZM19 enregistré sous ZM19_DATA.xls).", ""),
    ("2. Ouvrir le fichier : la mise à jour se fait toute seule. Sinon : Données > Actualiser tout.", ""),
    ("Si Excel demande les niveaux de confidentialité : choisir « Organisationnel ».", ""),
    ("Lire le tableau de bord", "h"),
    ("Les segments en haut (semaine, date, créneau, transporteur, cariste) filtrent tout le fichier, y compris les listes "
     "Hors_créneau, À_vérifier et Décalés.", ""),
    ("Vert = objectif atteint, orange = à surveiller, rouge = sous le seuil. Les objectifs se règlent dans Paramètres.", ""),
    ("Page 1 : respect des créneaux et tendance par semaine.", ""),
    ("Page 2 : hors créneau, caristes, transporteurs, qualité des saisies.", ""),
    ("Page 3 : temps de chargement selon les palettes, camions chargés un autre jour ou pas chargés.", ""),
    ("Page 4 : charge de l'activité (par jour, chargements simultanés, jour de la semaine, créneau) et comparaison des "
     "caristes et transporteurs à volume égal.", ""),
    ("Les règles", "h"),
    ("Un camion = un transporteur + une date et une heure de chargement prévues.", ""),
    ("Créneau : de l'heure prévue à la fin prévue du bon VTTK (sinon 2 h).", ""),
    ("Dans le créneau : le chargement finit avant la fin du créneau. Toléré : jusqu'à 20 min après. Hors créneau : "
     "au-delà.", ""),
    ("Hors créneau « début tardif » : le chargement a commencé en retard (camion arrivé tard ou préparation, SAP ne "
     "permet pas de savoir). « Chargement long » : le chargement a duré plus que d'habitude pour ce nombre de palettes.", ""),
    ("Chargé un autre jour : le chargement a commencé un autre jour que prévu, avec plus de 12 h d'écart. Non chargé : "
     "prévu mais rien n'est saisi (pas venu, annulé ou oubli de saisie). Ces camions ne comptent pas dans le respect "
     "des créneaux.", ""),
    ("Temps de chargement valide : entre 2 min et 3 h. En dehors, la saisie est à vérifier et n'entre pas dans les "
     "moyennes.", ""),
    ("Cariste : celui qui revient le plus souvent dans « Modifié par » des livraisons du camion.", ""),
    ("Palettes", "h"),
    ("Le nombre vient de ZM19 : une ligne = une UM scannée, convertie en palettes avec l'onglet Codes_Palettes "
     "(FE025 = 1, FE050 = 2, FA000 = 0…). Les UM qui ne correspondent à aucun camion sont ignorées.", ""),
    ("Sur les commandes à une palette par article (Cholet, CSF Nîmes…), un camion peut avoir 200 UM pour 33 places au "
     "sol. Au-delà de 66, il est marqué « Multi-UM ».", ""),
    ("Temps attendu : temps moyen des camions de la même tranche de palettes, sur toute la période. Écart = temps réel "
     "− temps attendu. Positif = plus long que d'habitude pour le même volume.", ""),
    ("Les onglets", "h"),
    ("Hors_créneau, À_vérifier, Décalés : la liste des camions concernés (avec l'action à faire dans SAP pour "
     "À_vérifier).", ""),
    ("Paramètres : tolérance, objectifs, seuils (cellules jaunes).", ""),
    ("Camions : une ligne par camion avec tous les calculs.", ""),
    ("CreneauStats, SemaineStats, CaristeStats, TransporteurStats : les chiffres par créneau, semaine, cariste, "
     "transporteur.", ""),
    ("Exclusions : créneaux à ignorer dans tous les calculs.", ""),
    ("Codes_Palettes : nombre de palettes par code support.", ""),
    ("LIKP_DATA, VTTK_DATA, ZM19_Synthese : données SAP, à ne pas modifier.", ""),
]


def guide_sheet(tmp, sb):
    sh = Sheet()
    st = {"t": sb.xf(16, True, color="FF1F4E79"), "h": sb.xf(12, True, color="FF1F4E79", valign="bottom"),
          "": sb.xf(10, color=BLACK, wrap=True, valign="top")}
    r = 2
    for text, kind in GUIDE:
        if kind == "h":
            r += 1
            sh.heights[r] = 24
        elif kind == "":
            sh.heights[r] = 15 * (1 + (len(text) - 1) // 115)
        sh.set(f"B{r}", text, st[kind])
        r += 1
    xml = V2.simple_sheet_xml(sh, "FF6B7280", {1: 2, 2: 105}, freeze_row=False, gridlines=False)
    (tmp / "xl" / "worksheets" / "sheet11.xml").write_text(xml, encoding="utf-8")


# ================================================================ _Calc
def calc_sheet(tmp, sb):
    sh = Sheet()
    b = sb.xf(10, True, color=BLACK)
    n = {}
    K = [  # name, label, formula
        ("K_Plan", "Camions planifiés", f"COUNTIFS({BASE})"),
        ("K_Real", "Camions réalisés", f'COUNTIFS({BASE},{C("Fin réelle")},">0")'),
        ("K_Dans", "Dans le créneau", f'COUNTIFS({BASE},{C("Statut créneau")},"Dans le créneau")'),
        ("K_Tol", "Dépassement toléré", f'COUNTIFS({BASE},{C("Statut créneau")},"Dépassement toléré")'),
        ("K_Hors", "Hors créneau", f'COUNTIFS({BASE},{C("Statut créneau")},"Hors créneau")'),
        ("K_AVerif", "À vérifier (autre jour)", f'COUNTIFS({BASE},{C("Statut créneau")},"À vérifier")'),
        ("K_NonReal", "Non réalisés", f'COUNTIFS({BASE},{C("Statut créneau")},"Non réalisé")'),
        ("K_Resp", "% respect", 'IF(K_Dans+K_Tol+K_Hors=0,"",(K_Dans+K_Tol)/(K_Dans+K_Tol+K_Hors))'),
        ("K_PctHors", "% hors", 'IF(K_Dans+K_Tol+K_Hors=0,"",K_Hors/(K_Dans+K_Tol+K_Hors))'),
        ("K_DT", "Hors : début tardif", f'COUNTIFS({BASE},{C("Type dépassement")},"Début tardif")'),
        ("K_CL", "Hors : chargement long", f'COUNTIFS({BASE},{C("Type dépassement")},"Chargement long")'),
        ("K_NTC", "Mesures valides", f'COUNTIFS({BASE},{C("Mesure valide")},1)'),
        ("K_TC", "TC moyen (jours)", f'IFERROR(AVERAGEIFS({C("TC (min)")},{BASE},{C("Mesure valide")},1)/1440,"")'),
        ("K_TCmin", "TC moyen (min)", 'IF(K_TC="","",K_TC*1440)'),
        ("K_Pct45", "% < seuil", f'IFERROR(COUNTIFS({BASE},{C("Mesure valide")},1,{C("TC (min)")},"<"&Param_SeuilTC)/K_NTC,"")'),
        ("K_Dem", "Démarrage moyen (min)", f'IFERROR(AVERAGEIFS({C("Démarrage (min)")},{BASE},{C("Écart OK")},1),"")'),
        ("K_DemTard", "Démarrages en retard > tolérance",
         f'COUNTIFS({BASE},{C("Écart OK")},1,{C("Démarrage (min)")},">"&Param_Tolerance)'),
        ("K_FS", "Fin → sortie (jours)", f'IFERROR(AVERAGEIFS({C("Fin vers sortie (min)")},{BASE},'
                                         f'{C("Fin vers sortie (min)")},">=0",{C("Fin vers sortie (min)")},"<=1440")/1440,"")'),
        ("K_Proc", "Process total (jours)", f'IFERROR(AVERAGEIFS({C("Process (min)")},{BASE},{C("Mesure valide")},1,'
                                            f'{C("Process (min)")},">=0",{C("Process (min)")},"<=1440")/1440,"")'),
        ("K_Verif", "Saisies à vérifier", f'COUNTIFS({C("Visible")},1,{C("Statut données")},"<>OK",'
                                          f'{C("Statut données")},"<>Exclu")'),
        ("K_MesInv", "Durées hors plage", f'COUNTIFS({BASE},{C("Mesure valide")},0)'),
        ("K_Excl", "Exclus", f'COUNTIFS({C("Visible")},1,{C("Exclu")},1)'),
        ("K_Dmin", "Première date", f'_xlfn.MINIFS({C("Date")},{C("Visible")},1)'),
        ("K_Dmax", "Dernière date", f'_xlfn.MAXIFS({C("Date")},{C("Visible")},1)'),
        ("K_DataMax", "Dernière fin de chargement (toutes données)", f'MAX({C("Fin réelle")})'),
        ("K_NCar", "Caristes actifs", 'COUNTIFS(TblCaristes[Camions],">0")'),
        ("K_NTr", "Transporteurs actifs", 'COUNTIFS(TblTransporteurs[Camions],">0")'),
        ("K_NL", "Lignes LIKP", "ROWS(LIKP_DATA[Livraison])"),
        ("K_NV", "Lignes VTTK", "ROWS(VTTK_DATA[Nº du transport])"),
        ("K_NCam", "Camions (toutes données)", f"COUNTA({C('Clé')})-1"),
        ("K_Pal", "Palettes chargées", f'SUMIFS({C("Palettes")},{BASE})'),
        ("K_NPal", "Camions avec palettes (ZM19)", f'COUNTIFS({BASE},{C("Palettes")},">0")'),
        ("K_PalCam", "Palettes / camion", 'IF(K_NPal=0,"",K_Pal/K_NPal)'),
        ("K_MinPal", "Minutes / palette", f'IFERROR(SUMIFS({C("TC (min)")},{BASE},{C("Mesure valide")},1,{C("Palettes")},">0")'
                                          f'/SUMIFS({C("Palettes")},{BASE},{C("Mesure valide")},1,{C("Palettes")},">0"),"")'),
        ("K_NZ", "UM ZM19 rattachées", 'SUMIFS(TblZM19S[Nb UM],TblZM19S[Rattachée],"Oui")'),
        ("K_ZHors", "UM ZM19 hors LIKP / VTTK", 'SUMIFS(TblZM19S[Nb UM],TblZM19S[Rattachée],"Non")'),
        ("K_ZInc", "UM ZM19 au code inconnu", 'SUMIFS(TblZM19S[Nb UM],TblZM19S[Code connu],"Non",TblZM19S[Rattachée],"Oui")'),
        ("K_ZD1", "ZM19 : première date", '_xlfn.MINIFS(TblZM19S[Première date],TblZM19S[Nb UM],">0")'),
        ("K_ZD2", "ZM19 : dernière date", '_xlfn.MAXIFS(TblZM19S[Dernière date],TblZM19S[Nb UM],">0")'),
        ("K_PN", "Analyse palettes : camions", f'COUNTIFS({C("Analyse pal.")},1)'),
        ("K_PXmax", "Palettes max (camions analysés)", f'_xlfn.MAXIFS({C("Palettes")},{C("Analyse pal.")},1)'),
        ("K_NEc", "Camions avec temps attendu", f'COUNTIFS({BASE},{C("Écart attendu (min)")},">-100000")'),
        ("K_Att", "Temps attendu moyen (min)", f'IFERROR(AVERAGEIFS({C("TC attendu (min)")},{BASE},{C("Écart attendu (min)")},">-100000"),"")'),
        ("K_AttTC", "Temps réel moyen des mêmes camions (min)", f'IFERROR(AVERAGEIFS({C("TC (min)")},{BASE},{C("Écart attendu (min)")},">-100000"),"")'),
        ("K_Ecart", "Écart moyen vs attendu (min)", f'IFERROR(AVERAGEIFS({C("Écart attendu (min)")},{BASE}),"")'),
        ("K_NLong", "Plus longs que la normale", f'COUNTIFS({BASE},{C("Plus long que normal")},1)'),
        ("K_PctLong", "% plus longs que la normale", 'IF(K_NEc=0,"",K_NLong/K_NEc)'),
        ("K_NMulti", "Camions multi-UM", f'COUNTIFS({BASE},{C("Profil UM")},"Multi-UM")'),
        ("K_NSim", "Camions avec simultanés calculés", f'COUNTIFS({BASE},{C("Simultanés")},">=0")'),
        ("K_PctSim", "% chargés en même temps qu'un autre", f'IF(K_NSim=0,"",COUNTIFS({BASE},{C("Simultanés")},">=1")/K_NSim)'),
        ("K_Sim0", "TC moyen chargé seul", f'IFERROR(AVERAGEIFS({C("TC (min)")},{BASE},{C("Simultanés")},0),"")'),
        ("K_Sim2", "TC moyen avec 2 autres et +", f'IFERROR(AVERAGEIFS({C("TC (min)")},{BASE},{C("Simultanés")},">=2"),"")'),
        ("K_DTard", "Chargés plus tard", f'COUNTIFS({BASE},{C("Décalé")},"Chargé plus tard")'),
        ("K_DTot", "Chargés plus tôt", f'COUNTIFS({BASE},{C("Décalé")},"Chargé plus tôt")'),
        ("K_NonCh", "Non chargés", f'COUNTIFS({BASE},{C("Décalé")},"Non chargé")'),
        ("K_Dec", "Chargés un autre jour", "K_DTard+K_DTot"),
        ("K_Dec1", "Chargés le lendemain", f'COUNTIFS({BASE},{C("Décalé")},"Chargé plus tard",{C("Décalage (j)")},1)'),
        ("K_DecMoy", "Décalage moyen (jours, plus tard)", f'IFERROR(AVERAGEIFS({C("Décalage (j)")},{BASE},{C("Décalé")},"Chargé plus tard"),"")'),
        ("K_LastW", "Dernière semaine (lundi)", f'_xlfn.MAXIFS({C("Lundi")},{C("Visible")},1,{C("Fin réelle")},">0")'),
        ("K_W", "Dernière semaine (libellé)", 'IFERROR(INDEX(TblSemaines[Semaine],MATCH(K_LastW,TblSemaines[Lundi],0)),"—")'),
        ("K_WResp", "Respect dernière semaine", 'IFERROR(INDEX(TblSemaines[% respect],MATCH(K_LastW,TblSemaines[Lundi],0)),"")'),
        ("K_W1Resp", "Respect semaine précédente", 'IFERROR(INDEX(TblSemaines[% respect],MATCH(K_LastW-7,TblSemaines[Lundi],0)),"")'),
        ("K_WN", "Camions dernière semaine", 'IFERROR(INDEX(TblSemaines[Camions],MATCH(K_LastW,TblSemaines[Lundi],0)),0)'),
    ]
    for i, (nm, lab, f) in enumerate(K, 1):
        sh.set(f"A{i}", lab)
        sh.set(f"B{i}", "=" + f, b)
        n[nm] = f"_Calc!$B${i}"

    # --- créneaux (cols D:L), rows 2..NCR+1
    hdr = ["Créneau", "Heure", "Camions", "Dans", "Toléré", "Hors", "% respect", "Début tardif", "Chargement long",
           "TC moyen (min)", "Démarrage moyen (min)", "Type dominant", "TC graph", "Attendu graph"]
    for j, h in enumerate(hdr):
        sh.set(f"{col(4 + j)}1", h, b)
    TC_ = "TblCreneaux"
    for k in range(NCR):
        rr = k + 2
        h = f"$E{rr}"
        sh.set(f"E{rr}", f'=IFERROR(SMALL({TC_}[Ordre],{k + 1}),"")')
        sh.set(f"D{rr}", f'=IF({h}="","",TEXT({h},"00")&"h")')

        def g(c):
            return f'=IF({h}="","",INDEX({TC_}[{c}],MATCH({h},{TC_}[Heure],0)))'
        for j, c in enumerate(["Camions", "Dans le créneau", "Toléré", "Hors créneau", "% respect", "Début tardif",
                               "Chargement long", "TC moyen (min)", "Démarrage moyen (min)", "Type dominant"]):
            sh.set(f"{col(6 + j)}{rr}", g(c))
        for cc, c in [("P", "TC moyen (min)"), ("Q", "TC attendu (min)")]:
            sh.set(f"{cc}{rr}", f'=IF({h}="",NA(),IF(ISNUMBER(INDEX({TC_}[{c}],MATCH({h},{TC_}[Heure],0))),'
                                f'INDEX({TC_}[{c}],MATCH({h},{TC_}[Heure],0)),NA()))')

    # --- semaines (cols R:Z), rows 2..NW+1 (chronological, last NW weeks with data)
    hdr = ["Semaine", "Lundi", "Camions", "% respect", "Objectif", "TC moyen (min)", "Objectif TC", "Hors", "% < seuil",
           "Libellé"]
    for j, h in enumerate(hdr):
        sh.set(f"{col(18 + j)}1", h, b)
    for k in range(NW):
        rr = k + 2
        pos = f"COUNT(TblSemaines[Ordre])-{NW - 1 - k}"
        sh.set(f"S{rr}", f'=IF({pos}<1,"",SMALL(TblSemaines[Ordre],{pos}))')
        m = f"MATCH($S{rr},TblSemaines[Lundi],0)"
        sh.set(f"R{rr}", f'=IF($S{rr}="","",INDEX(TblSemaines[Semaine],{m}))')
        sh.set(f"T{rr}", f'=IF($S{rr}="","",INDEX(TblSemaines[Camions],{m}))')
        sh.set(f"U{rr}", f'=IF($S{rr}="",NA(),N(INDEX(TblSemaines[% respect],{m})))')
        sh.set(f"V{rr}", f'=IF($S{rr}="",NA(),Param_ObjRespect)')
        sh.set(f"W{rr}", f'=IF($S{rr}="",NA(),IF(INDEX(TblSemaines[TC moyen (min)],{m})="",NA(),'
                         f'INDEX(TblSemaines[TC moyen (min)],{m})))')
        sh.set(f"X{rr}", f'=IF($S{rr}="",NA(),Param_ObjTC)')
        sh.set(f"Y{rr}", f'=IF($S{rr}="","",INDEX(TblSemaines[Hors créneau],{m}))')
        sh.set(f"Z{rr}", f'=IF($S{rr}="","",INDEX(TblSemaines[% < seuil],{m}))')
        sh.set(f"AA{rr}", f'=IF($S{rr}="","",RIGHT($R{rr},3)&" "&{dm(f"$S{rr}")})')

    # --- distribution of loading times (AC:AE)
    sh.set("AC1", "Tranche", b)
    sh.set("AD1", "Camions", b)
    bins = [("< 15 min", None, 15), ("15–30 min", 15, 30), ("30–45 min", 30, 45), ("45–60 min", 45, 60),
            ("60–90 min", 60, 90), ("≥ 90 min", 90, None)]
    for k, (lab, lo, hi) in enumerate(bins):
        rr = k + 2
        crit = f'{BASE},{C("Mesure valide")},1'
        if lo is not None:
            crit += f',{C("TC (min)")},">={lo}"'
        if hi is not None:
            crit += f',{C("TC (min)")},"<{hi}"'
        sh.set(f"AC{rr}", lab)
        sh.set(f"AD{rr}", f"=COUNTIFS({crit})")

    # --- data quality (AG:AH)
    sh.set("AG1", "Statut données", b)
    sh.set("AH1", "Camions", b)
    for k, lab in enumerate(["Sans bon VTTK", "Sans livraison LIKP", "Chargement non saisi", "Chargé un autre jour",
                             "Durée à vérifier", "Sortie march. avant fin"]):
        rr = k + 2
        sh.set(f"AG{rr}", lab)
        sh.set(f"AH{rr}", f'=COUNTIFS({C("Visible")},1,{C("Statut données")},AG{rr})')

    # --- top caristes / transporteurs (AJ:AP / AR:AX)
    def top(c0, T, who, cols_):
        sh.set(f"{col(c0)}1", "Rang", b)
        for j, c in enumerate([who] + cols_):
            sh.set(f"{col(c0 + 1 + j)}1", c, b)
        for k in range(NK):
            rr = k + 2
            key = f"${col(c0)}{rr}"
            sh.set(f"{col(c0)}{rr}", f'=IFERROR(LARGE({T}[Rang],{k + 1}),"")')
            for j, c in enumerate([who] + cols_):
                sh.set(f"{col(c0 + 1 + j)}{rr}", f'=IF({key}="","",INDEX({T}[{c}],MATCH({key},{T}[Rang],0)))')
    top(36, "TblCaristes", "Cariste", ["Camions", "TC moyen (min)", "% < seuil", "% respect", "Hors créneau",
                                       "Palettes", "Pal. / camion"])
    top(46, "TblTransporteurs", "Transporteur", ["Camions", "TC moyen (min)", "Démarrage moyen (min)", "% respect",
                                                 "Hors créneau"])

    # --- top hors créneau (BA:BL)
    hcols = ["Date", "Créneau", "Transporteur", "Cariste", "Début prévu", "Fin créneau", "Début réel", "Fin réelle",
             "Dépassement (min)", "Démarrage (min)", "TC (min)", "Type dépassement"]
    sh.set("BA1", "Rang", b)
    for j, c in enumerate(hcols):
        sh.set(f"{col(54 + j)}1", c, b)
    for k in range(NH):
        rr = k + 2
        sh.set(f"BA{rr}", f'=IFERROR(LARGE({C("Rang hors")},{k + 1}),"")')
        for j, c in enumerate(hcols):
            sh.set(f"{col(54 + j)}{rr}", f'=IF($BA{rr}="","",INDEX({C(c)},MATCH($BA{rr},{C("Rang hors")},0)))')

    # --- palettes bands (BP:CC): BR = temps attendu (mean of the band over the whole period, ignores the slicers)
    hdr = ["Tranche", "N°", "Attendu (moyenne période)", "Mesures", "Pal. moy.", "TC moyen (min)", "Min / palette", "Réalisés",
           "% respect", "Hors", "TC graph", "Attendu graph", "Écart moyen", "Mesures réf."]
    for j, h in enumerate(hdr):
        sh.set(f"{col(68 + j)}1", h, b)
    for k, (lab, lo) in enumerate(PAL_BANDS):
        rr = k + 2
        band = f'{C("Tranche pal.")},$BQ{rr}'
        an = f'{C("Analyse pal.")},1,{band}'
        sh.set(f"BP{rr}", lab)
        sh.set(f"BQ{rr}", k + 1)
        sh.set(f"CC{rr}", f'=COUNTIFS({C("Mesure valide")},1,{C("Exclu")},0,{band})')
        sh.set(f"BR{rr}", f'=IFERROR(AVERAGEIFS({C("TC (min)")},{C("Mesure valide")},1,{C("Exclu")},0,{band}),"")')
        sh.set(f"BS{rr}", f"=COUNTIFS({an})")
        sh.set(f"BT{rr}", f'=IFERROR(AVERAGEIFS({C("Palettes")},{an}),"")')
        sh.set(f"BU{rr}", f'=IFERROR(AVERAGEIFS({C("TC (min)")},{an}),"")')
        sh.set(f"BV{rr}", f'=IFERROR(SUMIFS({C("TC (min)")},{an})/SUMIFS({C("Palettes")},{an}),"")')
        sh.set(f"BW{rr}", f'=COUNTIFS({BASE},{band},{C("Fin réelle")},">0")')
        st_ = lambda v: f'COUNTIFS({BASE},{band},{C("Statut créneau")},"{v}")'  # noqa: E731
        sh.set(f"BX{rr}", f'=IFERROR(({st_("Dans le créneau")}+{st_("Dépassement toléré")})/({st_("Dans le créneau")}'
                          f'+{st_("Dépassement toléré")}+{st_("Hors créneau")}),NA())')
        sh.set(f"BY{rr}", f'={st_("Hors créneau")}')
        sh.set(f"BZ{rr}", f'=IF(ISNUMBER(BU{rr}),BU{rr},NA())')
        sh.set(f"CA{rr}", f'=IF(ISNUMBER(BR{rr}),BR{rr},NA())')
        sh.set(f"CB{rr}", f'=IFERROR(AVERAGEIFS({C("Écart attendu (min)")},{an}),"")')

    # --- step line "temps attendu" for the scatter (CE:CF): (lo,r1)-(e1,r1)-(e1,r2)-(e2,r2)-...-(xmax,rN)
    sh.set("CE1", "Attendu X", b)
    sh.set("CF1", "Attendu Y", b)
    nb_ = len(PAL_BANDS)
    pts = []
    for k in range(nb_):
        x0 = "1" if k == 0 else str(PAL_BANDS[k][1])
        x1 = str(PAL_BANDS[k + 1][1]) if k < nb_ - 1 else "MAX(K_PXmax,80)"
        pts += [(x0, k), (x1, k)]
    for i, (x, k) in enumerate(pts):
        rr = i + 2
        sh.set(f"CE{rr}", f"={x}")
        sh.set(f"CF{rr}", f"=CA{k + 2}")

    # --- daily (CH:CM), ND working days ending on the last selected date
    for j, h in enumerate(["Jour", "Libellé", "Camions", "Palettes", "TC moyen", "Attendu"]):
        sh.set(f"{col(86 + j)}1", h, b)
    sh.set("CO1", "Début", b)
    sh.set("CO2", f'=IF(ISNUMBER(K_Dmin),MAX(K_Dmin,WORKDAY(K_Dmax,-{ND - 1})),"")')
    for k in range(ND):
        rr = k + 2
        d = f"$CH{rr}"
        sh.set(f"CH{rr}", f'=IF($CO$2="","",IF(WORKDAY($CO$2-1,{k + 1})>K_Dmax,"",WORKDAY($CO$2-1,{k + 1})))')
        sh.set(f"CI{rr}", f'=IF({d}="","",{dm(d)})')
        by_ = f'{BASE},{C("Date")},{d}'
        sh.set(f"CJ{rr}", f'=IF({d}="",NA(),COUNTIFS({by_},{C("Fin réelle")},">0"))')
        sh.set(f"CK{rr}", f'=IF({d}="",NA(),SUMIFS({C("Palettes")},{by_}))')
        sh.set(f"CL{rr}", f'=IF({d}="",NA(),IFERROR(AVERAGEIFS({C("TC (min)")},{by_},{C("Mesure valide")},1),NA()))')
        sh.set(f"CM{rr}", f'=IF({d}="",NA(),IFERROR(AVERAGEIFS({C("TC attendu (min)")},{by_},'
                          f'{C("Écart attendu (min)")},">-100000"),NA()))')

    # --- simultaneous loadings (CQ:CU)
    for j, h in enumerate(["Chargés en même temps", "Camions", "TC moyen", "Attendu", "Pal. moy."]):
        sh.set(f"{col(95 + j)}1", h, b)
    for k, (lab, crit) in enumerate([("Seul à quai", "0"), ("Avec 1 autre", "1"), ("Avec 2 autres et +", '">=2"')]):
        rr = k + 2
        bys = f'{BASE},{C("Simultanés")},{crit}'
        sh.set(f"CQ{rr}", lab)
        sh.set(f"CR{rr}", f"=COUNTIFS({bys})")
        sh.set(f"CS{rr}", f'=IFERROR(AVERAGEIFS({C("TC (min)")},{bys}),NA())')
        sh.set(f"CT{rr}", f'=IFERROR(AVERAGEIFS({C("TC attendu (min)")},{bys},{C("Écart attendu (min)")},">-100000"),NA())')
        sh.set(f"CU{rr}", f'=IFERROR(AVERAGEIFS({C("Palettes")},{bys},{C("Palettes")},">0"),NA())')

    # --- weekday (CW:DA)
    for j, h in enumerate(["Jour", "Camions", "TC moyen", "Attendu", "Min / palette"]):
        sh.set(f"{col(101 + j)}1", h, b)
    for k, lab in enumerate(WEEKDAYS):
        rr = k + 2
        byw = f'{BASE},{C("Jour sem.")},{k + 1}'
        sh.set(f"CW{rr}", lab)
        sh.set(f"CX{rr}", f'=COUNTIFS({byw},{C("Fin réelle")},">0")')
        sh.set(f"CY{rr}", f'=IFERROR(AVERAGEIFS({C("TC (min)")},{byw},{C("Mesure valide")},1),NA())')
        sh.set(f"CZ{rr}", f'=IFERROR(AVERAGEIFS({C("TC attendu (min)")},{byw},{C("Écart attendu (min)")},">-100000"),NA())')
        sh.set(f"DA{rr}", f'=IFERROR(SUMIFS({C("TC (min)")},{byw},{C("Mesure valide")},1,{C("Palettes")},">0")'
                          f'/SUMIFS({C("Palettes")},{byw},{C("Mesure valide")},1,{C("Palettes")},">0"),NA())')

    # --- à volume égal: top caristes (DC:DJ) / transporteurs (DL:DS)
    eq = ["Camions", "Pal. / camion", "TC moyen (min)", "TC attendu (min)", "Écart vs attendu (min)", "% plus long"]
    top(107, "TblCaristes", "Cariste", eq)
    top(116, "TblTransporteurs", "Transporteur", eq)

    # --- transporteurs with the most trucks loaded another day / not loaded (DU:EA)
    dcols = ["Transporteur", "Camions", "Plus tard", "Plus tôt", "Non chargés", "Décalés"]
    sh.set("DU1", "Rang", b)
    for j, c in enumerate(dcols):
        sh.set(f"{col(126 + j)}1", c, b)
    for k in range(NDEC):
        rr = k + 2
        sh.set(f"DU{rr}", f'=IFERROR(LARGE(TblTransporteurs[Rang décalés],{k + 1}),"")')
        for j, c in enumerate(dcols):
            sh.set(f"{col(126 + j)}{rr}", f'=IF($DU{rr}="","",INDEX(TblTransporteurs[{c}],MATCH($DU{rr},'
                                          f'TblTransporteurs[Rang décalés],0)))')

    xml = V2.simple_sheet_xml(sh, "FF6B7280", {1: 34, 2: 14}, freeze_row=False)
    (tmp / "xl" / "worksheets" / "sheet12.xml").write_text(xml, encoding="utf-8")
    return n


# ================================================================ dashboard
def dashboard(tmp, sb, dx):
    sh = Sheet()
    S = {
        "bg": sb.xf(10, color=TXT, fill=BG),
        "title": sb.xf(20, True, color="FFFFFFFF", fill=BG),
        "right": sb.xf(10, color=TXT2, fill=BG, halign="right"),
        "right_i": sb.xf(9, italic=True, color=TXT2, fill=BG, halign="right"),
        "sub": sb.xf(10, color=TXT2, fill=BG),
        "filter": sb.xf(10, True, color="FFBFDBFE", fill=CARD, indent=1, border={"left": ("thick", BLUE)}),
        "filter2": sb.xf(10, True, color="FFBFDBFE", fill=CARD),
        "section": sb.xf(10, True, color=TXT2, fill=BG, valign="bottom", border={"bottom": ("thin", LINE)}),
        "note": sb.xf(8, italic=True, color=TXT2, fill=BG, valign="top", wrap=True),
        "link": sb.xf(9, True, color="FF60A5FA", fill=BG, halign="right", valign="bottom", border={"bottom": ("thin", LINE)}),
    }

    def card_styles(accent):
        a = {"left": ("thick", accent)}
        return {
            "lab0": sb.xf(8, True, color=TXT2, fill=CARD, indent=1, valign="bottom", border=a),
            "lab": sb.xf(8, True, color=TXT2, fill=CARD, valign="bottom"),
            "val0": lambda fmt, size: sb.xf(size, True, color="FFFFFFFF", fill=CARD, indent=1, fmt=fmt, border=a,
                                            halign="left"),
            "val": lambda fmt, size: sb.xf(size, True, color="FFFFFFFF", fill=CARD, fmt=fmt, halign="left"),
            "sub0": sb.xf(8, color=TXT2, fill=CARD, indent=1, valign="top", border=a, wrap=True),
            "sub": sb.xf(8, color=TXT2, fill=CARD, valign="top", wrap=True),
        }

    def th(align="center"):
        return sb.xf(9, True, color="FFE5E7EB", fill=LINE, halign=align, indent=1 if align == "left" else 0)

    def td(fmt="General", align="center", zebra=False, bold=False, color=TXT, size=10):
        return sb.xf(size, bold, color=color, fill=CARD2 if zebra else CARD, halign=align, fmt=fmt,
                     indent=1 if align == "left" else 0)

    last_row = 256
    for r in range(1, last_row + 1):
        for c in range(1, 27):
            sh.set(f"{col(c)}{r}", None, S["bg"])
    H = {1: 10, 2: 36, 3: 20, 4: 24, 5: 8, 13: 12, 14: 22, 15: 20, 16: 40, 17: 34, 18: 8, 19: 20, 20: 34, 21: 34,
         22: 12}
    for r in range(6, 13):
        H[r] = 22
    H.update({121: 20, 122: 40, 123: 40, 124: 10, 165: 20, 166: 40, 167: 40, 168: 10})
    for r in range(23, last_row + 1):
        H.setdefault(r, 18)
    sh.heights.update(H)
    CF = []   # (sqref, [(formula, color)])

    # header
    sh.block("B2:P2", "Shipping Loading — Tableau de bord des chargements", S["title"])
    sh.block("Q2:Y2", f'=IF(ISNUMBER(K_DataMax),"Données jusqu\'au "&{date_txt("K_DataMax")}&" "&TEXT(K_DataMax,"hh:mm"),"")',
             S["right"])
    sh.block("B3:P3", '=K_NL&" livraisons LIKP  ·  "&K_NV&" bons VTTK  ·  "&K_NZ&" UM ZM19 rattachées  ·  "&K_NCam&" camions"', S["sub"])
    sh.block("Q3:Y3", "Actualisation automatique à l'ouverture  ·  Données > Actualiser tout", S["right_i"])
    sh.block("B4:Y4", '="Sélection   ·   "&IF(ISNUMBER(K_Dmin),IF(K_Dmin=K_Dmax,' + date_txt("K_Dmin") + ',' + dm("K_Dmin")
             + '&" → "&' + date_txt("K_Dmax") + '),"aucune donnée")&"   ·   "&K_Plan&" camions planifiés   ·   "'
             '&K_NTr&" transporteurs   ·   "&K_NCar&" caristes"&IF(K_Excl>0,"   ·   "&K_Excl&" exclus","")',
             S["filter2"], first_style=S["filter"])

    sh.block("B8:Y10", "Les segments s'affichent ici après l'installation (voir Mode_emploi).", S["note"])
    cards_cols = [("B", "E"), ("G", "J"), ("L", "O"), ("Q", "T"), ("V", "Y")]

    def card(i, rows, label, value, fmt, sub, accent=BLUE, size=22, cf=None):
        c1, c2 = cards_cols[i]
        cs = card_styles(accent)
        rl, rv, rs = rows
        sh.block(f"{c1}{rl}:{c2}{rl}", label, cs["lab"], first_style=cs["lab0"])
        sh.block(f"{c1}{rv}:{c2}{rv}", value, cs["val"](fmt, size), first_style=cs["val0"](fmt, size))
        sh.block(f"{c1}{rs}:{c2}{rs}", sub, cs["sub"], first_style=cs["sub0"])
        if cf:
            CF.append((f"{c1}{rv}", [(f.replace("X", f"{c1}{rv}"), c) for f, c in cf]))

    resp_cf = [("AND(ISNUMBER(X),X>=Param_ObjRespect)", GOOD), ("AND(ISNUMBER(X),X>=Param_SeuilRespect)", WARN),
               ("ISNUMBER(X)", CRIT)]
    tc_cf = [("AND(ISNUMBER(X),X*1440<=Param_ObjTC)", GOOD), ("AND(ISNUMBER(X),X*1440<=Param_ObjTC*1.25)", WARN),
             ("ISNUMBER(X)", CRIT)]
    p45_cf = [("AND(ISNUMBER(X),X>=Param_ObjPct45)", GOOD), ("AND(ISNUMBER(X),X>=Param_ObjPct45-0.15)", WARN),
              ("ISNUMBER(X)", CRIT)]

    sh.block("B14:Y14", "INDICATEURS CLÉS  —  selon les segments sélectionnés", S["section"])
    A = (15, 16, 17)
    card(0, A, "CAMIONS RÉALISÉS", "=K_Real", INT,
         '="sur "&K_Plan&" planifiés · "&K_NonReal&" non réalisés"&IF(K_AVerif>0," · "&K_AVerif&" à vérifier (hors calcul)","")')
    card(1, A, "RESPECT DU CRÉNEAU", "=K_Resp", PCT,
         '="objectif "&TEXT(Param_ObjRespect*100,"0")&" % · "&K_Dans&" dans le créneau + "&K_Tol&" tolérés"',
         accent=GOOD, cf=resp_cf)
    card(2, A, "HORS CRÉNEAU", "=K_Hors", INT,
         '=IF(K_PctHors="","",TEXT(K_PctHors*100,"0")&" % des réalisés · début tardif : "&K_DT&" · chargement long : "&K_CL)',
         accent=CRIT)
    card(3, A, "TEMPS MOYEN DE CHARGEMENT", "=K_TC", DUR,
         '="objectif "&Param_ObjTC&" min · "&K_NTC&" mesures valides"', cf=tc_cf)
    card(4, A, "DÉMARRAGE VS HEURE PRÉVUE", "=K_Dem", SMIN,
         '="moyenne · "&K_DemTard&" démarrages avec plus de "&Param_Tolerance&" min de retard"')
    B = (19, 20, 21)
    card(0, B, "DERNIÈRE SEMAINE", "=K_WResp", PCT,
         '=K_W&" · "&K_WN&" camions · S-1 : "&IF(K_W1Resp="","—",TEXT(K_W1Resp*100,"0")&" % ("&'
         'IF(K_WResp="","",TEXT((K_WResp-K_W1Resp)*100,"+0;-0;0"))&" pts)")', accent=GOOD, size=18, cf=resp_cf)
    card(1, B, "CHARGEMENTS RAPIDES", "=K_Pct45", PCT,
         '="part des chargements < "&Param_SeuilTC&" min · objectif "&TEXT(Param_ObjPct45*100,"0")&" %"', size=18, cf=p45_cf)
    card(2, B, "FIN CHARGEMENT → SORTIE", "=K_FS", DUR, "moyenne : fin de chargement → sortie marchandise", size=18)
    card(3, B, "PROCESS TOTAL", "=K_Proc", DUR, "début chargement → sortie march.", size=18)
    card(4, B, "SAISIES À VÉRIFIER", "=K_Verif", INT,
         '="dont "&K_MesInv&" durées hors "&Param_TCMin&" min – "&Param_TCMax&" min · détail et actions : onglet À_vérifier"', accent=WARN, size=18)

    # --- créneaux table (B:L) + chart (N:Y)
    sh.block("B23:L23", "RESPECT DES CRÉNEAUX PAR HORAIRE", S["section"])
    sh.block("N23:Y23", "CAMIONS RÉALISÉS PAR CRÉNEAU", S["section"])
    for rng, t, al in [("B24:C24", "Créneau", "left"), ("D24:E24", "Camions", "center"), ("F24:G24", "% respect", "center"),
                       ("H24", "Hors", "center"), ("I24:J24", "TC moyen", "center"), ("K24:L24", "Démarrage", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NCR):
        r, s = 25 + k, k + 2
        z = k % 2 == 1
        e = f'_Calc!$D{s}=""'
        sh.block(f"B{r}:C{r}", f"=_Calc!D{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"D{r}:E{r}", f'=IF({e},"",_Calc!F{s})', td(INT, zebra=z))
        sh.block(f"F{r}:G{r}", f'=IF({e},"",_Calc!J{s})', td(PCT, zebra=z, bold=True))
        sh.block(f"H{r}", f'=IF({e},"",_Calc!I{s})', td(INT, zebra=z, color="FFFCA5A5"))
        sh.block(f"I{r}:J{r}", f'=IF(OR({e},_Calc!M{s}=""),"",_Calc!M{s}/1440)', td(DUR, zebra=z))
        sh.block(f"K{r}:L{r}", f'=IF(OR({e},_Calc!N{s}=""),"",_Calc!N{s})', td(SMIN, zebra=z))
    CF.append((f"F25:F{24 + NCR}", [(f.replace("X", "F25"), c) for f, c in resp_cf]))
    sh.block("B39:Y39", '="Créneau : de l\'heure prévue à la fin du bon VTTK (sinon "&Param_DureeCreneau&" min). Respecté si '
                        'le chargement finit au plus tard "&Param_Tolerance&" min après. Démarrage = début réel − heure prévue."',
             S["note"])

    # --- weekly trend (B:L) + chart (N:Y)
    sh.block("B41:L41", f"TENDANCE PAR SEMAINE  —  {NW} dernières semaines", S["section"])
    sh.block("N41:Y41", "RESPECT DU CRÉNEAU PAR SEMAINE", S["section"])
    for rng, t, al in [("B42:C42", "Semaine", "left"), ("D42:E42", "Camions", "center"), ("F42:G42", "% respect", "center"),
                       ("H42", "Hors", "center"), ("I42:J42", "TC moyen", "center"), ("K42:L42", "Rapides", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NW):
        r, s = 43 + k, k + 2
        z = k % 2 == 1
        e = f'_Calc!$S{s}=""'
        sh.block(f"B{r}:C{r}", f'=IF({e},"",_Calc!AA{s})', td(align="left", zebra=z, bold=True))
        sh.block(f"D{r}:E{r}", f'=IF({e},"",_Calc!T{s})', td(INT, zebra=z))
        sh.block(f"F{r}:G{r}", f'=IF({e},"",IF(ISNUMBER(_Calc!U{s}),_Calc!U{s},""))', td(PCT, zebra=z, bold=True))
        sh.block(f"H{r}", f'=IF({e},"",_Calc!Y{s})', td(INT, zebra=z, color="FFFCA5A5"))
        sh.block(f"I{r}:J{r}", f'=IF({e},"",IF(ISNUMBER(_Calc!W{s}),_Calc!W{s}/1440,""))', td(DUR, zebra=z))
        sh.block(f"K{r}:L{r}", f'=IF({e},"",_Calc!Z{s})', td(PCT, zebra=z))
    CF.append((f"F43:F{42 + NW}", [(f.replace("X", "F43"), c) for f, c in resp_cf]))
    CF.append((f"I43:I{42 + NW}", [(f.replace("X", "I43"), c) for f, c in tc_cf]))
    CF.append((f"K43:K{42 + NW}", [(f.replace("X", "K43"), c) for f, c in p45_cf]))

    # --- causes by slot chart (B:L) + weekly TC chart (N:Y): rows 56-71
    sh.block("B56:L56", "HORS CRÉNEAU  —  début tardif ou chargement long ?", S["section"])
    sh.block("N56:Y56", "TEMPS MOYEN DE CHARGEMENT PAR SEMAINE", S["section"])
    sh.block("B72:Y72", '="Début tardif : le chargement a commencé en retard (camion ou préparation, SAP ne permet pas de le '
                        'savoir). Chargement long : plus long que d\'habitude pour ce nombre de palettes. À vérifier : chargé '
                        'un autre jour ou plus de "&Param_TCMax&" min de chargement, hors calcul."', S["note"])

    # --- top caristes (B:L) / transporteurs (N:Y): rows 74-86
    sh.block("B74:L74", f"CARISTES  —  top {NK} par nombre de camions", S["section"])
    sh.block("N74:Y74", f"TRANSPORTEURS  —  top {NK} par nombre de camions", S["section"])
    for rng, t, al in [("B75:C75", "Cariste", "left"), ("D75", "Camions", "center"), ("E75", "Pal.", "center"),
                       ("F75:G75", "TC moyen", "center"), ("H75", "Pal/cam", "center"),
                       ("I75:J75", "Rapides", "center"), ("K75:L75", "% respect", "center"),
                       ("N75:P75", "Transporteur", "left"), ("Q75:R75", "Camions", "center"),
                       ("S75:T75", "TC moyen", "center"), ("U75:V75", "Démarrage", "center"),
                       ("W75:X75", "% respect", "center"), ("Y75", "Hors", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NK):
        r, s = 76 + k, k + 2
        z = k % 2 == 1
        sh.block(f"B{r}:C{r}", f"=_Calc!AK{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"D{r}", f"=_Calc!AL{s}", td(INT, zebra=z))
        sh.block(f"E{r}", f'=IF(N(_Calc!AQ{s})=0,"",_Calc!AQ{s})', td(INT, zebra=z))
        sh.block(f"F{r}:G{r}", f'=IF(N(_Calc!AM{s})=0,"",_Calc!AM{s}/1440)', td(DUR, zebra=z))
        sh.block(f"H{r}", f'=IF(N(_Calc!AR{s})=0,"",_Calc!AR{s})', td('0.0', zebra=z))
        sh.block(f"I{r}:J{r}", f"=_Calc!AN{s}", td(PCT, zebra=z))
        sh.block(f"K{r}:L{r}", f"=_Calc!AO{s}", td(PCT, zebra=z, bold=True))
        sh.block(f"N{r}:P{r}", f"=_Calc!AU{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"Q{r}:R{r}", f"=_Calc!AV{s}", td(INT, zebra=z))
        sh.block(f"S{r}:T{r}", f'=IF(N(_Calc!AW{s})=0,"",_Calc!AW{s}/1440)', td(DUR, zebra=z))
        sh.block(f"U{r}:V{r}", f"=_Calc!AX{s}", td(SMIN, zebra=z))
        sh.block(f"W{r}:X{r}", f"=_Calc!AY{s}", td(PCT, zebra=z, bold=True))
        sh.block(f"Y{r}", f"=_Calc!AZ{s}", td(INT, zebra=z, color="FFFCA5A5"))
    for rng, x in [(f"K76:K{75 + NK}", "K76"), (f"W76:W{75 + NK}", "W76")]:
        CF.append((rng, [(f.replace("X", x), c) for f, c in resp_cf]))
    for rng, x in [(f"F76:F{75 + NK}", "F76"), (f"S76:S{75 + NK}", "S76")]:
        CF.append((rng, [(f.replace("X", x), c) for f, c in tc_cf]))
    CF.append((f"I76:I{75 + NK}", [(f.replace("X", "I76"), c) for f, c in p45_cf]))

    # --- top hors créneau: rows 88-104
    sh.block("B88:S88", f"CAMIONS HORS CRÉNEAU  —  les {NH} plus gros dépassements de la sélection", S["section"])
    sh.block("T88:Y88", '=HYPERLINK("#\'Hors_créneau\'!A1","Voir les "&K_Hors&" camions hors créneau  →")', S["link"])
    hdrs = [("B89:C89", "Date", "left"), ("D89", "Créneau", "center"), ("E89:F89", "Transporteur", "left"),
            ("G89:H89", "Cariste", "left"), ("I89:J89", "Fin créneau", "center"), ("K89:L89", "Début réel", "center"),
            ("M89:N89", "Fin réelle", "center"), ("O89:P89", "Dépassement", "center"), ("Q89:R89", "Démarrage", "center"),
            ("S89:T89", "Chargement", "center"), ("U89:Y89", "Type de dépassement", "left")]
    for rng, t, al in hdrs:
        sh.block(rng, t, th(al))
    for k in range(NH):
        r, s = 90 + k, k + 2
        z = k % 2 == 1
        e = f'_Calc!$BA{s}=""'
        sh.block(f"B{r}:C{r}", f'=IF({e},"",_Calc!BB{s})', td(DATE, align="left", zebra=z))
        sh.block(f"D{r}", f'=IF({e},"",_Calc!BC{s})', td(zebra=z, bold=True))
        sh.block(f"E{r}:F{r}", f'=IF({e},"",_Calc!BD{s})', td(align="left", zebra=z, bold=True))
        sh.block(f"G{r}:H{r}", f'=IF({e},"",_Calc!BE{s})', td(align="left", zebra=z))
        sh.block(f"I{r}:J{r}", f'=IF({e},"",_Calc!BG{s})', td("hh:mm", zebra=z, color=TXT2))
        sh.block(f"K{r}:L{r}", f'=IF({e},"",_Calc!BH{s})', td("hh:mm", zebra=z))
        sh.block(f"M{r}:N{r}", f'=IF({e},"",_Calc!BI{s})', td("hh:mm", zebra=z))
        sh.block(f"O{r}:P{r}", f'=IF({e},"",_Calc!BJ{s}/1440)', td(DUR, zebra=z, bold=True, color="FFFCA5A5"))
        sh.block(f"Q{r}:R{r}", f'=IF({e},"",_Calc!BK{s})', td(SMIN, zebra=z))
        sh.block(f"S{r}:T{r}", f'=IF(OR({e},_Calc!BL{s}=""),"",_Calc!BL{s}/1440)', td(DUR, zebra=z))
        sh.block(f"U{r}:Y{r}", f'=IF({e},"",_Calc!BM{s})', td(align="left", zebra=z))
    CF.append((f"U90:U{89 + NH}", [('U90="Début tardif"', "FFF4A26B"), ('U90="Chargement long"', "FF93C5FD")]))

    # --- distribution (B:L) + data quality (N:Y): rows 106-117
    sh.block("B106:L106", "TEMPS DE CHARGEMENT  —  répartition des mesures valides", S["section"])
    sh.block("N106:U106", "QUALITÉ DES DONNÉES  —  saisies à vérifier", S["section"])
    sh.block("V106:Y106", '=HYPERLINK("#\'À_vérifier\'!A1","Détail et actions  →")', S["link"])
    for rng, t, al in [("N107:T107", "Statut données", "left"), ("U107:V107", "Camions", "center"),
                       ("W107:Y107", "Part", "center")]:
        sh.block(rng, t, th(al))
    expl = {"Sans bon VTTK": "", "Sans livraison LIKP": "", "Chargement non saisi": "",
            "Chargé un autre jour": "", "Durée à vérifier": "", "Sortie march. avant fin": ""}
    for k, lab in enumerate(expl):
        r, s = 108 + k, k + 2
        z = k % 2 == 1
        sh.block(f"N{r}:T{r}", f"=_Calc!AG{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"U{r}:V{r}", f"=_Calc!AH{s}", td(INT, zebra=z, color="FFFDE68A"))
        sh.block(f"W{r}:Y{r}", f'=IF(K_Plan+K_Excl=0,"",_Calc!AH{s}/(K_Plan))', td(PCT, zebra=z, color=TXT2))
    tot_l = sb.xf(10, True, color="FFFFFFFF", fill=LINE, halign="left", indent=1)
    tot = sb.xf(10, True, color="FFFFFFFF", fill=LINE, halign="center", fmt=INT)
    sh.block("N114:T114", "Total à vérifier", tot_l)
    sh.block("U114:V114", "=K_Verif", tot)
    sh.block("W114:Y114", '=IF(K_Plan=0,"",K_Verif/K_Plan)', sb.xf(10, True, color="FFFFFFFF", fill=LINE,
                                                                     halign="center", fmt=PCT))
    sh.block("N115:Y116", "Temps valide : entre 2 min et 3 h. Le détail et l'action à faire dans SAP sont dans l'onglet À_vérifier.", S["note"])
    sh.block("B118:Y118", "Un camion = un transporteur + une date et une heure prévues. Cariste = celui qui revient le plus dans les livraisons du camion.", S["note"])

    # --- page 3: loading time and volume (rows 120-162)
    ec_cf = [("AND(ISNUMBER(X),X<=0.5)", GOOD), ("AND(ISNUMBER(X),X<=5)", WARN), ("ISNUMBER(X)", CRIT)]
    sh.block("B120:Y120", "TEMPS DE CHARGEMENT ET VOLUME  —  à volume égal, le chargement est-il plus long que d'habitude ?",
             S["section"])
    P = (121, 122, 123)
    card(0, P, "PALETTES (UM) PAR CAMION", "=K_PalCam", "0.0",
         '=IF(K_NPal=0,"pas de données ZM19 sur la sélection",K_Pal&" palettes sur "&K_NPal&" camions, dont "&K_NMulti'
         '&" multi-UM")', accent=ORANGE, size=20)
    card(1, P, "TEMPS ATTENDU", "=K_Att", MIN,
         '="temps habituel pour ces volumes · réel : "&IF(K_AttTC="","—",TEXT(K_AttTC,"0")&" min")', accent=BLUE, size=20)
    card(2, P, "ÉCART AU TEMPS ATTENDU", "=K_Ecart", SMIN2,
         '=IF(K_NEc=0,"","réel − attendu sur "&K_NEc&" camions · négatif = plus rapide")',
         accent=BLUE, size=20, cf=ec_cf)
    card(3, P, "PLUS LONGS QUE LA NORMALE", "=K_PctLong", PCT,
         '=K_NLong&" camions à plus de "&Param_EcartAttendu&" min au-dessus de l\'attendu"', accent=WARN, size=20)
    card(4, P, "CHARGEMENTS SIMULTANÉS", "=K_PctSim", PCT,
         '="chargés en même temps qu\'un autre · seul : "&IF(K_Sim0="","—",TEXT(K_Sim0,"0")&" min")'
         '&", à 3 et + : "&IF(K_Sim2="","—",TEXT(K_Sim2,"0")&" min")', accent=GREY, size=20)

    sh.block("B125:L125", "TEMPS DE CHARGEMENT PAR TRANCHE DE PALETTES (UM)", S["section"])
    sh.block("N125:Y125", "TEMPS MOYEN DE LA SÉLECTION ET TEMPS ATTENDU", S["section"])
    for rng, t, al in [("B126:C126", "Palettes", "left"), ("D126", "Camions", "center"), ("E126", "Pal. moy.", "center"),
                       ("F126:G126", "TC moyen", "center"), ("H126:I126", "Attendu", "center"),
                       ("J126", "Écart", "center"), ("K126:L126", "% respect", "center")]:
        sh.block(rng, t, th(al))
    nb = len(PAL_BANDS)
    for k in range(nb):
        r, s_ = 127 + k, k + 2
        z = k % 2 == 1
        e = f'_Calc!$BS{s_}=0'
        sh.block(f"B{r}:C{r}", f"=_Calc!BP{s_}", td(align="left", zebra=z, bold=True))
        sh.block(f"D{r}", f'=_Calc!BS{s_}', td(INT, zebra=z))
        sh.block(f"E{r}", f'=IF({e},"",_Calc!BT{s_})', td("0", zebra=z))
        sh.block(f"F{r}:G{r}", f'=IF({e},"",_Calc!BU{s_}/1440)', td(DUR, zebra=z, bold=True))
        sh.block(f"H{r}:I{r}", f'=IF(_Calc!BR{s_}="","",_Calc!BR{s_}/1440)', td(DUR, zebra=z, color=TXT2))
        sh.block(f"J{r}", f'=IF(OR({e},_Calc!CB{s_}=""),"",_Calc!CB{s_})', td(SMIN2, zebra=z, bold=True))
        sh.block(f"K{r}:L{r}", f'=IF(ISNUMBER(_Calc!BX{s_}),_Calc!BX{s_},"")', td(PCT, zebra=z, bold=True))
    CF.append((f"J127:J{126 + nb}", [(f.replace("X", "J127"), c) for f, c in ec_cf]))
    CF.append((f"K127:K{126 + nb}", [(f.replace("X", "K127"), c) for f, c in resp_cf]))
    sh.block(f"B{128 + nb}:L{140}",
             "Palettes = UM scannées dans ZM19. Temps attendu = temps moyen des camions de la même tranche sur toute la "
             "période (il ne change pas avec les filtres). Écart positif = plus long que d'habitude pour le même volume.",
             S["note"])
    sh.block("B142:L142", "CHAQUE CAMION : PALETTES × TEMPS DE CHARGEMENT", S["section"])
    sh.block("N142:Y142", "RESPECT DU CRÉNEAU PAR TRANCHE DE PALETTES", S["section"])
    sh.block("B162:Y162", "Un point = un camion. Ligne orange = temps attendu selon le nombre de palettes.", S["note"])

    # --- shifted loadings (rows 164-184, page 3)
    sh.block("B164:S164", "CAMIONS CHARGÉS UN AUTRE JOUR QUE PRÉVU, OU PAS CHARGÉS", S["section"])
    sh.block("T164:Y164", '=HYPERLINK("#\'Décalés\'!A1","Voir la liste  →")', S["link"])
    D_ = (165, 166, 167)
    card(0, D_, "CHARGÉS UN AUTRE JOUR", "=K_Dec", INT,
         '=IF(K_Plan=0,"",TEXT(K_Dec/K_Plan*100,"0")&" % des camions prévus")', accent=WARN, size=20)
    card(1, D_, "CHARGÉS PLUS TARD", "=K_DTard", INT,
         '=IF(K_DTard=0,"","dont "&K_Dec1&" le lendemain")', accent=WARN, size=20)
    card(2, D_, "CHARGÉS PLUS TÔT", "=K_DTot", INT, "avant le jour prévu", accent=BLUE, size=20)
    card(3, D_, "NON CHARGÉS", "=K_NonCh", INT, "prévus mais aucun chargement saisi", accent=CRIT, size=20)
    card(4, D_, "LE PLUS CONCERNÉ", '=IF(_Calc!DV2="","—",_Calc!DV2)', "General",
         '=IF(_Calc!DV2="","",_Calc!EA2&" camions décalés ou non chargés sur "&_Calc!DW2)', accent=GREY, size=16)
    for rng, t, al in [("B169:D169", "Transporteur", "left"), ("E169:F169", "Camions", "center"),
                       ("G169:H169", "Plus tard", "center"), ("I169:J169", "Plus tôt", "center"),
                       ("K169:L169", "Non chargés", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NDEC):
        r, s_ = 170 + k, k + 2
        z = k % 2 == 1
        e = f'_Calc!$DU{s_}=""'
        sh.block(f"B{r}:D{r}", f'=IF({e},"",_Calc!DV{s_})', td(align="left", zebra=z, bold=True))
        sh.block(f"E{r}:F{r}", f'=IF({e},"",_Calc!DW{s_})', td(INT, zebra=z, color=TXT2))
        sh.block(f"G{r}:H{r}", f'=IF({e},"",_Calc!DX{s_})', td(INT, zebra=z, color="FFFDE68A"))
        sh.block(f"I{r}:J{r}", f'=IF({e},"",_Calc!DY{s_})', td(INT, zebra=z))
        sh.block(f"K{r}:L{r}", f'=IF({e},"",_Calc!DZ{s_})', td(INT, zebra=z, color="FFFCA5A5"))
    sh.block("N169:Y178", '="Chargé un autre jour : le chargement a commencé un autre jour que prévu, avec plus de "'
                          '&Param_EcartMax&" h d\'écart (camion venu plus tard ou plus tôt, ou chargement décalé).\n\n'
                          'Non chargé : prévu mais rien n\'est saisi dans SAP (pas venu, annulé ou oubli de saisie).\n\n'
                          'Ces camions ne comptent pas dans le respect des créneaux."', S["note"])

    # --- page 4: activity load (rows 186-222)
    sh.block("B186:Y186", "CHARGE DE L'ACTIVITÉ  —  le nombre de camions du jour et les chargements simultanés pèsent-ils ?",
             S["section"])
    sh.block("B204:Y204", f"Les {ND} derniers jours ouvrés de la sélection. Barres = camions du jour. Bleu = temps moyen "
                          "réel, orange = temps attendu selon les palettes. Bleu au-dessus = journée plus lente que "
                          "prévu pour son volume.", S["note"])
    sh.block("B206:L206", "TEMPS SELON LES CHARGEMENTS SIMULTANÉS", S["section"])
    sh.block("N206:Y206", "TEMPS MOYEN PAR JOUR DE LA SEMAINE", S["section"])
    sh.block("B222:Y222", "Chargés en même temps = autres camions en chargement sur la même période. Orange = temps attendu selon les palettes.", S["note"])

    # --- slots + same-volume comparison (rows 223-255, still page 4)
    sh.block("B224:Y224", "TEMPS MOYEN PAR CRÉNEAU  —  réel et attendu selon les palettes", S["section"])
    sh.block("B241:Y241", "À VOLUME ÉGAL  —  écart au temps attendu (positif = plus long que la normale pour les mêmes palettes)",
             S["section"])
    for rng, t, al in [("B242:C242", "Cariste", "left"), ("D242", "Camions", "center"), ("E242", "Pal/cam", "center"),
                       ("F242:G242", "TC moyen", "center"), ("H242:I242", "Attendu", "center"),
                       ("J242:K242", "Écart", "center"), ("L242", "> normal", "center"),
                       ("N242:P242", "Transporteur", "left"), ("Q242", "Camions", "center"), ("R242", "Pal/cam", "center"),
                       ("S242:T242", "TC moyen", "center"), ("U242:V242", "Attendu", "center"),
                       ("W242:X242", "Écart", "center"), ("Y242", "> normal", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NK):
        r, s_ = 243 + k, k + 2
        z = k % 2 == 1
        for cols_, base in [(("B:C", "D", "E", "F:G", "H:I", "J:K", "L"), 107),
                            (("N:P", "Q", "R", "S:T", "U:V", "W:X", "Y"), 116)]:
            src = [f"_Calc!{col(base + 1 + j)}{s_}" for j in range(7)]
            fm = [f"={src[0]}", f"={src[1]}", f'=IF(N({src[2]})=0,"",{src[2]})', f'=IF(N({src[3]})=0,"",{src[3]}/1440)',
                  f'=IF(N({src[4]})=0,"",{src[4]}/1440)', f'=IF(ISNUMBER({src[5]}),{src[5]},"")',
                  f'=IF(ISNUMBER({src[6]}),{src[6]},"")']
            sty = [td(align="left", zebra=z, bold=True), td(INT, zebra=z), td("0", zebra=z), td(DUR, zebra=z),
                   td(DUR, zebra=z, color=TXT2), td(SMIN2, zebra=z, bold=True), td(PCT, zebra=z)]
            for c_, f_, st_ in zip(cols_, fm, sty):
                c1, c2 = (c_.split(":") + [c_])[:2]
                sh.block(f"{c1}{r}:{c2}{r}" if c1 != c2 else f"{c1}{r}", f_, st_)
    for x in ("J243", "W243"):
        CF.append((f"{x}:{x[0]}{242 + NK}", [(f.replace("X", x), c) for f, c in ec_cf]))
    sh.block("B254:Y255", '="Top 10 par nombre de camions. Écart = temps réel − temps attendu, en moyenne. > normal = part '
             'des camions qui dépassent l\'attendu de plus de "&Param_EcartAttendu&" min."', S["note"])

    # --- XML
    widths = {1: 2.5}
    for c in range(2, 26):
        widths[c] = 7.2
    widths[26] = 2.5
    cols = "".join(f'<col min="{c}" max="{c}" width="{w}" style="{S["bg"]}" customWidth="1"/>' for c, w in widths.items())
    cols += f'<col min="27" max="80" width="9" style="{S["bg"]}"/>'
    sv = ('<sheetView showGridLines="0" showRowColHeaders="0" tabSelected="1" zoomScale="90" zoomScaleNormal="90" '
          'workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView>')
    cf_xml = ""
    prio = 1
    for sqref, rules in CF:
        cf_xml += f'<conditionalFormatting sqref="{sqref}">'
        for f, c in rules:
            cf_xml += (f'<cfRule type="expression" dxfId="{dx[c]}" priority="{prio}" stopIfTrue="1">'
                       f'<formula>{escape(f)}</formula></cfRule>')
            prio += 1
        cf_xml += "</conditionalFormatting>"
    tail = ('<pageMargins left="0.25" right="0.25" top="0.3" bottom="0.3" header="0.2" footer="0.2"/>'
            '<pageSetup paperSize="9" orientation="portrait" fitToHeight="0"/>'
            '<rowBreaks count="3" manualBreakCount="3"><brk id="55" max="16383" man="1"/>'
            '<brk id="118" max="16383" man="1"/><brk id="185" max="16383" man="1"/></rowBreaks>'
            '<drawing r:id="rId1"/>')
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<worksheet {WS_NS}><sheetPr><tabColor rgb="FF338CED"/><pageSetUpPr fitToPage="1"/></sheetPr>'
           f'<dimension ref="A1:Z{last_row}"/><sheetViews>{sv}</sheetViews>'
           f'<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/><cols>{cols}</cols>'
           f'<sheetData>{sh.rows_xml()}</sheetData>{sh.merges_xml()}{cf_xml}'
           '<printOptions horizontalCentered="1"/>' + tail + "</worksheet>")
    (tmp / "xl" / "worksheets" / "sheet1.xml").write_text(xml, encoding="utf-8")
    (tmp / "xl" / "worksheets" / "_rels" / "sheet1.xml.rels").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>', encoding="utf-8")
    return last_row


# ================================================================ charts
def line_multi(title, cat, series, val_fmt, val_max=None, labels=None):
    """series: (name, ref, color, dashed); labels: number format of the data labels of the first series"""
    sers = ""
    for i, (n, v, c, dash) in enumerate(series):
        s = V2._ser(i, n, cat, v, c, "line")
        if labels and i == 0:
            dl = (f'<c:dLbls><c:numFmt formatCode="{escape(labels, {chr(34): "&quot;"})}" sourceLinked="0"/>'
                  '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + V2._txpr(750, "E5E7EB")
                  + '<c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>'
                  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>')
            s = s.replace("<c:cat>", dl + "<c:cat>", 1)
        if dash:
            s = s.replace('<a:round/></a:ln>', '<a:prstDash val="dash"/><a:round/></a:ln>')
            s = re.sub(r"<c:marker>.*?</c:marker>", '<c:marker><c:symbol val="none"/></c:marker>', s, flags=re.S)
            s = s.replace('w="25400"', 'w="15875"')
        sers += s
    plot = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{sers}'
            '<c:marker val="1"/><c:axId val="2001"/><c:axId val="2002"/></c:lineChart>'
            + V2._axes(2001, 2002, val_fmt, val_max=val_max))
    return V2._space(plot, True, title)


def lbl_fmt(xml, fmt):
    """Number format for the data labels of a chart."""
    return xml.replace("<c:dLbls>", f'<c:dLbls><c:numFmt formatCode="{escape(fmt, {chr(34): "&quot;"})}" sourceLinked="0"/>')


def scatter_chart(title, xref, yref, color, trend_color, trend=("_Calc!$CE$2:$CE$11", "_Calc!$CF$2:$CF$11"),
                  trend_name="Temps attendu (moyenne de la tranche)"):
    tx = V2._txpr
    ser = ('<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Camions</c:v></c:tx>'
           '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'
           f'<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="{color}">'
           '<a:alpha val="75000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>'
           f'<c:xVal><c:numRef><c:f>{xref}</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>{yref}</c:f></c:numRef>'
           '</c:yVal><c:smooth val="0"/></c:ser>'
           f'<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>{escape(trend_name)}</c:v></c:tx>'
           f'<c:spPr><a:ln w="22225"><a:solidFill><a:srgbClr val="{trend_color}"/></a:solidFill>'
           '<a:prstDash val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
           f'<c:xVal><c:numRef><c:f>{trend[0]}</c:f></c:numRef></c:xVal>'
           f'<c:yVal><c:numRef><c:f>{trend[1]}</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>')
    grid = ('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="374151"/></a:solidFill></a:ln>'
            '</c:spPr></c:majorGridlines>')
    axl = '<c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="4B5563"/></a:solidFill></a:ln></c:spPr>'

    def ax(i, other, pos, fmt, label):
        ttl = (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" b="0"/></a:pPr><a:r>'
               f'<a:rPr lang="fr-FR" sz="800" b="0"><a:solidFill><a:srgbClr val="9CA3AF"/></a:solidFill></a:rPr>'
               f'<a:t>{label}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')
        return (f'<c:valAx><c:axId val="{i}"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>'
                f'<c:delete val="0"/><c:axPos val="{pos}"/>{grid if pos == "l" else ""}{ttl}'
                f'<c:numFmt formatCode="{escape(fmt, {chr(34): "&quot;"})}" sourceLinked="0"/><c:majorTickMark val="none"/>'
                f'<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>{axl}{tx(800, "9CA3AF")}'
                f'<c:crossAx val="{other}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>')
    plot = ('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>' + ser
            + '<c:axId val="3001"/><c:axId val="3002"/></c:scatterChart>'
            + ax(3001, 3002, "b", "0", "Palettes du camion") + ax(3002, 3001, "l", '0" min"', "Temps de chargement"))
    return V2._space(plot, True, title)


def combo_chart(title, cat, bars, lines, bar_fmt, line_fmt):
    """Bars on the left axis, lines on a right axis. bars/lines: (name, ref, color)."""
    sers_b = "".join(V2._ser(i, n, cat, v, c) for i, (n, v, c) in enumerate(bars))
    dl = ('<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + V2._txpr(700, "D1D5DB")
          + '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/>'
          '<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>')
    sers_l = ""
    for i, (n, v, c) in enumerate(lines, len(bars)):
        sl = V2._ser(i, n, cat, v, c, "line")
        if i > len(bars):
            sl = sl.replace('<a:round/></a:ln>', '<a:prstDash val="dash"/><a:round/></a:ln>')
        sers_l += sl
    ax2 = V2._axes(1003, 1004, line_fmt, val_pos="r", gridlines=False)
    ax2 = ax2.replace('<c:delete val="0"/><c:axPos val="b"/>', '<c:delete val="1"/><c:axPos val="b"/>', 1)
    ax2 = ax2.replace('<c:crosses val="autoZero"/><c:crossBetween', '<c:crosses val="max"/><c:crossBetween')
    plot = (f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{sers_b}{dl}'
            '<c:gapWidth val="60"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>'
            f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{sers_l}'
            '<c:marker val="1"/><c:axId val="1003"/><c:axId val="1004"/></c:lineChart>'
            + V2._axes(1001, 1002, bar_fmt) + ax2)
    return V2._space(plot, True, title)


SLICERS = [  # name, column (table column id), caption, columns, anchor ((c1,r1),(c2,r2))
    ("Semaine", "Semaine", "Semaine", 2, ((1, 5), (5, 12))),
    ("Date", "Date", "Date", 2, ((5, 5), (9, 12))),
    ("Créneau", "Créneau", "Créneau", 3, ((9, 5), (14, 12))),
    ("Transporteur", "Transporteur", "Transporteur / itinéraire", 3, ((14, 5), (20, 12))),
    ("Cariste", "Cariste", "Cariste", 2, ((20, 5), (25, 12))),
]


def charts_drawing_slicers(tmp):
    n2, w2 = NCR + 1, NW + 1
    nb = len(PAL_BANDS) + 1
    _sh, cm, cap = PSEUDO[CAM]
    charts = [
        (V2.bar_chart("Camions réalisés par créneau (heure de début)", f"_Calc!$D$2:$D${n2}",
                      [("Dans le créneau", f"_Calc!$G$2:$G${n2}", GOOD[2:]),
                       ("Dépassement toléré", f"_Calc!$H$2:$H${n2}", WARN[2:]),
                       ("Hors créneau", f"_Calc!$I$2:$I${n2}", CRIT[2:])], "0", stacked=True),
         (13, 23), (25, 38)),
        (line_multi("% respect du créneau par semaine", f"_Calc!$AA$2:$AA${w2}",
                    [("% respect", f"_Calc!$U$2:$U${w2}", GOOD[2:], False),
                     ("Objectif", f"_Calc!$V$2:$V${w2}", GREY[2:], True)], "0%", val_max=1, labels="0%"),
         (13, 41), (25, 55)),
        (V2.bar_chart("Hors créneau par créneau : début tardif / chargement long", f"_Calc!$D$2:$D${n2}",
                      [("Début tardif", f"_Calc!$K$2:$K${n2}", ORANGE[2:]),
                       ("Chargement long", f"_Calc!$L$2:$L${n2}", BLUE[2:])], "0", stacked=True),
         (1, 56), (12, 71)),
        (line_multi("Temps moyen de chargement par semaine (min)", f"_Calc!$AA$2:$AA${w2}",
                    [("TC moyen", f"_Calc!$W$2:$W${w2}", BLUE[2:], False),
                     ("Objectif", f"_Calc!$X$2:$X${w2}", GREY[2:], True)], '0" min"', labels="0"),
         (13, 56), (25, 71)),
        (lbl_fmt(V2.bar_chart("Temps moyen par tranche de palettes : sélection et temps attendu (min)",
                              f"_Calc!$BP$2:$BP${nb}",
                              [("TC moyen (sélection)", f"_Calc!$BZ$2:$BZ${nb}", BLUE[2:]),
                               ("Temps attendu", f"_Calc!$CA$2:$CA${nb}", ORANGE[2:])], '0" min"', labels=True), '0" min"'),
         (13, 125), (25, 140)),
        (scatter_chart("Temps de chargement selon le nombre de palettes (UM)", f"Camions!${cm['Pal. (graph)']}$2:"
                       f"${cm['Pal. (graph)']}${cap}", f"Camions!${cm['TC (graph)']}$2:${cm['TC (graph)']}${cap}",
                       BLUE[2:], ORANGE[2:], trend=(f"_Calc!$CE$2:$CE${1 + 2 * len(PAL_BANDS)}",
                                                    f"_Calc!$CF$2:$CF${1 + 2 * len(PAL_BANDS)}")),
         (1, 142), (12, 161)),
        (lbl_fmt(V2.bar_chart("% respect du créneau par tranche de palettes", f"_Calc!$BP$2:$BP${nb}",
                              [("% respect", f"_Calc!$BX$2:$BX${nb}", GOOD[2:])], "0%", labels=True), "0%"),
         (13, 142), (25, 161)),
        (combo_chart("Par jour : camions réalisés et temps moyen de chargement", f"_Calc!$CI$2:$CI${ND + 1}",
                     [("Camions", f"_Calc!$CJ$2:$CJ${ND + 1}", GREY[2:])],
                     [("Temps moyen réel", f"_Calc!$CL$2:$CL${ND + 1}", BLUE[2:]),
                      ("Temps attendu (palettes)", f"_Calc!$CM$2:$CM${ND + 1}", ORANGE[2:])], "0", '0" min"'),
         (1, 187), (25, 203)),
        (lbl_fmt(V2.bar_chart("Temps moyen selon le nombre de camions chargés en même temps", "_Calc!$CQ$2:$CQ$4",
                              [("TC moyen", "_Calc!$CS$2:$CS$4", BLUE[2:]),
                               ("Temps attendu", "_Calc!$CT$2:$CT$4", ORANGE[2:])], '0" min"', labels=True), '0" min"'),
         (1, 207), (12, 221)),
        (lbl_fmt(V2.bar_chart("Temps moyen par jour de la semaine", f"_Calc!$CW$2:$CW${len(WEEKDAYS) + 1}",
                              [("TC moyen", f"_Calc!$CY$2:$CY${len(WEEKDAYS) + 1}", BLUE[2:]),
                               ("Temps attendu", f"_Calc!$CZ$2:$CZ${len(WEEKDAYS) + 1}", ORANGE[2:])], '0" min"',
                              labels=True), '0" min"'),
         (13, 207), (25, 221)),
        (lbl_fmt(V2.bar_chart("Temps moyen par créneau : réel et attendu selon les palettes", f"_Calc!$D$2:$D${n2}",
                              [("TC moyen", f"_Calc!$P$2:$P${n2}", BLUE[2:]),
                               ("Temps attendu", f"_Calc!$Q$2:$Q${n2}", ORANGE[2:])], '0" min"', labels=True), '0" min"'),
         (1, 225), (25, 239)),
        (V2.bar_chart("Camions par tranche de temps de chargement", "_Calc!$AC$2:$AC$7",
                      [("Camions", "_Calc!$AD$2:$AD$7", BLUE[2:])], "0", labels=True),
         (1, 106), (12, 117)),
    ]
    cdir = tmp / "xl" / "charts"
    cdir.mkdir(parents=True, exist_ok=True)
    (tmp / "xl" / "drawings" / "_rels").mkdir(parents=True, exist_ok=True)
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    anchors = []

    def anchor(c1, r1, c2, r2, inner, off=0):
        return (f'<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{off}</xdr:colOff>'
                f'<xdr:row>{r1}</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col>'
                f'<xdr:colOff>0</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{inner}'
                '<xdr:clientData/></xdr:twoCellAnchor>')
    ct_add = []
    for i, (xml, (c1, r1), (c2, r2)) in enumerate(charts, 1):
        (cdir / f"chart{i}.xml").write_text(xml, encoding="utf-8")
        ct_add.append(f'<Override PartName="/xl/charts/chart{i}.xml" ContentType="application/'
                      'vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
        rels.append(f'<Relationship Id="rIdC{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    f'relationships/chart" Target="../charts/chart{i}.xml"/>')
        inner = (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{100 + i}" name="Graphique {i}"/>'
                 '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                 '</xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                 '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                 f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC{i}"/>'
                 '</a:graphicData></a:graphic></xdr:graphicFrame>')
        anchors.append(anchor(c1, r1, c2, r2, inner))
    rels.append("</Relationships>")
    (tmp / "xl" / "drawings" / "_rels" / "drawing1.xml.rels").write_text("".join(rels), encoding="utf-8")
    (tmp / "xl" / "drawings" / "drawing1.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/'
        'drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + "".join(anchors) + "</xdr:wsDr>", encoding="utf-8")

    return ct_add, []


# ================================================================ DataMashup
def opc_zip(entries, when=None):
    """Zip laid out exactly like the one Excel (System.IO.Packaging) writes inside the DataMashup:
    MS-DOS host, no file attributes, deflate, 'growth hint' padding extra field in local headers."""
    import zlib
    when = when or dt.datetime.now()
    dtime = (when.hour << 11) | (when.minute << 5) | (when.second // 2)
    ddate = ((when.year - 1980) << 9) | (when.month << 5) | when.day
    extra = struct.pack("<HHHH", 0xA220, 24, 0xA028, 20) + bytes(20)
    local, central = b"", b""
    for name, data in entries:
        nb = name.encode("ascii")
        co = zlib.compressobj(9, zlib.DEFLATED, -15)
        comp = co.compress(data) + co.flush()
        crc = zlib.crc32(data) & 0xFFFFFFFF
        off = len(local)
        local += struct.pack("<IHHHHHIIIHH", 0x04034B50, 20, 2, 8, dtime, ddate, crc, len(comp), len(data),
                             len(nb), len(extra)) + nb + extra + comp
        central += struct.pack("<IHHHHHHIIIHHHHHII", 0x02014B50, 45, 20, 2, 8, dtime, ddate, crc, len(comp),
                               len(data), len(nb), 0, 0, 0, 0, 0, off) + nb
    eocd = struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, len(entries), len(entries), len(central), len(local), 0)
    return local + central + eocd


def mashup(tmp, counts, now):
    p = tmp / "customXml" / "item4.xml"
    t = p.read_bytes().decode("utf-16")
    m = re.search(r">([A-Za-z0-9+/=\s]+)</DataMashup>", t)
    d = base64.b64decode(m.group(1))
    o = 4
    parts = []
    for _ in range(4):
        n, = struct.unpack_from("<I", d, o)
        o += 4
        parts.append(d[o:o + n])
        o += n
    pkg, perm, meta, endo = parts
    z = zipfile.ZipFile(io.BytesIO(pkg))
    files = {f: z.read(f) for f in z.namelist()}
    sec = files["Formulas/Section1.m"].decode("utf-8-sig")
    sec = sec.rstrip() + "\n"
    allq = [("Camions_PQ", PQ.M_CAMIONS, PQ.CAMIONS_COLS, PQ.CAMIONS_TYPES, CAM)]
    tnames = {"Liste_Creneaux": "TblCreneaux", "Liste_Semaines": "TblSemaines", "Liste_Caristes": "TblCaristes",
              "Liste_Transporteurs": "TblTransporteurs"}
    for q in ["Liste_Creneaux", "Liste_Semaines", "Liste_Caristes", "Liste_Transporteurs"]:
        mm, cols, types = PQ.QUERIES[q]
        allq.append((q, mm, cols, types, tnames[q]))
    for q, mm, *_ in allq:
        sec += f"\nshared {q} = {mm};\n"
    files["Formulas/Section1.m"] = sec.encode("utf-8")
    pkg = opc_zip([(f, files[f]) for f in ["Config/Package.xml", "[Content_Types].xml", "Formulas/Section1.m"]])

    mv, ml = struct.unpack_from("<II", meta, 0)
    mx = meta[8:8 + ml].decode("utf-8")
    rest = meta[8 + ml:]
    items = ""
    for q, _mm, cols, types, tname in allq:
        names_json = escape("[" + ",".join(f'"{c}"' for c in cols) + "]", {'"': "&quot;"})
        ids = ",".join(f'"Section1/{q}/AutoRemovedColumns1.{{{c},{i}}}"' for i, c in enumerate(cols))
        rel = escape(f'{{"columnCount":{len(cols)},"keyColumnNames":[],"queryRelationships":[],"columnIdentities":[{ids}],'
                     f'"ColumnCount":{len(cols)},"KeyColumnNames":[],"ColumnIdentities":[{ids}],"RelationshipInfo":[]}}',
                     {'"': "&quot;"})
        ftypes = base64.b64encode(bytes(types)).decode()
        e = [("IsPrivate", "l0"), ("QueryID", f"s{uuid.uuid4()}"), ("FillEnabled", "l1"), ("FillObjectType", "sTable"),
             ("FillToDataModelEnabled", "l0"), ("BufferNextRefresh", "l1"), ("ResultType", "sTable"),
             ("NameUpdatedAfterFill", "l0"), ("NavigationStepName", "sNavigation"), ("FillTarget", f"s{tname}"),
             ("FilledCompleteResultToWorksheet", "l1"), ("FillColumnNames", f"s{names_json}"),
             ("FillColumnTypes", f"s{ftypes}"), ("FillLastUpdated", f"d{now}"), ("FillErrorCount", "l0"),
             ("FillErrorCode", "sUnknown"), ("FillCount", f"l{counts[q]}"), ("FillStatus", "sComplete"),
             ("RelationshipInfoContainer", f"s{rel}"), ("AddedToDataModel", "l0")]
        items += (f"<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{q}</ItemPath></ItemLocation>"
                  "<StableEntries>" + "".join(f'<Entry Type="{a}" Value="{b}" />' for a, b in e)
                  + "</StableEntries></Item>")
    mx = mx.replace("</Items>", items + "</Items>")
    mb = mx.encode("utf-8")
    meta = struct.pack("<II", mv, len(mb)) + mb + rest
    out = struct.pack("<I", 0)
    for part in (pkg, perm, meta, endo):
        out += struct.pack("<I", len(part)) + part
    b64 = base64.b64encode(out).decode()
    t = t[:m.start(1)] + b64 + t[m.end(1):]
    p.write_bytes(("﻿" + t.lstrip("﻿")).encode("utf-16-le"))


# ================================================================ installation macro
def vba_str(text):
    """VBA function body building a string line by line."""
    out = []
    for line in text.split("\n"):
        out.append('    s = s & "' + line.replace('"', '""') + '" & vbLf')
    return "\n".join(out)


def vba_installer():
    queries = [("Codes_Palettes", PQ.M_CODES, None, None, 0),
               ("ZM19_DATA", PQ.M_ZM19, None, None, 0),
               ("ZM19_Synthese", PQ.M_ZM19_SYNTH, "ZM19_Synthese", "TblZM19S", len(PQ.ZM19_SYNTH_COLS)),
               ("Camions_PQ", PQ.M_CAMIONS, "Camions", CAM, len(PQ.CAMIONS_COLS)),
               ("Liste_Creneaux", PQ.QUERIES["Liste_Creneaux"][0], "CreneauStats", "TblCreneaux", 1),
               ("Liste_Semaines", PQ.QUERIES["Liste_Semaines"][0], "SemaineStats", "TblSemaines", 2),
               ("Liste_Caristes", PQ.QUERIES["Liste_Caristes"][0], "CaristeStats", "TblCaristes", 1),
               ("Liste_Transporteurs", PQ.QUERIES["Liste_Transporteurs"][0], "TransporteurStats", "TblTransporteurs", 1)]
    for _q, m, *_ in queries:
        m.encode("cp1252")   # the VBA editor works in the Windows code page
    seg = []
    for name, column, cap, ncols, ((c1, r1), (c2, r2)) in SLICERS:
        seg.append(f'    Segment lo, d, "{column}", "{cap}", "{col(c1 + 1)}{r1 + 1}", "{col(c2)}{r2}", {ncols}, '
                   f'{len(seg)}')
    body = [
        "' ===========================================================================",
        "' Shipping Loading - installation des requêtes Power Query (à lancer une fois)",
        "' Alt+F11 > Insertion > Module > coller ce texte > F5 (ou Exécuter > Exécuter Sub)",
        "' Version 3 : ajoute ZM19_DATA (palettes) et la table des codes supports.",
        "' ===========================================================================",
        "Option Explicit",
        "Private Etape As String",
        "Private Bilan As String",
        "",
        "Sub InstallerRequetes()",
        "    Dim wb As Workbook, ws As Worksheet, lo As ListObject, calc As Long",
        "    Set wb = ThisWorkbook",
        "    Bilan = \"\"",
        "    calc = Application.Calculation",
        "    Application.ScreenUpdating = False",
        "    Application.Calculation = xlCalculationManual",
        "    Application.DisplayAlerts = False",
        "    On Error Resume Next",
        "    wb.Queries.FastCombine = True   ' combine LIKP et VTTK sans demande de confidentialité",
        "    If Err.Number <> 0 Then Note \"Option « ignorer les niveaux de confidentialité » non appliquée\": Err.Clear",
        "    On Error GoTo 0",
    ]
    for q, _m, *_ in queries:
        body.append(f'    AjouterRequete "{q}", M_{q}()')
    for q, _m, sheet, tname, n in queries:
        if sheet is None:
            continue   # connection only
        body.append(f'    ChargerTable "{q}", "{sheet}", "{tname}", {n}')
    body += [
        "    AjouterSegments",
        "    On Error Resume Next",
        "    With wb.Worksheets(\"Camions\")   ' dates + heures : colonnes assez larges (sinon #####)",
        "        .Range(\"H:M\").ColumnWidth = 15",
        "        .Range(\"H:M\").NumberFormat = \"dd/mm/yy hh:mm\"",
        "    End With",
        "    For Each ws In wb.Worksheets",
        "        For Each lo In ws.ListObjects",
        "            If lo.SourceType = xlSrcQuery Then lo.QueryTable.RefreshOnFileOpen = True: lo.QueryTable.BackgroundQuery = False",
        "        Next lo",
        "    Next ws",
        "    On Error GoTo 0",
        "    Application.DisplayAlerts = True",
        "    Application.Calculation = calc",
        "    Application.CalculateFull",
        "    Application.ScreenUpdating = True",
        "    wb.Worksheets(\"Dashboard\").Activate",
        "    If Bilan = \"\" Then",
        "        MsgBox \"Installation terminée sans erreur.\" & vbLf & vbLf & \"Enregistrez (Ctrl+S) et répondez OUI pour \" & _",
        "            \"garder le format .xlsx sans macro.\", vbInformation",
        "    Else",
        "        MsgBox \"Installation terminée AVEC des problèmes :\" & vbLf & Bilan & vbLf & _",
        "            \"Faites une capture de ce message.\", vbExclamation",
        "    End If",
        "End Sub",
        "",
        "Private Sub Note(t As String)",
        "    Bilan = Bilan & \"- \" & t & vbLf",
        "End Sub",
        "",
        "Private Sub AjouterRequete(nom As String, formule As String)",
        "    Dim ws As Worksheet, i As Long",
        "    On Error Resume Next",
        "    For Each ws In ThisWorkbook.Worksheets",
        "        For i = ws.ListObjects.Count To 1 Step -1",
        "            If ws.ListObjects(i).Name = nom Then ws.ListObjects(i).Delete",
        "        Next i",
        "    Next ws",
        "    ThisWorkbook.Queries(nom).Delete",
        "    ThisWorkbook.Connections(\"Requête - \" & nom).Delete",
        "    Err.Clear",
        "    ThisWorkbook.Queries.Add Name:=nom, Formula:=formule",
        "    If Err.Number <> 0 Then Note \"Création de la requête \" & nom & \" : \" & Err.Description",
        "    On Error GoTo 0",
        "End Sub",
        "",
        "Private Sub ChargerTable(q As String, feuille As String, nomTable As String, nbCol As Long)",
        "    Dim ws As Worksheet, lo As ListObject",
        "    On Error GoTo Pb",
        "    Etape = \"préparation de l'onglet \" & feuille",
        "    Set ws = ThisWorkbook.Worksheets(feuille)",
        "    Do While ws.ListObjects.Count > 0",
        "        ws.ListObjects(1).Delete",
        "    Loop",
        "    ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, nbCol)).ClearContents",
        "    Etape = \"création du tableau \" & nomTable",
        "    Set lo = ws.ListObjects.Add(SourceType:=0, Source:=\"OLEDB;Provider=Microsoft.Mashup.OleDb.1;\" & _",
        "        \"Data Source=$Workbook$;Location=\" & q & \";Extended Properties=\"\"\"\"\", Destination:=ws.Range(\"$A$1\"))",
        "    Etape = \"paramétrage du tableau \" & nomTable",
        "    With lo.QueryTable",
        "        .CommandType = xlCmdSql",
        "        .CommandText = Array(\"SELECT * FROM [\" & q & \"]\")",
        "        .RowNumbers = False",
        "        .PreserveFormatting = True",
        "        .BackgroundQuery = False",
        "        .SaveData = True",
        "        .AdjustColumnWidth = False",
        "        .PreserveColumnInfo = True",
        "    End With",
        "    On Error Resume Next",
        "    lo.QueryTable.RefreshStyle = xlOverwriteCells",
        "    lo.QueryTable.RefreshOnFileOpen = True",
        "    Err.Clear",
        "    On Error GoTo Pb",
        "    Etape = \"actualisation de la requête \" & q & \" (lecture des fichiers LIKP / VTTK / ZM19)\"",
        "    lo.QueryTable.Refresh BackgroundQuery:=False",
        "    Etape = \"nom du tableau \" & nomTable",
        "    lo.Name = nomTable",
        "    lo.TableStyle = \"TableStyleMedium2\"",
        "    Exit Sub",
        "Pb:",
        "    Note Etape & \" : \" & Err.Description & \" (\" & Err.Number & \")\"",
        "    On Error Resume Next",
        "    If Not lo Is Nothing Then lo.Name = nomTable",
        "End Sub",
        "",
        "Private Sub AjouterSegments()",
        "    Dim i As Long, lo As ListObject, d As Worksheet",
        "    On Error Resume Next",
        "    For i = ThisWorkbook.SlicerCaches.Count To 1 Step -1",
        "        ThisWorkbook.SlicerCaches(i).Delete",
        "    Next i",
        "    Err.Clear",
        f"    Set lo = ThisWorkbook.Worksheets(\"Camions\").ListObjects(\"{CAM}\")",
        "    If lo Is Nothing Then Note \"Segments non créés : tableau TblCamions absent\": Exit Sub",
        "    On Error GoTo 0",
        "    Set d = ThisWorkbook.Worksheets(\"Dashboard\")",
    ] + seg + [
        "End Sub",
        "",
        "Private Sub Segment(lo As ListObject, d As Worksheet, champ As String, titre As String, c1 As String, "
        "c2 As String, nbCol As Long, idx As Long)",
        "    Dim sc As SlicerCache, sl As Slicer, r1 As Range, r2 As Range, nm As Variant, w2 As Worksheet",
        "    On Error GoTo Pb",
        "    Set r1 = d.Range(c1)",
        "    Set r2 = d.Range(c2)",
        "    Set sc = ThisWorkbook.SlicerCaches.Add2(lo, champ)",
        "    Set sl = sc.Slicers.Add(d, , , titre, r1.Top, r1.Left + 3, r2.Left + r2.Width - r1.Left - 6, "
        "r2.Top + r2.Height - r1.Top)",
        "    On Error Resume Next",
        "    sl.Style = \"SlicerStyleDark1\"",
        "    sl.NumberOfColumns = nbCol",
        "    ' mêmes segments en haut des feuilles de détail",
        "    For Each nm In Array(" + ", ".join(f'"{x}"' for x in DETAIL_SHEETS) + ")",
        "        Err.Clear",
        "        Set w2 = ThisWorkbook.Worksheets(nm)",
        "        Set sl = sc.Slicers.Add(w2, , , titre, w2.Range(\"B5\").Top, w2.Range(\"B5\").Left + idx * 150, 145, "
        "w2.Range(\"B5:B9\").Height)",
        "        sl.Style = \"SlicerStyleLight1\"",
        "        If Err.Number <> 0 Then Note \"Segment \" & champ & \" sur \" & nm & \" : \" & Err.Description",
        "    Next nm",
        "    Exit Sub",
        "Pb:",
        "    Note \"Segment \" & champ & \" : \" & Err.Description",
        "End Sub",
    ]
    for q, m, *_ in queries:
        body += ["", f"Private Function M_{q}() As String", "    Dim s As String", vba_str(m), f"    M_{q} = s",
                 "End Function"]
    return "\r\n".join(body) + "\r\n"


# ================================================================ main
def main(src, dst, zm_path=None):
    work = Path(tempfile.mkdtemp())
    tmp = work / "x"
    with zipfile.ZipFile(src) as z:
        z.extractall(tmp)
    likp = pd.read_excel(src, sheet_name="LIKP_DATA")
    vttk = pd.read_excel(src, sheet_name="VTTK_DATA")
    zm = PQ.zm19(zm_path) if zm_path else pd.DataFrame(columns=PQ.ZM19_COLS)
    cam = PQ.camions(likp, vttk, zm)
    lists = PQ.lists(cam)

    # --- drop everything that is rebuilt
    ws = tmp / "xl" / "worksheets"
    keep = {"sheet2.xml": "sheet10.xml", "sheet3.xml": "sheet9.xml", "sheet6.xml": "sheet8.xml"}
    for f in list(ws.glob("sheet*.xml")):
        if f.name in keep:
            f.rename(ws / ("_keep_" + keep[f.name]))
        else:
            f.unlink()
    for f in list((ws / "_rels").glob("*.rels")):
        if f.name[:-5] in keep:
            f.rename(ws / "_rels" / ("_keep_" + keep[f.name[:-5]] + ".rels"))
        else:
            f.unlink()
    for f in list(ws.glob("_keep_*")) + list((ws / "_rels").glob("_keep_*")):
        f.rename(f.with_name(f.name[6:]))
    for n in (3, 4, 6):
        (tmp / "xl" / "tables" / f"table{n}.xml").unlink()
    for d in ("charts", "drawings", "slicers", "slicerCaches"):
        shutil.rmtree(tmp / "xl" / d, ignore_errors=True)
    (tmp / "xl" / "calcChain.xml").unlink(missing_ok=True)
    (tmp / "xl" / "drawings" / "_rels").mkdir(parents=True)
    (tmp / "xl" / "worksheets" / "_rels").mkdir(exist_ok=True)

    sb = StyleBook(tmp / "xl" / "styles.xml")
    dx = add_dxfs(sb, [GOOD, WARN, CRIT, "FFF4A26B", "FF93C5FD"])
    pnames = params_sheet(tmp, sb)
    rng = {}
    rng["Camions"] = camions_sheet(tmp, sb, cam)
    rng["CreneauStats"] = creneau_sheet(tmp, sb, lists["Liste_Creneaux"])
    rng["SemaineStats"] = semaine_sheet(tmp, sb, [[a, b] for a, b in lists["Liste_Semaines"]])
    rng["CaristeStats"] = people_sheet(tmp, sb, lists["Liste_Caristes"], who="Cariste", T="TblCaristes",
                                       part="sheet5.xml", sheet="CaristeStats", table_no=13, qt_no=6, conn_id=6, qname="Liste_Caristes")
    rng["TransporteurStats"] = people_sheet(tmp, sb, lists["Liste_Transporteurs"], who="Transporteur",
                                            T="TblTransporteurs", part="sheet6.xml", sheet="TransporteurStats", table_no=14, qt_no=7, conn_id=7,
                                            qname="Liste_Transporteurs")
    rng["ZM19_Synthese"] = zm19_sheet(tmp, sb, PQ.zm19_synth(zm, likp, vttk))
    codes_sheet(tmp, sb)
    knames = calc_sheet(tmp, sb)
    guide_sheet(tmp, sb)
    last_row = dashboard(tmp, sb, dx)
    detail_sheets(tmp, sb, dx)
    sb.save()
    ct_charts, seg_names = charts_drawing_slicers(tmp)
    for pp in ("sheet1.xml", "sheet2.xml", "sheet3.xml", "sheet4.xml", "sheet5.xml", "sheet6.xml", "sheet12.xml",
               "sheet13.xml", "sheet14.xml", "sheet15.xml", "sheet16.xml", "sheet17.xml"):
        f = ws / pp
        f.write_text(resolve_sheet_xml(f.read_text(encoding="utf-8")), encoding="utf-8")

    # connections.xml and the DataMashup (customXml/item4.xml) are kept exactly as Excel wrote them

    # --- workbook.xml
    old = (tmp / "xl" / "workbook.xml").read_text(encoding="utf-8")
    sheets = "".join(f'<sheet name="{escape(n)}" sheetId="{i + 1}"' + (f' state="{s}"' if s else "")
                     + f' r:id="rId{i + 1}"/>' for i, (n, _p, s) in enumerate(SHEETS))
    likp_ref = re.search(r'DonnéesExternes_1"[^>]*>([^<]+)<', old).group(1)
    vttk_ref = re.search(r'DonnéesExternes_2"[^>]*>([^<]+)<', old).group(1)
    names = [
        (f'_xlnm.Print_Area" localSheetId="{IDX["Dashboard"]}', f"Dashboard!$A$1:$Z${last_row}"),
        (f'DonnéesExternes_1" localSheetId="{IDX["LIKP_DATA"]}" hidden="1', likp_ref),
        (f'DonnéesExternes_2" localSheetId="{IDX["VTTK_DATA"]}" hidden="1', vttk_ref),
    ]
    for k_, v in sorted({**pnames, **knames}.items()):
        names.append((k_, v))
    names.sort(key=lambda kv: kv[0].split('"')[0].lower())
    dn = "".join(f'<definedName name="{a}">{escape(b)}</definedName>' for a, b in names)
    nsl = len(SLICERS)
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/'
          'spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x15" '
          'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
          '<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="30527"/><workbookPr defaultThemeVersion="166925"/>'
          '<bookViews><workbookView xWindow="-120" yWindow="-120" windowWidth="29040" windowHeight="15720" activeTab="0"/>'
          f'</bookViews><sheets>{sheets}</sheets><definedNames>{dn}</definedNames>'
          '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
    (tmp / "xl" / "workbook.xml").write_text(wb, encoding="utf-8")

    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    rels = [f'<Relationship Id="rId{i + 1}" Type="{R}worksheet" Target="worksheets/{pp}"/>'
            for i, (_n, pp, _s) in enumerate(SHEETS)]
    rels += [f'<Relationship Id="rIdT" Type="{R}theme" Target="theme/theme1.xml"/>',
             f'<Relationship Id="rIdY" Type="{R}styles" Target="styles.xml"/>',
             f'<Relationship Id="rIdSS" Type="{R}sharedStrings" Target="sharedStrings.xml"/>',
             f'<Relationship Id="rIdCN" Type="{R}connections" Target="connections.xml"/>']
    rels += [f'<Relationship Id="rIdX{i}" Type="{R}customXml" Target="../customXml/item{i}.xml"/>' for i in range(1, 5)]
    (tmp / "xl" / "_rels" / "workbook.xml.rels").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships">' + "".join(rels) + "</Relationships>", encoding="utf-8")

    # --- content types
    W = "application/vnd.openxmlformats-officedocument."
    ov = [("/xl/workbook.xml", W + "spreadsheetml.sheet.main+xml")]
    ov += [(f"/xl/worksheets/{pp}", W + "spreadsheetml.worksheet+xml") for _n, pp, _s in SHEETS]
    ov += [(f"/xl/tables/table{n}.xml", W + "spreadsheetml.table+xml") for n in (1, 2, 5, 6)]
    ov += [(f"/xl/queryTables/queryTable{n}.xml", W + "spreadsheetml.queryTable+xml") for n in (1, 2)]
    ov += [("/xl/drawings/drawing1.xml", W + "drawing+xml"),
           ("/xl/theme/theme1.xml", W + "theme+xml"), ("/xl/styles.xml", W + "spreadsheetml.styles+xml"),
           ("/xl/sharedStrings.xml", W + "spreadsheetml.sharedStrings+xml"),
           ("/xl/connections.xml", W + "spreadsheetml.connections+xml"),
           ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
           ("/docProps/app.xml", W + "extended-properties+xml"),
           ("/docProps/custom.xml", W + "custom-properties+xml")]
    ov += [(f"/customXml/itemProps{i}.xml", W + "customXmlProperties+xml") for i in range(1, 5)]
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/'
          'package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.openxmlformats-'
          'officedocument.spreadsheetml.printerSettings"/><Default Extension="rels" ContentType="application/'
          'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
          + "".join(f'<Override PartName="{a}" ContentType="{b}"/>' for a, b in ov) + "".join(ct_charts) + "</Types>")
    (tmp / "[Content_Types].xml").write_text(ct, encoding="utf-8")

    titles = [n for n, _p, _s in SHEETS]
    (tmp / "docProps" / "app.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/'
        'officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/'
        'docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false'
        '</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Feuilles de calcul'
        f'</vt:lpstr></vt:variant><vt:variant><vt:i4>{len(titles)}</vt:i4></vt:variant></vt:vector></HeadingPairs>'
        f'<TitlesOfParts><vt:vector size="{len(titles)}" baseType="lpstr">'
        + "".join(f"<vt:lpstr>{escape(t)}</vt:lpstr>" for t in titles)
        + '</vt:vector></TitlesOfParts><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
        '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>', encoding="utf-8")

    # --- Exclusions sheet: not selected
    p = ws / "sheet8.xml"
    p.write_text(p.read_text(encoding="utf-8").replace(' tabSelected="1"', ""), encoding="utf-8")
    for pp in ("sheet9.xml", "sheet10.xml"):
        q = ws / pp
        q.write_text(q.read_text(encoding="utf-8").replace(' tabSelected="1"', ""), encoding="utf-8")

    vba = vba_installer()
    Path(dst).with_name("Installation_requetes.txt").write_text(vba, encoding="utf-8")

    files = [f for f in tmp.rglob("*") if f.is_file()]
    files.sort(key=lambda f: (f.name != "[Content_Types].xml", str(f)))
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, f.relative_to(tmp).as_posix())
    shutil.rmtree(work)
    return cam


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
