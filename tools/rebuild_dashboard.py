"""Rebuild Shipping_Loading_Dashboard.xlsx so it scales with the Power Query data.

Usage:
    python tools/rebuild_dashboard.py <source.xlsx> <output.xlsx>

What it does (directly on the XML parts, so that Power Query, connections,
slicers and the chart are preserved):
  * restores the LIKP_DATA queryTable part if it is ever missing;
  * enlarges every calculation grid (LIKP, VTTK, DetailLivraisons, Camions,
    key sheets, EvolutionData) and every reference to it;
  * adds the date to the truck key (Itinéraire|Heure prévue|Date) so that
    several days of history are no longer merged together;
  * replaces the slow cumulative formulas (COUNTIF/SUM/SUMPRODUCT on growing
    ranges) with linear ones;
  * removes locale dependent TEXT(date,"dd/mm/yyyy") formats;
  * removes calcChain and forceFullCalc (full recalculation on every click).
"""
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

# ---------------------------------------------------------------- capacities
CAP_L = 8000   # LIKP delivery lines (LIKP_DATA rows)
CAP_V = 5000   # VTTK loading orders (VTTK_DATA rows)
CAP_C = 2500   # distinct trucks (Itinéraire | heure prévue | date)
CAP_D = 400    # distinct dates

L_END, V_END, C_END, D_END = CAP_L + 1, CAP_V + 1, CAP_C + 1, CAP_D + 1

# (sheet, old last row) -> new last row, for absolute ranges in any formula
RANGE_MAP = {
    ("LIKP", 501): L_END,
    ("VTTK", 501): V_END,
    ("DetailLivraisons", 501): L_END,
    ("Camions", 201): C_END,
    ("_AllKeys", 1000): CAP_L,
    ("_CaristeKeys", 200): CAP_C,
    ("_TransporteurKeys", 200): CAP_C,
    ("_DateKeys", 200): CAP_C,
    ("EvolutionData", 51): D_END,
}


def remap_ranges(formula):
    for (sheet, old), new in RANGE_MAP.items():
        pat = re.compile(
            r"(?<![A-Za-z0-9_])(%s!\$[A-Z]{1,3}\$\d+:\$[A-Z]{1,3}\$)%d(?!\d)" % (re.escape(sheet), old)
        )
        formula = pat.sub(lambda m: m.group(1) + str(new), formula)
    return formula


def date_txt(x):
    """Locale independent dd/mm/yyyy (TEXT(x,"dd/mm/yyyy") breaks in French Excel)."""
    return f'TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")&"/"&YEAR({x})'


def dm(x):
    """Short locale independent dd/mm."""
    return f'TEXT(DAY({x}),"00")&"/"&TEXT(MONTH({x}),"00")'


def secs(x):
    return f"ROUND(MOD({x},1)*86400,0)"


def real_secs(x):
    """Actual SAP time: 00:00:00 means 'not entered' -> blank."""
    return f'=IF({x}="","",IF(ROUND(MOD({x},1)*86400,0)=0,"",ROUND(MOD({x},1)*86400,0)))'


# ------------------------------------------------------- formula overrides
def mirror(src_sheet, end, col):
    rng = f"{src_sheet}!${col}$1:${col}${end}"
    return f'=IF(INDEX({rng},ROW())="","",INDEX({rng},ROW()))'


LIKP_OV = {get_column_letter(i): mirror("LIKP_DATA", L_END, get_column_letter(i)) for i in range(1, 17)}
LIKP_OV.update({
    "Q": f'=IF(H2="","",{secs("H2")})',
    "R": f'=IF(I2="","",{secs("I2")})',
    # truck key now carries the loading date
    "S": '=IF(OR(C2="",Q2="",NOT(ISNUMBER(G2))),"",C2&"|"&Q2&"|"&G2)',
})

def shift6(raw, prev):
    d = f"MOD({prev}-{raw}+86400,86400)"
    return (f'=IF({raw}="","",IF({prev}="",{raw},IF(AND({d}>=19800,{d}<=23400),'
            f'MOD({raw}+21600,86400),{raw})))')


VTTK_OV = {get_column_letter(i): mirror("VTTK_DATA", V_END, get_column_letter(i)) for i in range(1, 22)}
VTTK_OV.update({
    "V": real_secs("K2"),
    "W": real_secs("L2"),
    "Y": real_secs("N2"),
    "AA": real_secs("O2"),
    "AC": real_secs("P2"),
    # 6h shift correction (unchanged rule), but nested IFs so that a blank
    # previous step no longer produces #VALUE!
    "X": shift6("W2", "V2"),
    "Z": shift6("Y2", "X2"),
    "AB": shift6("AA2", "Z2"),
    "AD": shift6("AC2", "AB2"),
    "AE": f'=IF(J2="","",{secs("J2")})',
    "AF": f'=IF(M2="","",{secs("M2")})',
    "AG": '=IF(OR(I2="",AE2="",NOT(ISNUMBER(Q2))),"",I2&"|"&AE2&"|"&Q2)',
})


def keys_ov(src):
    """Distinct-value helper sheets (_AllKeys, _CaristeKeys, ...), row 1 based."""
    return {
        "A": src,
        "B": f'=IF(A1="","",IF(MATCH(A1,$A$1:$A${{N}},0)=ROW(),1,0))',
        "C": '=IF(B1=1,D1,"")',
        "D": ("=N(B1)", "=D1+N(B2)"),  # running count of distinct values
    }


ALLKEYS_OV = keys_ov(f'=IFERROR(INDEX(LIKP!$S$2:$S${L_END},ROW()),"")')

CAMIONS_OV = {
    "A": f'=IFERROR(INDEX(_AllKeys!$A$1:$A${CAP_L},MATCH(ROW()-1,_AllKeys!$C$1:$C${CAP_L},0)),"")',
    "C": '=IF(A2="","",IFERROR(VALUE(MID(A2,FIND("|",A2)+1,FIND("|",A2,FIND("|",A2)+1)-FIND("|",A2)-1)),""))',
    "D": '=IF(A2="","",IFERROR(VALUE(MID(A2,FIND("|",A2,FIND("|",A2)+1)+1,20)),""))',
    # loading time: end before start = inconsistent SAP entry -> blank
    "O": '=IF(A2="","",IF(AND(J2<>"",I2<>""),IF(J2>=I2,J2-I2,""),""))',
    "AK": '=IFERROR(IF(A2="","",B2&" "&TEXT(C2/86400,"hh:mm")&IF(ISNUMBER(D2)," · "&TEXT(DAY(D2),"00")&"/"&TEXT(MONTH(D2),"00"),"")),"N/A")',
    "AM": f'=IF(A2="",0,IF(COUNTIFS(DetailLivraisons!$J$2:$J${L_END},ROW()-1,DetailLivraisons!$L$2:$L${L_END},1)>0,1,0))',
}

DETAIL_OV = {
    # running total of visible rows (was SUMPRODUCT on a growing range)
    "M": ("=L2", "=M2+L3"),
}

EVOL_OV = {
    "A": f'=IFERROR(INDEX(_DateKeys!$A$1:$A${CAP_C},MATCH(ROW()-1,_DateKeys!$C$1:$C${CAP_C},0)),"")',
    "B": '=IFERROR(IF(A2="","",IF(ISNUMBER(A2),' + date_txt("A2") + ',A2)),"N/A")',
}

# sheet xml, first generated row, old last row, new last row, overrides, extra columns
GRIDS = {
    "LIKP": ("sheet4.xml", 2, 501, L_END, LIKP_OV),
    "VTTK": ("sheet5.xml", 2, 501, V_END, VTTK_OV),
    "_AllKeys": ("sheet7.xml", 1, 1000, CAP_L, ALLKEYS_OV),
    "Camions": ("sheet8.xml", 2, 201, C_END, CAMIONS_OV),
    "DetailLivraisons": ("sheet11.xml", 2, 501, L_END, DETAIL_OV),
    "EvolutionData": ("sheet12.xml", 2, 51, D_END, EVOL_OV),
    "_CaristeKeys": ("sheet14.xml", 1, 200, CAP_C, keys_ov("=Camions!G2")),
    "_TransporteurKeys": ("sheet15.xml", 1, 200, CAP_C, keys_ov("=Camions!B2")),
    "_DateKeys": ("sheet16.xml", 1, 200, CAP_C, keys_ov("=Camions!D2")),
}

TABLE_REFS = {  # table part -> new ref
    "table3.xml": f"A1:S{L_END}",
    "table4.xml": f"A1:AG{V_END}",
    "table6.xml": f"A1:L{L_END}",
}

ROW_RE = re.compile(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
SENT = 900000  # sentinel row used to translate a template once


def compile_template(formula, origin_row):
    """Translate once to a sentinel row; returns a function row -> formula."""
    t = Translator(formula, origin=f"A{origin_row}").translate_formula(f"A{SENT}")
    parts = re.split(r"(?<=[A-Z$])(\d{6})(?!\d)", t)
    if len(parts) == 1:
        return lambda r: t

    def build(r):
        out = []
        for i, p in enumerate(parts):
            if i % 2 and abs(int(p) - SENT) < 1000:
                out.append(str(int(p) - SENT + r))
            else:
                out.append(p)
        return "".join(out)
    return build


def style_attr(attrs):
    m = re.search(r'\ss="(\d+)"', attrs)
    return m.group(1) if m else None


def rebuild_grid(xml, name, wb, first, old_last, new_last, ov):
    ws = wb[name]
    head, rest = xml.split("<sheetData>", 1)
    body, tail = rest.split("</sheetData>", 1)
    rows = {int(m.group(1)): m.group(0) for m in ROW_RE.finditer(body)}

    tpl_xml = rows[first]
    styles = {}
    for m in CELL_RE.finditer(tpl_xml):
        styles[m.group(1)] = style_attr(m.group(3))
    row_attr = re.match(r'<row r="\d+"([^>]*?)>', tpl_xml).group(1)
    row_attr = re.sub(r'\sspans="[^"]*"', "", row_attr)

    cols = {}
    max_col = max(column_index_from_string(c) for c in styles)
    for ci in range(1, max_col + 1):
        col = get_column_letter(ci)
        v = ws[f"{col}{first}"].value
        if isinstance(v, str) and v.startswith("="):
            cols[col] = (None, compile_template(remap_ranges(v), first))
        else:
            cols[col] = (None, None)
    for col, f in ov.items():
        if isinstance(f, tuple):
            f0, f1 = f
            f0 = remap_ranges(f0.replace("{N}", str(new_last)))
            f1 = remap_ranges(f1.replace("{N}", str(new_last)))
            cols[col] = (f0, compile_template(f1, first + 1))
        else:
            f = remap_ranges(f.replace("{N}", str(new_last)))
            cols[col] = (None, compile_template(f, first))
        if col not in styles:
            styles[col] = styles.get(get_column_letter(column_index_from_string(col) - 1))
    order = sorted(cols, key=column_index_from_string)

    out = [rows[r] for r in sorted(rows) if r < first]
    for r in range(first, new_last + 1):
        cells = []
        for col in order:
            f0, fn = cols[col]
            s = styles.get(col)
            sa = f' s="{s}"' if s else ""
            if r == first and f0 is not None:
                f = f0
            elif fn is not None:
                f = fn(r)
            else:
                cells.append(f'<c r="{col}{r}"{sa}/>')
                continue
            cells.append(f'<c r="{col}{r}"{sa}><f>{escape(f[1:])}</f></c>')
        out.append(f'<row r="{r}"{row_attr}>' + "".join(cells) + "</row>")
    shift = new_last - old_last
    for r in sorted(rows):
        if r > old_last:  # notes below the grid move down
            rx = rows[r]
            rx = re.sub(r'<row r="\d+"', f'<row r="{r + shift}"', rx, count=1)
            rx = re.sub(r'(<c r="[A-Z]+)%d"' % r, lambda m: f'{m.group(1)}{r + shift}"', rx)
            rx = re.sub(r'\sspans="[^"]*"', "", rx)
            out.append(rx)

    def fix_ref(m):
        def one(c):
            col, row = c.group(1), int(c.group(2))
            if row == old_last:
                row = new_last
            elif row > old_last:
                row += shift
            return f"{col}{row}"
        return m.group(1) + re.sub(r"([A-Z]{1,3})(\d+)", one, m.group(2)) + '"'
    tail = re.sub(r'((?:ref|sqref)=")([^"]*)"', fix_ref, tail)
    last_col = order[-1]
    head = re.sub(r'<dimension ref="[^"]*"/>',
                  f'<dimension ref="A1:{last_col}{max(new_last, *(r + shift for r in rows if r > old_last), new_last)}"/>', head)
    return head + "<sheetData>" + "".join(out) + "</sheetData>" + tail


def remap_formulas_in_xml(xml):
    def sub(m):
        return m.group(1) + remap_ranges(m.group(2)) + m.group(3)
    return re.sub(r"(<f[^>]*>)([^<]*)(</f>)", sub, xml)


def set_formula(xml, ref, formula, t_str=True):
    """Replace cell `ref` (must exist) by a formula cell keeping its style."""
    m = re.search(r'<c r="%s"([^>]*?)(?:/>|>.*?</c>)' % ref, xml, re.S)
    attrs = re.sub(r'\st="[^"]*"', "", m.group(1))
    t = ' t="str"' if t_str else ""
    new = f'<c r="{ref}"{attrs}{t}><f>{escape(formula.lstrip("="))}</f></c>'
    return xml[:m.start()] + new + xml[m.end():]


def main(src, dst, committed=None):
    tmp = Path(tempfile.mkdtemp())
    with zipfile.ZipFile(src) as z:
        z.extractall(tmp)
        names = z.namelist()
    wb = openpyxl.load_workbook(src)  # formulas only, used for templates
    ws_dir = tmp / "xl" / "worksheets"

    # 1. calculation grids
    for name, (part, first, old_last, new_last, ov) in GRIDS.items():
        p = ws_dir / part
        p.write_text(rebuild_grid(p.read_text(encoding="utf-8"), name, wb, first, old_last, new_last, ov),
                     encoding="utf-8")

    # 2. every other formula referencing those grids
    for part in ["sheet1.xml", "sheet6.xml", "sheet9.xml", "sheet10.xml", "sheet13.xml", "sheet17.xml"]:
        p = ws_dir / part
        p.write_text(remap_formulas_in_xml(p.read_text(encoding="utf-8")), encoding="utf-8")

    # 3. dashboard header: data check + locale independent date filter label
    p = ws_dir / "sheet1.xml"
    x = p.read_text(encoding="utf-8")
    K, Lr = f"DetailLivraisons!$K$2:$K${L_END}", f"DetailLivraisons!$L$2:$L${L_END}"
    mx, mn = f"_xlfn.MAXIFS({K},{Lr},1)", f"_xlfn.MINIFS({K},{Lr},1)"
    x = set_formula(x, "O3", '="Date : "&IFERROR(IF(SUM(' + Lr + ')=0,"—",IF(' + mx + "=" + mn + "," + date_txt(mx)
                    + ',' + dm(mn) + '&" → "&' + dm(mx) + ')),"—")')
    nL = "COUNT(LIKP_DATA!$B$2:$B$100000)"
    nV = "COUNT(VTTK_DATA!$A$2:$A$100000)"
    x = set_formula(x, "B3", f'=IF(OR({nL}>{CAP_L},{nV}>{CAP_V},Camions!$A${C_END}<>"",EvolutionData!$A${D_END}<>""),'
                    f'"⚠ CAPACITÉ DÉPASSÉE — voir onglet Mode_emploi",'
                    f'"Suivi des chargements — "&{nL}&" livraisons LIKP · "&{nV}&" bons VTTK · "'
                    f'&COUNTIF(Camions!$A$2:$A${C_END},"?*")&" camions")')
    p.write_text(x, encoding="utf-8")

    p = ws_dir / "sheet12.xml"
    x = p.read_text(encoding="utf-8")
    x = x.replace("<f>SUM(G2:G51)</f>", f"<f>SUM(G2:G{D_END})</f>")
    p.write_text(x, encoding="utf-8")

    # 4. tables
    for part, ref in TABLE_REFS.items():
        p = tmp / "xl" / "tables" / part
        x = p.read_text(encoding="utf-8")
        x = re.sub(r'(<table [^>]*?\sref=")[^"]*"', lambda m: m.group(1) + ref + '"', x, count=1)
        x = re.sub(r'(<autoFilter ref=")[^"]*"', lambda m: m.group(1) + ref + '"', x, count=1)
        p.write_text(x, encoding="utf-8")

    # 5. workbook: names, calc settings
    p = tmp / "xl" / "workbook.xml"
    x = p.read_text(encoding="utf-8")
    x = re.sub(r"(<definedName [^>]*>)([^<]*)(</definedName>)",
               lambda m: m.group(1) + remap_ranges(m.group(2)) + m.group(3), x)
    x = x.replace("DetailLivraisons!$A$1:$I$" + str(L_END), "DetailLivraisons!$A$1:$L$" + str(L_END))
    x = re.sub(r"<calcPr [^>]*/>", '<calcPr calcId="191029" fullCalcOnLoad="1"/>', x)
    p.write_text(x, encoding="utf-8")

    # 6. drop calcChain (Excel rebuilds it)
    (tmp / "xl" / "calcChain.xml").unlink(missing_ok=True)
    p = tmp / "xl" / "_rels" / "workbook.xml.rels"
    p.write_text(re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", p.read_text(encoding="utf-8")), encoding="utf-8")
    p = tmp / "[Content_Types].xml"
    p.write_text(re.sub(r'<Override [^>]*calcChain[^>]*/>', "", p.read_text(encoding="utf-8")), encoding="utf-8")

    # 7. restore the LIKP_DATA queryTable part referenced by table2 but missing
    qt2 = tmp / "xl" / "queryTables" / "queryTable2.xml"
    if not qt2.exists():
        qt2.write_text(QUERYTABLE2, encoding="utf-8")

    # 8. user guide sheet
    add_guide_sheet(tmp)

    # 9. zip ([Content_Types].xml first)
    files = [f for f in tmp.rglob("*") if f.is_file()]
    files.sort(key=lambda f: (f.name != "[Content_Types].xml", str(f)))
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, f.relative_to(tmp).as_posix())
    shutil.rmtree(tmp)


QUERYTABLE2 = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr16" '
    'xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" name="DonnéesExternes_1" '
    'connectionId="1" xr16:uid="{C94164B0-A907-4763-B930-F191AFD75DE0}" autoFormatId="16" applyNumberFormats="0" '
    'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="0"><queryTableRefresh nextId="17"><queryTableFields count="16">'
    + "".join(
        f'<queryTableField id="{i}" name="{escape(n)}" tableColumnId="{i}"/>'
        for i, n in enumerate([
            "Priorité livraison", "Livraison", "Itinéraire", "Point expédition/réception", "Date planifiée MS",
            "Date réelle MS", "Date de chargement", "Heure chargement", "Heure sortie march.", "Nombre de colis",
            "Number of Packages", "Créé par", "Heure", "Date de livraison", "Modifié par", "Modifié le"], 1))
    + "</queryTableFields></queryTableRefresh></queryTable>"
)

GUIDE = [
    ("Mode d'emploi — Shipping Loading Dashboard", "title"),
    ("", None),
    ("1. Mettre à jour les données", "h"),
    ("Exporter LIKP et VTTK depuis SAP et enregistrer les fichiers (mêmes noms, même emplacement) :", None),
    (r"   P:\Distribution\LOG_MTX3\Répertoires_nominatifs\Galaad Poivey\Tool_Box\Shipping_Loading\LIKP\LIKP_Loading_time.XLSX", None),
    (r"   P:\Distribution\LOG_MTX3\Répertoires_nominatifs\Galaad Poivey\Tool_Box\Shipping_Loading\VTTK\VTTK_Loading_time.XLSX", None),
    ("Dans ce classeur : onglet Données > Actualiser tout (Ctrl+Alt+F5).", None),
    ("Les requêtes Power Query remplissent LIKP_DATA et VTTK_DATA ; tout le reste se recalcule automatiquement.", None),
    ("Si le calcul est en mode manuel : Formules > Calculer maintenant (F9).", None),
    ("Le sous-titre du Dashboard affiche le nombre de livraisons / bons / camions importés : c'est le contrôle que l'actualisation a fonctionné.", None),
    ("", None),
    ("2. Ne pas modifier", "h"),
    ("LIKP_DATA, VTTK_DATA : écrasés à chaque actualisation.", None),
    ("LIKP, VTTK, Camions, DetailLivraisons, Stats et onglets masqués : formules de calcul.", None),
    ("Seul l'onglet Exclusions est à saisir (Itinéraire + heure prévue d'un créneau à exclure).", None),
    ("", None),
    ("3. Filtrer", "h"),
    ("Utiliser les segments Cariste / Transporteur / Date du Dashboard (ils filtrent le tableau DetailLivraisons).", None),
    ("", None),
    ("4. Règles de calcul", "h"),
    ("Un camion = Itinéraire + heure de chargement prévue + date de chargement (la date évite de mélanger les jours).", None),
    ("Date LIKP = « Date de chargement » ; date VTTK = « Date planif. enreg. ».", None),
    ("Temps de chargement = fin réelle − début réel (VTTK). En retard = fin réelle > fin prévue + 20 min.", None),
    ("", None),
    ("5. Capacité", "h"),
    (f"Lignes LIKP : {CAP_L} · Bons VTTK : {CAP_V} · Camions : {CAP_C} · Dates : {CAP_D}.", None),
    ("Si le sous-titre du Dashboard affiche « CAPACITÉ DÉPASSÉE », filtrer l'export SAP sur une période plus courte "
     "(ou ajouter un filtre de date dans Power Query), ou demander une extension du classeur.", None),
]


def add_styles(tmp):
    """Append 3 Arial styles (title, heading, body); returns their cellXfs ids."""
    p = tmp / "xl" / "styles.xml"
    x = p.read_text(encoding="utf-8")
    nf = int(re.search(r'<fonts count="(\d+)"', x).group(1))
    fonts = ('<font><b/><sz val="16"/><color rgb="FF1F2937"/><name val="Arial"/></font>'
             '<font><b/><sz val="11"/><color rgb="FF2F5597"/><name val="Arial"/></font>'
             '<font><sz val="10"/><color rgb="FF1F2937"/><name val="Arial"/></font>')
    x = re.sub(r'<fonts count="\d+"', f'<fonts count="{nf + 3}"', x)
    x = x.replace("</fonts>", fonts + "</fonts>", 1)
    nx = int(re.search(r'<cellXfs count="(\d+)"', x).group(1))
    xfs = "".join(f'<xf numFmtId="0" fontId="{nf + i}" fillId="0" borderId="0" xfId="0" applyFont="1"/>' for i in range(3))
    x = re.sub(r'<cellXfs count="\d+"', f'<cellXfs count="{nx + 3}"', x)
    x = x.replace("</cellXfs>", xfs + "</cellXfs>", 1)
    p.write_text(x, encoding="utf-8")
    return nx, nx + 1, nx + 2


def add_guide_sheet(tmp):
    st_title, st_h, st_body = add_styles(tmp)
    rows = []
    for i, (txt, kind) in enumerate(GUIDE, 1):
        if not txt:
            continue
        s = ' s="%d"' % {"title": st_title, "h": st_h}.get(kind, st_body)
        rows.append(f'<row r="{i}"><c r="A{i}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(txt)}</t></is></c></row>')
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
             '<sheetPr><tabColor rgb="FF2F5597"/></sheetPr><dimension ref="A1:A%d"/>'
             '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
             '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="140" customWidth="1"/></cols>'
             '<sheetData>%s</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
             '</worksheet>') % (len(GUIDE), "".join(rows))
    (tmp / "xl" / "worksheets" / "sheet18.xml").write_text(sheet, encoding="utf-8")
    p = tmp / "xl" / "_rels" / "workbook.xml.rels"
    x = p.read_text(encoding="utf-8")
    x = x.replace("</Relationships>",
                  '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                  'worksheet" Target="worksheets/sheet18.xml"/></Relationships>')
    p.write_text(x, encoding="utf-8")
    p = tmp / "[Content_Types].xml"
    x = p.read_text(encoding="utf-8")
    x = x.replace("</Types>", '<Override PartName="/xl/worksheets/sheet18.xml" ContentType="application/'
                  'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    p.write_text(x, encoding="utf-8")
    p = tmp / "xl" / "workbook.xml"
    x = p.read_text(encoding="utf-8")
    # second tab, right after the Dashboard; localSheetId of later sheets shift by one
    x = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (1 if int(m.group(1)) >= 1 else 0)}"', x)
    x = x.replace('<sheet name="VTTK_DATA"', '<sheet name="Mode_emploi" sheetId="18" r:id="rId99"/><sheet name="VTTK_DATA"', 1)
    p.write_text(x, encoding="utf-8")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
