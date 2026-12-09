"""Phase 2: redesigned dashboard on top of rebuild_dashboard.py.

Usage:
    python tools/dashboard_v2.py <source.xlsx> <output.xlsx>

Runs rebuild_dashboard (phase 1) then:
  * adds the 2-hour slot logic to Camions (slot hour, slot status);
  * rebuilds CaristeStats / TransporteurStats with durations as Excel times
    (no more seconds) and filter-aware columns;
  * adds a CreneauStats sheet (one row per slot start hour);
  * rebuilds the hidden calculation sheets (_KpiHelpers, ChartData);
  * rebuilds the Dashboard sheet, its slicers layout and its charts.
"""
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl.utils import column_index_from_string as cidx, get_column_letter as col

sys.path.insert(0, str(Path(__file__).parent))
import rebuild_dashboard as P1  # noqa: E402

C_END, L_END, D_END = P1.C_END, P1.L_END, P1.D_END
NS = 100            # rows in CaristeStats / TransporteurStats
S_END = NS + 1
NK = 10             # top N rows shown on the dashboard
NCR = 14            # slot rows shown
NEV = 30            # days in the evolution charts

F = "Camions_FiltreActif"

# ----------------------------------------------------------------- palette
BG = "FF111827"       # page
CARD = "FF1F2937"     # cards / tables
CARD2 = "FF243041"    # zebra
LINE = "FF374151"     # borders, table header
TXT = "FFF3F4F6"
TXT2 = "FF9CA3AF"
BLUE = "FF338CED"
GOOD, WARN, CRIT = "FF0AAC23", "FFFBB315", "FFDC3C3D"

DUR = '[<0.0416666666666667][m]" min";[h]"h"mm'
SMIN = '+0" min";-0" min";0" min"'
PCT = "0%"
INT = "#,##0"
DATE = "dd/mm/yyyy"


# ================================================================ styles
class StyleBook:
    def __init__(self, path):
        self.path = path
        self.x = path.read_text(encoding="utf-8")
        self.cache = {}
        self.numfmt_next = 180

    def _append(self, tag, item):
        m = re.search(r"<%s count=\"(\d+)\"" % tag, self.x)
        n = int(m.group(1))
        self.x = self.x[:m.start()] + f'<{tag} count="{n + 1}"' + self.x[m.end():]
        i = self.x.index(f"</{tag}>")
        self.x = self.x[:i] + item + self.x[i:]
        return n

    def numfmt(self, code):
        key = ("nf", code)
        if key in self.cache:
            return self.cache[key]
        if code == "General":
            return 0
        nid = self.numfmt_next
        self.numfmt_next += 1
        self._append("numFmts", f'<numFmt numFmtId="{nid}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>')
        self.cache[key] = nid
        return nid

    def xf(self, size=10, bold=False, italic=False, color=TXT, fill=None, halign=None, valign="center",
           indent=0, fmt="General", border=None, wrap=False):
        key = (size, bold, italic, color, fill, halign, valign, indent, fmt,
               tuple(sorted(border.items())) if border else None, wrap)
        if key in self.cache:
            return self.cache[key]
        font = ("<font>" + ("<b/>" if bold else "") + ("<i/>" if italic else "")
                + f'<sz val="{size}"/><color rgb="{color}"/><name val="Arial"/><family val="2"/></font>')
        fid = self._append("fonts", font)
        fill_id = 0
        if fill:
            fill_id = self._append("fills", f'<fill><patternFill patternType="solid"><fgColor rgb="{fill}"/>'
                                            f'<bgColor indexed="64"/></patternFill></fill>')
        bid = 0
        if border:
            parts = []
            for side in ("left", "right", "top", "bottom"):
                spec = border.get(side)
                if spec:
                    parts.append(f'<{side} style="{spec[0]}"><color rgb="{spec[1]}"/></{side}>')
                else:
                    parts.append(f"<{side}/>")
            bid = self._append("borders", "<border>" + "".join(parts) + "<diagonal/></border>")
        nid = self.numfmt(fmt)
        al = ""
        if halign or valign or indent or wrap:
            al = ("<alignment" + (f' horizontal="{halign}"' if halign else "") + (f' vertical="{valign}"' if valign else "")
                  + (f' indent="{indent}"' if indent else "") + (' wrapText="1"' if wrap else "") + "/>")
        xfx = (f'<xf numFmtId="{nid}" fontId="{fid}" fillId="{fill_id}" borderId="{bid}" xfId="0" applyNumberFormat="1" '
               f'applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{al}</xf>')
        i = self._append("cellXfs", xfx)
        self.cache[key] = i
        return i

    def save(self):
        self.path.write_text(self.x, encoding="utf-8")


# ================================================================ sheet writer
class Sheet:
    def __init__(self):
        self.cells = {}      # (row, colidx) -> (kind, value, style)
        self.heights = {}
        self.merges = []

    def set(self, ref, value=None, style=None):
        m = re.match(r"([A-Z]+)(\d+)$", ref)
        key = (int(m.group(2)), cidx(m.group(1)))
        if value is None:
            kind = None
        elif isinstance(value, str) and value.startswith("="):
            kind = "f"
        elif isinstance(value, str):
            kind = "s"
        else:
            kind = "n"
        old = self.cells.get(key)
        if old and style is None:
            style = old[2]
        self.cells[key] = (kind, value, style)

    def block(self, rng, value=None, style=None, merge=True, first_style=None):
        if ":" not in rng:
            rng = f"{rng}:{rng}"
        a, b = rng.split(":")
        ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        c1, r1, c2, r2 = cidx(ma.group(1)), int(ma.group(2)), cidx(mb.group(1)), int(mb.group(2))
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                st = first_style if (first_style is not None and c == c1) else style
                self.set(f"{col(c)}{r}", value if (r == r1 and c == c1) else None, st)
        if merge and (c1 != c2 or r1 != r2):
            self.merges.append(rng)

    def rows_xml(self):
        rows = {}
        for (r, c), v in self.cells.items():
            rows.setdefault(r, []).append((c, v))
        for r in self.heights:
            rows.setdefault(r, [])
        out = []
        for r in sorted(rows):
            h = self.heights.get(r)
            ha = f' ht="{h}" customHeight="1"' if h else ""
            cells = []
            for c, (kind, val, st) in sorted(rows[r]):
                ref = f"{col(c)}{r}"
                sa = f' s="{st}"' if st is not None else ""
                if kind == "f":
                    cells.append(f'<c r="{ref}"{sa}><f>{escape(val[1:])}</f></c>')
                elif kind == "s":
                    cells.append(f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>')
                elif kind == "n":
                    cells.append(f'<c r="{ref}"{sa}><v>{val}</v></c>')
                else:
                    cells.append(f'<c r="{ref}"{sa}/>')
            out.append(f'<row r="{r}"{ha}>' + "".join(cells) + "</row>")
        return "".join(out)

    def merges_xml(self):
        if not self.merges:
            return ""
        return f'<mergeCells count="{len(self.merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>"

    def dim(self):
        rmax = max(r for r, _ in self.cells)
        cmax = max(c for _, c in self.cells)
        return f"A1:{col(cmax)}{rmax}"


WS_NS = ('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
         'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def simple_sheet_xml(sh, tab, widths, freeze_row=True, autofilter=None, hidden_cols=(), extra_tail="",
                     zoom=100, gridlines=True, default_style=None, selected=False):
    cols = []
    for c, w in widths.items():
        lo, hi = (c, c) if isinstance(c, int) else c
        hid = ' hidden="1"' if lo in hidden_cols else ""
        ds = f' style="{default_style}"' if default_style is not None else ""
        cols.append(f'<col min="{lo}" max="{hi}" width="{w}" customWidth="1"{hid}{ds}/>')
    pane = ('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>') if freeze_row else ""
    sv = (f'<sheetView{" showGridLines=\"0\"" if not gridlines else ""}{" tabSelected=\"1\"" if selected else ""}'
          f' zoomScale="{zoom}" zoomScaleNormal="{zoom}" workbookViewId="0">{pane}</sheetView>')
    af = f'<autoFilter ref="{autofilter}"/>' if autofilter else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<worksheet {WS_NS}><sheetPr><tabColor rgb="{tab}"/></sheetPr><dimension ref="{sh.dim()}"/>'
            f'<sheetViews>{sv}</sheetViews><sheetFormatPr defaultRowHeight="15"/>'
            f'<cols>{"".join(cols)}</cols><sheetData>{sh.rows_xml()}</sheetData>{af}{sh.merges_xml()}'
            f'{extra_tail}</worksheet>')


# ================================================================ helpers
def add_names(tmp, names):
    p = tmp / "xl" / "workbook.xml"
    x = p.read_text(encoding="utf-8")
    for n, ref in names.items():
        x = re.sub(r'<definedName name="%s">[^<]*</definedName>' % n, "", x)
        x = x.replace("</definedNames>", f'<definedName name="{n}">{ref}</definedName></definedNames>')
    p.write_text(x, encoding="utf-8")


def insert_sheet(tmp, name, part, after, state=None):
    """Register a new worksheet part right after sheet `after`."""
    p = tmp / "xl" / "_rels" / "workbook.xml.rels"
    x = p.read_text(encoding="utf-8")
    rid = f"rId{200 + int(re.search(r'(\d+)', part).group(1))}"
    x = x.replace("</Relationships>", f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
                  f'officeDocument/2006/relationships/worksheet" Target="worksheets/{part}"/></Relationships>')
    p.write_text(x, encoding="utf-8")
    p = tmp / "[Content_Types].xml"
    x = p.read_text(encoding="utf-8")
    x = x.replace("</Types>", f'<Override PartName="/xl/worksheets/{part}" ContentType="application/'
                  'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    p.write_text(x, encoding="utf-8")
    p = tmp / "xl" / "workbook.xml"
    x = p.read_text(encoding="utf-8")
    sheets = re.findall(r"<sheet [^>]*/>", x)
    pos = [i for i, s in enumerate(sheets) if f'name="{after}"' in s][0] + 1
    ids = [int(i) for i in re.findall(r'sheetId="(\d+)"', x)]
    st = f' state="{state}"' if state else ""
    new = f'<sheet name="{name}" sheetId="{max(ids) + 1}"{st} r:id="{rid}"/>'
    x = x.replace(sheets[pos - 1], sheets[pos - 1] + new, 1)
    x = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (1 if int(m.group(1)) >= pos else 0)}"', x)
    p.write_text(x, encoding="utf-8")


ROW_RE = re.compile(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)


def append_columns(xml, cols, first, last, header_style, data_style, headers, styles=None):
    """Append formula columns (letter -> row-2 template using {r}) to an existing grid."""
    styles = styles or {}

    def sub(m):
        r = int(m.group(1))
        row = m.group(0)
        if row.endswith("/>"):
            row = row[:-2] + "></row>"
        add = ""
        if r == 1:
            for c, h in headers.items():
                add += f'<c r="{c}1" s="{header_style}" t="inlineStr"><is><t>{escape(h)}</t></is></c>'
        elif first <= r <= last:
            for c, f in cols.items():
                s = styles.get(c, data_style)
                add += f'<c r="{c}{r}" s="{s}"><f>{escape(f.format(r=r, p=r - 1)[1:])}</f></c>'
        row = re.sub(r'\sspans="[^"]*"', "", row)
        return row[:-6] + add + "</row>"
    return ROW_RE.sub(sub, xml)


def dm(x):
    return P1.dm(x)


def date_txt(x):
    return P1.date_txt(x)


# ================================================================ calculation sheets
def camions(tmp, sb):
    p = tmp / "xl" / "worksheets" / "sheet8.xml"
    x = p.read_text(encoding="utf-8")
    cols = {
        "AN": '=IF(A{r}="","",INT(C{r}/3600))',
        "AO": ('=IF(A{r}="","",IF(T{r}="Exclu","Exclu",IF(OR(J{r}="",N{r}=""),"Non réalisé",'
               'IF(J{r}<=N{r},"Dans le créneau",IF(J{r}-N{r}<=1200,"Dépassement ≤ 20 min","Hors créneau > 20 min")))))'),
    }
    x = append_columns(x, cols, 2, C_END, 9, 13, {"AN": "Heure début créneau", "AO": "Statut créneau"})
    x = x.replace("</cols>", '<col min="40" max="40" width="12" customWidth="1"/>'
                             '<col min="41" max="41" width="22" customWidth="1"/></cols>')
    x = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:AO{C_END + 3}"/>', x)
    p.write_text(x, encoding="utf-8")
    add_names(tmp, {
        "Camions_CreneauH": f"Camions!$AN$2:$AN${C_END}",
        "Camions_StatutCreneau": f"Camions!$AO$2:$AO${C_END}",
        "Camions_Date": f"Camions!$D$2:$D${C_END}",
    })


def stats_styles(sb):
    hdr = sb.xf(9, True, color="FFFFFFFF", fill="FF2C3E50", halign="center", wrap=True,
                border={"bottom": ("thin", "FF1F2937")})
    return {
        "hdr": hdr,
        "txt": sb.xf(10, color="FF1F2937", indent=1),
        "int": sb.xf(10, color="FF1F2937", halign="center", fmt=INT),
        "dur": sb.xf(10, color="FF1F2937", halign="center", fmt=DUR),
        "smin": sb.xf(10, color="FF1F2937", halign="center", fmt=SMIN),
        "pct": sb.xf(10, color="FF1F2937", halign="center", fmt=PCT),
        "help": sb.xf(9, color="FF9CA3AF", halign="center"),
        "note": sb.xf(9, italic=True, color="FF6B7280"),
    }


def stats_sheet(sb, title_col, keys_sheet, by_name, extra):
    """Generic per-entity stats sheet. extra: list of (header, formula, style) after the common block."""
    st = stats_styles(sb)
    sh = Sheet()
    common = [
        (title_col, f'=IFERROR(INDEX({keys_sheet}!$A$1:$A${P1.CAP_C},MATCH(ROW()-1,{keys_sheet}!$C$1:$C${P1.CAP_C},0)),"")', "txt"),
        ("Nb camions", f'=IF(A{{r}}="","",COUNTIFS({by_name},A{{r}}))', "int"),
        ("TC moyen", f'=IF(A{{r}}="","",IFERROR(AVERAGEIFS(Camions_Duree,{by_name},A{{r}})/86400,""))', "dur"),
    ]
    cols = common + extra
    sh.heights[1] = 32
    for i, (h, _, _) in enumerate(cols, 1):
        sh.set(f"{col(i)}1", h, st["hdr"])
    for r in range(2, S_END + 1):
        for i, (_, f, s) in enumerate(cols, 1):
            sh.set(f"{col(i)}{r}", f.format(r=r), st[s])
    sh.set(f"A{S_END + 2}", "Durées en heures:minutes (Excel), écarts en minutes. Colonnes « filtré » = selon les "
                            "segments du Dashboard. Créneau = 2 h à partir de l'heure de chargement prévue.", st["note"])
    return sh, len(cols)


def cariste_stats(tmp, sb):
    by = "Camions_Caristes"
    flt = f"{by},A{{r}},{F},1"
    extra = [
        ("TC min", f'=IF(A{{r}}="","",IFERROR(_xlfn.MINIFS(Camions_Duree,{by},A{{r}})/86400,""))', "dur"),
        ("TC max", f'=IF(A{{r}}="","",IFERROR(_xlfn.MAXIFS(Camions_Duree,{by},A{{r}})/86400,""))', "dur"),
        ("Nb camions (filtré)", f'=IF(A{{r}}="","",COUNTIFS({flt}))', "int"),
        ("TC moyen (filtré)", f'=IF(A{{r}}="","",IFERROR(AVERAGEIFS(Camions_Duree,{flt})/86400,""))', "dur"),
        ("TC min (filtré)", f'=IF(A{{r}}="","",IFERROR(_xlfn.MINIFS(Camions_Duree,{flt})/86400,""))', "dur"),
        ("TC max (filtré)", f'=IF(A{{r}}="","",IFERROR(_xlfn.MAXIFS(Camions_Duree,{flt})/86400,""))', "dur"),
        ("% dans le créneau (filtré)", f'=IF(A{{r}}="","",IFERROR(COUNTIFS({flt},Camions_StatutCreneau,"Dans le créneau")'
                                       f'/(COUNTIFS({flt},Camions_StatutCreneau,"Dans le créneau")+COUNTIFS({flt},Camions_StatutCreneau,"Dépassement ≤ 20 min")'
                                       f'+COUNTIFS({flt},Camions_StatutCreneau,"Hors créneau > 20 min")),""))', "pct"),
        ("Clé tri (aide)", '=IF(N(F{r})>0,F{r}*10000-ROW(),"")', "help"),
    ]
    sh, n = stats_sheet(sb, "Cariste", "_CaristeKeys", by, extra)
    widths = {1: 16, 2: 11, 3: 11, 4: 11, 5: 11, 6: 13, 7: 13, 8: 13, 9: 13, 10: 15, 11: 11}
    xml = simple_sheet_xml(sh, "FF6B8F71", widths, autofilter=f"A1:{col(n)}{S_END}")
    (tmp / "xl" / "worksheets" / "sheet9.xml").write_text(xml, encoding="utf-8")


def transporteur_stats(tmp, sb):
    by = "Camions_Itineraire"
    flt = f"{by},A{{r}},{F},1"
    extra = [
        ("Démarrage vs début créneau", f'=IF(A{{r}}="","",IFERROR(AVERAGEIFS(Camions_EcartDebut,{by},A{{r}})/60,""))', "smin"),
        ("Nb camions (filtré)", f'=IF(A{{r}}="","",COUNTIFS({flt}))', "int"),
        ("TC moyen (filtré)", f'=IF(A{{r}}="","",IFERROR(AVERAGEIFS(Camions_Duree,{flt})/86400,""))', "dur"),
        ("Démarrage vs créneau (filtré)", f'=IF(A{{r}}="","",IFERROR(AVERAGEIFS(Camions_EcartDebut,{flt})/60,""))', "smin"),
        ("% dans le créneau (filtré)", f'=IF(A{{r}}="","",IFERROR(COUNTIFS({flt},Camions_StatutCreneau,"Dans le créneau")'
                                       f'/(COUNTIFS({flt},Camions_StatutCreneau,"Dans le créneau")+COUNTIFS({flt},Camions_StatutCreneau,"Dépassement ≤ 20 min")'
                                       f'+COUNTIFS({flt},Camions_StatutCreneau,"Hors créneau > 20 min")),""))', "pct"),
        ("Hors créneau > 20 min (filtré)", f'=IF(A{{r}}="","",COUNTIFS({flt},Camions_StatutCreneau,"Hors créneau > 20 min"))', "int"),
        ("Clé tri (aide)", '=IF(N(E{r})>0,E{r}*10000-ROW(),"")', "help"),
    ]
    sh, n = stats_sheet(sb, "Transporteur / Itinéraire", "_TransporteurKeys", by, extra)
    widths = {1: 22, 2: 11, 3: 11, 4: 14, 5: 13, 6: 13, 7: 15, 8: 15, 9: 15, 10: 11}
    xml = simple_sheet_xml(sh, "FF6B8F71", widths, autofilter=f"A1:{col(n)}{S_END}")
    (tmp / "xl" / "worksheets" / "sheet10.xml").write_text(xml, encoding="utf-8")


def creneau_stats(tmp, sb):
    st = stats_styles(sb)
    sh = Sheet()
    flt = f"Camions_CreneauH,A{{r}},{F},1"
    stat = lambda s: f'COUNTIFS({flt},Camions_StatutCreneau,"{s}")'  # noqa: E731
    cols = [
        ("Heure début", None, "int"),
        ("Créneau (2 h)", '=TEXT(A{r},"00")&":00 – "&TEXT(A{r}+2,"00")&":00"', "txt"),
        ("Nb camions", '=COUNTIFS(Camions_CreneauH,A{r})', "int"),
        ("Nb camions (filtré)", f'=COUNTIFS({flt})', "int"),
        ("Réalisés (filtré)", f'=COUNTIFS({flt},Camions_Realise,"Oui")', "int"),
        ("Dans le créneau", "=" + stat("Dans le créneau"), "int"),
        ("Dépassement ≤ 20 min", "=" + stat("Dépassement ≤ 20 min"), "int"),
        ("Hors créneau > 20 min", "=" + stat("Hors créneau > 20 min"), "int"),
        ("% dans le créneau", '=IF(F{r}+G{r}+H{r}=0,"",F{r}/(F{r}+G{r}+H{r}))', "pct"),
        ("TC moyen (filtré)", f'=IFERROR(AVERAGEIFS(Camions_Duree,{flt})/86400,"")', "dur"),
        ("Démarrage vs début créneau (filtré)", f'=IFERROR(AVERAGEIFS(Camions_EcartDebut,{flt})/60,"")', "smin"),
        ("Rang (aide)", '=IF(C{r}>0,COUNTIF($C$2:C{r},">0"),"")', "help"),
    ]
    sh.heights[1] = 32
    for i, (h, _, _) in enumerate(cols, 1):
        sh.set(f"{col(i)}1", h, st["hdr"])
    for h in range(24):
        r = h + 2
        for i, (_, f, s) in enumerate(cols, 1):
            sh.set(f"{col(i)}{r}", h if f is None else f.format(r=r), st[s])
    sh.set("A27", "Un créneau = 2 h à partir de l'heure de chargement prévue (LIKP). Les camions sont regroupés par heure "
                  "de début (12:40 → créneau 12:00). Dans le créneau = fin de chargement réelle ≤ fin du créneau "
                  "(fin planifiée VTTK, sinon début + 2 h).", st["note"])
    widths = {1: 10, 2: 15, 3: 11, 4: 12, 5: 12, 6: 12, 7: 13, 8: 13, 9: 12, 10: 12, 11: 16, 12: 9}
    xml = simple_sheet_xml(sh, "FF6B8F71", widths, autofilter="A1:L25")
    (tmp / "xl" / "worksheets" / "sheet19.xml").write_text(xml, encoding="utf-8")
    insert_sheet(tmp, "CreneauStats", "sheet19.xml", "TransporteurStats")


def evolution(tmp, sb):
    p = tmp / "xl" / "worksheets" / "sheet12.xml"
    x = p.read_text(encoding="utf-8")
    durs = sb.xf(11, color="FF1F2937", fmt=DUR)
    pct = sb.xf(11, color="FF1F2937", fmt=PCT)
    dte = sb.xf(11, color="FF1F2937", fmt=DATE)
    flt = f"Camions_Date,A{{r}},{F},1"
    st = lambda s: f'COUNTIFS({flt},Camions_StatutCreneau,"{s}")'  # noqa: E731
    cols = {
        "K": f'=IF(A{{r}}="","",COUNTIFS({flt}))',
        "L": f'=IF(N(K{{r}})=0,"",IFERROR(AVERAGEIFS(Camions_Duree,{flt})/86400,""))',
        "M": (f'=IF(N(K{{r}})=0,"",IFERROR({st("Dans le créneau")}/({st("Dans le créneau")}+{st("Dépassement ≤ 20 min")}'
              f'+{st("Hors créneau > 20 min")}),""))'),
        "N": '=IF(N(K{r})>0,A{r},"")',
    }
    x = append_columns(x, cols, 2, D_END, 10, 13,
                       {"K": "Nb camions (filtré)", "L": "TC moyen (filtré)", "M": "% dans le créneau (filtré)",
                        "N": "Date (si filtrée)"}, styles={"L": durs, "M": pct, "N": dte})
    # TC moyen in seconds -> Excel duration
    x = re.sub(r'(<c r="C(\d+)")( s="\d+")?(><f>)(IF\(A\d+="","",IFERROR\(AVERAGEIFS\(Camions_Duree,[^<]*?\),""\)\))</f>',
               lambda m: f'{m.group(1)} s="{durs}"{m.group(4)}{m.group(5).replace("),", ")/86400,", 1)}</f>', x)
    x = re.sub(r'(<c r="D\d+"[^>]*><f>)([^<]*)(</f>)',
               lambda m: m.group(1) + re.sub(r"C(\d+)/60", r"C\1*1440", m.group(2)) + m.group(3), x)
    x = re.sub(r'<f>IF\(A(\d+)="","",IF\(C\1="","",ROUND\(C\1/60,1\)\)\)</f>',
               lambda m: f'<f>IF(A{m.group(1)}="","",IF(C{m.group(1)}="","",ROUND(C{m.group(1)}*1440,1)))</f>', x)
    x = x.replace("</cols>", '<col min="11" max="14" width="14" customWidth="1"/></cols>')
    x = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:N{D_END}"/>', x)
    p.write_text(x, encoding="utf-8")
    # rename header C ("TC moyen (sec)") -> shared string edit
    ss = tmp / "xl" / "sharedStrings.xml"
    s = ss.read_text(encoding="utf-8")
    s = s.replace("<t>TC moyen (sec)</t>", "<t>TC moyen</t>")
    ss.write_text(s, encoding="utf-8")


def kpi_sheet(tmp, sb):
    sh = Sheet()
    real = 'Camions_StatutCreneau,"{}"'
    base = f'(COUNTIFS({F},1,{real.format("Dans le créneau")})+COUNTIFS({F},1,{real.format("Dépassement ≤ 20 min")})' \
           f'+COUNTIFS({F},1,{real.format("Hors créneau > 20 min")}))'
    rows = [
        ("TC moyen", f'=IFERROR(AVERAGEIFS(Camions_Duree,{F},1)/86400,"—")', DUR),
        ("Démarrage moyen vs début créneau (min)", f'=IFERROR(AVERAGEIFS(Camions_EcartDebut,{F},1)/60,"—")', SMIN),
        ("Fin chargt → sortie march. (min)", f'=IFERROR(AVERAGEIFS(Camions_SortieSurFin,{F},1)/60,"—")', SMIN),
        ("Temps total process", f'=IFERROR(IF(AVERAGEIFS(Camions_ProcessTotal,{F},1)<0,"—",AVERAGEIFS(Camions_ProcessTotal,{F},1)/86400),"—")', DUR),
        ("Camions (filtré)", f"=COUNTIF({F},1)", INT),
        ("Réalisés", f'=COUNTIFS({F},1,Camions_Realise,"Oui")', INT),
        ("Dans le créneau", f'=COUNTIFS({F},1,{real.format("Dans le créneau")})', INT),
        ("Dépassement ≤ 20 min", f'=COUNTIFS({F},1,{real.format("Dépassement ≤ 20 min")})', INT),
        ("Hors créneau > 20 min", f'=COUNTIFS({F},1,{real.format("Hors créneau > 20 min")})', INT),
        ("% dans le créneau", f'=IFERROR(B7/{base},"—")', PCT),
        ("% hors créneau", f'=IFERROR(B9/{base},"—")', PCT),
        ("% < 45 min", f'=IFERROR(COUNTIFS({F},1,Camions_Duree,"<2700")/COUNTIFS({F},1,Camions_Duree,">=0"),"—")', PCT),
        ("Caristes actifs", f'=COUNTIF(CaristeStats!$F$2:$F${S_END},">0")', INT),
        ("Transporteurs actifs", f'=COUNTIF(TransporteurStats!$E$2:$E${S_END},">0")', INT),
        ("Données incomplètes", f'=COUNTIFS({F},1,Camions_Statut,"Livraison LIKP sans bon de chargement VTTK")'
                                f'+COUNTIFS({F},1,Camions_Statut,"Chargement VTTK sans livraison LIKP")'
                                f'+COUNTIFS({F},1,Camions_Statut,"Incohérence SM/transport")', INT),
        ("Dernière date importée", f"=MAX(Camions_Date)", DATE),
        ("% réalisés", '=IFERROR(B6/B5,"—")', PCT),
        ("Démarrages avant le créneau", f'=COUNTIFS({F},1,Camions_EcartDebut,"<0")', INT),
        ("Camions mesurés (TC)", f'=COUNTIFS({F},1,Camions_Duree,">=0")', INT),
    ]
    for i, (lab, f, fmt) in enumerate(rows, 1):
        sh.set(f"A{i}", lab, sb.xf(10, color="FF1F2937"))
        sh.set(f"B{i}", f, sb.xf(10, color="FF1F2937", fmt=fmt))
    xml = simple_sheet_xml(sh, "FF9CA3AF", {1: 40, 2: 16}, freeze_row=False)
    (tmp / "xl" / "worksheets" / "sheet13.xml").write_text(xml, encoding="utf-8")


def chart_data(tmp, sb):
    """Hidden sheet feeding the dashboard tables and charts."""
    sh = Sheet()
    h = sb.xf(9, True, color="FF1F2937")
    n = sb.xf(10, color="FF1F2937")
    dur = sb.xf(10, color="FF1F2937", fmt=DUR)
    pct = sb.xf(10, color="FF1F2937", fmt=PCT)
    smin = sb.xf(10, color="FF1F2937", fmt=SMIN)
    dte = sb.xf(10, color="FF1F2937", fmt=DATE)
    one = sb.xf(10, color="FF1F2937", fmt="0.0")

    def header(cells):
        for c, t in cells.items():
            sh.set(f"{c}1", t, h)

    # --- caristes top N (A:H)
    header({"A": "idx", "B": "Cariste", "C": "Camions", "D": "TC moyen", "E": "TC min", "F": "TC max",
            "G": "% créneau", "H": "TC moyen (min, graphe)"})
    CS = "CaristeStats"
    for k in range(1, NK + 1):
        r = k + 1
        sh.set(f"A{r}", f'=IFERROR(MATCH(LARGE({CS}!$K$2:$K${S_END},{k}),{CS}!$K$2:$K${S_END},0),"")', n)
        g = lambda c: f'=IF($A{r}="","",INDEX({CS}!${c}$2:${c}${S_END},$A{r}))'  # noqa: E731
        sh.set(f"B{r}", g("A"), n)
        sh.set(f"C{r}", g("F"), n)
        sh.set(f"D{r}", g("G"), dur)
        sh.set(f"E{r}", g("H"), dur)
        sh.set(f"F{r}", g("I"), dur)
        sh.set(f"G{r}", g("J"), pct)
        sh.set(f"H{r}", f'=IF(N(D{r})=0,NA(),D{r}*1440)', one)

    # --- transporteurs top N (J:P)
    header({"J": "idx", "K": "Transporteur", "L": "Camions", "M": "TC moyen", "N": "Démarrage",
            "O": "% créneau", "P": "Hors > 20"})
    TS = "TransporteurStats"
    for k in range(1, NK + 1):
        r = k + 1
        sh.set(f"J{r}", f'=IFERROR(MATCH(LARGE({TS}!$J$2:$J${S_END},{k}),{TS}!$J$2:$J${S_END},0),"")', n)
        g = lambda c: f'=IF($J{r}="","",INDEX({TS}!${c}$2:${c}${S_END},$J{r}))'  # noqa: E731
        sh.set(f"K{r}", g("A"), n)
        sh.set(f"L{r}", g("E"), n)
        sh.set(f"M{r}", g("F"), dur)
        sh.set(f"N{r}", g("G"), smin)
        sh.set(f"O{r}", g("H"), pct)
        sh.set(f"P{r}", g("I"), n)

    # --- slots (R:Z)
    header({"R": "idx", "S": "Créneau", "T": "Camions", "U": "Dans le créneau", "V": "Dépassement ≤ 20 min",
            "W": "Hors créneau > 20 min", "X": "% dans le créneau", "Y": "TC moyen", "Z": "Démarrage", "AA": "Libellé court"})
    CR = "CreneauStats"
    for k in range(1, NCR + 1):
        r = k + 1
        sh.set(f"R{r}", f'=IFERROR(MATCH({k},{CR}!$L$2:$L$25,0),"")', n)
        g = lambda c, z='""': f'=IF($R{r}="",{z},INDEX({CR}!${c}$2:${c}$25,$R{r}))'  # noqa: E731
        sh.set(f"S{r}", g("B"), n)
        sh.set(f"T{r}", g("D"), n)
        sh.set(f"U{r}", g("F", "0"), n)
        sh.set(f"V{r}", g("G", "0"), n)
        sh.set(f"W{r}", g("H", "0"), n)
        sh.set(f"X{r}", g("I"), pct)
        sh.set(f"Y{r}", g("J"), dur)
        sh.set(f"Z{r}", g("K"), smin)
        sh.set(f"AA{r}", f'=IF($R{r}="","",TEXT(INDEX({CR}!$A$2:$A$25,$R{r}),"00")&"h")', n)

    # --- loading time distribution (AB:AD)
    header({"AB": "Tranche", "AC": "Camions", "AD": "%"})
    buckets = [("< 15 min", 0, 900), ("15 – 30 min", 900, 1800), ("30 – 45 min", 1800, 2700),
               ("45 – 60 min", 2700, 3600), ("> 60 min", 3600, None)]
    for i, (lab, lo, hi) in enumerate(buckets, 2):
        sh.set(f"AB{i}", lab, n)
        cond = f'{F},1,Camions_Duree,">={lo}"' + (f',Camions_Duree,"<{hi}"' if hi else "")
        sh.set(f"AC{i}", f"=COUNTIFS({cond})", n)
        sh.set(f"AD{i}", f'=IFERROR(AC{i}/SUM($AC$2:$AC$6),"")', pct)

    # --- evolution: last NEV filtered dates (AF:AJ)
    header({"AF": "Date", "AG": "Jour", "AH": "TC moyen (min)", "AI": "% dans le créneau", "AJ": "Camions"})
    EV = "EvolutionData"
    cnt = f"MIN(COUNT({EV}!$N$2:$N${D_END}),{NEV})"
    for k in range(1, NEV + 1):
        r = k + 1
        sh.set(f"AF{r}", f'=IF({k}>{cnt},"",LARGE({EV}!$N$2:$N${D_END},{cnt}+1-{k}))', dte)
        sh.set(f"AG{r}", f'=IF(AF{r}="","",{dm(f"AF{r}")})', n)
        m = f"MATCH(AF{r},{EV}!$A$2:$A${D_END},0)"
        sh.set(f"AH{r}", f'=IF(AF{r}="",NA(),IFERROR(INDEX({EV}!$L$2:$L${D_END},{m})*1440,NA()))', one)
        sh.set(f"AI{r}", f'=IF(AF{r}="",NA(),IFERROR(INDEX({EV}!$M$2:$M${D_END},{m})+0,NA()))', pct)
        sh.set(f"AJ{r}", f'=IF(AF{r}="","",INDEX({EV}!$K$2:$K${D_END},{m}))', n)

    widths = {(1, 40): 12}
    xml = simple_sheet_xml(sh, "FF9CA3AF", widths, freeze_row=False)
    (tmp / "xl" / "worksheets" / "sheet17.xml").write_text(xml, encoding="utf-8")


# ================================================================ dashboard
def dashboard(tmp, sb):
    sh = Sheet()
    S = {}
    S["bg"] = sb.xf(10, color=TXT, fill=BG)
    S["title"] = sb.xf(20, True, color="FFFFFFFF", fill=BG, valign="center")
    S["right"] = sb.xf(10, color=TXT2, fill=BG, halign="right")
    S["right_i"] = sb.xf(9, italic=True, color=TXT2, fill=BG, halign="right")
    S["sub"] = sb.xf(10, color=TXT2, fill=BG)
    S["filter"] = sb.xf(10, True, color="FFBFDBFE", fill=CARD, indent=1,
                        border={"left": ("thick", BLUE)})
    S["filter2"] = sb.xf(10, True, color="FFBFDBFE", fill=CARD)
    S["section"] = sb.xf(10, True, color=TXT2, fill=BG, valign="bottom",
                         border={"bottom": ("thin", LINE)})
    S["note"] = sb.xf(8, italic=True, color=TXT2, fill=BG, valign="top", wrap=True)

    def card_styles(accent):
        a = {"left": ("thick", accent)}
        return {
            "lab0": sb.xf(8, True, color=TXT2, fill=CARD, indent=1, valign="bottom", border=a),
            "lab": sb.xf(8, True, color=TXT2, fill=CARD, valign="bottom"),
            "val0": lambda fmt, size: sb.xf(size, True, color="FFFFFFFF", fill=CARD, indent=1, fmt=fmt, border=a, halign="left"),
            "val": lambda fmt, size: sb.xf(size, True, color="FFFFFFFF", fill=CARD, fmt=fmt, halign="left"),
            "sub0": sb.xf(8, color=TXT2, fill=CARD, indent=1, valign="top", border=a),
            "sub": sb.xf(8, color=TXT2, fill=CARD, valign="top"),
        }

    def th(align="center"):
        return sb.xf(9, True, color="FFE5E7EB", fill=LINE, halign=align, indent=1 if align == "left" else 0)

    def td(fmt="General", align="center", zebra=False, bold=False, color=TXT):
        return sb.xf(10, bold, color=color, fill=CARD2 if zebra else CARD, halign=align, fmt=fmt,
                     indent=1 if align == "left" else 0)

    # --- page background
    last_row = 92
    for r in range(1, last_row + 1):
        for c in range(1, 27):
            sh.set(f"{col(c)}{r}", None, S["bg"])

    heights = {1: 10, 2: 36, 3: 20, 4: 24, 5: 8, 13: 12, 14: 22, 15: 20, 16: 40, 17: 20, 18: 10, 19: 18, 20: 30,
               21: 18, 22: 14, 23: 22, 24: 20, 39: 26, 40: 12, 41: 22, 42: 20, 54: 12, 55: 22, 56: 20}
    for r in range(6, 13):
        heights[r] = 22
    for r in range(25, 39):
        heights[r] = 18
    for r in range(43, 54):
        heights[r] = 18
    for r in range(57, 91):
        heights[r] = 18
    sh.heights.update(heights)

    K = "_KpiHelpers"
    CD = "ChartData"
    nL = "COUNT(LIKP_DATA!$B$2:$B$100000)"
    nV = "COUNT(VTTK_DATA!$A$2:$A$100000)"

    # --- header
    sh.block("B2:P2", "Shipping Loading — Tableau de bord des chargements", S["title"])
    sh.block("Q2:Y2", f'=IF(ISNUMBER({K}!$B$16),"Données jusqu\'au "&{date_txt(K + "!$B$16")},"")', S["right"])
    sh.block("B3:P3", f'=IF(OR({nL}>{P1.CAP_L},{nV}>{P1.CAP_V},Camions!$A${C_END}<>"",EvolutionData!$A${D_END}<>""),'
                      f'"⚠ CAPACITÉ DÉPASSÉE — voir onglet Mode_emploi",'
                      f'{nL}&" livraisons LIKP  ·  "&{nV}&" bons VTTK  ·  "&COUNTIF(Camions!$A$2:$A${C_END},"?*")&" camions importés")',
             S["sub"])
    sh.block("Q3:Y3", "Mise à jour : Données > Actualiser tout", S["right_i"])
    Kd, Ld = f"DetailLivraisons!$K$2:$K${L_END}", f"DetailLivraisons!$L$2:$L${L_END}"
    mx, mn = f"_xlfn.MAXIFS({Kd},{Ld},1)", f"_xlfn.MINIFS({Kd},{Ld},1)"
    dates = (f'IFERROR(IF(SUM({Ld})=0,"—",IF({mx}={mn},{date_txt(mx)},{dm(mn)}&" → "&{date_txt(mx)})),"—")')

    def one_sel(stats, ncol):
        rng = f"{stats}!${ncol}$2:${ncol}${S_END}"
        return (f'IF(COUNTIF({rng},">0")=1,INDEX({stats}!$A$2:$A${S_END},MATCH(TRUE,INDEX({rng}>0,0),0)),"Tous")')
    sh.block("B4:Y4", '="Filtres   ·   Cariste : "&' + one_sel("CaristeStats", "F") + '&"   ·   Transporteur : "&'
             + one_sel("TransporteurStats", "E") + '&"   ·   Dates : "&' + dates, S["filter2"], first_style=S["filter"])

    # --- KPI cards
    cards_cols = [("B", "E"), ("G", "J"), ("L", "O"), ("Q", "T"), ("V", "Y")]

    def card(i, rows, label, value, fmt, sub, accent=BLUE, size=22):
        c1, c2 = cards_cols[i]
        cs = card_styles(accent)
        rl, rv, rs = rows
        sh.block(f"{c1}{rl}:{c2}{rl}", label, cs["lab"], first_style=cs["lab0"])
        sh.block(f"{c1}{rv}:{c2}{rv}", value, cs["val"](fmt, size), first_style=cs["val0"](fmt, size))
        sh.block(f"{c1}{rs}:{c2}{rs}", sub, cs["sub"], first_style=cs["sub0"])

    sh.block("B14:Y14", "INDICATEURS CLÉS  —  selon les segments sélectionnés", S["section"])
    A = (15, 16, 17)
    card(0, A, "CAMIONS RÉALISÉS", f"={K}!$B$6", INT,
         f'="sur "&{K}!$B$5&" planifiés  ·  "&IFERROR(TEXT({K}!$B$17,"0%"),"—")')
    card(1, A, "RESPECT DU CRÉNEAU DE 2 H", f"={K}!$B$10", PCT,
         f'={K}!$B$7&" camions finis dans le créneau"', accent=GOOD)
    card(2, A, "HORS CRÉNEAU  > 20 MIN", f"={K}!$B$9", INT,
         f'=IFERROR(TEXT({K}!$B$11,"0%")&"  ·  "&{K}!$B$8&" dépassements ≤ 20 min","")', accent=CRIT)
    card(3, A, "TEMPS MOYEN DE CHARGEMENT", f"={K}!$B$1", DUR,
         f'="< 45 min : "&IFERROR(TEXT({K}!$B$12,"0%"),"—")&"  ·  "&{K}!$B$19&" mesurés"')
    card(4, A, "DÉMARRAGE VS DÉBUT DU CRÉNEAU", f"={K}!$B$2", SMIN,
         f'={K}!$B$18&" démarrages avant l\'heure prévue"')
    B = (19, 20, 21)
    card(0, B, "FIN CHARGEMENT → SORTIE MARCH.", f"={K}!$B$3", SMIN, "moyenne", size=16)
    card(1, B, "TEMPS TOTAL DU PROCESSUS", f"={K}!$B$4", DUR, "début chargement → sortie march.", size=16)
    card(2, B, "CARISTES ACTIFS", f"={K}!$B$13", INT, "sur la sélection", size=16)
    card(3, B, "TRANSPORTEURS", f"={K}!$B$14", INT, "itinéraires sur la sélection", size=16)
    card(4, B, "DONNÉES INCOMPLÈTES", f"={K}!$B$15", INT, "sans bon VTTK ou incohérence SM", accent=WARN, size=16)

    # --- slots table (B:L) + chart (N:Y)
    sh.block("B23:L23", "RESPECT DES CRÉNEAUX PAR HORAIRE", S["section"])
    sh.block("N23:Y23", "RÉPARTITION PAR CRÉNEAU (camions réalisés)", S["section"])
    hdrs = [("B24:D24", "Créneau", "left"), ("E24:F24", "Camions", "center"), ("G24:H24", "% dans créneau", "center"),
            ("I24:J24", "Hors > 20 min", "center"), ("K24:L24", "TC moyen", "center")]
    for rng, t, al in hdrs:
        sh.block(rng, t, th(al))
    for k in range(NCR):
        r, s = 25 + k, k + 2
        z = k % 2 == 1
        sh.block(f"B{r}:D{r}", f"={CD}!S{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"E{r}:F{r}", f'=IF({CD}!S{s}="","",{CD}!T{s})', td(INT, zebra=z))
        sh.block(f"G{r}:H{r}", f'=IF({CD}!S{s}="","",{CD}!X{s})', td(PCT, zebra=z, color="FF86EFAC"))
        sh.block(f"I{r}:J{r}", f'=IF({CD}!S{s}="","",{CD}!W{s})', td(INT, zebra=z, color="FFFCA5A5"))
        sh.block(f"K{r}:L{r}", f'=IF({CD}!S{s}="","",{CD}!Y{s})', td(DUR, zebra=z))
    sh.block("B39:Y39", "Créneau = 2 h à partir de l'heure de chargement prévue (fin planifiée VTTK si elle existe).  "
                        "Dans le créneau : fin réelle ≤ fin du créneau  ·  Dépassement toléré : ≤ 20 min  ·  "
                        "Hors créneau : > 20 min après la fin.  Détail : onglet CreneauStats.", S["note"])

    # --- caristes (B:L) / transporteurs (N:Y)
    sh.block("B41:L41", "CARISTES  —  top 10 par nombre de camions", S["section"])
    sh.block("N41:Y41", "TRANSPORTEURS  —  top 10 par nombre de camions", S["section"])
    for rng, t, al in [("B42:D42", "Cariste", "left"), ("E42:F42", "Camions", "center"), ("G42:H42", "TC moyen", "center"),
                       ("I42:J42", "TC min", "center"), ("K42:L42", "TC max", "center"),
                       ("N42:P42", "Transporteur", "left"), ("Q42:R42", "Camions", "center"), ("S42:T42", "TC moyen", "center"),
                       ("U42:V42", "Démarrage", "center"), ("W42:Y42", "% dans créneau", "center")]:
        sh.block(rng, t, th(al))
    for k in range(NK):
        r, s = 43 + k, k + 2
        z = k % 2 == 1
        sh.block(f"B{r}:D{r}", f"={CD}!B{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"E{r}:F{r}", f"={CD}!C{s}", td(INT, zebra=z))
        sh.block(f"G{r}:H{r}", f"={CD}!D{s}", td(DUR, zebra=z))
        sh.block(f"I{r}:J{r}", f"={CD}!E{s}", td(DUR, zebra=z, color=TXT2))
        sh.block(f"K{r}:L{r}", f"={CD}!F{s}", td(DUR, zebra=z, color=TXT2))
        sh.block(f"N{r}:P{r}", f"={CD}!K{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"Q{r}:R{r}", f"={CD}!L{s}", td(INT, zebra=z))
        sh.block(f"S{r}:T{r}", f"={CD}!M{s}", td(DUR, zebra=z))
        sh.block(f"U{r}:V{r}", f"={CD}!N{s}", td(SMIN, zebra=z))
        sh.block(f"W{r}:Y{r}", f"={CD}!O{s}", td(PCT, zebra=z, color="FF86EFAC"))
    tot = lambda fmt: sb.xf(10, True, color="FFFFFFFF", fill=LINE, halign="center", fmt=fmt)  # noqa: E731
    tot_l = sb.xf(10, True, color="FFFFFFFF", fill=LINE, halign="left", indent=1)
    sh.block("B53:D53", "Total sélection", tot_l)
    sh.block("E53:F53", f"={K}!$B$5", tot(INT))
    sh.block("G53:H53", f"={K}!$B$1", tot(DUR))
    sh.block("N53:P53", "Total sélection", tot_l)
    sh.block("Q53:R53", f"={K}!$B$5", tot(INT))
    sh.block("S53:T53", f"={K}!$B$1", tot(DUR))
    sh.block("U53:V53", f"={K}!$B$2", tot(SMIN))
    sh.block("W53:Y53", f"={K}!$B$10", tot(PCT))
    sh.block("I53:L53", f'="< 45 min : "&IFERROR(TEXT({K}!$B$12,"0%"),"—")', tot("General"))

    # --- loading times (B:L) / evolution (N:Y)
    sh.block("B55:L55", "TEMPS DE CHARGEMENT  —  répartition", S["section"])
    sh.block("N55:Y55", f"ÉVOLUTION  —  {NEV} derniers jours de la sélection", S["section"])
    for rng, t, al in [("B56:E56", "Tranche", "left"), ("F56:H56", "Camions", "center"), ("I56:L56", "Part", "center")]:
        sh.block(rng, t, th(al))
    for k in range(5):
        r, s = 57 + k, k + 2
        z = k % 2 == 1
        sh.block(f"B{r}:E{r}", f"={CD}!AB{s}", td(align="left", zebra=z, bold=True))
        sh.block(f"F{r}:H{r}", f"={CD}!AC{s}", td(INT, zebra=z))
        sh.block(f"I{r}:L{r}", f"={CD}!AD{s}", td(PCT, zebra=z))
    sh.block("B91:Y91", "Temps de chargement = fin réelle − début réel (VTTK)  ·  Démarrage = début réel − début du créneau  ·  "
                        "Camion = itinéraire + heure prévue + date  ·  Les heures SAP à 00:00 (non saisies) sont ignorées.",
             S["note"])

    # --- assemble XML
    widths = {1: 2.5}
    for c in range(2, 26):
        widths[c] = 6.6
    widths[13] = 2.5   # gutter between left/right blocks (column M)
    widths[26] = 2.5
    cols = "".join(f'<col min="{c}" max="{c}" width="{w}" style="{S["bg"]}" customWidth="1"/>' for c, w in widths.items())
    cols += f'<col min="27" max="80" width="9" style="{S["bg"]}"/>'
    sv = ('<sheetView showGridLines="0" showRowColHeaders="0" tabSelected="1" zoomScale="90" zoomScaleNormal="90" '
          'workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView>')
    tail = ('<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>'
            '<pageSetup paperSize="9" orientation="portrait" fitToHeight="0"/>'
            '<drawing r:id="rId1"/><extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" '
            'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x14:slicerList '
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicer r:id="rId2"/>'
            '</x14:slicerList></ext></extLst>')
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<worksheet {WS_NS}><sheetPr><tabColor rgb="FF338CED"/><pageSetUpPr fitToPage="1"/></sheetPr>'
           f'<dimension ref="A1:Z{last_row}"/><sheetViews>{sv}</sheetViews>'
           f'<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/><cols>{cols}</cols>'
           f'<sheetData>{sh.rows_xml()}</sheetData>{sh.merges_xml()}'
           '<printOptions horizontalCentered="1"/>' + tail + "</worksheet>")
    (tmp / "xl" / "worksheets" / "sheet1.xml").write_text(xml, encoding="utf-8")


# ================================================================ charts
C_NS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def _txpr(size=900, color="D1D5DB", bold=False):
    b = ' b="1"' if bold else ' b="0"'
    return (f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{size}"{b}><a:solidFill><a:srgbClr val="{color}"/>'
            f'</a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="fr-FR"/></a:p></c:txPr>')


def _title(text):
    return (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"><a:solidFill>'
            f'<a:srgbClr val="F3F4F6"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:r><a:rPr lang="fr-FR" '
            f'sz="1000" b="1"><a:solidFill><a:srgbClr val="F3F4F6"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>'
            f'<a:t>{escape(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')


def _axes(cat_id, val_id, val_fmt, val_max=None, cat_pos="b", val_pos="l", gridlines=True):
    grid = ('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="374151"/></a:solidFill></a:ln>'
            '</c:spPr></c:majorGridlines>') if gridlines else ""
    mx = f'<c:max val="{val_max}"/>' if val_max is not None else ""
    noline = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
    axline = '<c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="4B5563"/></a:solidFill></a:ln></c:spPr>'
    return (f'<c:catAx><c:axId val="{cat_id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
            f'<c:axPos val="{cat_pos}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/>'
            f'<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>{axline}{_txpr(800)}<c:crossAx val="{val_id}"/>'
            f'<c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>'
            f'<c:noMultiLvlLbl val="0"/></c:catAx>'
            f'<c:valAx><c:axId val="{val_id}"/><c:scaling><c:orientation val="minMax"/>{mx}<c:min val="0"/></c:scaling>'
            f'<c:delete val="0"/><c:axPos val="{val_pos}"/>{grid}<c:numFmt formatCode="{escape(val_fmt, {chr(34): "&quot;"})}" '
            f'sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            f'{noline}{_txpr(800, "9CA3AF")}<c:crossAx val="{cat_id}"/><c:crosses val="autoZero"/>'
            f'<c:crossBetween val="between"/></c:valAx>')


def _ser(i, name, cat, val, color, kind="bar"):
    if kind == "bar":
        sp = f'<c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
        extra = '<c:invertIfNegative val="0"/>'
    else:
        sp = (f'<c:spPr><a:ln w="25400" cap="rnd"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
              f'<a:round/></a:ln></c:spPr>')
        extra = (f'<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="{color}"/>'
                 f'</a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill></a:ln></c:spPr></c:marker>')
    return (f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:v>{escape(name)}</c:v></c:tx>{sp}{extra}'
            f'<c:cat><c:strRef><c:f>{cat}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{val}</c:f></c:numRef></c:val>'
            + ('<c:smooth val="0"/>' if kind == "line" else "") + "</c:ser>")


def _space(plot, legend, title):
    leg = ('<c:legend><c:legendPos val="t"/><c:overlay val="0"/>' + _txpr(800) + "</c:legend>") if legend else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<c:chartSpace {C_NS}><c:roundedCorners val="0"/><c:chart>{_title(title)}<c:autoTitleDeleted val="0"/>'
            f'<c:plotArea><c:layout/>{plot}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>{leg}'
            '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'
            f'<c:spPr><a:solidFill><a:srgbClr val="{CARD[2:]}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
            f'{_txpr(800)}</c:chartSpace>')


def bar_chart(title, cat, series, val_fmt, stacked=False, horizontal=False, labels=False):
    sers = "".join(_ser(i, n, cat, v, c) for i, (n, v, c) in enumerate(series))
    dl = ('<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + _txpr(800, "F3F4F6")
          + '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/>'
          '<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>') if labels else ""
    plot = (f'<c:barChart><c:barDir val="{"bar" if horizontal else "col"}"/>'
            f'<c:grouping val="{"stacked" if stacked else "clustered"}"/><c:varyColors val="0"/>{sers}{dl}'
            f'<c:gapWidth val="{60 if stacked else 80}"/>' + ('<c:overlap val="100"/>' if stacked else "")
            + '<c:axId val="1001"/><c:axId val="1002"/></c:barChart>'
            + _axes(1001, 1002, val_fmt, cat_pos="l" if horizontal else "b", val_pos="b" if horizontal else "l"))
    return _space(plot, len(series) > 1, title)


def line_chart(title, cat, name, val, color, val_fmt, val_max=None):
    plot = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{_ser(0, name, cat, val, color, "line")}'
            '<c:marker val="1"/><c:axId val="2001"/><c:axId val="2002"/></c:lineChart>'
            + _axes(2001, 2002, val_fmt, val_max=val_max))
    return _space(plot, False, title)


def charts_and_drawing(tmp):
    CD = "ChartData"
    n2 = NCR + 1
    charts = [
        # (xml, from(col,row), to(col,row)) zero-based anchors
        (bar_chart("Camions réalisés par créneau (heure de début)", f"{CD}!$AA$2:$AA${n2}",
                   [("Dans le créneau", f"{CD}!$U$2:$U${n2}", GOOD[2:]),
                    ("Dépassement ≤ 20 min", f"{CD}!$V$2:$V${n2}", WARN[2:]),
                    ("Hors créneau > 20 min", f"{CD}!$W$2:$W${n2}", CRIT[2:])], "0", stacked=True),
         (13, 23), (25, 38)),
        (bar_chart("Camions par tranche de temps de chargement", f"{CD}!$AB$2:$AB$6",
                   [("Camions", f"{CD}!$AC$2:$AC$6", BLUE[2:])], "0", labels=True),
         (1, 62), (12, 74)),
        (line_chart("Temps moyen de chargement par jour (min)", f"{CD}!$AG$2:$AG${NEV + 1}", "TC moyen (min)",
                    f"{CD}!$AH$2:$AH${NEV + 1}", BLUE[2:], '0" min"'),
         (13, 55), (25, 72)),
        (line_chart("Respect du créneau par jour", f"{CD}!$AG$2:$AG${NEV + 1}", "% dans le créneau",
                    f"{CD}!$AI$2:$AI${NEV + 1}", GOOD[2:], "0%", val_max=1),
         (13, 72), (25, 89)),
        (bar_chart("Temps moyen par cariste (min) — top 10", f"{CD}!$B$2:$B${NK + 1}",
                   [("TC moyen (min)", f"{CD}!$H$2:$H${NK + 1}", BLUE[2:])], '0" min"', labels=True),
         (1, 74), (12, 89)),
    ]

    cdir = tmp / "xl" / "charts"
    for f in cdir.glob("chart*.xml"):
        f.unlink()
    ct = tmp / "[Content_Types].xml"
    ctx = re.sub(r'<Override PartName="/xl/charts/chart\d+\.xml"[^>]*/>', "", ct.read_text(encoding="utf-8"))
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    anchors = []
    for i, (xml, (c1, r1), (c2, r2)) in enumerate(charts, 1):
        (cdir / f"chart{i}.xml").write_text(xml, encoding="utf-8")
        ctx = ctx.replace("</Types>", f'<Override PartName="/xl/charts/chart{i}.xml" ContentType="application/'
                          'vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>')
        rels.append(f'<Relationship Id="rIdC{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    f'relationships/chart" Target="../charts/chart{i}.xml"/>')
        anchors.append(
            f'<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff>'
            f'<xdr:row>{r1}</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col>'
            f'<xdr:colOff>0</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{100 + i}" name="Graphique {i}"/>'
            '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
            'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC{i}"/>'
            '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    ct.write_text(ctx, encoding="utf-8")
    rels.append("</Relationships>")
    (tmp / "xl" / "drawings" / "_rels" / "drawing1.xml.rels").write_text("".join(rels), encoding="utf-8")

    # slicers: keep their XML, move them
    d = (tmp / "xl" / "drawings" / "drawing1.xml").read_text(encoding="utf-8")
    slicers = {}
    for m in re.finditer(r"<xdr:twoCellAnchor[^>]*>(?:(?!</xdr:twoCellAnchor>).)*?<sle:slicer [^>]*name=\"([^\"]+)\""
                         r"(?:(?!</xdr:twoCellAnchor>).)*</xdr:twoCellAnchor>", d, re.S):
        slicers[m.group(1)] = m.group(0)
    pos = {"Cariste": ((1, 5), (9, 12)), "Transporteur": ((9, 5), (17, 12)), "Date": ((17, 5), (25, 12))}
    gap = 45720
    for name, ((c1, r1), (c2, r2)) in pos.items():
        a = slicers[name]
        a = re.sub(r"<xdr:from>.*?</xdr:from>", f"<xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{gap if c1 > 1 else 0}"
                   f"</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>", a, count=1, flags=re.S)
        a = re.sub(r"<xdr:to>.*?</xdr:to>", f"<xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>0</xdr:colOff>"
                   f"<xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>", a, count=1, flags=re.S)
        a = a.replace('editAs="absolute"', 'editAs="oneCell"')
        slicers[name] = a
    head = d[:d.index("<xdr:twoCellAnchor")]
    head = head.replace("<xdr:wsDr ", "<xdr:wsDr ", 1)
    out = head + "".join(slicers[n] for n in ("Cariste", "Transporteur", "Date")) + "".join(anchors) + "</xdr:wsDr>"
    (tmp / "xl" / "drawings" / "drawing1.xml").write_text(out, encoding="utf-8")

    # slicer look: dark style, several columns
    p = tmp / "xl" / "slicers" / "slicer1.xml"
    x = p.read_text(encoding="utf-8")
    cols = {"Cariste": 3, "Transporteur": 4, "Date": 4}
    for name, n in cols.items():
        x = re.sub(r'(<slicer name="%s"[^>]*?)\s*/>' % name,
                   lambda m: re.sub(r'\s(columnCount|style|startItem)="[^"]*"', "", m.group(1))
                   + f' columnCount="{n}" style="SlicerStyleDark1"/>', x)
    x = x.replace('caption="Transporteur"', 'caption="Transporteur / itinéraire"')
    p.write_text(x, encoding="utf-8")


def guide_update(tmp):
    p = tmp / "xl" / "worksheets" / "sheet18.xml"
    x = p.read_text(encoding="utf-8")
    add = [
        ("6. Créneaux de 2 h", True),
        ("Chaque camion a un créneau de 2 h qui commence à l'heure de chargement prévue (LIKP « Heure chargement »). "
         "La fin du créneau = fin planifiée VTTK si elle existe, sinon début + 2 h.", False),
        ("Dans le créneau = fin de chargement réelle ≤ fin du créneau · Dépassement toléré = ≤ 20 min · "
         "Hors créneau = plus de 20 min après la fin du créneau.", False),
        ("Démarrage vs début du créneau = début réel − heure prévue (négatif = commencé en avance).", False),
        ("Durées affichées en minutes / heures (plus de secondes) ; détail par horaire dans l'onglet CreneauStats.", False),
    ]
    styles = re.findall(r'<c r="A\d+" s="(\d+)"', x)
    h_style, body = styles[1], styles[-1]
    rows = re.findall(r'<row r="(\d+)"', x)
    r = int(rows[-1]) + 2
    new = ""
    for t, is_h in add:
        new += (f'<row r="{r}"><c r="A{r}" s="{h_style if is_h else body}" t="inlineStr"><is><t xml:space="preserve">'
                f'{escape(t)}</t></is></c></row>')
        r += 1
    x = x.replace("</sheetData>", new + "</sheetData>")
    x = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:A{r}"/>', x)
    x = x.replace("Temps de chargement = fin réelle − début réel (VTTK). En retard = fin réelle > fin prévue + 20 min.",
                  "Temps de chargement = fin réelle − début réel (VTTK). Hors créneau = fin réelle > fin du créneau + 20 min.")
    p.write_text(x, encoding="utf-8")


# ================================================================ main
def main(src, dst):
    work = Path(tempfile.mkdtemp())
    p1 = work / "phase1.xlsx"
    P1.main(src, str(p1))
    tmp = work / "x"
    with zipfile.ZipFile(p1) as z:
        z.extractall(tmp)
    sb = StyleBook(tmp / "xl" / "styles.xml")
    camions(tmp, sb)
    cariste_stats(tmp, sb)
    transporteur_stats(tmp, sb)
    creneau_stats(tmp, sb)
    evolution(tmp, sb)
    kpi_sheet(tmp, sb)
    chart_data(tmp, sb)
    dashboard(tmp, sb)
    sb.save()
    charts_and_drawing(tmp)
    guide_update(tmp)
    # stale filter ranges of the rebuilt stats sheets
    p = tmp / "xl" / "workbook.xml"
    x = p.read_text(encoding="utf-8")
    x = x.replace("CaristeStats!$A$1:$H$61", f"CaristeStats!$A$1:$K${S_END}")
    x = x.replace("TransporteurStats!$A$1:$F$61", f"TransporteurStats!$A$1:$J${S_END}")
    p.write_text(x, encoding="utf-8")

    files = [f for f in tmp.rglob("*") if f.is_file()]
    files.sort(key=lambda f: (f.name != "[Content_Types].xml", str(f)))
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, f.relative_to(tmp).as_posix())
    shutil.rmtree(work)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
