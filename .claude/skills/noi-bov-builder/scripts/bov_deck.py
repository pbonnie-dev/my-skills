"""Build the editable BOV PowerPoint from analysis.json + recalculated workbook values.

Rules enforced here:
  * every number comes from V(key, fmt), i.e. a workbook cell (or a declared
    source field via {{src.*}}); each use is logged to the audit map;
  * narrative fields may contain numbers only as {{key|fmt}} tokens (lint);
  * text, tables and charts are native editable objects.
Design follows references/deck-design-spec.md.
"""
import copy, datetime as dt, math, os, re, subprocess, shutil
from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
import bov_model as M
import bov_charts as C
import bov_images as IMG

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "assets", "default-bov-template.pptx")
NSA = "http://schemas.openxmlformats.org/drawingml/2006/main"
PROSE_FIELDS = ("headline", "positioning_points", "comp_observations", "pricing_considerations", "qualifications")
STATIC_LABELS = ["T-12", "0-3 mo", "4-6 mo", "7-12 mo", ">12 mo", "16:9"]
NUM_WORDS = {0: "No", 1: "One", 2: "Two", 3: "Three", 4: "Four", 5: "Five", 6: "Six", 7: "Seven", 8: "Eight", 9: "Nine", 10: "Ten"}

# ------------------------------------------------------------------ formats
def _d(x):
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, str):
        return dt.date.fromisoformat(x[:10])
    return x

def _usd(x, nd=0):
    s = f"${abs(x):,.{nd}f}"
    return ("−" + s) if x < 0 else s

FMT = {
    "usd0": lambda x: _usd(x, 0),
    "usd2": lambda x: _usd(x, 2),
    "usd_k": lambda x: ("−" if x < 0 else "") + f"${abs(x)/1e3:,.0f}K",
    "usd_m1": lambda x: ("−" if x < 0 else "") + f"${abs(x)/1e6:,.1f}M",
    "usd_m2": lambda x: ("−" if x < 0 else "") + f"${abs(x)/1e6:,.2f}M",
    "pct1": lambda x: f"{x*100:.1f}%",
    "pct2": lambda x: f"{x*100:.2f}%",
    "int": lambda x: f"{x:,.0f}",
    "dec1": lambda x: f"{x:,.1f}",
    "bp": lambda x: f"{x:,.0f} bp",
    "date_long": lambda x: _d(x).strftime("%B %-d, %Y"),
    "date_short": lambda x: _d(x).strftime("%b %-d, %Y"),
    "mon_year": lambda x: _d(x).strftime("%b %Y"),
    "month_year": lambda x: _d(x).strftime("%B %Y"),
    "date_num": lambda x: _d(x).strftime("%-m/%-d/%Y"),
}


def month_label(m, short=False):
    """'2026-03' -> 'Mar 2026' (or 'Mar' when short)."""
    try:
        d_ = dt.date.fromisoformat(str(m)[:7] + "-01")
        return d_.strftime("%b") if short else d_.strftime("%b %Y")
    except ValueError:
        return str(m)
NUM_FMTS = ["usd0", "usd2", "usd_k", "usd_m1", "usd_m2", "pct1", "pct2", "int", "dec1", "bp"]
DATE_FMTS = ["date_long", "date_short", "mon_year", "month_year", "date_num"]
ROUND_RULE = {"usd0": "nearest $1", "usd2": "nearest $0.01", "usd_k": "nearest $1K", "usd_m1": "nearest $0.1M",
              "usd_m2": "nearest $0.01M", "pct1": "0.1 pt", "pct2": "0.01 pt", "int": "whole number", "dec1": "0.1",
              "bp": "whole bp"}

# ------------------------------------------------------------------ helpers
def C_contrast(a, b):
    return contrast(a, b)


def rgb(h):
    h = h.lstrip("#"); return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

def lum(h):
    h = h.lstrip("#"); c = [int(h[i:i+2], 16) / 255 for i in (0, 2, 4)]
    c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]

def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True); return (la + 0.05) / (lb + 0.05)

def mix(h, w, t):
    h, w = h.lstrip("#"), w.lstrip("#")
    return "".join(f"{round(int(h[i:i+2],16)*(1-t)+int(w[i:i+2],16)*t):02X}" for i in (0, 2, 4))

def darken_until(h, bg="FFFFFF", target=4.5):
    x = h.lstrip("#")
    for _ in range(20):
        if contrast(x, bg) >= target:
            return x
        x = mix(x, "000000", 0.12)
    return x


def palette(brand):
    p = {"ink": "1A1D21", "body": "3C4148", "muted": "6E737A", "hair": "D9D6D0", "hair_dark": "A9A7A2",
         "accent": "2F5A62", "accent_soft": "A9BCBE", "highlight": "B59A6A", "warm": "F6F4F0", "bg": "FFFFFF"}
    if brand and brand.get("primary") and brand.get("mode", "").upper() != "DEFAULT":
        prim = brand["primary"].lstrip("#")
        p["accent"] = darken_until(prim)
        p["accent_soft"] = mix(p["accent"], "FFFFFF", 0.62)
        if brand.get("accent"):
            p["highlight"] = brand["accent"].lstrip("#")
    return p


class Fit:
    """Approximate text-fit check with real font metrics (no autoshrink)."""
    def __init__(self):
        self.font_path = None
        for name in ("Aptos", "Inter", "Liberation Sans", "DejaVu Sans"):
            try:
                out = subprocess.run(["fc-match", "-f", "%{file}", name], capture_output=True, text=True, timeout=5).stdout
                if out and os.path.exists(out):
                    self.font_path = out; break
            except Exception:
                pass
        self.cache = {}
        self.warnings = []

    def width(self, text, pt, bold=False):
        if not self.font_path:
            return len(text) * pt * 0.55
        key = (pt,)
        if key not in self.cache:
            self.cache[key] = ImageFont.truetype(self.font_path, int(pt * 10))
        return self.cache[key].getlength(text) / 10 * (1.04 if bold else 1.0)

    def lines(self, text, pt, width_in, bold=False):
        wpt = width_in * 72
        n = 0
        for para in text.split("\n"):
            words, cur = para.split(" "), ""
            n += 1
            for w in words:
                trial = (cur + " " + w).strip()
                if self.width(trial, pt, bold) > wpt and cur:
                    n += 1; cur = w
                else:
                    cur = trial
        return n

    def check(self, slide_no, name, paras, w_in, h_in, spacing=1.18):
        need = 0
        for text, pt, bold, space_after in paras:
            need += self.lines(text, pt, w_in, bold) * pt * spacing + space_after
        if need > h_in * 72 + 2:
            self.warnings.append({"slide": slide_no, "shape": name, "needed_in": round(need / 72, 2), "box_in": round(h_in, 2)})


# ------------------------------------------------------------------ builder
class Deck:
    def __init__(self, a, vals, cellmap, base_dir, template=None, mode="DEFAULT"):
        self.a, self.vals, self.cellmap, self.base = a, vals, cellmap, base_dir
        self.mode = mode
        self.brand = a.get("brand") or {}
        self.P = palette(self.brand if mode != "DEFAULT" else None)
        self.hf = self.brand.get("font_heading") or "Aptos Display"
        self.bf = self.brand.get("font_body") or "Aptos"
        self.prs = Presentation(template or TEMPLATE)
        self.audit, self.chart_log, self.static = [], [], set()
        self.chart_qa, self.image_qa, self.value_columns = [], [], []
        self.used_photos = set()
        self.fit = Fit()
        self.slide_no = 0
        self.unit = M.is_unit_asset(a)
        self.op_mode = M.validate(a)[0]
        self.limited = self.op_mode.startswith("PRELIMINARY")
        self.eyebrow_cover = "BROKER OPINION OF VALUE · " + ("PRELIMINARY / LIMITED — INTERNAL SCENARIO" if self.limited else "PRELIMINARY")
        self.lint_errors = []
        self._lint()
        self._prep_template()

    # ---------------- values
    def raw(self, key):
        if key.startswith("src.") and key not in self.vals:
            cur = self.a
            for part in key[4:].split("."):
                cur = cur.get(part) if isinstance(cur, dict) else None
                if cur is None:
                    raise KeyError(f"source field {key} not found in analysis.json")
            return cur
        if key not in self.vals or self.vals[key] in (None, ""):
            raise KeyError(f"workbook value {key} not available")
        return self.vals[key]

    def has(self, key):
        try:
            self.raw(key); return True
        except KeyError:
            return False

    def V(self, key, fmt="usd0"):
        x = self.raw(key)
        if fmt == "raw" and isinstance(x, (dt.date, dt.datetime)):
            s = FMT["date_long"](x); fmt = "date_long"
        elif fmt == "raw":
            s = str(x)
        else:
            s = FMT[fmt](x)
        self.audit.append({"slide": self.slide_no, "text": s, "key": key,
                           "cell": self.cellmap.get(key, "analysis.json:" + key[4:] if key.startswith("src.") else ""),
                           "value": x if not isinstance(x, (dt.date, dt.datetime)) else _d(x).isoformat(),
                           "rounding": ROUND_RULE.get(fmt, "as source")})
        return s

    TOK = re.compile(r"\{\{\s*([\w.]+)\s*(?:\|\s*(\w+))?\s*\}\}")

    def T(self, text):
        return C.fix_articles(self.TOK.sub(lambda m: self.V(m.group(1), m.group(2) or "raw"), text))

    def _lint(self):
        dk = self.a.get("deck") or {}
        fields = [(f, dk.get(f)) for f in PROSE_FIELDS] + [("assumptions.cap_rate_basis", self.a.get("assumptions", {}).get("cap_rate_basis"))]
        for name, val in fields:
            for s in ([val] if isinstance(val, str) else (val or [])):
                bare = self.TOK.sub("", s).replace("T-12", "")
                if re.search(r"\d", bare):
                    self.lint_errors.append(f"{name}: untokenized number in '{s}'")
                for m in self.TOK.finditer(s):
                    if not self.has(m.group(1)):
                        self.lint_errors.append(f"{name}: token {m.group(1)} has no workbook/source value")

    def label(self, s):
        """Register a builder-generated structural label (allowed in audit)."""
        self.static.add(s); return s

    # ---------------- template prep
    def _prep_template(self):
        prs = self.prs
        for sid in list(prs.slides._sldIdLst):
            prs.part.drop_rel(sid.rId); prs.slides._sldIdLst.remove(sid)
        lay = {l.name: l for l in prs.slide_layouts}
        self.L_cover = lay.get("BOV Cover")
        self.L_content = lay.get("BOV Content")
        self.L_blank = lay.get("Blank")
        fic = " · Fictional test data" if self.a.get("fictional") else ""
        footer = f"{self.a['property']['name']} · Preliminary broker opinion of value · DRAFT — broker review required{fic}"
        for l in prs.slide_layouts:
            for sh in l.shapes:
                if sh.has_text_frame and "{{FOOTER}}" in sh.text_frame.text:
                    sh.text_frame.paragraphs[0].runs[0].text = footer
        if self.mode == "TRUE TEMPLATE":
            return  # preserve the firm's theme, masters and layouts
        # theme colors / fonts for brand
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        tp = prs.slide_masters[0].part.part_related_by(RT.THEME)
        th = etree.fromstring(tp.blob)
        ns = {"a": NSA}
        cs = th.find(".//a:clrScheme", ns)
        for k, v in (("accent1", self.P["accent"]), ("accent2", self.P["accent_soft"]), ("accent3", self.P["highlight"]), ("hlink", self.P["accent"])):
            el = cs.find(f"a:{k}", ns)
            for c in list(el):
                el.remove(c)
            etree.SubElement(el, f"{{{NSA}}}srgbClr", val=v)
        fs = th.find(".//a:fontScheme", ns)
        fs.find("a:majorFont/a:latin", ns).set("typeface", self.hf)
        fs.find("a:minorFont/a:latin", ns).set("typeface", self.bf)
        tp._blob = etree.tostring(th, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---------------- primitives
    def new_slide(self, layout=None):
        self.slide_no += 1
        return self.prs.slides.add_slide(layout or self.L_content)

    def text(self, s, x, y, w, h, paras, name="Text", anchor="top", inset=0.04, check=True):
        """paras: list of dicts {t, size, color, bold, font, align, after, caps, spacing}"""
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = name
        tf = tb.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(inset); tf.margin_top = tf.margin_bottom = Inches(0.02)
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        bodyPr = tf._txBody.find(qn("a:bodyPr"))
        for c in list(bodyPr):
            bodyPr.remove(c)
        etree.SubElement(bodyPr, qn("a:noAutofit"))
        fitp = []
        for i, p in enumerate(paras):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            runs = p["t"] if isinstance(p["t"], list) else [(p["t"], {})]
            for txt, ov in runs:
                r = para.add_run(); r.text = txt
                f = r.font
                f.size = Pt(ov.get("size", p.get("size", 14)))
                f.bold = ov.get("bold", p.get("bold", False))
                f.name = ov.get("font", p.get("font", self.bf))
                f.color.rgb = rgb(ov.get("color", p.get("color", self.P["body"])))
                if p.get("caps_spacing"):
                    r._r.get_or_add_rPr().set("spc", str(p["caps_spacing"]))
            para.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[p.get("align", "l")]
            if p.get("after"):
                para.space_after = Pt(p["after"])
            if p.get("line"):
                para.line_spacing = p["line"]
            if p.get("bullet"):
                pPr = para._p.get_or_add_pPr()
                pPr.set("marL", str(Emu(Inches(0.2)))); pPr.set("indent", str(-Emu(Inches(0.2))))
                bc = etree.SubElement(pPr, qn("a:buClr")); etree.SubElement(bc, qn("a:srgbClr"), val=self.P["accent"])
                etree.SubElement(pPr, qn("a:buFont"), typeface="Arial")
                etree.SubElement(pPr, qn("a:buChar"), char="–")
            fitp.append(("".join(t for t, _ in runs), p.get("size", 14), p.get("bold", False), p.get("after", 0)))
        if check:
            self.fit.check(self.slide_no, name, fitp, w - 2 * inset - (0.2 if any(p.get("bullet") for p in paras) else 0), h - 0.04)
        return tb

    def rect(self, s, x, y, w, h, fill=None, line=None, name="Shape", shape=MSO_SHAPE.RECTANGLE):
        r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h)); r.name = name
        if fill:
            r.fill.solid(); r.fill.fore_color.rgb = rgb(fill)
        else:
            r.fill.background()
        if line:
            r.line.color.rgb = rgb(line); r.line.width = Pt(0.75)
        else:
            r.line.fill.background()
        r.shadow.inherit = False
        return r

    def hair(self, s, x, y, w, color=None, name="Divider"):
        ln = s.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
        ln.line.color.rgb = rgb(color or self.P["hair"]); ln.line.width = Pt(0.75); ln.name = name
        return ln

    def picture(self, s, path, x, y, w, h, name="Photo"):
        im = Image.open(path); iw, ih = im.size
        pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h)); pic.name = name
        box, img = w / h, iw / ih
        if img > box:
            c = (1 - box / img) / 2; pic.crop_left = c; pic.crop_right = c
        else:
            c = (1 - img / box) / 2; pic.crop_top = c; pic.crop_bottom = c
        return pic

    def place_photo(self, s, fp, x, y, w, h, role, layout, name="Photo"):
        pic = self.picture(s, fp, x, y, w, h, name=name)
        self.image_qa.append(IMG.record(fp, role, self.slide_no, w, h, layout, self.base))
        self.used_photos.add(os.path.abspath(fp))
        return pic

    def gradient(self, s, x, y, w, h, a0=0, a1=70000, ang=5400000, name="Legibility gradient"):
        r = self.rect(s, x, y, w, h, fill="000000", name=name)
        spPr = r._element.spPr
        for c in list(spPr):
            if c.tag in (qn("a:solidFill"), qn("a:noFill"), qn("a:gradFill")):
                spPr.remove(c)
        g = etree.Element(qn("a:gradFill"), rotWithShape="1")
        gs = etree.SubElement(g, qn("a:gsLst"))
        for pos, al in ((0, a0), (100000, a1)):
            e = etree.SubElement(gs, qn("a:gs"), pos=str(pos))
            c = etree.SubElement(e, qn("a:srgbClr"), val="000000"); etree.SubElement(c, qn("a:alpha"), val=str(al))
        etree.SubElement(g, qn("a:lin"), ang=str(ang), scaled="0")
        spPr.insert(1, g)
        return r

    def frame(self, s, eyebrow, title, source=None, title_w=None):
        if s.shapes.title is not None:
            s.shapes.title.text = title
            tf = s.shapes.title.text_frame; tf.word_wrap = True
            tw_ = (title_w or 12.13) - 0.2
            tsz = next((z for z in (28, 26, 24, 22) if self.fit.lines(title, z, tw_) * z * 1.18 <= 0.85 * 72 + 2), 22)
            for p in tf.paragraphs:
                for r in p.runs:
                    r.font.name = self.hf; r.font.size = Pt(tsz); r.font.color.rgb = rgb(self.P["ink"])
            self.fit.check(self.slide_no, "Title", [(title, tsz, False, 0)], tw_, 0.85)
        self.text(s, 0.6, 0.42, 9.5, 0.32, [{"t": eyebrow.upper(), "size": 10.5, "color": self.P["accent"], "bold": True, "caps_spacing": 150}], name="Eyebrow")
        logo = self.brand.get("logo")
        if logo and self.mode == "BRAND REFERENCE":
            lp = os.path.join(self.base, logo)
            if os.path.exists(lp):
                im = Image.open(lp); ar = im.size[0] / im.size[1]
                h = 0.34; w = min(h * ar, 1.6); h = w / ar
                pic = s.shapes.add_picture(lp, Inches(12.73 - w), Inches(0.36), Inches(w), Inches(h)); pic.name = "Logo"
        if source:
            self.text(s, 0.6, 6.45, 12.13, 0.48, [{"t": source, "size": 10, "color": self.P["muted"]}], name="Source note")

    def table(self, s, x, y, col_w, rows, header, align=None, size=12, row_h=0.4, name="Table",
              bold_rows=(), accent_rows=(), muted_cols=(), hdr_size=10, row_heights=None):
        nrows, ncols = len(rows) + 1, len(header)
        rh = list(row_heights) if row_heights else [row_h] * len(rows)
        shp = s.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(sum(col_w)), Inches(max(row_h * 0.85, 0.34) + sum(rh)))
        shp.name = name
        tbl = shp.table
        tblPr = tbl._tbl.tblPr
        tblPr.set("firstRow", "0"); tblPr.set("bandRow", "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        for j, w in enumerate(col_w):
            tbl.columns[j].width = Inches(w)
        align = align or ["l"] + ["r"] * (ncols - 1)
        for i in range(nrows):
            tbl.rows[i].height = Inches(rh[i - 1] if i else max(row_h * 0.85, 0.34))
            for j in range(ncols):
                cell = tbl.cell(i, j)
                txt = header[j] if i == 0 else rows[i - 1][j]
                cell.text = ""
                tf = cell.text_frame; tf.word_wrap = True
                p = tf.paragraphs[0]
                r = p.add_run(); r.text = str(txt)
                f = r.font; f.name = self.bf
                if i == 0:
                    f.size = Pt(hdr_size); f.bold = True; f.color.rgb = rgb(self.P["muted"])
                else:
                    f.size = Pt(size)
                    f.bold = (i - 1) in bold_rows or (i - 1) in accent_rows
                    f.color.rgb = rgb(self.P["accent"] if (i - 1) in accent_rows else (self.P["muted"] if j in muted_cols else self.P["ink"]))
                p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[align[j]]
                cell.margin_left = Inches(0.06 if j else 0.02); cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.BOTTOM if i == 0 else MSO_ANCHOR.MIDDLE
                tcPr = cell._tc.get_or_add_tcPr()
                for c in list(tcPr):
                    tcPr.remove(c)
                for side in ("lnL", "lnR", "lnT", "lnB"):
                    ln = etree.SubElement(tcPr, qn(f"a:{side}"))
                    if side == "lnB":
                        ln.set("w", "9525" if i == 0 else "6350")
                        sf = etree.SubElement(ln, qn("a:solidFill"))
                        etree.SubElement(sf, qn("a:srgbClr"), val=self.P["hair_dark"] if i == 0 else self.P["hair"])
                    else:
                        ln.set("w", "0"); etree.SubElement(ln, qn("a:noFill"))
                etree.SubElement(tcPr, qn("a:noFill"))
                if i > 0:
                    self.fit.check(self.slide_no, f"{name} r{i}c{j}", [(str(txt), size, False, 0)], col_w[j] - 0.12, rh[i - 1] + 0.12)
        return shp

    # ---------------- charts
    def chart_base(self, ch, legend=False, size=11):
        ch.font.size = Pt(size); ch.font.name = self.bf; ch.font.color.rgb = rgb(self.P["muted"])
        ch.has_legend = legend
        if legend:
            ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(size)
        cs = ch._chartSpace
        spPr = cs.find(qn("c:spPr"))
        if spPr is None:
            spPr = etree.SubElement(cs, qn("c:spPr"))
            txPr = cs.find(qn("c:txPr"))
            if txPr is not None:
                cs.remove(spPr); txPr.addprevious(spPr)
        for c in list(spPr):
            spPr.remove(c)
        etree.SubElement(spPr, qn("a:noFill"))
        ln = etree.SubElement(spPr, qn("a:ln")); etree.SubElement(ln, qn("a:noFill"))

    def axis_quiet(self, ax, visible=True, gridlines=False, fmt=None):
        ax.has_major_gridlines = gridlines
        if gridlines:
            ax.major_gridlines.format.line.color.rgb = rgb(self.P["hair"]); ax.major_gridlines.format.line.width = Pt(0.5)
        ax.format.line.color.rgb = rgb(self.P["hair"])
        ax.visible = visible
        if fmt:
            ax.tick_labels.number_format = fmt; ax.tick_labels.number_format_is_linked = False
        from pptx.enum.chart import XL_TICK_MARK
        ax.major_tick_mark = XL_TICK_MARK.NONE; ax.minor_tick_mark = XL_TICK_MARK.NONE

    def add_chart(self, s, kind, x, y, w, h, cats, series, name, keys, scale=1.0):
        cd = CategoryChartData()
        cd.categories = cats
        for nm, vals in series:
            cd.add_series(nm, vals)
        gf = s.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        gf.name = name
        gf.chart.has_title = False
        for si, ks in enumerate(keys):
            self.chart_log.append({"slide": self.slide_no, "chart": name, "series": si, "keys": [(k, scale) for k in ks]})
        return gf.chart

    # ---------------- V1.2.1 chart label policy (see bov_charts.py)
    def plan_hbar(self, w, h, cats, label_texts, cat_pt=11, label_pt=11, axis_labels=False):
        return C.bar_geometry(w, h, cats, cat_pt, label_texts, label_pt, self.bf, axis_labels=axis_labels)

    def apply_hbar(self, ch, name, w, h, g, values, label_pt=11):
        """Horizontal bars with OUTSIDE_END labels: reserve label room inside the plot."""
        plan = C.LabelPlan(self.slide_no, name, "bar-outside")
        C.set_manual_layout(ch, g["x"] / w, g["y"] / h, g["w"] / w, g["h"] / h)
        room = g["w"] - g["label_w"] - 0.04
        if room <= g["w"] * 0.35:
            plan.note(f"label column {g['label_w']:.2f} in leaves too little bar length ({room:.2f} in)", "FAIL")
        self._signed_axis(ch, plan, list(values), g["w"], g["label_w"] + 0.04)
        n = len(values)
        if g["h"] / max(n, 1) < g["row_need"]:
            plan.note(f"rows {g['h']/n:.2f} in tall < {g['row_need']:.2f} in needed for category labels", "WARN")
        if not g["cats_fit"]:
            plan.note("a category label could not be wrapped to fit its column even at 9 pt / 3 lines", "FAIL")
        ch.category_axis.tick_labels.font.size = Pt(g["cat_pt"])
        plan.note(f"plot {g['w']:.2f} x {g['h']:.2f} in; category column {g['x']:.2f} in; label room {g['label_w']:.2f} in; axis {ch.value_axis.minimum_scale:,.0f} to {ch.value_axis.maximum_scale:,.0f}")
        self._label_font(ch, label_pt)
        self.chart_qa.append(plan.d)

    def apply_columns(self, ch, name, w, h, cats, series_vals, label_texts, cat_pt=11, label_pt=11, legend=False,
                      gap=80, overlap=0, labeled_points=None, allow_drop=False):
        """Vertical clustered columns with OUTSIDE_END labels."""
        plan = C.LabelPlan(self.slide_no, name, "column-outside")
        n, ns = len(cats), len(series_vals)
        lines = max(str(c).count("\n") + 1 for c in cats)
        top = 0.06 + (C.text_h(cat_pt) + 0.1 if legend else 0)
        bottom = C.text_h(cat_pt, lines) + 0.1
        pw, ph = w - 0.12, h - top - bottom
        C.set_manual_layout(ch, 0.06 / w, top / h, pw / w, ph / h)
        slot = pw / n
        group = slot / (1 + gap / 100)
        bar = group / ns
        spacing = bar * (1 - overlap / 100) if ns > 1 else slot
        if any(C.text_w(c, cat_pt, self.bf) > slot * 0.98 for c in cats):
            plan.note("category labels wider than their slot", "WARN")
        pt = label_pt
        lw = lambda p: max((C.text_w(t, p, self.bf) for t in label_texts), default=0)
        while pt > C.MIN_LABEL_PT and lw(pt) > spacing - 0.04 and labeled_points is None:
            pt -= 0.5
        has_labels = True
        if labeled_points is None and lw(pt) > spacing - 0.04:
            if allow_drop:
                ch.plots[0].has_data_labels = False; has_labels = False
                plan.note(f"labels ({lw(pt):.2f} in) wider than bar spacing ({spacing:.2f} in) even at {pt} pt; removed - values are in the adjacent table", "WARN")
            else:
                plan.note(f"labels ({lw(pt):.2f} in) wider than bar spacing ({spacing:.2f} in)", "FAIL")
        lh = C.text_h(pt) + 0.08
        self._signed_axis(ch, plan, [v for vs in series_vals for v in vs], ph, lh)
        if has_labels and labeled_points is None:
            self._label_font(ch, pt)
        plan.note(f"plot {pw:.2f} x {ph:.2f} in; bar {bar:.2f} in; label {lw(pt):.2f} in @ {pt} pt; axis {ch.value_axis.minimum_scale:,.0f} to {ch.value_axis.maximum_scale:,.0f}")
        self.chart_qa.append(plan.d)
        return pt

    def _signed_axis(self, ch, plan, values, plot_len, label_len):
        """V1.2.2: sign-aware value axis. Zero stays inside the range; negative bars keep outside-label room
        below/left of their ends; a visible zero baseline and low-position category labels when negatives exist."""
        lo, hi = C.value_axis_range(values, plot_len, label_len)
        ch.value_axis.minimum_scale = lo
        ch.value_axis.maximum_scale = hi
        bad = C.out_of_range(values, lo, hi)
        if bad:
            plan.note(f"values {bad} fall outside axis {lo:,.0f} to {hi:,.0f}", "FAIL")
        if C.has_negative(values):
            ca = ch.category_axis
            ca.format.line.color.rgb = rgb(self.P["muted"]); ca.format.line.width = Pt(1)
            ca.visible = True
            ax = ca._element
            tlp = ax.find(qn("c:tickLblPos"))
            if tlp is None:
                tlp = etree.SubElement(ax, qn("c:tickLblPos"))
                # schema order: tickLblPos follows majorTickMark/minorTickMark
                anchor = ax.find(qn("c:minorTickMark")) if ax.find(qn("c:minorTickMark")) is not None else ax.find(qn("c:majorTickMark"))
                if anchor is not None:
                    anchor.addnext(tlp)
            tlp.set("val", "low")
            for ser in ch.plots[0].series:
                ser.invert_if_negative = False
            plan.note(f"negative values present: axis {lo:,.0f} to {hi:,.0f} with zero baseline drawn; category labels at the low edge")

    def _axis_tick(self, v, hi):
        if hi >= 1e9:
            return f"${v/1e9:,.1f}B"
        if hi >= 1e6:
            return f"${v/1e6:,.1f}M"
        if hi >= 1e4:
            return f"${v/1e3:,.0f}K"
        return f"${v:,.0f}"

    def _fit_size(self, text, width_in, sizes, bold=True):
        """Largest size at which `text` stays on one line within width_in (measured, with margin)."""
        for sz in sizes:
            if C.text_w(text, sz, self.hf, bold) <= width_in:
                return sz
        return sizes[-1]

    def _label_font(self, ch, pt):
        plot = ch.plots[0]
        if plot.has_data_labels:
            dl = plot.data_labels
            dl.font.size = Pt(pt); dl.font.color.rgb = rgb(self.P["ink"]); dl.font.name = self.bf
            dl.position = XL_LABEL_POSITION.OUTSIDE_END

    # ================================================================ SLIDES
    def s_cover(self):
        a, p = self.a, self.a["property"]
        if self.mode == "TRUE TEMPLATE":
            return self._cover_template()
        pick = IMG.pick_cover(a, self.base)
        cover = pick["photo"] if pick else None
        self.cover_pick = pick
        s = self.new_slide(self.L_blank)
        date_txt = self.V("src.prepared_date", "month_year") if a.get("prepared_date") else ""
        firm = self.brand.get("firm_name") if self.mode != "DEFAULT" else None
        fic = "Fictional test case — not a real property, offering or appraisal." if a.get("fictional") else ""
        if pick and not pick["full_bleed"]:
            return self._cover_framed(pick, date_txt, firm, fic)
        if cover and os.path.exists(os.path.join(self.base, cover["path"])):
            self.place_photo(s, pick["path"], 0, 0, 13.333, 7.5, "cover", "full-bleed cover", name="Cover photo")
            self.gradient(s, 0, 2.6, 13.333, 4.9, 0, 74000)
            self.gradient(s, 0, 0, 13.333, 1.5, 38000, 0, name="Top legibility gradient")
            W, M_ = "FFFFFF", "E6E6E6"
            self.text(s, 0.75, 3.75, 10.5, 0.36, [{"t": self.eyebrow_cover, "size": 12, "color": M_, "bold": True, "caps_spacing": 200}], name="Cover eyebrow")
            self.text(s, 0.75, 4.15, 11.0, 1.05, [{"t": p["name"], "size": next((z for z in (42, 36, 30, 26) if self.fit.lines(p["name"], z, 10.9, True) * z * 1.18 <= 1.05 * 72), 26), "color": W, "bold": True, "font": self.hf}], name="Cover title")
            self.text(s, 0.75, 5.2, 11.0, 0.42, [{"t": p.get("address", ""), "size": 17, "color": W}], name="Cover address")
            line = " · ".join(x for x in (("Prepared by " + firm) if firm else None, date_txt) if x)
            self.text(s, 0.75, 5.68, 11.0, 0.36, [{"t": line, "size": 13, "color": M_}], name="Cover prepared")
            if fic:
                self.text(s, 0.75, 6.05, 8.0, 0.32, [{"t": fic, "size": 10.5, "color": M_}], name="Cover fictional note")
            if cover.get("synthetic"):
                self.text(s, 7.9, 6.95, 5.0, 0.36, [{"t": cover.get("caption") or "Illustrative image — not the subject property", "size": 9.5, "color": M_, "align": "r"}], name="Photo label")
            tag_fill = None
        else:
            self.text(s, 0.75, 2.9, 11, 0.36, [{"t": self.eyebrow_cover, "size": 12, "color": self.P["accent"], "bold": True, "caps_spacing": 200}], name="Cover eyebrow")
            self.text(s, 0.75, 3.3, 11.5, 1.2, [{"t": p["name"], "size": next((z for z in (44, 38, 32, 28) if self.fit.lines(p["name"], z, 11.4, True) * z * 1.18 <= 1.2 * 72), 28), "color": self.P["ink"], "bold": True, "font": self.hf}], name="Cover title")
            self.text(s, 0.75, 4.5, 11, 0.42, [{"t": p.get("address", ""), "size": 17, "color": self.P["body"]}], name="Cover address")
            line = " · ".join(x for x in (("Prepared by " + firm) if firm else None, date_txt) if x)
            self.text(s, 0.75, 4.98, 11, 0.36, [{"t": line, "size": 13, "color": self.P["muted"]}], name="Cover prepared")
            if fic:
                self.text(s, 0.75, 5.4, 9, 0.32, [{"t": fic, "size": 10.5, "color": self.P["muted"]}], name="Cover fictional note")
            W = None
        # draft tag (top right)
        tag = self.text(s, 9.3, 0.45, 3.45, 0.36, [{"t": "DRAFT — BROKER REVIEW REQUIRED", "size": 10, "bold": True, "align": "c",
                                                     "color": "FFFFFF" if W else self.P["accent"], "caps_spacing": 80}], name="Draft tag", anchor="middle")
        tag.line.color.rgb = rgb("FFFFFF" if W else self.P["accent"]); tag.line.width = Pt(0.75)
        logo = self.brand.get("logo")
        if logo and self.mode != "DEFAULT" and os.path.exists(os.path.join(self.base, logo)):
            lp = os.path.join(self.base, logo); im = Image.open(lp); ar = im.size[0] / im.size[1]
            w = 2.2; h = w / ar
            if W:
                self.rect(s, 0.6, 0.4, w + 0.24, h + 0.16, fill="FFFFFF", name="Logo plate", shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.12
            pic = s.shapes.add_picture(lp, Inches(0.72), Inches(0.48), Inches(w), Inches(h)); pic.name = "Logo"

    def _cover_framed(self, pick, date_txt, firm, fic):
        """Resolution-aware cover: photo sized to stay sharp, title set on white."""
        p, P, s = self.a["property"], self.P, self.prs.slides[-1]
        cover = pick["photo"]
        w, h, _ = IMG.fit_box(pick["size"], 6.0, 5.2)
        x, y = 12.73 - w, max(1.35, (7.5 - h) / 2 + 0.15)
        self.place_photo(s, pick["path"], x, y, w, h, "cover", "framed cover (source too small for full-bleed)", name="Cover photo")
        if cover.get("synthetic") or cover.get("caption"):
            cw_ = w
            ch_ = 0.06 + self.fit.lines(cover.get("caption") or "", 10, cw_ - 0.1) * 10 * 1.2 / 72
            self.text(s, 12.73 - cw_, y + h + 0.06, cw_, ch_, [{"t": cover.get("caption") or "", "size": 10, "color": P["muted"], "align": "r"}], name="Photo label")
        tw = x - 0.75 - 0.35
        self.text(s, 0.75, 2.35, tw, 0.36, [{"t": self.eyebrow_cover, "size": 11, "color": P["accent"], "bold": True, "caps_spacing": 160}], name="Cover eyebrow")
        tsize = next((z for z in (40, 36, 32, 28, 24) if self.fit.lines(p["name"], z, tw - 0.1, True) * z * 1.15 <= 1.5 * 72), 24)
        self.text(s, 0.75, 2.8, tw, 1.55, [{"t": p["name"], "size": tsize, "color": P["ink"], "bold": True, "font": self.hf, "line": 0.95}], name="Cover title", anchor="bottom")
        self.text(s, 0.75, 4.45, tw, 0.7, [{"t": p.get("address", ""), "size": 15, "color": P["body"]}], name="Cover address")
        line = " · ".join(x_ for x_ in (("Prepared by " + firm) if firm else None, date_txt) if x_)
        self.text(s, 0.75, 5.2, tw, 0.36, [{"t": line, "size": 13, "color": P["muted"]}], name="Cover prepared")
        if fic:
            self.text(s, 0.75, 5.6, tw, 0.55, [{"t": fic, "size": 10.5, "color": P["muted"]}], name="Cover fictional note")
        tag = self.text(s, 9.3, 0.45, 3.45, 0.36, [{"t": "DRAFT — BROKER REVIEW REQUIRED", "size": 10, "bold": True, "align": "c",
                                                     "color": P["accent"], "caps_spacing": 80}], name="Draft tag", anchor="middle")
        tag.line.color.rgb = rgb(P["accent"]); tag.line.width = Pt(0.75)
        logo = self.brand.get("logo")
        if logo and self.mode != "DEFAULT" and os.path.exists(os.path.join(self.base, logo)):
            lp = os.path.join(self.base, logo); im = Image.open(lp); ar = im.size[0] / im.size[1]
            lw = 2.2; lh = lw / ar
            pic = s.shapes.add_picture(lp, Inches(0.72), Inches(0.48), Inches(lw), Inches(lh)); pic.name = "Logo"

    def _cover_template(self):
        a, p = self.a, self.a["property"]
        s = self.new_slide(self.L_cover)
        date_txt = self.V("src.prepared_date", "month_year") if a.get("prepared_date") else ""
        for ph in s.placeholders:
            t = str(ph.placeholder_format.type)
            if "SUBTITLE" in t:
                ph.text = " · ".join(x for x in (p.get("address", ""), "Broker opinion of value — preliminary", date_txt) if x)
            elif "TITLE" in t:
                ph.text = p["name"]
            elif "PICTURE" in t:
                cover = next((x for x in (a.get("deck") or {}).get("photos", []) if x.get("role") == "cover"), None)
                if cover and os.path.exists(os.path.join(self.base, cover["path"])):
                    ph.insert_picture(os.path.join(self.base, cover["path"]))
        for ph in list(s.placeholders):
            if ph.has_text_frame and not ph.text_frame.text.strip():
                ph._element.getparent().remove(ph._element)
        tag = self.text(s, 9.3, 0.45, 3.45, 0.36, [{"t": "DRAFT — BROKER REVIEW REQUIRED", "size": 10, "bold": True, "align": "c",
                                                     "color": self.P["accent"], "caps_spacing": 80}], name="Draft tag", anchor="middle")
        tag.line.color.rgb = rgb(self.P["accent"]); tag.line.width = Pt(0.75)
        if a.get("fictional"):
            self.text(s, 0.75, 6.75, 9, 0.32, [{"t": "Fictional test case — not a real property, offering or appraisal.", "size": 10.5, "color": self.P["muted"]}], name="Cover fictional note")

    def s_exec(self):
        a = self.a; P = self.P
        s = self.new_slide()
        caps = a["assumptions"].get("cap_rates", [])
        base_i = next((i for i, c in enumerate(caps) if c.get("base")), (len(caps) // 2) if caps else None)
        g = a["assumptions"].get("guidance")
        title = "Preliminary value perspective"
        if g and base_i is not None and self.has(f"val.adj.{base_i}"):
            bv = self.raw(f"val.adj.{base_i}")
            if self.raw("g.low") <= bv <= self.raw("g.high"):
                title = "Preliminary guidance brackets the base-case income value"
        n = self.raw("comps.count") if self.has("comps.count") else 0
        self.frame(s, "Value perspective", title,
                   "Sources: workbook VALUATION, NOI_BRIDGE and SALES_COMPS sheets. Values rounded for display; exact figures in the workbook.")
        y = 1.95
        if g:
            self.text(s, 0.6, y, 6.9, 0.36, [{"t": g.get("label", "Preliminary pricing guidance"), "size": 14, "color": P["muted"]}], name="Guidance label")
            big = f"{self.V('g.low','usd_m2')} – {self.V('g.high','usd_m2')}"
            self.text(s, 0.6, y + 0.38, 6.9, 1.0, [{"t": big, "size": self._fit_size(big, 6.7, (50, 44, 38, 32, 28)), "bold": True, "color": P["accent"], "font": self.hf}], name="Guidance figure")
            lines = []
            if self.unit:
                lines.append(f"{self.V('g.low.per_unit','usd0')} – {self.V('g.high.per_unit','usd0')} per unit · "
                             f"{self.V('g.low.per_sf','usd2')} – {self.V('g.high.per_sf','usd2')} per SF")
            else:
                lines.append(f"{self.V('g.low.per_sf','usd2')} – {self.V('g.high.per_sf','usd2')} per SF")
            if self.has("g.low.cap_adj"):
                lines.append(f"{self.V('g.high.cap_adj','pct2')} – {self.V('g.low.cap_adj','pct2')} implied cap rate on adjusted NOI")
            dsz = min(self._fit_size(l, 6.7, (16, 14.5, 13, 12), False) for l in lines)
            self.text(s, 0.6, y + 1.5, 6.9, 0.8, [{"t": l, "size": dsz, "color": P["body"], "after": 4} for l in lines], name="Guidance detail")
        elif caps and self.has("val.adj.0"):
            self.text(s, 0.6, y, 6.9, 0.36, [{"t": "Income scenario range — not a pricing opinion", "size": 14, "color": P["muted"]}], name="Guidance label")
            big = f"{self.V(f'val.adj.{len(caps)-1}','usd_m1')} – {self.V('val.adj.0','usd_m1')}"
            self.text(s, 0.6, y + 0.38, 6.9, 1.0, [{"t": big, "size": self._fit_size(big, 6.7, (50, 44, 38, 32, 28)), "bold": True, "color": P["accent"], "font": self.hf}], name="Scenario figure")
        else:
            self.text(s, 0.6, y, 6.9, 1.4, [{"t": "No cap rate or pricing guidance approved", "size": 26, "bold": True, "color": P["ink"], "font": self.hf},
                                             {"t": "Income valuation is not stated. Broker input required.", "size": 15, "color": P["body"]}], name="No valuation")
        basis = []
        if caps:
            rates = sorted(range(len(caps)), key=lambda i: caps[i]["rate"])
            basis.append(f"Direct capitalization of adjusted T-12 NOI at broker-approved cap-rate scenarios of "
                         f"{self.V(f'cap.{rates[0]}.rate','pct2')} – {self.V(f'cap.{rates[-1]}.rate','pct2')}")
        if n:
            basis[-1:] = [(basis[-1] + ", cross-checked against " if basis else "Indicated by ") +
                          f"{NUM_WORDS.get(int(n), self.V('comps.count','int')).lower()} supplied closed sale{'s' if n != 1 else ''}."]
        elif basis:
            basis[-1] += ". No supplied sales comparables."
        cb = a["assumptions"].get("cap_rate_basis")
        if cb:
            basis.append(cb)
        if self.limited:
            why = [i["message"].split(".")[0] for i in M.validate(a)[1] if i["code"] in ("no_comps", "no_valid_comps", "no_cap")]
            basis.insert(0, "PRELIMINARY / LIMITED: " + "; ".join(why) + ". Not a supported opinion of market value.")
        self.text(s, 0.6, 4.55, 6.7, 1.75, [{"t": b, "size": 13.5, "color": P["body"] if not b.startswith("PRELIMINARY /") else P["ink"], "bold": b.startswith("PRELIMINARY /"), "after": 6} for b in basis], name="Valuation basis")
        # right column stats
        stats = []
        if self.has("noi.adjusted"):
            sub = f"Reported {self.V('noi.reported','usd0')}"
            if abs(self.raw("adj.total")) > 0.5:
                sub += f" {'+' if self.raw('adj.total') >= 0 else '−'} {self.V('adj.total','usd0').lstrip(chr(8722))} {('approved adjustment' + ('s' if len(a['assumptions'].get('noi_adjustments', [])) > 1 else '')) if a['assumptions'].get('noi_adjustments') else 'reserves'}"
            stats.append(("Adjusted NOI", self.V("noi.adjusted", "usd0"), sub))
        if base_i is not None and self.has(f"val.adj.{base_i}"):
            stats.append(("Base-case income value", self.V(f"val.adj.{base_i}", "usd0"), f"at {self.V(f'cap.{base_i}.rate','pct2')} on adjusted NOI"))
        key = "ppu" if self.unit else "psf"
        if self.has(f"comps.{key}.median"):
            unit_lbl = "unit" if self.unit else "SF"
            stats.append((f"Comparable median per {unit_lbl}", self.V(f"comps.{key}.median", "usd0" if self.unit else "usd2"),
                          f"{self.V(f'comps.{key}.min','usd0' if self.unit else 'usd2')} – {self.V(f'comps.{key}.max','usd0' if self.unit else 'usd2')} across {self.V(f'comps.{key}.count','int')} sales"))
        yy = 1.95
        for i, (lab, val, sub) in enumerate(stats):
            if i:
                self.hair(s, 8.25, yy - 0.12, 4.48)
            self.text(s, 8.25, yy, 4.48, 0.3, [{"t": lab.upper(), "size": 10.5, "bold": True, "color": P["muted"], "caps_spacing": 100}], name=f"Stat {i+1} label")
            self.text(s, 8.25, yy + 0.3, 4.48, 0.62, [{"t": val, "size": self._fit_size(val, 4.3, (30, 26, 22), False), "color": P["ink"], "font": self.hf}], name=f"Stat {i+1} value")
            nsz = next((z for z in (12, 11, 10) if self.fit.lines(sub, z, 4.4) <= 1), 10)
            self.text(s, 8.25, yy + 0.95, 4.48, 0.36 if self.fit.lines(sub, nsz, 4.4) <= 1 else 0.5, [{"t": sub, "size": nsz, "color": P["muted"]}], name=f"Stat {i+1} note")
            yy += 1.5

    def s_property(self):
        a, p, P = self.a, self.a["property"], self.P
        s = self.new_slide()
        cands = IMG.candidates(a, self.base, ("exterior", "cover"))
        # prefer an exterior not already on the cover, if it holds up at this size; else reuse the sharpest
        best = None
        for ph_, fp_, size_ in sorted(cands, key=lambda t: -t[2][0]):
            w_, h_, ppi_ = IMG.fit_box(size_, 5.33, 3.95)
            fresh = os.path.abspath(fp_) not in self.used_photos
            score = (ppi_ >= IMG.ACCEPTABLE and fresh, ppi_)
            if best is None or score > best[0]:
                best = (score, ph_, fp_, w_, h_)
        ph = best[1] if best else None
        has_photo = bool(best)
        title = self.T(a["deck"]["headline"]) if (a.get("deck") or {}).get("headline") else p["name"]
        self.frame(s, "Property overview", title, f"Sources: {p.get('source','property overview')}; {(a.get('rent_roll') or {}).get('source','')}".rstrip("; "),
                   title_w=12.13)
        facts = [("Address", p.get("address")), ("Property type", p.get("asset_description") or p.get("asset_class"))]
        if self.unit and self.has("p.units"):
            facts.append(("Units", self.V("p.units", "int")))
        if self.has("p.sf"):
            facts.append(("Rentable area", self.V("p.sf", "int") + " SF"))
        rr = a.get("rent_roll") or {}
        if self.unit and rr.get("rows"):
            mix = []
            i = 0
            while self.has(f"rr.type.{i}.count"):
                ty = list(dict.fromkeys(r.get("type") for r in rr["rows"]))[i]
                mix.append(f"{self.V(f'rr.type.{i}.count','int')} × {ty}")
                i += 1
            facts.append(("Unit mix", " · ".join(mix)))
        yb = " / ".join(x for x in (p.get("year_built"), p.get("renovated")) if x)
        if yb:
            facts.append(("Year built / renovated", yb))
        site = " · ".join(x for x in (p.get("site"), p.get("parking")) if x)
        if site:
            facts.append(("Site / parking", site))
        if self.has("rr.occ_units"):
            if self.unit:
                facts.append(("Occupancy", f"{self.V('rr.occ_units','pct1')} ({self.V('rr.occupied','int')} of {self.V('rr.units','int')} units) at {self.V('src.rr.as_of','date_short')}"))
            else:
                facts.append(("Occupancy", f"{self.V('rr.occ_sf_pct','pct1')} of SF leased at {self.V('src.rr.as_of','date_short')}"))
        facts = facts[:8]
        fw = 6.4 if has_photo else 12.13
        y = 1.95
        rh = min(0.56, 4.4 / max(len(facts), 1))
        for i, (lab, val) in enumerate(facts):
            self.text(s, 0.6, y, 2.1, rh, [{"t": lab, "size": 12, "color": P["muted"]}], name=f"Fact label {i+1}", anchor="middle")
            self.text(s, 2.7, y, fw - 2.1, rh, [{"t": str(val), "size": 14.5, "color": P["ink"]}], name=f"Fact value {i+1}", anchor="middle")
            self.hair(s, 0.6, y + rh, fw)
            y += rh
        if has_photo:
            _, _, fp, w_, h_ = best
            self.place_photo(s, fp, 12.73 - w_, 1.95, w_, h_, ph.get("role"), "property overview panel", name="Property photo")
            if ph.get("synthetic") or ph.get("caption"):
                self.text(s, 12.73 - w_, 1.95 + h_ + 0.05, w_, 0.5, [{"t": ph.get("caption") or "", "size": 10, "color": P["muted"]}], name="Photo caption")

    def s_positioning(self):
        a, P = self.a, self.P
        pts = (a.get("deck") or {}).get("positioning_points") or []
        if not pts:
            return
        s = self.new_slide()
        self.frame(s, "Positioning", "What the supplied evidence supports",
                   "Points restate supplied documents and workbook figures only; no market, demand or neighborhood claims are made.")
        photos = [x for x in (a.get("deck") or {}).get("photos", []) if x.get("role") in ("interior", "amenity")
                  and os.path.exists(os.path.join(self.base, x["path"]))][:2]
        w = 6.6 if photos else 11.5
        self.text(s, 0.6, 1.95, w, 3.9, [{"t": self.T(t), "size": 16, "color": P["body"], "bullet": True, "after": 10} for t in pts], name="Positioning points")
        if not a["property"].get("location_context"):
            self.text(s, 0.6, 5.9, w, 0.5, [{"t": [("Location context not supplied. ", {"bold": True, "color": P["ink"]}),
                                                   ("Submarket, access and amenities require broker input.", {})], "size": 12.5, "color": P["muted"]}], name="Location note")
        yy = 1.95
        for i, ph in enumerate(photos):
            fp = os.path.join(self.base, ph["path"])
            pw_, ph_h, _ = IMG.fit_box(IMG.px(fp), 4.98, 1.8 if len(photos) > 1 else 3.9)
            self.place_photo(s, fp, 12.73 - pw_, yy, pw_, ph_h, ph.get("role"), "positioning panel", name=f"Photo {i+1}")
            cap_h = 0.28 if self.fit.lines(ph.get("caption", ""), 10, 4.9) <= 1 else 0.48
            self.text(s, 7.75, yy + ph_h + 0.03, 4.98, cap_h, [{"t": ph.get("caption", ""), "size": 10, "color": P["muted"], "align": "r"}], name=f"Photo {i+1} caption")
            yy += ph_h + cap_h + 0.14

    def s_rentroll(self):
        a, P = self.a, self.P
        rr = a.get("rent_roll") or {}
        if not rr.get("rows"):
            return
        s = self.new_slide()
        conflict = any("renew" in (e.get("issue", "").lower()) and "unresolved" in e.get("status", "").lower() for e in a.get("exceptions", []))
        if self.unit:
            title = f"{self.V('rr.occupied','int')} of {self.V('rr.units','int')} units occupied; {self.V('rr.exp.within6','int')} leases expire within six months"
        else:
            title = f"{self.V('rr.occ_sf_pct','pct1')} leased with a {self.V('rr.walt_years','dec1')}-year weighted average remaining term"
        src = f"Source: {rr.get('source','rent roll')}, as of {self.V('src.rr.as_of','date_long')}. Run-rate snapshot, not T-12 collections."
        if rr.get("market_rent_label"):
            src += f" *Market rent: {rr['market_rent_label']}; not used in valuation."
        self.frame(s, "Rent roll and occupancy" if self.unit else "Tenancy and rollover", title, src)
        if self.unit:
            self.text(s, 0.6, 1.95, 3.0, 0.9, [{"t": self.V("rr.occ_units", "pct1"), "size": 44, "bold": True, "color": P["accent"], "font": self.hf}], name="Occupancy figure")
            self.text(s, 3.65, 2.08, 3.6, 0.7, [{"t": f"physical occupancy, {self.V('rr.occupied','int')} of {self.V('rr.units','int')} units", "size": 13, "color": P["body"]},
                                                {"t": f"Avg contract rent {self.V('rr.avg_rent','usd0')}/mo · {self.V('rr.avg_rent_psf_month','usd2')}/SF", "size": 13, "color": P["body"]}], name="Occupancy detail")
            types = list(dict.fromkeys(r.get("type") for r in rr["rows"]))
            hdr = ["Unit type", "Units", "Avg SF", "Avg rent"] + (["Market*"] if self.has("rr.type.0.avg_market") else [])
            rows = []
            for i, ty in enumerate(types[:6]):
                row = [ty, self.V(f"rr.type.{i}.count", "int"), self.V(f"rr.type.{i}.avg_sf", "int"), self.V(f"rr.type.{i}.avg_rent", "usd0")]
                if len(hdr) == 5:
                    row.append(self.V(f"rr.type.{i}.avg_market", "usd0") if self.has(f"rr.type.{i}.avg_market") else "—")
                rows.append(row)
            cw = [2.0, 0.9, 1.0, 1.25] + ([1.25] if len(hdr) == 5 else [])
            self.table(s, 0.6, 3.25, cw, rows, hdr, size=13, row_h=0.46, name="Unit mix table", muted_cols=(4,))
            notes = []
            if self.has("rr.ltl_pct"):
                notes.append(f"Contract rents sit {self.V('rr.ltl_pct','pct1')} below the stated market rents*; shown for information only.")
            self.text(s, 0.6, 4.95, 6.4, 1.2, [{"t": t, "size": 12.5, "color": P["body"], "after": 4} for t in notes], name="Rent note")
            cats = [self.label(c) for c in ("0-3 mo", "4-6 mo", "7-12 mo", ">12 mo")]
            ks = ["rr.exp.0_3", "rr.exp.4_6", "rr.exp.7_12", "rr.exp.gt12"]
            ch = self.add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 7.5, 2.25, 5.23, 3.0, cats, [("Leases", [self.raw(k) for k in ks])],
                                "Lease expiration chart", [ks])
            for k in ks:
                self.V(k, "int")
            self._style_columns(ch, [P["accent"]] * 4, "0", label=True)
            self.apply_columns(ch, "Lease expiration chart", 5.23, 3.0, cats, [[self.raw(k) for k in ks]],
                               [FMT["int"](self.raw(k)) for k in ks])
            self.text(s, 7.5, 1.95, 5.23, 0.3, [{"t": "Occupied leases by months to expiration", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")
            note = f"First expirations: {self.V('rr.exp.first_count','int')} leases on {self.V('src.rr.first_expiry','date_long')}."
            if conflict:
                note += " Renewal status requires confirmation."
            self.text(s, 7.5, 5.35, 5.23, 0.7, [{"t": note, "size": 12, "color": P["body"]}], name="Rollover note")
        else:
            self.text(s, 0.6, 1.95, 3.0, 0.9, [{"t": self.V("rr.occ_sf_pct", "pct1"), "size": 44, "bold": True, "color": P["accent"], "font": self.hf}], name="Occupancy figure")
            self.text(s, 3.65, 2.05, 3.7, 0.8, [{"t": f"of {self.V('rr.sf','int')} SF leased", "size": 13, "color": P["body"]},
                                                {"t": f"In-place rent {self.V('rr.avg_rent_psf_year','usd2')}/SF/yr · largest lease {self.V('rr.top_share','pct1')} of rent", "size": 13, "color": P["body"]}], name="Occupancy detail")
            rows = []
            for ri, r in enumerate(rr["rows"][:7]):
                occ = str(r.get("status", "")).lower().startswith("occ")
                rows.append([r.get("id"), f"{r.get('sf',0):,.0f}", r.get("lease_type") or ("Not stated" if occ else "—"),
                             M.d(r["lease_end"]).strftime("%b %Y") if r.get("lease_end") else ("Vacant" if not occ else "MTM / n/a"),
                             self.V(f"rr.row.{ri}.psf_yr", "usd2") if occ and self.has(f"rr.row.{ri}.psf_yr") else "—"])
            self.table(s, 0.6, 3.15, [1.5, 1.1, 1.45, 1.2, 1.25], rows, ["Suite", "SF", "Lease basis", "Expires", "Rent $/SF/yr"],
                       size=12.5, row_h=0.42, name="Tenancy table")
            asof = M.d(rr["as_of"])
            cats = [self.label(str(asof.year + k)) for k in range(6)]
            ks = [f"rr.expyr.{k}.sf" for k in range(6)]
            ch = self.add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 7.5, 2.25, 5.23, 3.0, cats, [("SF expiring", [self.raw(k) for k in ks])],
                                "SF expiration chart", [ks])
            for k in ks:
                self.V(k, "int")
            self._style_columns(ch, [P["accent"]] * 6, "#,##0", label=True)
            self.apply_columns(ch, "SF expiration chart", 5.23, 3.0, cats, [[self.raw(k) for k in ks]],
                               [FMT["int"](self.raw(k)) for k in ks])
            self.text(s, 7.5, 1.95, 5.23, 0.3, [{"t": "Occupied SF by lease expiration year", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")
            self.text(s, 7.5, 5.35, 5.23, 0.8, [{"t": "Lease basis is shown as supplied; NNN is not assumed. Suite IDs used instead of tenant names.", "size": 12, "color": P["body"]}], name="Lease note")

    def _style_columns(self, ch, colors, fmt, label=True, gap=80, size=11, bar=False):
        self.chart_base(ch)
        plot = ch.plots[0]; plot.gap_width = gap
        for si, ser in enumerate(plot.series):
            ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(colors[si] if si < len(colors) else colors[-1])
            ser.format.line.fill.background()
            ser.invert_if_negative = False
        if label:
            plot.has_data_labels = True
            dl = plot.data_labels; dl.number_format = fmt; dl.number_format_is_linked = False
            dl.font.size = Pt(size); dl.font.color.rgb = rgb(self.P["ink"])
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        self.axis_quiet(ch.value_axis, visible=False)
        self.axis_quiet(ch.category_axis, visible=True)
        ch.category_axis.tick_labels.font.size = Pt(size)

    def s_financials(self):
        a, P, t = self.a, self.P, self.a["t12"]
        s = self.new_slide()
        per = "Per unit" if self.unit else "Per SF"
        psfx = ".per_unit" if self.unit else ".per_sf"
        pf = "usd0" if self.unit else "usd2"
        period = f"{self.V('src.t12.period_start','mon_year')} – {self.V('src.t12.period_end','mon_year')}"
        self.frame(s, f"Financial performance · {t.get('basis','T-12 actual')}",
                   f"Reported T-12 NOI of {self.V('noi.reported','usd0')} on {self.V('t12.egi','usd0')} of revenue",
                   f"Source: {t.get('source','T-12')} ({period}, reported before adjustments). Ties to the statement's own totals. "
                   f"Excludes debt service, income taxes, depreciation and reserves. Line-item detail in the workbook.")
        go, _ = M.groups(t["revenue"])
        rows, bold, acc = [], [], []
        for i, gname in enumerate(go):
            rows.append([gname, self.V(f"t12.rev.grp.{i}", "usd0"), "", self.V(f"t12.rev.grp.{i}.pct_egi", "pct1")])
        rows.append(["Effective gross income", self.V("t12.egi", "usd0"), self.V("t12.egi" + psfx, pf), "100.0%"]); bold.append(len(rows) - 1)
        self.label("100.0%")
        rows.append(["Operating expenses", self.V("t12.opex", "usd0"), self.V("t12.opex" + psfx, pf), self.V("t12.opex_ratio", "pct1")])
        rows.append(["Net operating income", self.V("noi.reported", "usd0"), self.V("noi.reported" + psfx, pf), ""]); acc.append(len(rows) - 1)
        self.table(s, 0.6, 1.95, [3.0, 1.45, 1.1, 1.05], rows, ["T-12 category", "Amount", per, "% of EGI"], size=13, row_h=0.47,
                   name="T-12 summary table", bold_rows=bold, accent_rows=acc)
        eo, et = M.groups(t["expenses"])
        idx = sorted(range(len(eo)), key=lambda i: -et[eo[i]])[:8]
        idx = list(reversed(idx))
        ks = [f"t12.exp.grp.{i}" for i in idx]
        ev = [self.raw(k) for k in ks]
        g = self.plan_hbar(5.18, 3.85, [eo[i] for i in idx], [FMT["usd0"](v) for v in ev])
        ch = self.add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, 7.55, 2.3, 5.18, 3.85, g["cats"],
                            [("Operating expenses", ev)], "Expense chart", [ks])
        for k in ks:
            self.V(k, "usd0")
        self._style_columns(ch, [P["accent"]], '$#,##0', label=True, gap=55, size=11)
        self.apply_hbar(ch, "Expense chart", 5.18, 3.85, g, ev)
        self.text(s, 7.55, 1.95, 5.18, 0.32, [{"t": f"Where operating expenses go · {self.V('t12.opex_ratio','pct1')} of EGI", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")

    def s_bridge(self):
        a, P = self.a, self.P
        adjs = a["assumptions"].get("noi_adjustments", [])
        if not adjs and abs(self.raw("adj.reserves")) < 0.5:
            return
        s = self.new_slide()
        n = len(adjs)
        word = NUM_WORDS.get(n, str(n)).lower()
        res = abs(self.raw("adj.reserves")) > 0.5
        if n and res:
            what = f"{word} approved adjustment{'s' if n != 1 else ''} and reserves"
        elif n:
            what = f"{word} approved adjustment{'s' if n != 1 else ''}"
        else:
            what = "the approved reserve deduction"
        self.frame(s, "NOI adjustment", f"Adjusted NOI of {self.V('noi.adjusted','usd0')} after {what}",
                   "Reported NOI + approved positive adjustments − approved negative adjustments = adjusted NOI. Source figures are not overwritten (workbook NOI_BRIDGE, ASSUMPTIONS).")
        items = [("Reported T-12 NOI", self.V("noi.reported", "usd0"), P["ink"])]
        for i, adj in enumerate(adjs):
            sign = "+" if adj["amount"] >= 0 else "−"
            items.append((adj["label"], f"{sign} {self.V(f'adj.{i}','usd0').lstrip(chr(8722))}", P["ink"]))
        if abs(self.raw("adj.reserves")) > 0.5:
            items.append(("Replacement reserves", f"− {self.V('adj.reserves','usd0').lstrip(chr(8722))}", P["ink"]))
        items.append(("Adjusted NOI", self.V("noi.adjusted", "usd0"), P["accent"]))
        cw = 12.13 / len(items)
        for i, (lab, val, col) in enumerate(items):
            x = 0.6 + i * cw
            self.text(s, x, 1.95, cw - 0.25, 0.62, [{"t": lab.upper() if len(lab) < 30 else lab, "size": 10.5, "bold": True, "color": P["muted"], "caps_spacing": 60 if len(lab) < 30 else 0}], name=f"Bridge label {i+1}", anchor="bottom")
            self.text(s, x, 2.6, cw - 0.25, 0.72, [{"t": val, "size": 32, "color": col, "bold": i == len(items) - 1, "font": self.hf}], name=f"Bridge value {i+1}")
        self.hair(s, 0.6, 3.5, 12.13)
        y = 3.72
        paras = []
        for i, adj in enumerate(adjs):
            paras.append({"t": [(adj["label"] + ". ", {"bold": True, "color": P["ink"]}), (adj.get("basis", ""), {})], "size": 13, "color": P["body"], "after": 4})
            if self.has(f"adj.{i}.month_ex"):
                ev = adj["evidence"]; mlab = month_label(a["t12"]["months"][ev["month_index"]])
                self.label(mlab)
                nm = len(a["t12"]["months"]) - 1
                self.label(f"other {nm} months")
                paras.append({"t": f"{ev['line']} in {mlab} totaled {self.V(f'adj.{i}.month_total','usd0')}; excluding this item, {self.V(f'adj.{i}.month_ex','usd0')} "
                                   f"vs. a {self.V(f'adj.{i}.other_avg','usd0')} average for the other {nm} months.", "size": 13, "color": P["body"], "after": 4})
        paras.append({"t": "Buyers may not credit normalization adjustments; the bridge keeps reported and adjusted NOI side by side.", "size": 13, "color": P["muted"]})
        self.text(s, 0.6, y, 6.4, 2.7, paras, name="Adjustment basis")
        nm = len(a["t12"].get("months", []))
        if nm and self.has("t12.month.0.noi"):
            ks = [f"t12.month.{m}.noi" for m in range(nm)]
            hi = next((adj["evidence"]["month_index"] for adj in adjs if adj.get("evidence")), None)
            mcats = [self.label(month_label(m, short=True)) for m in a["t12"]["months"]]
            ch = self.add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 7.4, 4.0, 5.33, 2.35, mcats,
                                [("Monthly NOI", [self.raw(k) for k in ks])], "Monthly NOI chart", [ks])
            self._style_columns(ch, [P["accent_soft"]], '$#,##0', label=False, gap=45, size=9)
            for m in a["t12"]["months"]:
                self.label(m)
            mv = [self.raw(k) for k in ks]
            self.apply_columns(ch, "Monthly NOI chart", 5.33, 2.35, mcats, [mv],
                               [FMT["usd0"](mv[hi])] if hi is not None else [], cat_pt=9, label_pt=10, gap=45,
                               labeled_points=[hi] if hi is not None else [])
            annotate = False
            if hi is not None:
                # does an above-bar label clear the neighbouring bars?
                pw_, ph_ = 5.33 - 0.12, 2.35 - 0.06 - (C.text_h(9) + 0.1)
                lo_, M_ = ch.value_axis.minimum_scale, ch.value_axis.maximum_scale
                yv = lambda v: (v - lo_) / (M_ - lo_) * ph_          # inches above the plot bottom
                slot_ = pw_ / len(mv); bar_ = slot_ / 1.45
                lw_ = C.text_w(FMT["usd0"](mv[hi]), 10, self.bf); lh_ = C.text_h(10)
                if mv[hi] >= 0:
                    lab0 = yv(mv[hi]) + 0.03; lab1 = lab0 + lh_
                else:                                                  # OUTSIDE_END of a negative bar is below it
                    lab1 = yv(mv[hi]) - 0.03; lab0 = lab1 - lh_
                if lab0 < -0.02 or lab1 > ph_ + 0.02:
                    annotate = True
                for j in range(len(mv)):
                    if j == hi:
                        continue
                    cj0 = slot_ * (j + 0.5) - bar_ / 2; cj1 = cj0 + bar_
                    l0 = slot_ * (hi + 0.5) - lw_ / 2; l1 = l0 + lw_
                    b0, b1 = sorted((yv(0), yv(mv[j])))
                    if l0 < cj1 and cj0 < l1 and lab0 < b1 and b0 < lab1:
                        annotate = True
                    if l0 < -0.02 or l1 > pw_ + 0.02:
                        annotate = True
                if annotate:
                    self.chart_qa[-1]["decisions"].append("highlight label would overlap neighbouring bars; value moved to the chart heading")
            if hi is not None and not annotate:
                pt = ch.plots[0].series[0].points[hi]
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(P["accent"])
                dl = pt.data_label; dl.has_text_frame = True
                dl.text_frame.text = self.V(f"t12.month.{hi}.noi", "usd0")
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
                dl.text_frame.paragraphs[0].runs[0].font.size = Pt(10)
                dl.text_frame.paragraphs[0].runs[0].font.color.rgb = rgb(P["ink"])
                if hi in (0, len(mv) - 1):
                    self.chart_qa[-1]["decisions"].append("highlighted label at plot edge - checked against half-slot room")
            head = [{"t": f"Monthly reported NOI, {self.label(month_label(a['t12']['months'][0]))} – {self.label(month_label(a['t12']['months'][-1]))}", "size": 11.5, "bold": True, "color": P["ink"]}]
            if hi is not None and annotate:
                head.append({"t": f"Highlighted: {self.label(month_label(a['t12']['months'][hi]))}, {self.V(f't12.month.{hi}.noi', 'usd0')}", "size": 10.5, "color": P["accent"]})
            self.text(s, 7.4, 3.56 if len(head) > 1 else 3.7, 5.33, 0.44 if len(head) > 1 else 0.3, head, name="Chart title")

    def s_comps(self):
        a, P = self.a, self.P
        comps = a.get("comps", [])
        if not comps:
            s = self.new_slide()
            self.frame(s, "Comparable sales", "No sales comparables were supplied",
                       "The Skill does not source or invent comparable sales.")
            self.text(s, 0.6, 2.0, 11, 1.6, [{"t": "Market support requires broker-verified closed sales with dates, prices and building size. "
                                                    "This draft is PRELIMINARY / LIMITED until they are supplied.", "size": 18, "color": P["body"]}], name="No comps")
            return
        inc = [(i, c) for i, c in enumerate(comps) if M.comp_include_flag(c)]
        excl = [(i, c) for i, c in enumerate(comps) if not M.comp_include_flag(c)]
        key = "ppu" if self.unit else "psf"
        n = self.raw("comps.count")
        rng_parts = (self.raw(f"comps.{key}.min"), self.raw(f"comps.{key}.max")) if self.has(f"comps.{key}.min") else None
        hdr = ["Comparable", "Sale date", "Price"] + (["Units"] if self.unit else []) + ["SF"] + (["$ / unit"] if self.unit else []) + ["$ / SF", "Cap rate†"]
        cw = [2.75, 1.45, 1.55] + ([0.75] if self.unit else []) + [0.95] + ([1.35] if self.unit else []) + [1.35, 1.5]
        scale = 12.13 / sum(cw); cw = [w * scale for w in cw]
        g = a["assumptions"].get("guidance")
        # ---- slide 1 (first page) is created now so V() audit rows carry the right slide number
        s = self.new_slide()
        self.frame(s, "Comparable sales", f"{NUM_WORDS.get(int(n), str(n))} supplied closed sale{'s' if n != 1 else ''}" +
                   (f", {self.V(f'comps.{key}.min','usd0' if self.unit else 'usd2')} – {self.V(f'comps.{key}.max','usd0' if self.unit else 'usd2')} per {'unit' if self.unit else 'SF'}" if rng_parts else ""), None)
        def comp_row(i, c):
            r = [c.get("name") or c.get("id"), M.d(c["sale_date"]).strftime("%b %-d, %Y"), self.V(f"comp.{i}.price", "usd0")]
            if self.unit:
                r.append(f"{c.get('units'):,}" if c.get("units") else "—")
            r.append(f"{c.get('sf'):,}" if c.get("sf") else "—")
            if self.unit:
                r.append(self.V(f"comp.{i}.ppu", "usd0") if self.has(f"comp.{i}.ppu") else "—")
            r.append(self.V(f"comp.{i}.psf", "usd2") if self.has(f"comp.{i}.psf") else "—")
            r.append(self.V(f"comp.{i}.cap", "pct2") if self.has(f"comp.{i}.cap") else "n/a")
            return r
        dense = len(inc) > 6
        tsz, base_h, line_h = (11.5, 0.40, 0.19) if dense else (12.5, 0.47, 0.22)
        def height(r):
            lines = C.wrap_lines(str(r[0]), tsz, self.bf, cw[0] - 0.16, 9)[0].count("\n") + 1
            return base_h + line_h * (lines - 1)
        crow = [comp_row(i, c) for i, c in inc]
        tail = []
        med = ["Median", "", ""] + ([""] if self.unit else []) + [""]
        if self.unit:
            med.append(self.V("comps.ppu.median", "usd0") if self.has("comps.ppu.median") else "")
        med.append(self.V("comps.psf.median", "usd2") if self.has("comps.psf.median") else "")
        med.append(self.V("comps.cap.median", "pct2") if self.has("comps.cap.median") else "")
        tail.append(("bold", med))
        if g:
            sub = ["Subject — guidance", self.V("src.valuation_date", "date_short"), f"{self.V('g.low','usd_m2')} – {self.V('g.high','usd_m2')}"]
            if self.unit:
                sub.append(self.V("p.units", "int"))
            sub.append(self.V("p.sf", "int"))
            if self.unit:
                sub.append(f"{self.V('g.low.per_unit','usd_k')} – {self.V('g.high.per_unit','usd_k')}")
            sub.append(f"{self.V('g.low.per_sf','usd0')} – {self.V('g.high.per_sf','usd0')}")
            sub.append(f"{self.V('g.high.cap_adj','pct2')} – {self.V('g.low.cap_adj','pct2')}*" if self.has("g.low.cap_adj") else "")
            tail.append(("acc", sub))
        notes = ["†Comp cap rate = supplied sale NOI ÷ sale price. "
                 + ("NOI basis is unverified, so cap rates are reference only and are not used to set value. " if any(not c.get("noi_basis_verified") for _, c in inc if c.get("noi")) else "")
                 + ("*Implied on adjusted NOI. " if g else "")]
        for i, c in excl:
            why = {"listing": "listing / asking price, not a closed sale", "unknown": "transaction status unclear"}.get(M.comp_status(c),
                  "missing sale date or price" if not (c.get("sale_date") and c.get("price")) else "excluded by broker")
            notes.append(f"Excluded: {c.get('name') or c.get('id')} — {why}.")
        notes.append(f"Source: {', '.join(sorted(set(c.get('source','').split(' row')[0] for c in comps)))}. Broker-supplied; no comparables were sourced independently.")
        notes_h = sum(self.fit.lines(t, 11, 12.05) for t in notes) * 11 * 1.25 / 72 + 0.12
        HDR, TOP, BOTTOM = 0.40, 1.95, 6.38
        tail_h = sum(height(r) for _, r in tail)
        hs = [height(r) for r in crow]
        def fits(chunk_h, last):
            extra = (tail_h + 0.25 + notes_h) if last else 0.4
            return TOP + HDR + chunk_h + extra <= BOTTOM
        pages = None
        for k in range(1, len(crow) + 2):
            size = -(-len(crow) // k) if crow else 0
            chunks = [list(range(j, min(j + size, len(crow)))) for j in range(0, len(crow), size)] if crow else [[]]
            while len(chunks) < k:
                chunks.append([])
            if all(fits(sum(hs[i] for i in ch), ci == len(chunks) - 1) for ci, ch in enumerate(chunks)):
                pages = [[crow[i] for i in ch] for ch in chunks]
                break
        if pages is None:
            pages = [[r] for r in crow] + [[]]
        for pi, page in enumerate(pages):
            if pi:
                s = self.new_slide()
                self.frame(s, "Comparable sales", "Comparable sales (continued)", None)
            last = pi == len(pages) - 1
            rows = list(page); hts = [height(r) for r in rows]; bold, acc = [], []
            if last:
                for kind, r in tail:
                    rows.append(r); hts.append(height(r))
                    (bold if kind == "bold" else acc).append(len(rows) - 1)
            self.table(s, 0.6, TOP, cw, rows, hdr, size=tsz, row_h=base_h, name="Comp table", bold_rows=bold, accent_rows=acc,
                       hdr_size=10.5, row_heights=hts)
            if last:
                self.text(s, 0.6, TOP + HDR + sum(hts) + 0.25, 12.13, notes_h, [{"t": t, "size": 11, "color": P["muted"], "after": 3} for t in notes], name="Comp notes")
            elif len(pages) > 1:
                self.text(s, 0.6, BOTTOM - 0.3, 12.13, 0.3, [{"t": "Continued on the next slide; median and notes follow the last comparable.", "size": 10.5, "color": P["muted"]}], name="Continued note")

    def s_comp_context(self):
        a, P = self.a, self.P
        obs = (a.get("deck") or {}).get("comp_observations") or []
        key = "ppu" if self.unit else "psf"
        inc = [(i, c) for i, c in enumerate(a.get("comps", [])) if M.comp_include_flag(c) and self.has(f"comp.{i}.{key}")]
        if not inc:
            return
        s = self.new_slide()
        self.frame(s, "Comparable context", "What the supplied sales suggest, and what they cannot establish",
                   "Source: workbook SALES_COMPS. Broker-supplied transactions; comparability notes come from the supplied files only.")
        cats = [c.get("name") or c.get("id") for _, c in inc]
        ks = [f"comp.{i}.{key}" for i, _ in inc]
        vals = [self.raw(k) for k in ks]
        g = a["assumptions"].get("guidance")
        if g and self.has(f"g.low.per_{'unit' if self.unit else 'sf'}"):
            cats += ["Subject — guidance low", "Subject — guidance high"]
            gk = [f"g.low.per_{'unit' if self.unit else 'sf'}", f"g.high.per_{'unit' if self.unit else 'sf'}"]
            ks += gk; vals += [self.raw(k) for k in gk]
        cats, ks, vals = cats[::-1], ks[::-1], vals[::-1]
        for k in ks:
            self.V(k, "usd0" if self.unit else "usd2")
        lfmt = "usd0" if self.unit else "usd2"
        g2 = self.plan_hbar(6.6, 3.9, cats, [FMT[lfmt](v) for v in vals])
        ch = self.add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, 0.6, 2.3, 6.6, 3.9, g2["cats"], [(f"Price per {'unit' if self.unit else 'SF'}", vals)], "Comp price chart", [ks])
        self._style_columns(ch, [P["accent_soft"]], '$#,##0' if self.unit else '$#,##0.00', label=True, gap=45)
        self.apply_hbar(ch, "Comp price chart", 6.6, 3.9, g2, vals)
        ser = ch.plots[0].series[0]
        for j, c in enumerate(cats):
            if str(c).startswith("Subject"):
                pt = ser.points[j]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(P["accent"])
        self.text(s, 0.6, 1.95, 6.6, 0.32, [{"t": f"Sale price per {'unit' if self.unit else 'SF'} (axis starts at zero)", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")
        self.text(s, 7.7, 1.95, 5.03, 4.4, [{"t": self.T(t), "size": 14.5, "color": P["body"], "bullet": True, "after": 9} for t in obs], name="Comp observations")

    def s_income(self):
        a, P = self.a, self.P
        caps = a["assumptions"].get("cap_rates", [])
        if not caps or not self.has("val.adj.0"):
            return
        s = self.new_slide()
        order = sorted(range(len(caps)), key=lambda i: caps[i]["rate"])
        lo, hi = order[-1], order[0]
        base_i = next((i for i, c in enumerate(caps) if c.get("base")), None)
        self.frame(s, "Income approach · direct capitalization",
                   f"Income approach indicates {self.V(f'val.adj.{lo}','usd_m2')} – {self.V(f'val.adj.{hi}','usd_m2')} on adjusted NOI",
                   f"Value = NOI ÷ cap rate (workbook VALUATION, formula-driven). {a['assumptions'].get('cap_rate_basis','')}")
        cats = [self.V(f"cap.{i}.rate", "pct2") for i in order]
        k_rep = [f"val.rep.{i}" for i in order]; k_adj = [f"val.adj.{i}" for i in order]
        ch = self.add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 2.3, 6.7, 3.95, cats,
                            [(f"Reported NOI", [self.raw(k) for k in k_rep]), (f"Adjusted NOI", [self.raw(k) for k in k_adj])],
                            "Valuation chart", [k_rep, k_adj])
        for k in k_rep + k_adj:
            self.V(k, "usd_m2")
        self._style_columns(ch, [P["accent_soft"], P["accent"]], '$#,##0.00,,"M"', label=True, gap=50, size=11)
        ch.plots[0].overlap = -8
        ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(11)
        rv, av = [self.raw(k) for k in k_rep], [self.raw(k) for k in k_adj]
        self.apply_columns(ch, "Valuation chart", 6.7, 3.95, cats, [rv, av], [FMT["usd_m2"](v) for v in rv + av],
                           legend=True, gap=50, overlap=-8, allow_drop=True)
        self.text(s, 0.6, 1.95, 6.7, 0.32, [{"t": "Indicated value by cap rate (axis starts at zero)", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")
        rows = []
        for i in order:
            r = [self.V(f"cap.{i}.rate", "pct2") + ("  base" if i == base_i else ""), self.V(f"val.adj.{i}", "usd0")]
            r.append(self.V(f"val.adj.{i}.per_unit", "usd0") if self.unit else self.V(f"val.adj.{i}.per_sf", "usd2"))
            r.append(self.V(f"val.rep.{i}", "usd0"))
            rows.append(r)
        acc = [order.index(base_i)] if base_i is not None else []
        self.table(s, 7.7, 1.95, [1.2, 1.45, 1.1, 1.28], rows, ["Cap rate", "Adjusted NOI", "Per unit" if self.unit else "Per SF", "Reported NOI"],
                   size=12.5, row_h=0.46, name="Scenario table", accent_rows=acc, muted_cols=(3,))
        notes = []
        if len(order) > 1 and self.has("val.adj.step.0"):
            steps = [f"val.adj.step.{i}" for i in range(len(caps) - 1)]
            sv = [self.raw(k) for k in steps]
            if len(steps) > 1:
                notes.append(f"Each {self.V('cap.step_bp.0','bp')} step moves adjusted value by {self.V(steps[sv.index(min(sv))],'usd_m2')} – {self.V(steps[sv.index(max(sv))],'usd_m2')}.")
            else:
                notes.append(f"A {self.V('cap.step_bp.0','bp')} step moves adjusted value by {self.V(steps[0],'usd_m2')}.")
        if base_i is not None and abs(self.raw("adj.total")) > 0.5:
            verb = "add" if self.raw(f"val.addback.{base_i}") >= 0 else "reduce value by"
            notes.append(f"Adjustments {verb} {self.V(f'val.addback.{base_i}','usd_m2').lstrip(chr(8722))} at the {self.V(f'cap.{base_i}.rate','pct2')} base case.")
        self.text(s, 7.7, 2.05 + 0.46 * (len(rows) + 1) + 0.2, 5.03, 1.8, [{"t": t, "size": 13, "color": P["body"], "after": 6, "bullet": True} for t in notes], name="Scenario notes")

    def s_pricing(self):
        a, P = self.a, self.P
        caps = a["assumptions"].get("cap_rates", [])
        g = a["assumptions"].get("guidance")
        pc = (a.get("deck") or {}).get("pricing_considerations") or []
        if not (caps or g or pc):
            return
        s = self.new_slide()
        self.frame(s, "Pricing considerations", "How the guidance compares with each value indication" if g else "How the value indications compare",
                   "Source: workbook VALUATION. Bars are native, editable chart data; labels show low – high.")
        bars = []
        if caps and self.has("val.adj.0"):
            order = sorted(range(len(caps)), key=lambda i: caps[i]["rate"])
            bars.append(("Income — adjusted NOI", f"val.adj.{order[-1]}", f"val.adj.{order[0]}"))
            bars.append(("Income — reported NOI", f"val.rep.{order[-1]}", f"val.rep.{order[0]}"))
        if self.has("ci.ppu.min"):
            bars.append(("Comp $/unit × subject units", "ci.ppu.min", "ci.ppu.max"))
        if self.has("ci.psf.min"):
            bars.append(("Comp $/SF × subject SF", "ci.psf.min", "ci.psf.max"))
        if g:
            bars.append(("Preliminary guidance", "g.low", "g.high"))
        if bars:
            bars = bars[::-1]
            lows = [self.raw(b[1]) for b in bars]; highs = [self.raw(b[2]) for b in bars]
            span = max(highs) - min(lows)
            step = C.nice_step(span * 1.25 if span > 0 else max(highs) * 0.1, 4)
            lo_axis = max(0.0, math.floor(min(lows) / step) * step)
            hi_axis = math.ceil(max(highs) / step) * step
            if hi_axis - max(highs) < step * 0.05:
                hi_axis += step
            lf = "usd_m2" if max(highs) >= 1e6 else "usd_k"
            texts = [f"{FMT[lf](self.raw(b[1]))} – {FMT[lf](self.raw(b[2]))}" for b in bars]
            CW, CH, CX, CY = 7.0, 3.6, 0.6, 2.3
            lab_pt = 10.5
            g = self.plan_hbar(CW, CH, [b[0] for b in bars], [], axis_labels=True)
            span_axis = hi_axis - lo_axis
            need = [C.text_w(t, lab_pt, self.bf) + 2 * 0.06 for t in texts]
            barw = [(h - l) / span_axis * g["w"] for h, l in zip(highs, lows)]
            fill_rng = P["accent_soft"]
            hl = P["highlight"]
            fills = [hl if b[1] == "g.low" else fill_rng for b in bars]
            inside = all(n_ <= w_ for n_, w_ in zip(need, barw))
            plan = C.LabelPlan(self.slide_no, "Football field chart", "range-inside" if inside else "range-value-column")
            col_w = 0.0
            if not inside:
                col_w = max(max(C.text_w(t, lab_pt, self.bf), self.fit.width(t, lab_pt) / 72 * 1.05) for t in texts) + 0.25
                CW2 = CW - col_w
                g = self.plan_hbar(CW2, CH, [b[0] for b in bars], [], axis_labels=True)
                plan.note("range labels do not all fit inside their bars (narrowest needs "
                          f"{max(n_ - w_ for n_, w_ in zip(need, barw)):.2f} in more); labels moved to a value column")
            else:
                CW2 = CW
                plan.note("all range labels fit inside their bars with padding")
            ch = self.add_chart(s, XL_CHART_TYPE.BAR_STACKED, CX, CY, CW2, CH, g["cats"],
                                [("Low", lows), ("Range", [h - l for h, l in zip(highs, lows)])], "Football field chart",
                                [[b[1] for b in bars], [None] * len(bars)])
            self.chart_base(ch)
            plot = ch.plots[0]; plot.gap_width = 70; plot.overlap = 100
            base, rng = plot.series[0], plot.series[1]
            base.format.fill.background(); base.format.line.fill.background()
            rng.format.fill.solid(); rng.format.fill.fore_color.rgb = rgb(fill_rng); rng.format.line.fill.background()
            for j, b in enumerate(bars):
                pt = rng.points[j]
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(fills[j])
                lab = f"{self.V(b[1], lf)} – {self.V(b[2], lf)}"
                if inside:
                    dl = pt.data_label; dl.has_text_frame = True
                    dl.text_frame.text = lab
                    dl.position = XL_LABEL_POSITION.CENTER
                    col = "FFFFFF" if C_contrast(fills[j], "FFFFFF") >= C_contrast(fills[j], P["ink"]) else P["ink"]
                    if C_contrast(fills[j], col) < 4.5:
                        plan.note(f"label contrast {C_contrast(fills[j], col):.1f}:1 on {b[0]}", "WARN")
                    run = dl.text_frame.paragraphs[0].runs[0]; run.font.size = Pt(lab_pt); run.font.color.rgb = rgb(col)
            g["y"] = 0.06
            C.set_manual_layout(ch, g["x"] / CW2, g["y"] / CH, g["w"] / CW2, g["h"] / CH)
            va = ch.value_axis; va.minimum_scale = lo_axis; va.maximum_scale = hi_axis; va.major_unit = step
            self.axis_quiet(va, visible=True, gridlines=True, fmt=C.money_axis_fmt(hi_axis))
            va.tick_labels.font.size = Pt(10)
            self.axis_quiet(ch.category_axis, visible=True); ch.category_axis.tick_labels.font.size = Pt(g["cat_pt"])
            for v_ in [lo_axis + k * step for k in range(int(round((hi_axis - lo_axis) / step)) + 1)]:
                self.label(self._axis_tick(v_, hi_axis))
            if not inside:
                n = len(bars)
                y0 = CY + g["y"]
                self.text(s, CX + CW2 + 0.05, 1.95, col_w, 0.32, [{"t": "Low – high", "size": 10, "bold": True, "color": P["muted"], "align": "l"}],
                          name="Range value header", check=False)
                for j, b in enumerate(bars):
                    yc = y0 + g["h"] * (1 - (j + 0.5) / n)
                    tb = self.text(s, CX + CW2 + 0.05, yc - 0.16, col_w, 0.32,
                                   [{"t": f"{self.V(b[1], lf)} – {self.V(b[2], lf)}", "size": lab_pt, "color": P["ink"],
                                     "bold": b[1] == "g.low"}], name=f"Range value {j+1}", anchor="middle")
                    self.value_columns.append({"slide": self.slide_no, "chart": "Football field chart", "row": j, "n": n,
                                               "shape": tb.name, "y_center": yc})
            plan.note(f"axis {lo_axis:,.0f} – {hi_axis:,.0f} step {step:,.0f} (does not start at zero; disclosed)")
            self.chart_qa.append(plan.d)
            self.text(s, CX, 1.95, CW2, 0.32 if C.text_w("Value indications, low – high (axis does not start at zero)", 12, self.bf, True) < CW2 - 0.1 else 0.52, [{"t": "Value indications, low – high (axis does not start at zero)", "size": 12, "bold": True, "color": P["ink"]}], name="Chart title")
            if g and self.has("g.low.cap_adj"):
                self.text(s, 0.6, 5.95, 7.0, 0.5, [{"t": f"Guidance implies {self.V('g.high.cap_adj','pct2')} – {self.V('g.low.cap_adj','pct2')} on adjusted NOI; "
                                                         f"{self.V('g.high.cap_rep','pct2')} – {self.V('g.low.cap_rep','pct2')} on reported NOI.", "size": 12.5, "color": P["body"]}], name="Implied caps")
        self.text(s, 8.05, 1.95, 4.68, 4.4, [{"t": "What could move pricing", "size": 13, "bold": True, "color": P["ink"], "after": 6}] +
                  [{"t": self.T(t), "size": 13.5, "color": P["body"], "bullet": True, "after": 8} for t in pc], name="Pricing considerations")

    def s_notes(self):
        a, P = self.a, self.P
        s = self.new_slide()
        self.frame(s, "Notes and limitations", "Sources, qualifications and open items for broker review",
                   "Internal exception detail is in the companion review checklist and the workbook QA_EXCEPTIONS sheet.")
        srcs = [x.get("file", "") for x in a.get("sources", [])]
        quals = [self.T(q) for q in (a.get("deck") or {}).get("qualifications", [])] or [
            "Preliminary broker opinion of value draft — not an appraisal and not approved for distribution."]
        if not any("workbook" in q for q in quals):
            quals.append("Figures match the companion Excel workbook at generation time; later workbook edits do not update this deck.")
        opens = [e["client_facing"] for e in a.get("exceptions", []) if e.get("client_facing")]
        cols = [("Sources", srcs, 12.5), ("Basis and qualifications", quals, 13), ("Open items for broker review", opens, 13)]
        x = 0.6
        for i, (h, items, sz) in enumerate(cols):
            self.text(s, x, 1.95, 3.85, 4.4, [{"t": h, "size": 13, "bold": True, "color": P["ink"], "after": 8}] +
                      [{"t": t, "size": sz, "color": P["body"], "bullet": True, "after": 5} for t in items], name=f"Notes column {i+1}")
            x += 4.14

    # ================================================================ RUN
    def build(self, out_path):
        if self.lint_errors:
            raise ValueError("Narrative lint failed (numbers must be {{key|fmt}} tokens):\n  " + "\n  ".join(self.lint_errors))
        self.s_cover(); self.s_exec(); self.s_property(); self.s_positioning(); self.s_rentroll()
        self.s_financials(); self.s_bridge(); self.s_comps(); self.s_comp_context(); self.s_income(); self.s_pricing(); self.s_notes()
        cp = self.prs.core_properties
        firm = self.brand.get("firm_name") if self.mode != "DEFAULT" else None
        cp.title = f"{self.a['property']['name']} — Broker Opinion of Value (draft)"
        cp.subject = f"Preliminary BOV draft · deck mode {self.mode}"
        cp.keywords = f"BOV; draft; {self.mode}"
        cp.author = firm or "NOI BOV Builder"
        cp.comments = (f"Generated by NOI BOV Builder V1.2.2 in {self.mode} mode"
                       + (f" for {firm}" if firm else "") + ". Figures match the companion workbook at generation time.")
        self.prs.save(out_path)
        return out_path

    # allowed tokens for audit
    def allowed_tokens(self):
        from bov_verify import number_tokens
        allowed = {}
        def add(s, why):
            for t in number_tokens(str(s)):
                allowed.setdefault(t, why)
        for k, v in self.vals.items():
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                for f in NUM_FMTS:
                    add(FMT[f](v), f"workbook {k}")
            elif isinstance(v, (dt.date, dt.datetime)):
                for f in DATE_FMTS:
                    add(FMT[f](v), f"workbook {k}")
        prose = set(PROSE_FIELDS)
        def walk(o, path=""):
            if isinstance(o, dict):
                for k, v in o.items():
                    if k in prose or k in ("approval",):
                        continue
                    walk(v, path + "." + k)
            elif isinstance(o, list):
                for v in o:
                    walk(v, path)
            elif isinstance(o, (int, float)) and not isinstance(o, bool):
                add(f"{o:,}", "source field" + path); add(str(o), "source field" + path)
            elif isinstance(o, str):
                add(o, "source field" + path)
                try:
                    dd = dt.date.fromisoformat(o[:10]) if re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", o) else None
                except ValueError:
                    dd = None
                if dd:
                    for f in DATE_FMTS:
                        add(FMT[f](dd), "source date" + path)
        walk(self.a)
        for s_ in self.static | set(STATIC_LABELS):
            add(s_, "builder label")
        return allowed


def render(pptx_path, out_dir, dpi=60):
    """Render slides to PNGs + a contact sheet via LibreOffice + pdftoppm. Returns list of PNGs or []."""
    import bov_recalc
    exe = bov_recalc.soffice()
    if not exe or not shutil.which("pdftoppm"):
        return []
    os.makedirs(out_dir, exist_ok=True)
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path], capture_output=True, timeout=240)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
    if not os.path.exists(pdf):
        return []
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, os.path.join(out_dir, "slide")], capture_output=True, timeout=240)
    pngs = sorted(f for f in os.listdir(out_dir) if f.startswith("slide") and f.endswith(".png"))
    ims = [Image.open(os.path.join(out_dir, f)) for f in pngs]
    if ims:
        w, h = ims[0].size; cols = 3; rows_ = -(-len(ims) // cols)
        sheet = Image.new("RGB", (w * cols + 8 * (cols - 1), h * rows_ + 8 * (rows_ - 1)), (150, 150, 150))
        for i, im in enumerate(ims):
            sheet.paste(im, ((i % cols) * (w + 8), (i // cols) * (h + 8)))
        sheet.save(os.path.join(out_dir, "contact_sheet.png"))
    return [os.path.join(out_dir, f) for f in pngs]
