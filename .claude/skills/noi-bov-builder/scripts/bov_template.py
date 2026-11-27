"""TRUE TEMPLATE mode: build on the firm's own layouts, then fit geometry.

configure(): choose the firm's cover/content layouts and adopt its theme palette/fonts.
adapt():     after the deck is built on the 13.333 x 7.5 in design grid, scale every
             non-placeholder shape and font to the template's slide size and move
             the content zone below the firm's title placeholder.
Everything stays editable; the firm's masters, theme and layout decorations are kept.
"""
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.oxml.ns import qn
import bov_deck as D

DESIGN_W = 13.333 * 914400


def configure(deck, det):
    lay = {l.name: l for m in deck.prs.slide_masters for l in m.slide_layouts}
    deck.L_content = lay[det["content_layout"]]
    deck.L_cover = lay[det["cover_layout"]]
    deck.L_blank = lay.get("Blank") or deck.L_content
    c = det.get("theme_colors", {})
    if c.get("accent1"):
        acc = D.darken_until(c["accent1"])
        deck.P["accent"] = acc
        deck.P["accent_soft"] = D.mix(acc, "FFFFFF", 0.62)
    if c.get("accent2"):
        deck.P["highlight"] = c["accent2"]
    f = det.get("theme_fonts", {})
    deck.hf = f.get("heading") or deck.hf
    deck.bf = f.get("body") or deck.bf


def _scale_fonts(el, k):
    for tag in ("a:rPr", "a:defRPr", "a:endParaRPr"):
        for r in el.iter(qn(tag)):
            if r.get("sz"):
                r.set("sz", str(max(700, int(int(r.get("sz")) * k))))


def adapt(deck, path):
    prs = Presentation(path)
    k = prs.slide_width / DESIGN_W
    lay_title = None
    for sh in deck.L_content.placeholders:
        if "TITLE" in str(sh.placeholder_format.type):
            lay_title = (sh.top, sh.top + sh.height)
    for idx, s in enumerate(prs.slides):
        is_cover = idx == 0
        title_ph = s.shapes.title
        t_bottom = lay_title[1] if lay_title else int(1.63 * 914400 * k)
        t_top = lay_title[0] if lay_title else 0
        z0, z1 = 1.85 * 914400 * k, 6.95 * 914400 * k
        new_z0 = max(z0, t_bottom + 0.1 * 914400 * k)
        f = (z1 - new_z0) / (z1 - z0)
        for sh in list(s.shapes):
            if sh.is_placeholder:
                if sh.has_text_frame:
                    # keep the firm's placement, font and color; size to the design scale so long titles fit
                    t = str(sh.placeholder_format.type)
                    size = 28 if not is_cover else (20 if "SUBTITLE" in t else 40)
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(size * k)
                continue
            if sh.name == "Eyebrow" and t_top < int(0.8 * 914400 * k):
                sh._element.getparent().remove(sh._element)
                continue
            x, y, w, h = sh.left * k, sh.top * k, sh.width * k, sh.height * k
            if not is_cover and y >= z0 - 0.05 * 914400 and f < 0.999:
                y = new_z0 + (y - z0) * f
                h = h * f
            sh.left, sh.top, sh.width, sh.height = int(x), int(y), int(w), int(h)
            _scale_fonts(sh._element, k * min(1.0, f if not is_cover else 1.0) if f < 1 else k)
            if getattr(sh, "has_chart", False) and sh.has_chart:
                cs = sh.chart._chartSpace
                _scale_fonts(cs, k)
            if getattr(sh, "has_table", False) and sh.has_table:
                for col in sh.table.columns:
                    col.width = int(col.width * k)
                for row in sh.table.rows:
                    row.height = int(row.height * k * (f if f < 1 else 1))
    prs.save(path)
