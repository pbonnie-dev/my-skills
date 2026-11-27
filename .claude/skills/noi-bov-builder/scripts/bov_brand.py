"""Branding preflight: decide DEFAULT / BRAND REFERENCE / TRUE TEMPLATE.

A .pptx is NOT treated as a reusable template just because it has slides.
TRUE TEMPLATE requires: a 16:9 slide size, a content layout with a title
placeholder, a cover layout, and evidence the firm actually builds on its
layouts (it is a .potx, or most existing slides use placeholder layouts rather
than Blank) plus brand-specific master/layout design (pictures, custom names
or a non-default theme).
"""
import os, re, shutil, tempfile, zipfile
from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

NSA = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
DEFAULT_LAYOUT_NAMES = {"Title Slide", "Title and Content", "Section Header", "Two Content", "Comparison", "Title Only",
                        "Blank", "Content with Caption", "Picture with Caption", "Title and Vertical Text",
                        "Vertical Title and Text"}


def open_any(path):
    """Open .pptx or .potx (potx is converted to a temporary .pptx)."""
    if path.lower().endswith((".potx", ".potm")):
        tmp = tempfile.mkdtemp()
        out = os.path.join(tmp, "template_as_pptx.pptx")
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                                        b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
                zout.writestr(item, data)
        return Presentation(out), out
    return Presentation(path), path


def ph_types(layout):
    return [str(p.placeholder_format.type).split(" ")[0] for p in layout.placeholders]


def detect(path):
    prs, opened = open_any(path)
    reasons = []
    ratio = prs.slide_width / prs.slide_height
    is_potx = path.lower().endswith((".potx", ".potm"))
    layouts = [l for m in prs.slide_masters for l in m.slide_layouts]
    content = [l for l in layouts if any(t in ("TITLE",) for t in ph_types(l)) and not any(t == "CENTER_TITLE" for t in ph_types(l))]
    cover = [l for l in layouts if any(t == "CENTER_TITLE" for t in ph_types(l))]
    # prefer title-only content layout
    content.sort(key=lambda l: (0 if "title only" in l.name.lower() else 1, len(l.placeholders)))
    slides = list(prs.slides)
    on_ph = [s for s in slides if s.slide_layout.name != "Blank" and any(
        p.placeholder_format.type is not None for p in s.placeholders if p.has_text_frame and p.text_frame.text.strip())]
    on_blank = [s for s in slides if s.slide_layout.name == "Blank" or not s.placeholders]
    design_pics = sum(1 for m in prs.slide_masters for sh in m.shapes if sh.shape_type == 13) + \
                  sum(1 for l in layouts for sh in l.shapes if sh.shape_type == 13)
    custom_names = [l.name for l in layouts if l.name not in DEFAULT_LAYOUT_NAMES]
    th = etree.fromstring(prs.slide_masters[0].part.part_related_by(RT.THEME).blob)
    theme_name = th.get("name", "")
    colors = {}
    for k in ("dk1", "dk2", "accent1", "accent2", "accent3", "accent4"):
        el = th.find(f".//a:clrScheme/a:{k}", NSA)
        if el is not None and len(el):
            c = el[0]
            colors[k] = c.get("val") or c.get("lastClr")
    fonts = {"heading": (th.find(".//a:majorFont/a:latin", NSA).get("typeface") if th.find(".//a:majorFont/a:latin", NSA) is not None else None),
             "body": (th.find(".//a:minorFont/a:latin", NSA).get("typeface") if th.find(".//a:minorFont/a:latin", NSA) is not None else None)}
    # slide-level fonts/colors (brand reference decks often hard-code them)
    used_fonts, used_colors = {}, {}
    for s in slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.name:
                            used_fonts[r.font.name] = used_fonts.get(r.font.name, 0) + 1
                        try:
                            if r.font.color and r.font.color.type is not None and r.font.color.rgb:
                                used_colors[str(r.font.color.rgb)] = used_colors.get(str(r.font.color.rgb), 0) + 1
                        except AttributeError:
                            pass
            try:
                if sh.fill.type == 1:
                    c = str(sh.fill.fore_color.rgb); used_colors[c] = used_colors.get(c, 0) + 1
            except Exception:
                pass
    branded = design_pics > 0 or bool(custom_names) or theme_name not in ("Office Theme", "")
    builds_on_layouts = is_potx or (not slides and bool(custom_names)) or (slides and len(on_ph) >= max(1, len(slides) // 2))
    if abs(ratio - 16 / 9) > 0.02:
        reasons.append(f"Slide size ratio {ratio:.2f} is not 16:9.")
    if not content:
        reasons.append("No content layout with a title placeholder.")
    if not cover:
        reasons.append("No cover/title-slide layout.")
    if not builds_on_layouts and slides:
        reasons.append(f"{len(on_blank)} of {len(slides)} sample slides are built on Blank layouts or without placeholders; layouts are not demonstrably reused.")
    if not builds_on_layouts and not slides:
        reasons.append("Empty presentation with only default layouts; nothing firm-specific to reuse.")
    if not branded:
        reasons.append("Masters/layouts carry no firm-specific design (default names, default theme, no images).")
    mode = "TRUE TEMPLATE" if (content and cover and builds_on_layouts and branded and abs(ratio - 16 / 9) <= 0.02) else "BRAND REFERENCE"
    return {"file": os.path.basename(path), "opened_as": opened, "mode": mode, "reasons": reasons,
            "slides": len(slides), "slides_on_placeholder_layouts": len(on_ph), "layouts": [l.name for l in layouts],
            "content_layout": content[0].name if content else None, "cover_layout": cover[0].name if cover else None,
            "theme_name": theme_name, "theme_colors": colors, "theme_fonts": fonts,
            "slide_fonts": sorted(used_fonts, key=lambda k: -used_fonts[k])[:4],
            "slide_colors": sorted(used_colors, key=lambda k: -used_colors[k])[:6],
            "slide_size_in": [round(prs.slide_width / 914400, 3), round(prs.slide_height / 914400, 3)]}
