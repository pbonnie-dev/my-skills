"""Independent visual QA for the generated deck (V1.2.2: adds axis-range, zero-baseline and negative-bar checks).

Two layers, both run on the SAVED .pptx (never on the builder's own intentions):

A. Chart/slide MODEL check (python-pptx + raw chart XML). Re-derives each
   native chart's geometry from its XML (frame, manual plot layout, axis
   scale, gap/overlap, values, label positions, number formats, fonts and
   fills) and measures every data label and category label with real font
   metrics. This models how PowerPoint places labels - it is the check that
   catches the defects seen in PowerPoint but not in LibreOffice:
     - OUTSIDE_END labels with no reserved room (PowerPoint forces them inside the bar)
     - inside/centre labels wider than their bar (part-in / part-out)
     - dark-on-dark or low-contrast label text
     - neighbouring label collisions, category labels wider than their space
     - fonts below 9 pt, shapes outside the slide, overlapping text boxes,
       mixed label placement inside one chart, misaligned value columns.
   Charts with no manual layout are checked against an ESTIMATED auto layout
   and reported as such.

B. RENDER check (LibreOffice PDF + pdfplumber). Uses the actual rendered word
   boxes and filled rectangles: words off the page, word/word overlaps, words
   straddling a bar edge, and contrast of words drawn on a filled shape.
   This verifies the LibreOffice rendering only - it is NOT evidence of
   Microsoft PowerPoint appearance.

Every PASS line corresponds to an executed check; counts are reported.
"""
import os, re
from lxml import etree
from pptx import Presentation
from pptx.util import Emu
import bov_charts as C

NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
SLIDE_W, SLIDE_H = 13.333, 7.5
MIN_PT = 9.0


def _in(emu):
    return Emu(emu).inches


def _lum(h):
    h = h.lstrip("#"); c = [int(h[i:i+2], 16) / 255 for i in (0, 2, 4)]
    c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


def contrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def excel_fmt(v, code):
    """Minimal Excel number-format emulator for the codes the deck uses."""
    code = (code or "General").split(";")[0]
    if code == "General":
        return f"{v:,.0f}" if float(v).is_integer() else f"{v}"
    suffix = "".join(re.findall(r'"([^"]*)"', code))
    core = re.sub(r'"[^"]*"', "", code)
    scale = len(re.search(r"(,*)$", core.rstrip()).group(1))
    core = core.rstrip(",")
    dec = len(core.split(".")[1]) if "." in core else 0
    x = v / (1000 ** scale)
    sep = "," in core
    s = f"{abs(x):,.{dec}f}" if sep else f"{abs(x):.{dec}f}"
    pre = "$" if "$" in core else ""
    pct = "%" if "%" in core else ""
    if pct:
        s = f"{abs(x)*100:.{dec}f}"
    return ("-" if x < 0 else "") + pre + s + pct + suffix


class Findings:
    def __init__(self):
        self.items, self.checks = [], 0

    def ok(self, n=1):
        self.checks += n

    def add(self, sev, slide, where, msg):
        self.checks += 1
        self.items.append({"severity": sev, "slide": slide, "where": where, "issue": msg})

    def fails(self):
        return [i for i in self.items if i["severity"] == "FAIL"]


def _color(el, default="1A1D21"):
    if el is None:
        return default
    c = el.find(".//a:solidFill/a:srgbClr", NS)
    return c.get("val") if c is not None else default


def _sz(el, default=10.0):
    if el is None:
        return default
    r = el.find(".//a:defRPr", NS)
    if r is None:
        r = el.find(".//a:rPr", NS)
    return int(r.get("sz")) / 100 if r is not None and r.get("sz") else default


def _pos(dl, default="outEnd"):
    if dl is None:
        return default
    p = dl.find("c:dLblPos", NS)
    return p.get("val") if p is not None else default


def _shows(dl):
    if dl is None:
        return False
    sv = dl.find("c:showVal", NS)
    rich = dl.find("c:tx/c:rich", NS)
    return (sv is not None and sv.get("val") in ("1", "true")) or rich is not None


def check_chart(F, sno, gf, family):
    name = gf.name
    lat = gf.chart._chartSpace.find("c:txPr//a:latin", NS)
    family = lat.get("typeface") if lat is not None else family
    fx, fy, fw, fh = _in(gf.left), _in(gf.top), _in(gf.width), _in(gf.height)
    cs = gf.chart._chartSpace
    pa = cs.find(".//c:plotArea", NS)
    bc = pa.find("c:barChart", NS)
    if bc is None:
        F.ok(); return
    horiz = bc.find("c:barDir", NS).get("val") == "bar"
    grouping = bc.find("c:grouping", NS).get("val")
    gap = int(bc.find("c:gapWidth", NS).get("val")) if bc.find("c:gapWidth", NS) is not None else 150
    ov = int(bc.find("c:overlap", NS).get("val")) if bc.find("c:overlap", NS) is not None else 0
    sers = bc.findall("c:ser", NS)
    cats = [p.text for p in sers[0].findall("c:cat//c:pt/c:v", NS)]
    n = len(cats)
    vals = [[float(p.text) for p in s.findall("c:val//c:pt/c:v", NS)] for s in sers]
    va = pa.find("c:valAx", NS)
    sc = va.find("c:scaling", NS)
    vmin_el = sc.find("c:min", NS)
    vmax_el = sc.find("c:max", NS)
    stacked_top = [sum(v[i] for v in vals) for i in range(n)] if grouping == "stacked" else [max(v[i] for v in vals) for i in range(n)]
    data_max = max(stacked_top) if stacked_top else 0
    if grouping == "stacked":
        ends = [sum(vals[k][i] for k in range(j + 1)) for i in range(n) for j in range(len(vals))]
    else:
        ends = [v for vs in vals for v in vs]
    data_min = min(ends + [0.0])
    vmin = float(vmin_el.get("val")) if vmin_el is not None else (data_min * 1.05 if data_min < 0 else 0.0)
    ml = pa.find("c:layout/c:manualLayout", NS)
    estimated = ml is None
    if not estimated:
        g = {k: float(ml.find(f"c:{k}", NS).get("val")) for k in "xywh"}
        px, py, pw, ph = g["x"] * fw, g["y"] * fh, g["w"] * fw, g["h"] * fh
    cat_sz = _sz(pa.find("c:catAx/c:txPr", NS), _sz(cs.find("c:txPr", NS), 10))
    cat_deleted = (pa.find("c:catAx/c:delete", NS) is not None and pa.find("c:catAx/c:delete", NS).get("val") in ("1", "true"))
    cat_w = max((C.text_w(c or "", cat_sz, family) for c in cats), default=0)
    if estimated:
        F.add("WARN", sno, name, "no manual plot layout: label room depends on each renderer's auto-layout (geometry estimated)")
        px = (cat_w + 0.1) if horiz else 0.1
        py = 0.15; pw = fw - px - 0.15; ph = fh - py - (0.1 if horiz else 0.35)
    if vmax_el is None:
        vmax = data_max * 1.05  # PowerPoint auto max hugs the data; label room is not guaranteed
        if not estimated:
            F.add("WARN", sno, name, "value-axis maximum on auto")
    else:
        vmax = float(vmax_el.get("val"))
    span = (vmax - vmin) or 1
    # V1.2.2: every plotted value must lie inside the configured axis range (else the bar is clipped or invisible)
    bad = C.out_of_range(ends, vmin, vmax)
    if bad:
        F.add("FAIL", sno, name, f"data value(s) {', '.join(f'{b:,.2f}' for b in bad)} outside the value-axis range "
                                 f"[{vmin:,.2f}, {vmax:,.2f}] - the bar is clipped or invisible")
    else:
        F.ok()
    if C.has_negative(ends):
        ca = pa.find("c:catAx", NS)
        # zero baseline: the category axis crosses at zero and its line is drawn
        crosses = va.find("c:crosses", NS)
        crosses_at = va.find("c:crossesAt", NS)
        cross_ok = (crosses_at is not None and float(crosses_at.get("val")) == 0) or \
                   (crosses_at is None and (crosses is None or crosses.get("val") == "autoZero"))
        ln = ca.find("c:spPr/a:ln", NS) if ca is not None else None
        ln_hidden = (ca is None or cat_deleted or (ln is not None and ln.find("a:noFill", NS) is not None))
        ln_col = _color(ca.find("c:spPr/a:ln", NS), "868686") if ca is not None else "FFFFFF"
        if not cross_ok or not (vmin < 0 <= vmax) and not (vmin <= 0 < vmax):
            F.add("FAIL", sno, name, "negative values but the category axis does not cross at zero - no zero baseline")
        elif ln_hidden:
            F.add("FAIL", sno, name, "negative values but the zero baseline (category axis line) is not drawn")
        elif contrast(ln_col, "FFFFFF") < 3:
            F.add("FAIL", sno, name, f"zero baseline colour {ln_col} only {contrast(ln_col, 'FFFFFF'):.1f}:1 on white")
        else:
            F.ok()
        # negative fill must not be inverted (PowerPoint draws inverted solid fills white = invisible)
        for s_ in sers:
            inv = s_.find("c:invertIfNegative", NS)
            if inv is not None and inv.get("val") in ("1", "true"):
                F.add("FAIL", sno, name, "invertIfNegative is on: negative bars render with an inverted (white) fill in PowerPoint")
                break
        else:
            F.ok()
        # category labels must not sit on the zero line inside negative bars
        tlp = ca.find("c:tickLblPos", NS) if ca is not None else None
        if not cat_deleted and vmin < 0 < vmax and (tlp is None or tlp.get("val") == "nextTo"):
            F.add("FAIL", sno, name, "category labels sit at the zero line and collide with negative bars (set tick labels 'low')")
        else:
            F.ok()
    # category labels
    if not cat_deleted:
        if horiz:
            if cat_w > px - 0.03:
                F.add("FAIL", sno, name, f"category label {cat_w:.2f} in wider than its {px:.2f} in column (clipped or wrapped by the renderer)")
            else:
                F.ok()
            if cat_sz < MIN_PT:
                F.add("FAIL", sno, name, f"category labels {cat_sz} pt < {MIN_PT}")
        else:
            slot = pw / max(n, 1)
            if cat_w > slot * 0.98:
                F.add("WARN", sno, name, f"category label {cat_w:.2f} in wider than slot {slot:.2f} in")
            else:
                F.ok()
    # bar geometry
    slot = (ph if horiz else pw) / max(n, 1)
    group = slot / (1 + gap / 100)
    ns = len(sers)
    clustered = grouping == "clustered"
    bar_t = group / ns if clustered and ns > 1 else group
    boxes = []
    positions = set()
    bars_rect = []  # (series, idx, x0, x1, y0, y1) in plot coords: along-axis = value, cross = slot position
    for si2, s2 in enumerate(sers):
        for i2 in range(n):
            st = sum(vals[k][i2] for k in range(si2)) if grouping == "stacked" else C.bar_base(vmin, vmax)
            en = st + vals[si2][i2] if grouping == "stacked" else vals[si2][i2]
            sp2 = s2.find("c:spPr", NS)
            if sp2 is not None and sp2.find("a:noFill", NS) is not None:
                continue
            lo_, hi_ = sorted((st, en))
            a0_ = (min(max(lo_, vmin), vmax) - vmin) / span * (pw if horiz else ph); a1_ = (max(min(hi_, vmax), vmin) - vmin) / span * (pw if horiz else ph)
            off_ = slot * i2 + (slot - group) / 2 + (bar_t * si2 if clustered and ns > 1 else 0)
            bars_rect.append((si2, i2, a0_, a1_, off_, off_ + bar_t))
    for si, s in enumerate(sers):
        sdl = s.find("c:dLbls", NS)
        plot_dl = bc.find("c:dLbls", NS)
        base_dl = sdl if sdl is not None else plot_dl
        sp = s.find("c:spPr", NS)
        sfill = None
        if sp is not None:
            if sp.find("a:noFill", NS) is not None:
                sfill = "NONE"
            else:
                sfill = _color(sp, None)
        pt_fill = {int(d.find("c:idx", NS).get("val")): _color(d.find("c:spPr", NS), sfill) for d in s.findall("c:dPt", NS)}
        pt_dl = {int(d.find("c:idx", NS).get("val")): d for d in (sdl.findall("c:dLbl", NS) if sdl is not None else [])}
        fmt_el = (base_dl.find("c:numFmt", NS) if base_dl is not None else None)
        fcode = fmt_el.get("formatCode") if fmt_el is not None else "General"
        for i in range(n):
            dl = pt_dl.get(i, base_dl)
            if dl is None or not _shows(dl):
                continue
            if dl is not base_dl and dl.find("c:delete", NS) is not None:
                continue
            pos = _pos(dl, "ctr" if grouping == "stacked" else "outEnd")
            positions.add(pos)
            rich = dl.find("c:tx/c:rich", NS)
            txt = "".join(t.text or "" for t in rich.findall(".//a:t", NS)) if rich is not None else excel_fmt(vals[si][i], fcode)
            szv = _sz(dl.find("c:txPr", NS) if rich is None else rich, _sz(base_dl.find("c:txPr", NS) if base_dl is not None else None, 10))
            col = _color(dl.find("c:txPr", NS) if rich is None else rich, _color(base_dl.find("c:txPr", NS) if base_dl is not None else None, "1A1D21"))
            fill = pt_fill.get(i, sfill) or "4472C4"
            lw, lh = C.text_w(txt, szv, family) / C.SAFETY * 1.03, C.text_h(szv)
            if szv < MIN_PT:
                F.add("FAIL", sno, name, f"label '{txt}' {szv} pt < {MIN_PT}")
            start = sum(vals[k][i] for k in range(si)) if grouping == "stacked" else C.bar_base(vmin, vmax)
            end = start + vals[si][i] if grouping == "stacked" else vals[si][i]
            negbar = end < start
            L_ = (pw if horiz else ph)
            clamp = lambda v: (min(max(v, vmin), vmax) - vmin) / span * L_
            a0, a1 = sorted((clamp(start), clamp(end)))
            length = max(a1 - a0, 0)
            along_room = a0 if negbar else L_ - a1        # outside-end labels of negative bars go toward the axis minimum
            need_along = lw if horiz else lh
            # cross-axis centre of this bar
            off = (slot - group) / 2 + (bar_t * si if clustered and ns > 1 else 0) + bar_t / 2
            if pos == "outEnd":
                if along_room < need_along + 0.03:
                    F.add("FAIL", sno, name, f"outside label '{txt}' needs {need_along:.2f} in beyond its bar but only {along_room:.2f} in remains - "
                                              "PowerPoint will push it inside the bar or clip it" + (" (estimated layout)" if estimated else ""))
                    if fill != "NONE" and contrast(col, fill) < 3:
                        F.add("FAIL", sno, name, f"if forced inside, '{txt}' is {col} on {fill} ({contrast(col, fill):.1f}:1)")
                else:
                    F.ok()
                if contrast(col, "FFFFFF") < 4.5:
                    F.add("FAIL", sno, name, f"outside label '{txt}' contrast {contrast(col,'FFFFFF'):.1f}:1 on white")
                if negbar:
                    b1 = a0 - 0.03
                    box = (b1 - lw, b1, off - lh / 2, off + lh / 2) if horiz else (off - lw / 2, off + lw / 2, b1 - lh, b1)
                else:
                    b0 = a1 + 0.03
                    box = (b0, b0 + lw, off - lh / 2, off + lh / 2) if horiz else (off - lw / 2, off + lw / 2, b0, b0 + lh)
            else:
                if (lw if horiz else lh) + 0.06 > length or (not horiz and lw > bar_t):
                    F.add("FAIL", sno, name, f"label '{txt}' ({lw:.2f} in) does not fit inside its {length:.2f} in bar - part-in/part-out")
                else:
                    F.ok()
                if fill == "NONE" or contrast(col, fill) < 4.5:
                    F.add("FAIL", sno, name, f"inside label '{txt}' contrast {col} on {fill} = {contrast(col, fill if fill != 'NONE' else 'FFFFFF'):.1f}:1")
                else:
                    F.ok()
                mid = (a0 + a1) / 2
                box = (mid - lw / 2, mid + lw / 2, off - lh / 2, off + lh / 2) if horiz else (off - lw / 2, off + lw / 2, mid - lh / 2, mid + lh / 2)
            if not horiz:
                left, right = slot * i + box[0], slot * i + box[1]
                if left < -0.05 or right > pw + 0.05:
                    F.add("FAIL", sno, name, f"label '{txt}' extends past the plot edge")
            boxes.append((txt, box, slot * i))
            # label vs other bars (along-axis extent a, cross-axis extent c, in plot coordinates)
            if horiz:
                la0, la1, lc0, lc1 = box[0], box[1], slot * i + box[2], slot * i + box[3]
            else:
                lc0, lc1, la0, la1 = slot * i + box[0], slot * i + box[1], box[2], box[3]
            for (s3, i3, b0_, b1_, c0_, c1_) in bars_rect:
                if (s3, i3) == (si, i):
                    continue
                if la0 < b1_ - 0.01 and b0_ < la1 - 0.01 and lc0 < c1_ - 0.01 and c0_ < lc1 - 0.01:
                    F.add("FAIL", sno, name, f"label '{txt}' overlaps the bar for '{cats[i3]}'")
                    break
    # label/label collisions (boxes are in cross-axis coords relative to slot start)
    norm = []
    for txt, (x0, x1, y0, y1), base in boxes:
        if horiz:
            norm.append((txt, x0, x1, base + y0, base + y1))
        else:
            norm.append((txt, base + x0, base + x1, y0, y1))
    for i in range(len(norm)):
        for j in range(i + 1, len(norm)):
            a, b = norm[i], norm[j]
            if a[1] < b[2] - 0.01 and b[1] < a[2] - 0.01 and a[3] < b[4] - 0.01 and b[3] < a[4] - 0.01:
                F.add("FAIL", sno, name, f"labels '{a[0]}' and '{b[0]}' overlap")
    if len(positions) > 1:
        F.add("WARN", sno, name, f"mixed label placement in one chart: {sorted(positions)}")
    elif positions:
        F.ok()
    return {"name": name, "frame": (fx, fy, fw, fh), "plot": (px, py, pw, ph), "n": n, "horiz": horiz}


def _shape_box(sh):
    return (_in(sh.left), _in(sh.top), _in(sh.left + sh.width), _in(sh.top + sh.height))


def _overlap(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0]); h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if w > 0 and h > 0 else 0


def check_pptx(pptx, family="Aptos", value_columns=None, image_qa=None):
    F = Findings()
    prs = Presentation(pptx)
    geoms = {}
    for sno, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        pics = [s for s in shapes if s.shape_type == 13]
        full_bleed = any((s.width * s.height) > 0.8 * prs.slide_width * prs.slide_height for s in pics)
        texts = []
        for sh in shapes:
            x0, y0, x1, y1 = _shape_box(sh)
            if x0 < -0.01 or y0 < -0.01 or x1 > SLIDE_W + 0.01 or y1 > SLIDE_H + 0.01:
                F.add("FAIL", sno, sh.name, f"outside slide bounds ({x0:.2f},{y0:.2f})-({x1:.2f},{y1:.2f})")
            else:
                F.ok()
            if sh.has_chart:
                geoms.setdefault(sno, {})[sh.name] = check_chart(F, sno, sh, family)
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append(sh)
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size is not None and r.font.size.pt < MIN_PT:
                            F.add("FAIL", sno, sh.name, f"text '{r.text[:30]}' at {r.font.size.pt} pt < {MIN_PT}")
                        if not full_bleed and r.font.color and r.font.color.type is not None:
                            try:
                                c = str(r.font.color.rgb)
                                if contrast(c, "FFFFFF") < 4.5:
                                    F.add("FAIL", sno, sh.name, f"text colour {c} contrast {contrast(c,'FFFFFF'):.1f}:1 on white")
                            except AttributeError:
                                pass
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.font.size is not None and r.font.size.pt < MIN_PT:
                                    F.add("FAIL", sno, sh.name, f"table text {r.font.size.pt} pt < {MIN_PT}")
        # overlaps: text vs text, text vs chart/picture/table (cover full-bleed photo is an intended backdrop)
        solids = [s for s in shapes if s.has_chart or s.has_table or (s.shape_type == 13 and not full_bleed and s.name != "Logo")]
        for i in range(len(texts)):
            for j in range(i + 1, len(texts)):
                if _overlap(_shape_box(texts[i]), _shape_box(texts[j])) > 0.02:
                    F.add("FAIL", sno, f"{texts[i].name} / {texts[j].name}", "text boxes overlap")
                else:
                    F.ok()
            for so in solids:
                if _overlap(_shape_box(texts[i]), _shape_box(so)) > 0.02:
                    F.add("FAIL", sno, f"{texts[i].name} / {so.name}", "text box overlaps a chart, table or photo")
    # value columns aligned with chart rows
    shapes_by = {(sno, sh.name): sh for sno, sl in enumerate(prs.slides, 1) for sh in sl.shapes}
    for vc in value_columns or []:
        g = geoms.get(vc["slide"], {}).get(vc["chart"])
        sh = shapes_by.get((vc["slide"], vc["shape"]))
        if not g or not sh:
            F.add("FAIL", vc["slide"], vc["shape"], "value-column label or its chart missing"); continue
        fx, fy, fw, fh = g["frame"]; px, py, pw, ph = g["plot"]
        yc = fy + py + ph * (1 - (vc["row"] + 0.5) / g["n"])
        my = (_in(sh.top) + _in(sh.top + sh.height)) / 2
        if abs(my - yc) > 0.06:
            F.add("FAIL", vc["slide"], vc["shape"], f"value label centre {my:.2f} in vs row centre {yc:.2f} in")
        else:
            F.ok()
    # embedded images unchanged (no recompression)
    if image_qa:
        import hashlib
        blobs = {hashlib.sha1(s.image.blob).hexdigest() for sl in prs.slides for s in sl.shapes if s.shape_type == 13}
        for r in image_qa:
            if r["sha1"] in blobs:
                F.ok()
            else:
                F.add("FAIL", r["slide"], r["file"], "embedded image bytes differ from source (re-encoded)")
    return F


def check_render(pdf_path, skip_pages=(1,)):
    """LibreOffice-rendered PDF: word boxes vs page, other words and filled rectangles."""
    F = Findings()
    try:
        import pdfplumber
    except ImportError:
        F.add("WARN", 0, "render", "pdfplumber not installed - render geometry check not run")
        return F
    with pdfplumber.open(pdf_path) as pdf:
        for pno, pg in enumerate(pdf.pages, 1):
            W, H = pg.width, pg.height
            words = pg.extract_words(extra_attrs=["non_stroking_color", "size"], keep_blank_chars=False, use_text_flow=False)
            for w in words:
                if w["x0"] < -0.5 or w["x1"] > W + 0.5 or w["top"] < -0.5 or w["bottom"] > H + 0.5:
                    F.add("FAIL", pno, "render", f"'{w['text']}' rendered off the page")
                else:
                    F.ok()
            for i in range(len(words)):
                a = words[i]
                for j in range(i + 1, len(words)):
                    b = words[j]
                    iw = min(a["x1"], b["x1"]) - max(a["x0"], b["x0"]); ih = min(a["bottom"], b["bottom"]) - max(a["top"], b["top"])
                    if iw > 1.0 and ih > 1.5:
                        small = min((a["x1"] - a["x0"]) * (a["bottom"] - a["top"]), (b["x1"] - b["x0"]) * (b["bottom"] - b["top"]))
                        if iw * ih > 0.15 * small:
                            F.add("FAIL", pno, "render", f"words '{a['text']}' and '{b['text']}' overlap")
            if pno in skip_pages:
                continue
            rects = [r for r in pg.rects if r.get("fill") and r["width"] > 4 and r["height"] > 4 and r["width"] * r["height"] < 0.4 * W * H]
            for w in words:
                wa = (w["x1"] - w["x0"]) * (w["bottom"] - w["top"])
                for r in rects:
                    iw = min(w["x1"], r["x1"]) - max(w["x0"], r["x0"]); ih = min(w["bottom"], r["bottom"]) - max(w["top"], r["top"])
                    if iw <= 0.5 or ih <= 0.5:
                        continue
                    frac = iw * ih / wa
                    fc = r.get("non_stroking_color") or (1, 1, 1)
                    fhex = "".join(f"{round(float(c)*255):02X}" for c in (fc if len(fc) == 3 else (fc[0],) * 3))
                    tc = w.get("non_stroking_color") or (0, 0, 0)
                    thex = "".join(f"{round(float(c)*255):02X}" for c in (tc if len(tc) == 3 else (tc[0],) * 3))
                    if 0.12 < frac < 0.88:
                        F.add("FAIL", pno, "render", f"'{w['text']}' straddles the edge of a filled shape ({frac:.0%} inside)")
                    elif frac >= 0.88 and contrast(thex, fhex) < 3.0:
                        F.add("FAIL", pno, "render", f"'{w['text']}' {thex} on {fhex} contrast {contrast(thex, fhex):.1f}:1")
                    else:
                        F.ok()
    return F


def report(F_model, F_render):
    lines = []
    for title, F in (("Model check (chart XML geometry; models PowerPoint placement)", F_model),
                     ("Render check (LibreOffice PDF - not PowerPoint)", F_render)):
        nf = len(F.fails()); nw = len([i for i in F.items if i["severity"] == "WARN"])
        lines.append(f"{title}: {F.checks} checks, {nf} FAIL, {nw} WARN")
        for i in F.items:
            lines.append(f"  [{i['severity']}] slide {i['slide']} {i['where']}: {i['issue']}")
    return "\n".join(lines)


if __name__ == "__main__":
    import sys
    fm = check_pptx(sys.argv[1])
    fr = check_render(sys.argv[2]) if len(sys.argv) > 2 else Findings()
    print(report(fm, fr))
    sys.exit(1 if fm.fails() or fr.fails() else 0)
