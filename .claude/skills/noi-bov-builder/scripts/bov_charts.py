"""Native-chart geometry and data-label policy (V1.2.1).

Why this exists: V1.2 left plot-area size and value-axis maximum on "auto".
PowerPoint then runs the longest bar to the plot edge, and an OUTSIDE_END
label that no longer fits is silently pushed back inside the bar (dark text
on a dark bar), or a range label spills past a narrow bar. LibreOffice lays
the same chart out differently, so V1.2's render check could not see it.

Policy (applies to every bar/column chart the deck builds):
  1. The plot area gets an explicit manual layout (inner target), so the
     geometry is known instead of guessed by each renderer.
  2. Space for category labels and data labels is measured with real font
     metrics (plus a safety factor for font substitution) BEFORE the plot
     is sized.
  3. OUTSIDE_END labels: the value-axis maximum is raised so the largest
     bar ends one label-width short of the plot edge. The axis still starts
     at zero and stays linear, so bar proportions are unchanged; the value
     axis is hidden on these charts, so no tick values are distorted.
  4. INSIDE labels are used only when every bar is wide enough for its
     label with padding; label colour is chosen by contrast against the fill.
  5. Range (floating-bar) charts: if any range label does not fit inside its
     bar, ALL range labels move to an editable value column beside the plot,
     aligned to the category rows - never part-in/part-out.
  6. If clustered-column labels would collide with neighbours even at the
     minimum font size, labels are removed only when the same values are
     shown in a table on the slide (caller passes allow_drop=True).
Every decision is recorded in Deck.chart_qa and re-checked independently by
bov_visualqa from the saved XML.
"""
import math, os, subprocess
from lxml import etree
from PIL import ImageFont
from pptx.oxml.ns import qn

MIN_LABEL_PT = 9.0          # never shrink chart text below this
SAFETY = 1.10               # font-substitution / renderer width safety factor
PAD_IN = 0.08               # breathing room between bar end and label
_font_cache = {}


def font_file(family):
    for name in (family, "Carlito" if "calibri" in (family or "").lower() else None, "Inter", "Liberation Sans", "DejaVu Sans"):
        if not name:
            continue
        try:
            out = subprocess.run(["fc-match", "-f", "%{file}", name], capture_output=True, text=True, timeout=5).stdout
            if out and os.path.exists(out):
                return out
        except Exception:
            pass
    return None


def text_w(text, pt, family=None, bold=False):
    """Width in inches of the longest line of `text`, with safety factor."""
    key = (family, int(pt * 10))
    if key not in _font_cache:
        f = font_file(family)
        _font_cache[key] = ImageFont.truetype(f, int(pt * 10)) if f else None
    fnt = _font_cache[key]
    best = 0.0
    for line in str(text).split("\n"):
        w = (fnt.getlength(line) / 10) if fnt else len(line) * pt * 0.55
        best = max(best, w)
    return best / 72 * SAFETY * (1.04 if bold else 1.0)


def text_h(pt, lines=1):
    return lines * pt * 1.22 / 72


def wrap_label(text, pt, family, max_in, max_lines=2):
    """Word-wrap a category label to <= max_lines lines that fit max_in. Returns (label, fits)."""
    if text_w(text, pt, family) <= max_in:
        return text, True
    words = str(text).split(" ")
    best = None
    for cut in range(1, len(words)):
        a, b = " ".join(words[:cut]), " ".join(words[cut:])
        w = max(text_w(a, pt, family), text_w(b, pt, family))
        if best is None or w < best[0]:
            best = (w, a + "\n" + b)
    if best and best[0] <= max_in and max_lines >= 2:
        return best[1], True
    return (best[1] if best else text), False


def set_manual_layout(chart, x, y, w, h):
    """Inner plot rectangle as fractions of the chart frame."""
    pa = chart._chartSpace.find(qn("c:chart")).find(qn("c:plotArea"))
    old = pa.find(qn("c:layout"))
    if old is not None:
        pa.remove(old)
    lay = etree.Element(qn("c:layout"))
    ml = etree.SubElement(lay, qn("c:manualLayout"))
    etree.SubElement(ml, qn("c:layoutTarget"), val="inner")
    etree.SubElement(ml, qn("c:xMode"), val="edge")
    etree.SubElement(ml, qn("c:yMode"), val="edge")
    for k, v in (("x", x), ("y", y), ("w", w), ("h", h)):
        etree.SubElement(ml, qn(f"c:{k}"), val=f"{max(0.0, min(1.0, v)):.4f}")
    pa.insert(0, lay)


def nice_step(span, target=4):
    raw = span / max(target, 1)
    if raw <= 0:
        return 1
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def money_axis_fmt(vmax):
    if vmax >= 1e9:
        return '$#,##0.0,,,"B"'
    if vmax >= 1e6:
        return '$#,##0.0,,"M"'
    if vmax >= 1e4:
        return '$#,##0,"K"'
    return '$#,##0'


def bar_geometry(w, h, cat_labels, cat_pt, label_texts, label_pt, family, legend=False, axis_labels=False,
                 max_cat_frac=0.42):
    """Horizontal bar chart: wrapped categories, category font size and plot rect (inches, chart-relative).
    Tries the requested category size with up to 2 lines, then 3 lines, then steps the font down to 9 pt."""
    max_cat = w * max_cat_frac
    best = None
    pt = cat_pt
    while pt >= MIN_LABEL_PT:
        for ml in (2, 3):
            cats, fits = [], True
            for c in cat_labels:
                lab, ok = wrap_lines(c, pt, family, max_cat, ml)
                cats.append(lab); fits &= ok
            if fits:
                best = (pt, cats, True); break
        if best:
            break
        pt -= 0.5
    if not best:
        best = (MIN_LABEL_PT, cats, False)
    pt, cats, fits = best
    cat_w = max(text_w(c, pt, family) for c in cats) + 0.14
    lab_w = max((text_w(t, label_pt, family) for t in label_texts), default=0) + PAD_IN
    top = 0.06 + (text_h(pt) + 0.08 if legend else 0)
    bottom = 0.06 + (text_h(pt) + 0.06 if axis_labels else 0)
    lines = max(c.count("\n") + 1 for c in cats)
    row_need = text_h(pt, lines) + 0.06
    return {"cats": cats, "cats_fit": fits, "cat_pt": pt, "x": cat_w, "y": top, "w": w - cat_w - 0.06, "h": h - top - bottom,
            "label_w": lab_w, "row_need": row_need}


def wrap_lines(text, pt, family, max_in, max_lines):
    """Greedy word wrap into <= max_lines lines no wider than max_in. Returns (label, fits)."""
    words, lines, cur = str(text).split(" "), [], ""
    for wd in words:
        t = (cur + " " + wd).strip()
        if cur and text_w(t, pt, family) > max_in:
            lines.append(cur); cur = wd
        else:
            cur = t
    lines.append(cur)
    ok = len(lines) <= max_lines and all(text_w(l, pt, family) <= max_in for l in lines)
    return "\n".join(lines), ok


class LabelPlan:
    """Record of one chart's label decisions (for the QA report)."""
    def __init__(self, slide, chart, kind):
        self.d = {"slide": slide, "chart": chart, "kind": kind, "decisions": [], "status": "OK"}

    def note(self, msg, status=None):
        self.d["decisions"].append(msg)
        if status == "WARN" and self.d["status"] == "OK":
            self.d["status"] = "WARN"
        if status == "FAIL":
            self.d["status"] = "FAIL"


# ------------------------------------------------------------------ V1.2.2 signed value axes
def value_axis_range(values, plot_len, label_pos, label_neg=None):
    """Value-axis (min, max) for bars with OUTSIDE_END labels, sign-aware.

    values     : every plotted value (all series)
    plot_len   : plot length along the value axis (inches)
    label_pos  : room needed beyond the end of a POSITIVE bar (inches)
    label_neg  : room needed beyond the end of a NEGATIVE bar (defaults to label_pos)

    * positive-only -> min 0, max raised so the largest bar ends one label short of the edge
      (identical to the V1.2.1 rule);
    * negative-only -> max 0 (zero baseline at the top/right edge), min lowered symmetrically;
    * mixed sign    -> zero sits inside the plot, both extremes keep label room.
    The returned range always contains 0 and every value."""
    label_neg = label_pos if label_neg is None else label_neg
    vals = [float(v) for v in values if v is not None]
    pos = max(max(vals, default=0.0), 0.0)
    neg = min(min(vals, default=0.0), 0.0)
    if pos == 0 and neg == 0:
        return 0.0, 1.0
    need = (label_pos if pos > 0 else 0.0) + (label_neg if neg < 0 else 0.0)
    avail = max(plot_len - need, plot_len * 0.5)
    k = (pos - neg) / avail                      # data units per inch
    vmax = pos + (label_pos * k if pos > 0 else 0.0)
    vmin = neg - (label_neg * k if neg < 0 else 0.0)
    return vmin, vmax


def has_negative(values):
    return any(v is not None and float(v) < 0 for v in values)


def out_of_range(values, vmin, vmax, eps=1e-9):
    """Values a renderer would clip or hide with this axis range (also: zero outside the range)."""
    span = max(abs(vmax - vmin), 1.0)
    tol = span * eps
    return [v for v in values if v is not None and (float(v) < vmin - tol or float(v) > vmax + tol)]


def bar_base(vmin, vmax):
    """Where clustered bars start (PowerPoint/Excel default crosses=autoZero): 0 when inside the range."""
    if vmin <= 0 <= vmax:
        return 0.0
    return vmin if vmin > 0 else vmax


A_AN_NUM = None


def article_for_number(numtxt):
    """'an' when the spoken number starts with a vowel sound (8, 11, 18, 80-89, 800-899, 8,000, 11,000, 18,000, 80,000 ...)."""
    s = numtxt.lstrip()
    if not s or not s[0].isdigit():
        return "a"
    lead = s.split(",")[0].split(".")[0]
    if lead.startswith("8"):
        return "an"
    if lead in ("11", "18"):
        return "an"
    return "a"


def fix_articles(text):
    """Correct 'a'/'an' immediately before a digit-initial number ('A 80,000-SF' -> 'An 80,000-SF').
    Currency ('a $1.2M') is untouched: 'dollar' takes 'a'."""
    import re as _re

    def rep(m):
        art, sp, num = m.group(1), m.group(2), m.group(3)
        want = article_for_number(num)
        if art.lower() == want:
            return m.group(0)
        out = want.capitalize() if art[0].isupper() else want
        return out + sp + num
    return _re.sub(r"\b(an|An|AN|a|A)(\s+)(\d[\d,]*(?:\.\d+)?)", rep, text)
