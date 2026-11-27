"""V1.2.2 regression tests: signed value axes, axis-range visual QA, a/an article fix.

Run:  python3 tests/test_v122_axes.py [--render]
  --render additionally converts the test charts with LibreOffice and checks the
  rendered PDF (bars drawn on the correct side of a visible zero line).
Microsoft PowerPoint is NOT used by any test here.
"""
import os, sys, shutil, subprocess, tempfile, traceback
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))
from lxml import etree
from pptx import Presentation
from pptx.util import Inches
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
import bov_charts as C
import bov_deck as D
import bov_visualqa as VQ

NS = VQ.NS
CASES = {
    "positive_only": [52000, 48000, 61000, 39000, 55000, 47000],
    "negative_only": [-12000, -4500, -20000, -8000, -15000, -3000],
    "mixed_sign":    [50750, 50750, 46750, 50750, -9750, 54750],   # mirrors the Mesa Gateway Aug-26 month
}
CATS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
RESULTS = []


def t(name):
    def deco(fn):
        def run(*a, **k):
            try:
                fn(*a, **k); RESULTS.append((name, "PASS", ""))
            except Exception as e:
                RESULTS.append((name, "FAIL", f"{type(e).__name__}: {e}"))
                traceback.print_exc()
        return run
    return deco


def fake_deck():
    """A Deck with only the chart machinery wired up (no analysis needed)."""
    d = D.Deck.__new__(D.Deck)
    d.P = D.palette(None); d.bf = "Aptos"; d.hf = "Aptos Display"
    d.slide_no = 1; d.chart_qa = []; d.chart_log = []
    return d


def build_chart(prs, values, kind="col", label_highlight=None, legacy_zero_min=False, invert=False, tick_next_to=False):
    d = fake_deck()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    w, h = 5.33, 2.6
    if kind == "col":
        ch = d.add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, 0.6, 0.8, w, h, CATS, [("NOI", values)], "Test chart", [[]])
        labeled = label_highlight is not None
        d._style_columns(ch, [d.P["accent_soft"]], '$#,##0', label=not labeled, gap=45, size=10)
        texts = [D.FMT["usd0"](values[label_highlight])] if labeled else [D.FMT["usd0"](v) for v in values]
        d.apply_columns(ch, "Test chart", w, h, CATS, [values], texts, cat_pt=10, label_pt=10, gap=45,
                        labeled_points=[label_highlight] if labeled else None, allow_drop=True)
        if labeled:
            pt = ch.plots[0].series[0].points[label_highlight]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = D.rgb(d.P["accent"])
            dl = pt.data_label; dl.has_text_frame = True; dl.text_frame.text = D.FMT["usd0"](values[label_highlight])
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
    else:
        g = d.plan_hbar(w, h, CATS, [D.FMT["usd0"](v) for v in values], cat_pt=10, label_pt=10)
        ch = d.add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, 0.6, 0.8, w, h, CATS, [("NOI", values)], "Test chart", [[]])
        d._style_columns(ch, [d.P["accent"]], '$#,##0', label=True, gap=55, size=10)
        d.apply_hbar(ch, "Test chart", w, h, g, values, label_pt=10)
    if legacy_zero_min:           # reproduce the V1.2.1 defect
        ch.value_axis.minimum_scale = 0
    if invert:
        ch.plots[0].series[0].invert_if_negative = True
    if tick_next_to:
        tl = ch.category_axis._element.find(D.qn("c:tickLblPos"))
        if tl is not None:
            tl.set("val", "nextTo")
    return ch, d


def save_and_check(prs, path):
    prs.save(path)
    F = VQ.check_pptx(path, family="Aptos")
    return F


def axis_of(path):
    prs = Presentation(path)
    out = []
    for sl in prs.slides:
        for sh in sl.shapes:
            if sh.has_chart:
                pa = sh.chart._chartSpace.find(".//c:plotArea", NS)
                sc = pa.find("c:valAx/c:scaling", NS)
                vals = [float(p.text) for p in pa.findall(".//c:ser/c:val//c:pt/c:v", NS)]
                tl = pa.find("c:catAx/c:tickLblPos", NS)
                out.append((float(sc.find("c:min", NS).get("val")), float(sc.find("c:max", NS).get("val")), vals,
                            tl.get("val") if tl is not None else None))
    return out


def new_prs():
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    return prs


# ------------------------------------------------------------------ unit tests
@t("unit: value_axis_range contains zero and every value (pos / neg / mixed)")
def test_unit_range():
    for nm, v in CASES.items():
        lo, hi = C.value_axis_range(v, 2.0, 0.3)
        assert lo <= 0 <= hi, (nm, lo, hi)
        assert not C.out_of_range(v, lo, hi), (nm, lo, hi)


@t("unit: positive-only range identical to V1.2.1 rule (min 0, max = vmax*L/(L-label))")
def test_unit_positive_unchanged():
    v = CASES["positive_only"]; L, lab = 2.0, 0.3
    lo, hi = C.value_axis_range(v, L, lab)
    assert lo == 0 and abs(hi - max(v) * L / (L - lab)) < 1e-6, (lo, hi)


@t("unit: negative-only range has max 0 (baseline at edge) and label room below the deepest bar")
def test_unit_negative():
    v = CASES["negative_only"]; L, lab = 2.0, 0.3
    lo, hi = C.value_axis_range(v, L, lab)
    assert hi == 0 and lo < min(v)
    assert abs((min(v) - lo) / (hi - lo) * L - lab) < 1e-6      # exactly one label of room


@t("unit: mixed range keeps label room at both ends")
def test_unit_mixed():
    v = CASES["mixed_sign"]; L, lab = 2.0, 0.3
    lo, hi = C.value_axis_range(v, L, lab)
    k = (hi - lo) / L
    assert abs((hi - max(v)) / k - lab) < 1e-6 and abs((min(v) - lo) / k - lab) < 1e-6


@t("unit: out_of_range flags the V1.2.1 defect (-9,750 with min 0)")
def test_unit_oor():
    assert C.out_of_range(CASES["mixed_sign"], 0, 60000) == [-9750]


@t("unit: a/an before numbers")
def test_articles():
    exp = {"A 80,000-SF asset": "An 80,000-SF asset", "a 8-suite": "an 8-suite", "a 11-year": "an 11-year",
           "a 18,000-SF": "an 18,000-SF", "An 25,000-SF": "A 25,000-SF", "a 1,080,000 rent": "a 1,080,000 rent",
           "a 180-day": "a 180-day", "a $80,000 fee": "a $80,000 fee", "an 800-SF office": "an 800-SF office",
           "A 75.0% leased": "A 75.0% leased", "An 8.5% yield": "An 8.5% yield"}
    for i, o in exp.items():
        assert C.fix_articles(i) == o, (i, C.fix_articles(i), o)


# ------------------------------------------------------------------ deck + visual-QA tests
def make_case(tmp, nm, kind, **kw):
    prs = new_prs()
    v = CASES[nm]
    hi = None
    if kind == "col-highlight":
        hi = v.index(min(v)) if nm != "positive_only" else 2
    build_chart(prs, v, "bar" if kind == "bar" else "col", label_highlight=hi, **kw)
    path = os.path.join(tmp, f"{nm}_{kind}{'_' + '_'.join(k for k in kw if kw[k]) if any(kw.values()) else ''}.pptx")
    F = save_and_check(prs, path)
    return path, F


def test_builds(tmp):
    for nm in CASES:
        for kind in ("col", "col-highlight", "bar"):
            @t(f"deck+QA: {nm} / {kind}: axis covers data, 0 FAIL")
            def run():
                path, F = make_case(tmp, nm, kind)
                lo, hi, vals, tl = axis_of(path)[0]
                assert lo <= 0 <= hi and not C.out_of_range(vals, lo, hi), (lo, hi, vals)
                if C.has_negative(vals):
                    assert tl == "low", tl
                if nm == "positive_only":
                    assert lo == 0
                if nm == "negative_only":
                    assert hi == 0
                fails = F.fails()
                assert not fails, [f["issue"] for f in fails]
            run()


def test_defect_detection(tmp):
    @t("QA must FAIL: mixed data with V1.2.1 axis min 0 (the Mesa Aug-26 defect)")
    def a():
        _, F = make_case(tmp, "mixed_sign", "col-highlight", legacy_zero_min=True)
        msgs = [f["issue"] for f in F.fails()]
        assert any("outside the value-axis range" in m for m in msgs), msgs
    a()

    @t("QA must FAIL: negative-only data with axis min 0")
    def b():
        _, F = make_case(tmp, "negative_only", "bar", legacy_zero_min=True)
        assert any("outside the value-axis range" in f["issue"] for f in F.fails())
    b()

    @t("QA must FAIL: invertIfNegative on with negative bars")
    def c():
        _, F = make_case(tmp, "mixed_sign", "col", invert=True)
        assert any("invertIfNegative" in f["issue"] for f in F.fails())
    c()

    @t("QA must FAIL: mixed-sign category labels left at the zero line")
    def d():
        _, F = make_case(tmp, "mixed_sign", "col", tick_next_to=True)
        assert any("zero line" in f["issue"] for f in F.fails())
    d()

    @t("QA must PASS positive-only charts unchanged (no false positives)")
    def e():
        _, F = make_case(tmp, "positive_only", "col")
        assert not F.fails()
    e()


# ------------------------------------------------------------------ LibreOffice render test
def test_render(tmp):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        RESULTS.append(("render: LibreOffice", "SKIP", "LibreOffice not installed")); return
    import pdfplumber
    for nm in CASES:
        @t(f"render (LibreOffice): {nm}: every bar drawn on the correct side of the zero line, nothing clipped")
        def run():
            prs = new_prs()
            build_chart(prs, CASES[nm], "col", label_highlight=None)
            p = os.path.join(tmp, f"render_{nm}.pptx"); prs.save(p)
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, p], capture_output=True, timeout=180)
            pdf = p[:-5] + ".pdf"
            lo, hi, vals, _ = axis_of(p)[0]
            with pdfplumber.open(pdf) as doc:
                pg = doc.pages[0]
                fill = D.palette(None)["accent_soft"]
                want = tuple(int(fill[i:i + 2], 16) / 255 for i in (0, 2, 4))
                bars = []
                for r in pg.rects + [c for c in pg.curves]:
                    col = r.get("non_stroking_color")
                    if col and len(col) == 3 and all(abs(a - b) < 0.02 for a, b in zip(col, want)):
                        bars.append(r)
                assert len(bars) == len(vals), f"{len(bars)} bars rendered for {len(vals)} values"
                bars.sort(key=lambda r: r["x0"])
                # zero line in page coords from the positive/negative bar extents
                tops = [b["top"] for b in bars]; bots = [b["bottom"] for b in bars]
                if all(v >= 0 for v in vals):
                    base = max(bots); assert max(bots) - min(bots) < 0.5, "positive bars do not share a baseline"
                elif all(v <= 0 for v in vals):
                    base = min(tops); assert max(tops) - min(tops) < 0.5, "negative bars do not hang from one baseline"
                else:
                    pos = [b for b, v in zip(bars, vals) if v > 0]; neg = [b for b, v in zip(bars, vals) if v < 0]
                    base = sum(b["bottom"] for b in pos) / len(pos)
                    for b in neg:
                        assert abs(b["top"] - base) < 0.5, "negative bar does not start at the zero line"
                        assert b["bottom"] > base + 1, "negative bar has no visible height below zero"
                    for b in pos:
                        assert b["bottom"] <= base + 0.5
                # heights proportional to values
                unit = None
                for b, v in zip(bars, vals):
                    hgt = b["bottom"] - b["top"]
                    assert hgt > 1, f"bar for {v} invisible ({hgt:.2f} pt)"
                    unit = unit or hgt / abs(v)
                    assert abs(hgt / abs(v) - unit) / unit < 0.03, f"bar for {v} not proportional"
                # baseline line drawn
                lines = [l for l in pg.lines if abs(l["top"] - l["bottom"]) < 0.5 and abs(l["top"] - base) < 1.0]
                assert lines, "no zero baseline line rendered" if C.has_negative(vals) else "no category axis line"
        run()


def test_render_control(tmp):
    """Negative control: the V1.2.1 axis (min 0) must lose the negative bar in the render, proving the render test bites."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return
    import pdfplumber

    @t("render control (LibreOffice): V1.2.1 axis min 0 hides the -9,750 bar (defect reproduced)")
    def run():
        prs = new_prs()
        build_chart(prs, CASES["mixed_sign"], "col", legacy_zero_min=True)
        p = os.path.join(tmp, "render_legacy.pptx"); prs.save(p)
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, p], capture_output=True, timeout=180)
        fill = D.palette(None)["accent_soft"]
        want = tuple(int(fill[i:i + 2], 16) / 255 for i in (0, 2, 4))
        with pdfplumber.open(p[:-5] + ".pdf") as doc:
            pg = doc.pages[0]
            bars = [r for r in pg.rects + pg.curves if r.get("non_stroking_color") and len(r["non_stroking_color"]) == 3
                    and all(abs(a - b) < 0.02 for a, b in zip(r["non_stroking_color"], want)) and r["bottom"] - r["top"] > 1]
        assert len(bars) < len(CASES["mixed_sign"]), f"expected the negative bar to vanish, found {len(bars)} visible bars"
    run()


def main():
    tmp = tempfile.mkdtemp(prefix="bov122_")
    test_unit_range(); test_unit_positive_unchanged(); test_unit_negative(); test_unit_mixed(); test_unit_oor(); test_articles()
    test_builds(tmp); test_defect_detection(tmp)
    if "--render" in sys.argv:
        test_render(tmp); test_render_control(tmp)
    w = max(len(n) for n, _, _ in RESULTS)
    for n, st, msg in RESULTS:
        print(f"{st:4}  {n}" + (f"  -- {msg}" if msg else ""))
    nf = sum(1 for _, st, _ in RESULTS if st == "FAIL")
    print(f"\n{len(RESULTS)} tests: {len(RESULTS) - nf - sum(1 for _, s, _ in RESULTS if s == 'SKIP')} PASS, {nf} FAIL, "
          f"{sum(1 for _, s, _ in RESULTS if s == 'SKIP')} SKIP  (scratch: {tmp})")
    sys.exit(1 if nf else 0)


if __name__ == "__main__":
    main()
