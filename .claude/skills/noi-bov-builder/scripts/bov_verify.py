"""Independent checks: oracle vs recalculated workbook, input-change test, deck audit."""
import copy, datetime as dt, json, os, re, shutil, tempfile
from openpyxl import load_workbook
import bov_model as M
import bov_recalc as R


def read_cells(xlsx, cellmap):
    wb = load_workbook(xlsx, data_only=True)
    out = {}
    for k, ref in cellmap.items():
        sh, addr = ref.split("!")
        out[k] = wb[sh][addr.replace("$", "")].value
    return out


def _eq(a, b, tol):
    if isinstance(b, (dt.date, dt.datetime)) or isinstance(a, (dt.date, dt.datetime)):
        da = a.date() if isinstance(a, dt.datetime) else a
        db = b.date() if isinstance(b, dt.datetime) else b
        return da == db
    if a in ("", None) and b in ("", None):
        return True
    try:
        return abs(float(a) - float(b)) <= tol * max(1.0, abs(float(b)) * 1e-9) or abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return a == b


def compare(xlsx, cellmap, oracle, tol=0.005):
    """Return (rows, n_pass, n_fail). Compares every key present in both."""
    wbv = read_cells(xlsx, cellmap)
    rows, ok, bad = [], 0, 0
    for k in sorted(oracle):
        if k not in cellmap:
            continue
        w = wbv.get(k)
        good = _eq(w, oracle[k], tol)
        rows.append({"key": k, "cell": cellmap[k], "oracle": oracle[k], "workbook": w, "result": "PASS" if good else "FAIL"})
        ok += good
        bad += (not good)
    return rows, ok, bad


def qa_results(xlsx, cellmap):
    wbv = read_cells(xlsx, {k: v for k, v in cellmap.items() if k.startswith("qa.")})
    wb = load_workbook(xlsx, data_only=True)
    out = []
    for k, val in wbv.items():
        sh, addr = cellmap[k].split("!")
        rown = int(re.sub(r"\D", "", addr.split("$")[-1]))
        out.append({"check": wb[sh].cell(rown, 1).value, "result": val})
    return out


def input_change_test(xlsx, cellmap, analysis):
    """Change a cap rate and the first adjustment in a COPY of the workbook, recalc,
    and compare dependents against the oracle recomputed with the same changes."""
    a2 = copy.deepcopy(analysis)
    changes = {}
    if a2["assumptions"].get("cap_rates"):
        a2["assumptions"]["cap_rates"][0]["rate"] = round(a2["assumptions"]["cap_rates"][0]["rate"] + 0.01, 6)
        changes["cap.0.rate"] = a2["assumptions"]["cap_rates"][0]["rate"]
    if a2["assumptions"].get("noi_adjustments"):
        a2["assumptions"]["noi_adjustments"][0]["amount"] = 0
        changes["adj.0"] = 0
    a2["assumptions"]["reserves_rate"] = 250 if M.is_unit_asset(a2) else 0.15
    changes["adj.reserves_rate"] = a2["assumptions"]["reserves_rate"]
    if a2["assumptions"].get("guidance"):
        a2["assumptions"]["guidance"]["low"] = a2["assumptions"]["guidance"]["low"] - 500000
        changes["g.low"] = a2["assumptions"]["guidance"]["low"]
    tmp = tempfile.mkdtemp()
    cp = os.path.join(tmp, "change_test.xlsx")
    shutil.copy(xlsx, cp)
    wb = load_workbook(cp)
    for k, val in changes.items():
        sh, addr = cellmap[k].split("!")
        wb[sh][addr.replace("$", "")].value = val
    wb.save(cp)
    rc = R.recalc(cp)
    if rc["status"] == "unavailable":
        return {"status": "NOT TESTED", "reason": rc["message"], "changes": changes}
    rows, ok, bad = compare(cp, cellmap, M.compute(a2))
    changed_keys = [r_["key"] for r_ in rows if r_["key"].startswith(("val.", "noi.adjusted", "g.", "adj."))]
    shutil.rmtree(tmp, ignore_errors=True)
    return {"status": "PASS" if bad == 0 and not rc["errors"] else "FAIL", "changes": changes,
            "checked": ok + bad, "failed": [r_ for r_ in rows if r_["result"] == "FAIL"][:10],
            "formula_errors": rc["errors"], "dependents_checked": len(changed_keys)}


# ---------------------------------------------------------------- deck audit
NUM = re.compile(r"\$?\(?-?\d[\d,]*(?:\.\d+)?\)?(?:[ ]?(?:M|K|bp)\b|%)?")


def norm(tok):
    t = tok.replace(" ", "").replace("(", "").replace(")", "").replace("−", "-").lstrip("-").rstrip(",")
    return t


def number_tokens(text):
    text = text.replace("−", "-").replace("–", " ").replace("—", " ")
    out = []
    for m in NUM.finditer(text):
        t = norm(m.group(0))
        if re.fullmatch(r"[\d,]+", t) and len(t.replace(",", "")) == 1 and False:
            continue
        out.append(t)
    return out


def deck_text(pptx_path):
    """Yield (slide_no, where, text) for every text run block, table cell and chart label."""
    from pptx import Presentation
    prs = Presentation(pptx_path)
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            yield from _shape_text(i, sh)


def _shape_text(i, sh):
    if sh.shape_type == 6:  # group
        for x in sh.shapes:
            yield from _shape_text(i, x)
        return
    if sh.name.startswith("SlideNo"):
        return
    if sh.has_text_frame and sh.text_frame.text.strip():
        yield i, sh.name, sh.text_frame.text
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            for c in row.cells:
                if c.text.strip():
                    yield i, sh.name + " (table)", c.text
    if getattr(sh, "has_chart", False) and sh.has_chart:
        ch = sh.chart
        for plot in ch.plots:
            for ser in plot.series:
                for pt_i in range(len(list(ser.values))):
                    try:
                        dl = ser.points[pt_i].data_label
                        if dl.has_text_frame and dl.text_frame.text.strip():
                            yield i, sh.name + " (chart label)", dl.text_frame.text
                    except Exception:
                        pass
            try:
                for c in plot.categories:
                    yield i, sh.name + " (chart category)", str(c)
            except Exception:
                pass


def audit_deck(pptx_path, allowed_tokens, chart_values=None):
    """Every numeric token in the deck must be in allowed_tokens (built from
    workbook values + declared source fields). Returns (n_checked, untraced list)."""
    n, bad = 0, []
    for sl, where, text in deck_text(pptx_path):
        for tok in number_tokens(text):
            n += 1
            if tok not in allowed_tokens:
                bad.append({"slide": sl, "shape": where, "token": tok, "text": text[:120]})
    return n, bad


def audit_chart_data(pptx_path, chart_log, workbook_vals, tol=0.6):
    """chart_log: list of {slide, chart, series, keys} recorded by the deck builder.
    Verifies native chart data values equal the workbook values for those keys."""
    from pptx import Presentation
    prs = Presentation(pptx_path)
    res = []
    for entry in chart_log:
        s = prs.slides[entry["slide"] - 1]
        ch = next(sh.chart for sh in s.shapes if getattr(sh, "has_chart", False) and sh.has_chart and sh.name == entry["chart"])
        ser = [x for p in ch.plots for x in p.series][entry["series"]]
        vals = list(ser.values)
        for v, (k, scale) in zip(vals, entry["keys"]):
            if k is None:
                continue
            w = workbook_vals.get(k)
            exp = None if w is None else float(w) / scale
            ok = exp is not None and abs(v - exp) <= tol * max(1e-9, entry.get("tol", 1e-6)) + 1e-6
            res.append({"slide": entry["slide"], "chart": entry["chart"], "key": k, "chart_value": v, "workbook": exp,
                        "result": "PASS" if ok else "FAIL"})
    return res
