#!/usr/bin/env python3
"""NOI BOV Builder - single entry point.

  python bov.py preflight analysis.json          # before approval: mode, flags, proposed figures
  python bov.py brand  firm_deck.pptx|.potx      # BRAND REFERENCE vs TRUE TEMPLATE
  python bov.py build  analysis.json --out DIR [--template FILE]   # after explicit approval only
  python bov.py render deck.pptx DIR             # slide PNGs + contact sheet
  python bov.py checkpoint analysis.json         # the short broker checkpoint only

Requires python-pptx, openpyxl, Pillow, lxml. LibreOffice (soffice) is optional:
used to recalculate/verify the workbook and render slides.
"""
import argparse, csv, json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import bov_model as M


def safe_name(s):
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")


def money(x):
    return f"${x:,.0f}"


def cmd_preflight(path):
    a = M.load(path)
    mode, iss = M.validate(a)
    v = M.compute(a) if not any(i["code"] in ("no_financials", "month_count") for i in iss) else {}
    print(f"OPERATING MODE: {mode}\n")
    if v:
        print("PROPOSED FIGURES (independent Python calculation - not yet approved)")
        for k, lab in (("t12.egi", "T-12 EGI"), ("t12.opex", "T-12 OpEx"), ("noi.reported", "Reported NOI"),
                       ("adj.total", "Proposed adjustments (incl. reserves)"), ("noi.adjusted", "Adjusted NOI")):
            if k in v:
                print(f"  {lab:40s} {money(v[k])}")
        for i, c in enumerate(a.get("assumptions", {}).get("cap_rates", [])):
            if f"val.adj.{i}" in v:
                print(f"  Value @ {c['rate']:.2%} ({c.get('label','')}): adjusted {money(v[f'val.adj.{i}'])} | reported {money(v.get(f'val.rep.{i}',0))}")
        for k, lab in (("comps.ppu", "Comp $/unit"), ("comps.psf", "Comp $/SF"), ("comps.cap", "Comp cap rate (ref.)")):
            if f"{k}.min" in v:
                f = (lambda x: f"{x:.2%}") if "cap" in k else (lambda x: f"${x:,.2f}")
                print(f"  {lab:40s} {f(v[k+'.min'])} - {f(v[k+'.max'])} (median {f(v[k+'.median'])}, n={v[k+'.count']})")
        if "g.low" in v:
            print(f"  Guidance {money(v['g.low'])} - {money(v['g.high'])}; implied cap on adjusted NOI "
                  f"{v.get('g.high.cap_adj',0):.2%} - {v.get('g.low.cap_adj',0):.2%}")
        if "rr.units" in v:
            print(f"  Rent roll: {v['rr.units']} rows, {v['rr.occupied']} occupied ({v['rr.occ_units']:.1%} by count, {v['rr.occ_sf_pct']:.1%} by SF)")
    print("\nFLAGS (by escalation tier)")
    for tier in ("BLOCKING", "REQUIRES APPROVAL", "NON-BLOCKING REVIEW"):
        its = [i for i in iss if M.issue_tier(i) == tier]
        if its:
            print(f" {tier}")
            for i in sorted(its, key=lambda x: ["BLOCKER", "HIGH", "MEDIUM", "LOW", "INFO"].index(x["severity"])):
                print(f"  [{i['severity']}] {i['message']}")
    import bov_images
    rows, iflags = bov_images.preflight(a, os.path.dirname(os.path.abspath(path)))
    if rows or iflags:
        print("\nIMAGES (detail goes to the QA checklist, not the checkpoint)")
        for r in rows:
            print(f"  {r['file']}: {r['px']} px, role {r['role']}, full-bleed {r['full_bleed_ppi']} ppi, sharp up to ~{r['max_sharp_width_in']} in wide"
                  + (" [AI/illustrative]" if r["synthetic"] else ""))
        for f in iflags:
            print(f"  NOTE: {f}")
    import bov_checkpoint
    print("\n----- CHECKPOINT DRAFT (send this; edit wording only, never the numbers) -----")
    print(bov_checkpoint.build(a))
    print("----- END CHECKPOINT DRAFT -----")
    print("\nNEXT: send the checkpoint and STOP. Do not run 'build' until the broker explicitly approves.")
    return 0 if mode != "BLOCKED" else 2


def cmd_brand(path):
    import bov_brand
    r = bov_brand.detect(path)
    print(json.dumps({k: v for k, v in r.items() if k != "opened_as"}, indent=1))
    return 0


def cmd_build(path, out, template=None, skip_render=False):
    import bov_workbook, bov_recalc, bov_verify, bov_deck, bov_checklist
    a = M.load(path)
    base = os.path.dirname(os.path.abspath(path))
    probs = M.approval_problems(a)
    if probs:
        print("STOP: no valid explicit broker approval. Present the checkpoint and wait for the broker's reply.\n  "
              + "\n  ".join(probs))
        return 3
    mode, iss = M.validate(a)
    if mode == "BLOCKED":
        print("STOP: preflight is BLOCKED:\n  " + "\n  ".join(i["message"] for i in iss if i["severity"] == "BLOCKER"))
        return 2
    os.makedirs(out, exist_ok=True)
    aud = os.path.join(out, "_audit"); os.makedirs(aud, exist_ok=True)
    nm = safe_name(a["property"]["name"])
    xlsx = os.path.join(out, f"{nm}_BOV_Valuation.xlsx")
    pptx = os.path.join(out, f"{nm}_BOV_Draft.pptx")
    md = os.path.join(out, f"{nm}_BOV_Review_Checklist.md")
    ver = {"mode": mode}
    failures = []

    # 1. workbook first
    cellmap = bov_workbook.build(a, xlsx)
    json.dump(cellmap, open(os.path.join(aud, "cellmap.json"), "w"), indent=0)
    rc = bov_recalc.recalc(xlsx)
    ver["recalc"] = rc
    oracle = M.compute(a)
    if rc["status"] == "unavailable":
        print("NOTE: LibreOffice unavailable - workbook not recalculated here; deck uses the independent Python values "
              "for the same cells. Excel will calculate on open. Mark workbook verification NOT TESTED.")
        vals = {k: oracle[k] for k in cellmap if k in oracle}
        for k in cellmap:
            if k.startswith("src.") and k in oracle:
                vals[k] = oracle[k]
        ver["oracle"] = {"pass": 0, "fail": 0, "note": "not recalculated"}
    else:
        if rc["errors"]:
            failures.append(f"Workbook formula errors: {rc['errors'][:5]}")
        rows, ok, bad = bov_verify.compare(xlsx, cellmap, oracle)
        ver["oracle"] = {"pass": ok, "fail": bad, "failures": [r for r in rows if r["result"] == "FAIL"][:20]}
        if bad:
            failures.append(f"{bad} workbook values differ from the independent calculation")
        with open(os.path.join(aud, "workbook_vs_oracle.csv"), "w", newline="") as f:
            wr = csv.DictWriter(f, fieldnames=["key", "cell", "oracle", "workbook", "result"]); wr.writeheader(); wr.writerows(rows)
        ver["qa"] = bov_verify.qa_results(xlsx, cellmap)
        if any(q["result"] != "PASS" for q in ver["qa"]):
            print("WARNING: workbook tie-out FAIL: " + "; ".join(q["check"] for q in ver["qa"] if q["result"] != "PASS"))
        ver["input_change"] = bov_verify.input_change_test(xlsx, cellmap, a)
        if ver["input_change"]["status"] == "FAIL":
            failures.append("Input-change test failed")
        vals = bov_verify.read_cells(xlsx, cellmap)

    # 2. branding
    tmode, tpl = "DEFAULT", None
    b = a.get("brand") or {}
    if template:
        import bov_brand
        det = bov_brand.detect(template)
        ver["brand_reasons"] = det["reasons"]
        if det["mode"] == "TRUE TEMPLATE":
            tmode, tpl = "TRUE TEMPLATE", det["opened_as"]
        else:
            tmode = "BRAND REFERENCE"
            ver["brand_reasons"].append("Fell back to BRAND REFERENCE: modern default layout with the firm's logo/colors.")
    elif b.get("primary") or b.get("logo"):
        tmode = "BRAND REFERENCE"
    ver["brand_mode"] = tmode

    # 3. deck from workbook values
    deck = bov_deck.Deck(a, vals, cellmap, base, template=tpl, mode=tmode)
    if tmode == "TRUE TEMPLATE":
        import bov_template
        bov_template.configure(deck, det)
    try:
        deck.build(pptx)
    except ValueError as e:
        print(str(e)); return 4
    if tmode == "TRUE TEMPLATE":
        bov_template.adapt(deck, pptx)
    with open(os.path.join(aud, "number_audit_map.csv"), "w", newline="") as f:
        wr = csv.DictWriter(f, fieldnames=["slide", "text", "key", "cell", "value", "rounding"]); wr.writeheader(); wr.writerows(deck.audit)
    allowed = deck.allowed_tokens()
    n, untraced = bov_verify.audit_deck(pptx, allowed)
    ver["deck_audit"] = {"checked": n, "untraced": untraced}
    if untraced:
        failures.append(f"{len(untraced)} deck numbers not traceable to the workbook or a source field: {untraced[:5]}")
    ch = bov_verify.audit_chart_data(pptx, deck.chart_log, vals)
    ver["chart_audit"] = {"pass": sum(r["result"] == "PASS" for r in ch), "total": len(ch), "fails": [r for r in ch if r["result"] != "PASS"]}
    if ver["chart_audit"]["fails"]:
        failures.append(f"Chart data mismatch: {ver['chart_audit']['fails'][:3]}")
    ver["fit_warnings"] = deck.fit.warnings
    if deck.fit.warnings:
        failures.append(f"{len(deck.fit.warnings)} text-fit overflow(s) (estimated): " + "; ".join(f"slide {w['slide']} {w['shape']}" for w in deck.fit.warnings[:6]))
    ver["slides"] = deck.slide_no

    # 4. render
    pngs = [] if skip_render else bov_deck.render(pptx, os.path.join(aud, "render"))
    ver["rendered"] = len(pngs)

    # 4b. visual QA (V1.2.2): chart-XML geometry model + LibreOffice render geometry
    import bov_visualqa as VQ
    fm = VQ.check_pptx(pptx, deck.bf, deck.value_columns, deck.image_qa)
    pdf = os.path.join(aud, "render", os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    fr = VQ.check_render(pdf) if os.path.exists(pdf) else VQ.Findings()
    ver["visual_qa"] = {"model_checks": fm.checks, "model_fail": len(fm.fails()),
                        "model_warn": len([i for i in fm.items if i["severity"] == "WARN"]),
                        "render_checks": fr.checks, "render_fail": len(fr.fails()),
                        "render_ran": os.path.exists(pdf), "items": fm.items + fr.items}
    ver["chart_plans"] = deck.chart_qa
    ver["image_qa"] = deck.image_qa
    ver["cover_layout"] = (("full-bleed" if deck.cover_pick["full_bleed"] else "framed") if getattr(deck, "cover_pick", None) else "typographic")
    with open(os.path.join(aud, "visual_qa.txt"), "w") as f:
        f.write(VQ.report(fm, fr) + "\n\nChart label plans:\n" + "\n".join(
            f"  slide {c['slide']} {c['chart']} [{c['kind']}] {c['status']}: " + "; ".join(c["decisions"]) for c in deck.chart_qa))
    if fm.fails() or fr.fails():
        failures.append(f"Visual QA: {len(fm.fails())} model FAIL, {len(fr.fails())} render FAIL (see _audit/visual_qa.txt)")
    if any(c["status"] == "FAIL" for c in deck.chart_qa):
        failures.append("Chart label plan FAIL: " + "; ".join(c["chart"] for c in deck.chart_qa if c["status"] == "FAIL"))

    # 5. checklist
    bov_checklist.build(a, vals, ver, [os.path.basename(xlsx), os.path.basename(pptx)], md)
    json.dump(ver, open(os.path.join(aud, "verification.json"), "w"), indent=1, default=str)

    print(f"Workbook : {xlsx}\nDeck     : {pptx} ({deck.slide_no} slides, mode {tmode})\nChecklist: {md}")
    print(f"Recalc   : {rc.get('status')} ({rc.get('formulas','?')} formulas, {len(rc.get('errors',[]))} errors)")
    print(f"Oracle   : {ver['oracle'].get('pass')} PASS / {ver['oracle'].get('fail')} FAIL")
    if "input_change" in ver:
        print(f"Change   : {ver['input_change']['status']}")
    print(f"Deck     : {n - len(untraced)}/{n} numbers traced; charts {ver['chart_audit']['pass']}/{ver['chart_audit']['total']}")
    print(f"Fit      : {len(deck.fit.warnings)} estimated overflow warnings {deck.fit.warnings[:6]}")
    vq = ver["visual_qa"]
    print(f"Visual QA: model {vq['model_checks']} checks / {vq['model_fail']} FAIL / {vq['model_warn']} WARN; "
          f"render {vq['render_checks'] if vq['render_ran'] else 'NOT RUN'} checks / {vq['render_fail']} FAIL (LibreOffice, not PowerPoint)")
    soft = [r for r in deck.image_qa if r["verdict"] in ("SOFT", "POOR")]
    print(f"Images   : {len(deck.image_qa)} placed, cover {ver['cover_layout']}" + (f"; {len(soft)} SOFT/POOR: " + ", ".join(f"{r['file']} {r['ppi']} ppi" for r in soft) if soft else "; none below 110 ppi"))
    print(f"Render   : {len(pngs)} slide images in {os.path.join(aud, 'render')}" if pngs else "Render   : not available (LibreOffice/pdftoppm missing) - inspect in PowerPoint")
    if failures:
        print("\nVERIFICATION FAILED - do not hand off as finished:\n  " + "\n  ".join(failures))
        return 5
    print("\nAll automated checks passed. Now LOOK at the rendered slides before handing off.")
    return 0


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p1 = sub.add_parser("preflight"); p1.add_argument("analysis")
    p2 = sub.add_parser("brand"); p2.add_argument("file")
    p3 = sub.add_parser("build"); p3.add_argument("analysis"); p3.add_argument("--out", required=True)
    p3.add_argument("--template"); p3.add_argument("--no-render", action="store_true")
    p4 = sub.add_parser("render"); p4.add_argument("pptx"); p4.add_argument("out")
    p5 = sub.add_parser("checkpoint"); p5.add_argument("analysis")
    x = ap.parse_args()
    if x.cmd == "preflight":
        sys.exit(cmd_preflight(x.analysis))
    if x.cmd == "brand":
        sys.exit(cmd_brand(x.file))
    if x.cmd == "build":
        sys.exit(cmd_build(x.analysis, x.out, x.template, x.no_render))
    if x.cmd == "checkpoint":
        import bov_checkpoint
        print(bov_checkpoint.build(M.load(x.analysis))); sys.exit(0)
    if x.cmd == "render":
        import bov_deck
        print("\n".join(bov_deck.render(x.pptx, x.out)))


if __name__ == "__main__":
    main()
