"""Write the property-specific internal review checklist (markdown).

Contains only this property's QA. Skill development notes never go here.
"""
import os
import datetime as dt
import bov_model as M


def fm(x):
    return f"${x:,.0f}" if isinstance(x, (int, float)) else str(x)


def build(a, vals, ver, files, path):
    p, asm = a["property"], a.get("assumptions", {})
    ap = a.get("approval") or {}
    mode, iss = M.validate(a)
    L = []
    w = L.append
    w(f"# {p['name']} — Internal BOV Review Checklist\n")
    w(f"**INTERNAL ONLY. Not for client distribution.**{' Fictional test case.' if a.get('fictional') else ''} Prepared {a.get('prepared_date', dt.date.today().isoformat())}.  ")
    w(f"**Status:** Draft — broker review required before any external use. **Basis:** {M.status_label(a)}.  ")
    w("**Deliverables:** " + " · ".join(f"`{f}`" for f in files) + "\n")
    w("## 1. Source inventory\n")
    w("| File | Used for | Read |\n|---|---|---|")
    for s in a.get("sources", []):
        w(f"| {s.get('file','')} | {s.get('used_for','')} | {s.get('read','')} |")
    w("")
    w("## 2. Approved assumptions\n")
    w(f"**Approved by:** {ap.get('approved_by','NOT APPROVED')} — {ap.get('method','')} {ap.get('date','')}.  ")
    w(f"**Broker response (verbatim):** \"{ap.get('user_response','')}\"\n")
    w("| Assumption | Value |\n|---|---|")
    w(f"| NOI basis | Reported {fm(vals.get('noi.reported'))} → adjusted {fm(vals.get('noi.adjusted'))} |")
    for i, adj in enumerate(asm.get("noi_adjustments", [])):
        w(f"| Adjustment {i+1} | {adj['label']}: {fm(adj['amount'])} |")
    w(f"| Reserves | {asm.get('reserves_rate',0)} per {asm.get('reserves_basis','unit')} per year ({asm.get('reserves_note','')}) |")
    if asm.get("management_fee"):
        w(f"| Management fee | {asm['management_fee']} |")
    if asm.get("occupancy"):
        w(f"| Occupancy | {asm['occupancy']} |")
    caps = asm.get("cap_rates", [])
    if caps:
        w(f"| Cap rates | {' / '.join(f'{c['rate']:.2%}' + (' (base)' if c.get('base') else '') for c in caps)} — {asm.get('cap_rate_basis','')} |")
    else:
        w("| Cap rates | NONE SUPPLIED — income value not stated |")
    g = asm.get("guidance")
    w(f"| Pricing guidance | {fm(g['low'])} – {fm(g['high'])} ({g.get('basis','')}) |" if g else "| Pricing guidance | None approved |")
    w(f"| Valuation date | {a.get('valuation_date','')} |\n")
    w("## 3. Reconciliations and verification\n")
    w("| Check | Result |\n|---|---|")
    for q in ver.get("qa", []):
        w(f"| {q['check']} | {q['result']} |")
    rc = ver.get("recalc", {})
    w(f"| Workbook recalculation (LibreOffice) | {rc.get('status','not run')}: {rc.get('formulas','?')} formulas, {len(rc.get('errors',[]))} errors |")
    o = ver.get("oracle", {})
    w(f"| Workbook vs independent Python recalculation | {o.get('pass',0)}/{o.get('pass',0)+o.get('fail',0)} PASS |")
    ic = ver.get("input_change", {})
    w(f"| Input-change test ({', '.join(f'{k}→{v}' for k,v in ic.get('changes',{}).items())}) | {ic.get('status','not run')} |")
    da = ver.get("deck_audit", {})
    w(f"| Deck numbers traced to workbook cells or source fields | {da.get('checked',0) - len(da.get('untraced',[]))}/{da.get('checked',0)} traced; {len(da.get('untraced',[]))} untraced |")
    ca = ver.get("chart_audit", {})
    w(f"| Native chart data vs workbook | {ca.get('pass',0)}/{ca.get('total',0)} PASS |")
    w(f"| Text-fit warnings (estimated) | {len(ver.get('fit_warnings',[]))} |")
    w(f"| Slides rendered for visual review | {ver.get('rendered',0)} |\n")
    w("## 4. Known discrepancies and open items (prioritized)\n")
    order = {"BLOCKER": 0, "HIGH": 1, "MEDIUM": 2, "LOW": 3, "INFO": 4}
    for i, e in enumerate(sorted(a.get("exceptions", []), key=lambda e: order.get(e.get("severity", "INFO").upper(), 5)), 1):
        w(f"{i}. **[{M.exception_tier(e)}] {e.get('severity','')} — {e.get('issue','')}** Status: {e.get('status','')}. Action: {e.get('action','')} _Evidence: {e.get('evidence','')}_")
    extra = [x for x in iss if x["code"] not in ("comp_noi_basis",)]
    if extra:
        w("\n**Automated preflight flags:**\n")
        for x in extra:
            w(f"- [{M.issue_tier(x)}] {x['severity']}: {x['message']}")
    w("\n## 5. Comparable suitability\n")
    comps = a.get("comps", [])
    if not comps:
        w("- No comparables supplied. None were sourced or invented. Analysis is preliminary.")
    for c in comps:
        st = M.comp_status(c)
        inc = M.comp_include_flag(c)
        w(f"- {c.get('id','')} {c.get('name','')}: {st}, {'included' if inc else 'EXCLUDED'}; sale date {c.get('sale_date') or 'MISSING'}; "
          f"{'NOI supplied (basis ' + ('verified' if c.get('noi_basis_verified') else 'unverified — cap rate reference only') + ')' if c.get('noi') else 'no NOI — excluded from cap-rate statistics'}.")
    w("- No qualitative adjustments were made unless documented in the comp notes.\n")
    w("## 6. Branding and template\n")
    b = a.get("brand") or {}
    w(f"- Mode: **{ver.get('brand_mode', b.get('mode','DEFAULT'))}**. {b.get('notes','')}")
    for r in ver.get("brand_reasons", []):
        w(f"- {r}")
    w(f"- Fonts: {b.get('font_heading','Aptos Display')} / {b.get('font_body','Aptos')} set in the theme. Machines without Aptos substitute another sans-serif; check text fit in PowerPoint.")
    if ver.get("fit_warnings"):
        w(f"- Estimated text-fit warnings: " + "; ".join(f"slide {x['slide']} {x['shape']}" for x in ver["fit_warnings"][:8]))
    vq = ver.get("visual_qa") or {}
    if vq:
        w("\n## 6a. Visual QA (charts, labels, layout)\n")
        w(f"- Chart-XML model check (re-derives plot geometry, label boxes, contrast and fonts from the saved deck; models PowerPoint label placement): "
          f"**{vq.get('model_checks')} checks, {vq.get('model_fail')} FAIL, {vq.get('model_warn')} WARN**.")
        w(f"- Rendered-geometry check on the LibreOffice PDF (word overlaps, text straddling bars, contrast on fills, off-page text): "
          + (f"**{vq.get('render_checks')} checks, {vq.get('render_fail')} FAIL**." if vq.get("render_ran") else "**NOT RUN** (no renderer)."))
        for it in [i for i in vq.get("items", []) if i["severity"] in ("FAIL", "WARN")][:12]:
            w(f"  - [{it['severity']}] slide {it['slide']} {it['where']}: {it['issue']}")
        for c in ver.get("chart_plans", []):
            w(f"- Slide {c['slide']} · {c['chart']}: {c['kind']} — " + "; ".join(c["decisions"][:2]))
    iq = ver.get("image_qa") or []
    w("\n## 6b. Image quality\n")
    w(f"- Cover layout: **{ver.get('cover_layout','typographic')}** (full-bleed needs about 130+ effective ppi across 13.33 in; otherwise a framed cover keeps the photo sharp).")
    if iq:
        w("\n| Slide | Image | Role | Source px | Placed (in) | Effective ppi | Verdict | Crop |")
        w("|---|---|---|---|---|---|---|---|")
        for r in iq:
            w(f"| {r['slide']} | {os.path.basename(r['file'])} | {r['role']} | {r['px']} | {r['box_in']} | {r['ppi']} | {r['verdict']} | {r['crop_pct']}% |")
        w("\nSHARP ≥144 ppi · ACCEPTABLE 110–143 · SOFT 80–109 · POOR <80. Images are embedded unaltered (byte-identical to source; checked) and cropped non-destructively; aspect ratios are preserved.")
        soft = [r for r in iq if r["verdict"] in ("SOFT", "POOR")]
        if soft:
            w("- **Action:** supply larger originals for: " + ", ".join(os.path.basename(r["file"]) for r in soft) + ".")
    else:
        w("- No property photos placed.")
    unused = [ph["path"] for ph in (a.get("deck") or {}).get("photos", []) if ph["path"] not in {r["file"] for r in iq}]
    if unused:
        w("- Supplied but not placed: " + ", ".join(unused) + ".")
    w("\n## 7. Not verified in this run\n")
    w("- **Microsoft PowerPoint rendering was not tested.** Slides were rendered with LibreOffice; chart-label safety was checked by modelling the saved chart geometry, which is not the same as viewing it in PowerPoint. Open the deck once in PowerPoint before sending.")
    w("- Excel recalculation used LibreOffice; open the workbook once in Excel.")
    w("- No live link between workbook and deck: regenerate or edit slides after any workbook change.\n")
    w("## 8. Required before any client distribution\n")
    w("- [ ] Resolve every HIGH and MEDIUM item above.")
    if not asm.get("cap_rates_market_supported"):
        w("- [ ] Replace hypothetical cap rates and guidance with market-supported broker judgment.")
    w("- [ ] Replace illustrative or AI-generated imagery with authorized property photography." if any(ph.get("synthetic") for ph in (a.get("deck") or {}).get("photos", [])) else "- [ ] Confirm photo usage rights.")
    w("- [ ] Add firm-approved confidentiality language and location context.")
    w("- [ ] Regenerate or manually update the deck after any workbook change.")
    open(path, "w").write("\n".join(L) + "\n")
    return path
