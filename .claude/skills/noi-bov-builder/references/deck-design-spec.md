# NOI BOV Builder — Modern Deck Design Specification (V1.2.2)

> Runtime note: in this Skill, the financial, approval and evidence rules referred to below as the "Master PRD" are summarized in `underwriting-rules.md` and `SKILL.md`. Item 10.6 is a development release test, not a per-property step. `scripts/bov_deck.py` implements this specification; render and inspect every deck anyway.

**Status:** Controlling reference for the default editable BOV deck. This file belongs at `references/deck-design-spec.md` in the installable Skill. It does not replace the Master PRD's financial, approval, or evidence rules.

## 1. Visual direction
A modern, high-end commercial real estate investment-sales presentation: editorial restraint, confident typography, generous negative space, precise data visualization, and property photography where verified and permitted. Do not imitate dated corporate pitch decks. The result must be useful and editable, not merely attractive.

## 2. Canvas and hierarchy
- 16:9 landscape, consistent safe margins (target at least 0.45 in on all sides for content).
- One principal message per slide, ideally expressed as a concise descriptive title rather than a slogan.
- Normally one or two dominant numerical takeaways per slide; supporting details are subordinate.
- Prefer white or warm-neutral backgrounds. Use one restrained accent color; apply brokerage brand colors to headings, selected figures and small details, not large opaque fills.
- No full-width colored header bars, decorative horizontal rules, heavy shadows, or gratuitous icons.
- Consistent alignment and spacing across the entire deck.

## 3. Cover
- If an appropriate authorized property photo is supplied: full-bleed photo with a minimal, high-contrast title overlay. Use only the minimum overlay/gradient necessary for legibility; **no solid full-width color panel**.
- Include property name, address (if supplied), BOV / preliminary broker opinion, firm identity and date; mark DRAFT / BROKER REVIEW REQUIRED unobtrusively but legibly.
- If no reliable photo exists, use a polished typographic cover; never generate or imply a real subject-property photograph.
- If photos are synthetic/illustrative, clearly label them as such on the slide and recommend replacement before distribution.

## 4. Typography
- Preferred: Aptos Display for headlines, Aptos for body; fallback Arial when unavailable. Do not assume rendering metrics are identical across platforms.
- Suggested starting ranges: cover title 28–42 pt; interior title 24–32 pt; key figures 26–40 pt; body 14–18 pt; dense tables 11–13 pt; sources/notes 9–11 pt. Use judgment based on actual rendered fit, never force illegible text to hit a slide count.
- Provide text-box breathing room; avoid auto-shrink that reduces body text excessively. Inspect rendered output and test in Microsoft PowerPoint when available.

## 5. Tables and financial density
- No heavy grid or enclosing borders. Use thin, low-contrast horizontal row dividers, subtle header treatment, and right-aligned numerical columns.
- A financial summary slide should show approximately 6–8 meaningful T-12 categories, not every expense account. Put detail and reconciliation in the XLSX.
- As a starting guardrail, limit standard tables to 8 body rows per slide; use a second purposeful slide or move detail to Excel when needed. A comp table may exceed this only if still demonstrably legible.
- Label financial periods, units, and bases: T-12, annualized rent roll, reported NOI, adjusted NOI, hypothetical cap-rate scenario, etc.

## 6. Charts
- Use minimal gridlines, no decorative border, and direct labels where practical.
- Charts must answer an analytical question (cap-rate sensitivity, income/expense split, comp price/unit or price/SF), not fill space.
- Do not use false precision or visually misleading axes. Clearly label any hypothetical broker-approved scenarios.
- Charts and their underlying data must be editable when feasible.

## 7. Narrative and slide flow
- Cover → executive value perspective → property overview → evidence-backed positioning → concise financials → transparent NOI adjustment summary → comparable sales → income approach and sensitivity → pricing considerations → qualifications.
- Adapt order and count (usually 8–12) to supported data. Omit redundant or unsupported sections.
- Lead with evidence-backed broker perspective. Do not invent investment merits, local market growth, tenant quality, neighborhood facts, or comparability adjustments.
- Keep the detailed audit trail in Excel and the internal QA checklist, not in small type throughout the owner-facing deck.

## 8. Brand adaptation modes
**BRAND REFERENCE:** User supplies logo, colors, fonts, or a presentation with no demonstrably reusable layouts (e.g., slides built on Blank layouts). Keep the modern default deck structure; apply only approved visual identity and text.

**TRUE TEMPLATE:** User supplies a `.potx` or `.pptx` with usable layouts/masters and the environment can edit those layouts reliably. Populate those layouts while preserving editability; otherwise fall back to BRAND REFERENCE mode and disclose the limitation.

Do not assume a PPTX is a reusable template solely because it contains slides. Record detected mode and any fallback in the QA checklist. Use navy/brass or similar palettes sparingly even when supplied.

## 9. Single numerical source of truth
- First generate and validate/recalculate the XLSX. Every number in PowerPoint—including prose, chart labels, headlines and callouts—must map to a verified workbook cell or approved nonfinancial source field.
- Maintain a temporary audit mapping: `slide number | text/figure | workbook sheet/cell or source | value | rounding rule`.
- Check the complete deck against the approved workbook, not only its tables. Do not type plausible standalone numbers into narrative text.

## 10. Visual and functional acceptance
1. Render every slide and inspect for clipping, overlaps, illegible text, excessive density, inconsistent alignment and poor image contrast.
2. Verify representative text boxes, tables and charts are editable rather than full-slide screenshots.
3. Independently verify financial and narrative numbers, source periods, and approved assumptions.
4. Confirm branding mode and note any fallback.
5. Open in Microsoft PowerPoint when available; otherwise mark Office compatibility **NOT TESTED**.
6. Rerun Cypress Terrace and compare against V1; test a second firm's colors/logo without compromising the modern layout.


## 11. Chart label policy (V1.2.1; signed axes V1.2.2, implemented in `scripts/bov_charts.py`)
- Every bar/column chart has an explicit manual plot layout; space for category labels and data labels is measured (real font metrics + 10% substitution margin) before the plot is sized.
- **Outside labels** (default for single values): the value-axis maximum is raised so the largest bar ends one label-width short of the plot edge. Axis starts at zero and stays linear; the value axis is hidden on these charts. Labels are ink on white.
- **Signed data (V1.2.2, `value_axis_range`)**: the value axis always contains zero and every plotted value. Positive-only charts keep min 0 (unchanged). Negative-only charts get max 0 with label room below the deepest bar. Mixed-sign charts place zero inside the plot with one label of room at each extreme. Whenever a negative value is present: the zero baseline (category-axis line) is drawn in the muted ink colour at 1 pt, category tick labels move to the low edge so they never sit inside negative bars, `invertIfNegative` is off, and negative outside-end labels sit beyond the bar end (below/left), ink on white. A hard-coded `minimum_scale = 0` is no longer used anywhere.
- **Inside labels** only when every bar is wide enough for its label plus padding; colour chosen by contrast against the fill (≥ 4.5:1). Never dark on dark.
- **Range (floating-bar) charts:** if any range label does not fit inside its bar, all range labels move to an editable value column beside the plot, aligned to the rows. Never part-in/part-out.
- Clustered columns: font steps down to a 9 pt minimum; if labels would still collide, they are removed only where the same values are in a table on the slide (disclosed in the QA log).
- Long category names wrap to two lines; anything that still does not fit is a QA failure, not a silent clip.
- Axis ticks scale to the data ($K / $M / $B) so very large and very small properties both read correctly. Truncated axes keep the "axis does not start at zero" disclosure.
- Charts remain native and editable; nothing is rasterized.

## 12. Images (V1.2.1, `scripts/bov_images.py`)
- Effective resolution = source pixels per slide-inch after the crop. SHARP ≥ 144 ppi · ACCEPTABLE 110–143 · SOFT 80–109 · POOR < 80.
- Cover: the sharpest cover/exterior image is chosen. Full-bleed only at ≥ 130 ppi across 13.33 in (≈ 1,730 px wide); otherwise a framed cover sizes the photo to stay sharp. No photo → typographic cover.
- Panels are sized from the source's resolution and aspect (bounded crop), never upscaled aggressively; images are embedded byte-for-byte and cropped non-destructively; aspect ratio is never distorted.
- AI-generated or illustrative images keep their on-slide label. Image-quality detail goes to the QA checklist, not the broker checkpoint.

## 13. Visual QA (V1.2.1; axis checks V1.2.2, `scripts/bov_visualqa.py`)
- **Model check** on the saved deck: re-derives each chart's geometry from its XML and checks label room, part-in/part-out labels, label/fill contrast, label collisions, category-label space, fonts ≥ 9 pt, shapes within the slide, overlapping text/chart/table/photo boxes, value-column alignment and unaltered image bytes.
- **Axis checks (V1.2.2):** FAIL whenever any plotted value (or stacked cumulative end) lies outside its chart's configured value-axis range (clipped or invisible bar). With negative values: FAIL if the category axis does not cross at zero, the zero baseline is hidden or below 3:1 contrast on white, `invertIfNegative` is on, or category labels sit at the zero line of a mixed-sign chart. Bar and label geometry is modelled from the zero crossing, so negative bars and their below-bar labels are checked for room, overlaps and contrast.
- **Render check** on the LibreOffice PDF: off-page words, word overlaps, words straddling a bar edge, contrast of words drawn on fills.
- Neither is Microsoft PowerPoint. Report PowerPoint rendering as NOT TESTED unless it was opened there.

**Release rule:** Visual polish never overrides source integrity, the mandatory broker approval checkpoint, or financial traceability.
