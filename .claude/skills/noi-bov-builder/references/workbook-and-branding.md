# Workbook contract and branding modes

## Workbook (`scripts/bov_workbook.py` builds it; do not hand-build)
| Sheet | Contents |
|---|---|
| START_HERE | Identity, period, mode, approval record, key outputs (live links), source files, sheet guide, legend, limitations |
| SOURCE_FINANCIALS | T-12 lines exactly as supplied (blue on grey = source fact) with source refs; recomputed EGI/OpEx/NOI; the statement's own totals for tie-out; full rent roll with helper formulas and summary |
| ASSUMPTIONS | The **only** editable inputs (yellow): adjustments, reserves, cap rates (validated 0–25%), guidance, valuation date, approval record |
| NOI_BRIDGE | Linked line items, reported NOI, adjustments, adjusted NOI, per unit/SF, % EGI, category summary used by the deck, adjustment evidence |
| SALES_COMPS | Broker-supplied comps; Include Y/N toggle; $/unit, $/SF and cap rate by formula only when valid; statistics; listings in a separate block |
| VALUATION | Cap-rate grid on reported and adjusted NOI, per unit/SF, step sizes, comp-implied ranges, guidance with implied cap rates |
| QA_EXCEPTIONS | Live PASS/FAIL tie-outs, exceptions with both sources, automated preflight flags |

Formulas use only functions available in Excel 2010+ and LibreOffice (no MINIFS, XLOOKUP or LET), no macros and no external links. `fullCalcOnLoad` is set, so Excel recalculates on open. Changing ASSUMPTIONS recalculates every dependent figure, but the PowerPoint does **not** update. Regenerate the deck.

## Number audit (in `_audit/`)
- `cellmap.json`: every reportable key → workbook cell.
- `workbook_vs_oracle.csv`: each key's recalculated workbook value vs the independent Python calculation.
- `number_audit_map.csv`: `slide | text | key | cell | value | rounding` for every number the deck prints.
- `verification.json`: recalculation, oracle, input-change test, deck text audit (every numeric token traced), chart data audit, text-fit estimates.

## Branding modes
Run `bov.py brand <file>` on any supplied .pptx/.potx and record the result in `brand.mode`.

- **DEFAULT:** no brand supplied. Neutral template (`assets/default-bov-template.pptx`): warm-neutral palette, one muted teal accent, Aptos Display/Aptos with Arial-class fallback. No logo.
- **BRAND REFERENCE:** a logo, colors or fonts, or a sample deck without reusable layouts (for example, slides built on Blank). Keep the modern default layout. Apply the logo (cover plate and small top-right mark) and use the primary color as the accent (darkened automatically if contrast is too low). Use the secondary color only for small highlights. Never use large colored fills or header bars, even if the reference deck does.
- **TRUE TEMPLATE:** a .potx, or a .pptx whose slides demonstrably use its own layouts, with a 16:9 size, a title-only content layout, a cover layout, and firm-specific design. Pass it with `--template`. Content goes onto the firm's layouts, keeping their masters, theme fonts and decorations; geometry is scaled to the slide size. Inspect the render: firm templates vary, and any collision is fixed by switching to BRAND REFERENCE and disclosing it.

Never claim exact preservation of a firm template unless you verified the render. Never create brokerage credentials, transaction counts or biographies. Include a credentials slide only if the broker supplied approved copy (add it manually in PowerPoint).

## Fonts
The theme fonts are Aptos Display / Aptos. Machines without Aptos (older Office, LibreOffice) substitute another sans-serif, so text boxes are sized with slack, and the build estimates fit using real font metrics. For a firm that standardizes on Arial, change the theme fonts in PowerPoint (Design → Variants → Fonts) or set `brand.font_heading/font_body`.
