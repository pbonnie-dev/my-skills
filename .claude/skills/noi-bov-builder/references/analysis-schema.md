# analysis.json — canonical per-property data

Write one `analysis.json` per property in a working folder. File paths inside it (photos, logo) are relative to that folder, so copy or reference the uploaded files from there. All money is in USD, as numbers (no "$" or commas). Rates are decimals (`0.0525`, not `5.25`). Dates are ISO (`2026-10-31`).

Every material number needs a `source` (file plus sheet/row/page). Never fill a field with a guess: leave it out or null, and add an exception.

## Structure

```json
{
  "schema_version": "1.2.1",
  "fictional": false,
  "prepared_date": "YYYY-MM-DD",
  "property": {
    "name": "Example Court Apartments",
    "address": "123 Example St, City, ST 00000",
    "state": "ST",
    "asset_class": "multifamily | industrial | retail | office | mixed-use",
    "asset_description": "Garden-style multifamily",
    "units": 24,
    "rentable_sf": 18000,
    "year_built": "1990", "renovated": "text as supplied", "renovated_year": "2018",
    "site": "1.1 acres", "parking": "30 surface spaces",
    "construction": "as supplied", "amenities": "as supplied",
    "location_context": null,
    "source": "Overview.pdf p.1"
  },
  "valuation_date": "YYYY-MM-DD",
  "t12": {
    "period_start": "YYYY-MM-DD", "period_end": "YYYY-MM-DD",
    "basis": "T-12 actual | Annualized N months | Budget | Pro forma",
    "source": "T12.xlsx sheet X",
    "months": ["2025-11", "2025-12", "..."],
    "revenue": [ {"name": "Gross Potential Rent", "group": "Gross potential rent", "values": [/* 12 monthly numbers */], "source": "row 9"} ],
    "expenses": [ {"name": "Real Estate Taxes", "group": "Real estate taxes", "values": [/* ... */], "source": "row 18"} ],
    "reported_totals": {"egi": 0, "opex": 0, "noi": 0, "source": "T12.xlsx N15/N28/N30", "tolerance": 1},
    "resolution": "only if the broker resolved a tie-out difference: their explanation"
  },
  "rent_roll": {
    "as_of": "YYYY-MM-DD", "source": "RentRoll.xlsx",
    "market_rent_label": "how the source describes its market rent column, if any",
    "rows": [ {"id": "101", "type": "1 BR / 1 BA", "sf": 650, "status": "Occupied | Vacant",
               "rent_monthly": 2080, "market_rent_monthly": 2160, "lease_start": "YYYY-MM-DD", "lease_end": "YYYY-MM-DD",
               "lease_type": "NNN | Modified gross | Gross (commercial; as stated)", "other_monthly": 65,
               "notes": "as supplied (no tenant names)", "source": "row 6"} ]
  },
  "comps": [ {"id": "C-1", "name": "Comp property", "address": "as supplied", "asset_class": "Multifamily",
              "status": "Closed | Listing | Under contract (exactly as the source says)", "sale_date": "YYYY-MM-DD",
              "price": 9000000, "units": 28, "sf": 20000, "year_built": 1992, "noi": 480000,
              "noi_basis_verified": false, "include": true, "exclude_reason": "", "source": "Comps.xlsx row 6", "notes": "as supplied"} ],
  "assumptions": {
    "noi_adjustments": [ {"label": "Add back one-time roof repair (Jun-26)", "amount": 12000,
                          "basis": "evidence in words, e.g. invoice number and date", "source": "file refs",
                          "evidence": {"line": "<exact expense line name>", "month_index": 7}} ],
    "reserves_rate": 0, "reserves_basis": "unit | sf", "reserves_note": "broker convention",
    "management_fee": "As reported ...", "occupancy": "T-12 actuals ...",
    "cap_rates": [ {"label": "Scenario A", "rate": 0.0500, "source": "broker-supplied"},
                   {"label": "Scenario B (base)", "rate": 0.0525, "base": true, "source": "broker-supplied"} ],
    "cap_rates_market_supported": false,
    "cap_rate_basis": "one sentence, no digits: who supplied the rates and whether market evidence supports them",
    "guidance": {"low": 10000000, "high": 10500000, "label": "Preliminary pricing guidance", "basis": "broker-approved"}
  },
  "sources": [ {"file": "T12.xlsx", "used_for": "T-12 Nov-25 to Oct-26", "read": "Yes | Partial: pages 3-4 unreadable"} ],
  "exceptions": [ {"id": "E1", "severity": "HIGH | MEDIUM | LOW | INFO | BLOCKER", "issue": "both values and both sources",
                   "evidence": "file refs", "status": "UNRESOLVED | Approved ... | Disclosed", "action": "what resolves it",
                   "client_facing": "short phrase for the deck's open-items list, or omit"} ],
  "deck": {
    "photos": [ {"path": "inputs/photo.jpg", "role": "cover | exterior | interior | amenity", "synthetic": false, "caption": "..."} ],
    "headline": "A {{p.units|int}}-unit garden community at {{rr.occ_units|pct1}} occupancy",
    "positioning_points": ["evidence-backed facts only, numbers as tokens"],
    "comp_observations": ["what the comps suggest AND what they cannot establish"],
    "pricing_considerations": ["what could move pricing; evidence-based"],
    "qualifications": ["Preliminary broker opinion of value draft - not an appraisal ..."]
  },
  "brand": {"mode": "DEFAULT | BRAND REFERENCE | TRUE TEMPLATE", "firm_name": "only if supplied", "logo": "inputs/logo.png",
            "primary": "#RRGGBB", "accent": "#RRGGBB", "font_heading": "Aptos Display", "font_body": "Aptos", "notes": "detection result"},
  "approval": {"approved": false}
}
```

### Field notes
- `group` decides the T-12 summary categories in the deck. Aim for about 3 revenue groups and 5 to 8 expense groups. Lines that share a group are summed.
- Omit `months` and use `"total": n` instead of `values` when only annual figures exist.
- `units` applies only to multifamily. For commercial assets, leave `units` out; `$/SF` is used.
- Set `include: false` with an `exclude_reason` to drop a comp; it stays visible in the workbook. Listings are excluded automatically.
- Mark photos `synthetic: true` when the source says they are AI-generated or illustrative, or when they visibly conflict with the described property. The caption must say so.
- Photos and logo are optional. Without a photo, the cover is typographic.
- After approval, `approval.user_response` must hold the broker's own words. If the broker supplied cap rates or guidance in an earlier message, put those words verbatim in `approval.cap_rate_quote`. The build checks that every cap rate and guidance figure appears in one of the two.
- Optional `short` on an adjustment or exception: a few words used in the short checkpoint (for example "sewer-line repair"). Must contain no numbers.

## Narrative tokens — `{{key|fmt}}`
Narrative fields may contain digits **only** inside tokens (the literal "T-12" is the one exception). The build refuses untokenized numbers.

**Formats:** `usd0` $1,234 · `usd2` $1,234.56 · `usd_k` $312K · `usd_m1` $10.5M · `usd_m2` $10.47M · `pct1` 96.9% · `pct2` 5.25% · `int` 1,234 · `dec1` 2.4 · `bp` 25 bp · `date_long` October 31, 2026 · `date_short` Oct 31, 2026 · `mon_year` Oct 2026 · `month_year` October 2026 · `date_num` 10/31/2026 · `raw` (source text as-is).

**Workbook keys** (i = 0-based index in the order given in analysis.json):

| Area | Keys |
|---|---|
| Property | `p.units`, `p.sf`, `p.units_stated`, `p.sf_stated` |
| T-12 | `t12.egi`, `t12.opex`, `t12.opex_ratio`, `t12.rev.grp.i`, `t12.rev.grp.i.pct_egi`, `t12.exp.grp.i`, `t12.exp.grp.i.pct_egi`, `t12.rev.line.i`, `t12.exp.line.i`, `t12.month.m.noi`, `t12.egi.per_unit`/`.per_sf` |
| NOI | `noi.reported`, `noi.adjusted` (+ `.per_unit`, `.per_sf`), `adj.i`, `adj.total`, `adj.reserves`, `adj.i.month_total`, `adj.i.month_ex`, `adj.i.other_avg` |
| Rent roll | `rr.units`, `rr.occupied`, `rr.vacant`, `rr.occ_units`, `rr.sf`, `rr.occ_sf_pct`, `rr.rent_monthly`, `rr.rent_annual`, `rr.gpr_monthly`, `rr.gpr_annual`, `rr.avg_rent`, `rr.avg_rent_psf_month`, `rr.avg_rent_psf_year`, `rr.ltl_pct`, `rr.renewal_flags`, `rr.top_share`, `rr.walt_years`, `rr.exp.0_3`, `rr.exp.4_6`, `rr.exp.7_12`, `rr.exp.gt12`, `rr.exp.within6`, `rr.exp.first_count`, `src.rr.first_expiry`, `src.rr.as_of`, `rr.type.i.count`, `rr.type.i.avg_sf`, `rr.type.i.avg_rent`, `rr.type.i.avg_market` |
| Comps | `comps.count`, `comps.ppu.min/median/avg/max/count`, `comps.psf.*`, `comps.cap.*`, `comp.i.price`, `comp.i.ppu`, `comp.i.psf`, `comp.i.cap`, `src.comps.date_min`, `src.comps.date_max`, `ci.ppu.min/median/max`, `ci.psf.*` |
| Valuation | `cap.i.rate`, `val.rep.i`, `val.adj.i`, `val.adj.i.per_unit`, `val.adj.i.per_sf`, `val.addback.i`, `val.adj.step.i`, `cap.step_bp.i` |
| Guidance | `g.low`, `g.high`, `g.low.per_unit`, `g.low.per_sf`, `g.low.cap_adj`, `g.low.cap_rep` (same for `g.high`) |
| Source fields | `src.<path>` reads analysis.json directly, e.g. `{{src.property.year_built}}`, `{{src.t12.period_end|date_long}}` |

A key exists only when its inputs exist (for example, no `comps.ppu.*` for industrial). The build reports any token without a value.
