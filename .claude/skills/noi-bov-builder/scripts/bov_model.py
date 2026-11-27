"""NOI BOV Builder - canonical analysis model, validation and independent oracle.

analysis.json (written by Claude from the broker's files) is the single
per-property data structure. This module:
  * validates it and raises exceptions/flags (preflight),
  * determines the operating mode (READY / PRELIMINARY / BLOCKED),
  * computes every reportable figure in plain Python (the "oracle").

The oracle is deliberately independent of the Excel formulas: the workbook is
recalculated by LibreOffice and compared against these values key by key.
"""
import json, math, re, statistics, datetime as dt

ASSET_CLASSES = {"multifamily", "industrial", "retail", "office", "mixed-use"}
UNIT_ASSETS = {"multifamily"}
CLOSED_WORDS = ("closed", "sold", "sale")
LISTING_WORDS = ("list", "asking", "offer", "pending", "under contract", "marketed")


def load(path):
    with open(path) as f:
        return json.load(f)


def d(s):
    """Parse ISO date string -> date (or None)."""
    if not s:
        return None
    if isinstance(s, (dt.date, dt.datetime)):
        return s if isinstance(s, dt.date) else s.date()
    return dt.date.fromisoformat(str(s)[:10])


def is_unit_asset(a):
    return a["property"].get("asset_class", "").lower() in UNIT_ASSETS


def comp_status(c):
    s = str(c.get("status", "")).lower()
    if any(w in s for w in LISTING_WORDS):
        return "listing"
    if any(w in s for w in CLOSED_WORDS):
        return "closed"
    return "unknown"


def months_between(end, asof):
    return (end.year - asof.year) * 12 + end.month - asof.month


def line_total(line):
    if line.get("values"):
        return sum(line["values"])
    return line.get("total", 0) or 0


def groups(lines):
    order, tot = [], {}
    for ln in lines:
        g = ln.get("group") or ln["name"]
        if g not in tot:
            order.append(g)
            tot[g] = 0
        tot[g] += line_total(ln)
    return order, tot


def included_comps(a):
    """Closed, dated comps the broker kept. Returns list of (index, comp)."""
    out = []
    for i, c in enumerate(a.get("comps", [])):
        if comp_status(c) == "closed" and c.get("include", True) and c.get("sale_date") and c.get("price"):
            out.append((i, c))
    return out


def comp_include_flag(c):
    return comp_status(c) == "closed" and c.get("include", True) and bool(c.get("sale_date")) and bool(c.get("price"))


# --------------------------------------------------------------------------
# ORACLE
# --------------------------------------------------------------------------
def compute(a):
    """Return {key: value} for every reportable figure. Pure Python."""
    v = {}
    p = a["property"]
    t = a.get("t12") or {}
    rev, exp = t.get("revenue", []), t.get("expenses", [])
    rr = a.get("rent_roll") or {}
    rows = rr.get("rows", [])
    unit_asset = is_unit_asset(a)

    # property denominators
    if rows:
        v["rr.units"] = len(rows)
        v["rr.sf"] = sum(r.get("sf") or 0 for r in rows)
    units = (p.get("units_used") or v.get("rr.units") or p.get("units")) if unit_asset else None
    sf = p.get("rentable_sf_used") or (v.get("rr.sf") if rows and v.get("rr.sf") else p.get("rentable_sf"))
    if unit_asset and units:
        v["p.units"] = units
    if sf:
        v["p.sf"] = sf
    if p.get("units") is not None:
        v["p.units_stated"] = p["units"]
    if p.get("rentable_sf") is not None:
        v["p.sf_stated"] = p["rentable_sf"]

    def per(key, val):
        v[key] = val
        if v.get("p.units"):
            v[key + ".per_unit"] = val / v["p.units"]
        if v.get("p.sf"):
            v[key + ".per_sf"] = val / v["p.sf"]

    # T-12
    if rev or exp:
        for i, ln in enumerate(rev):
            v[f"t12.rev.line.{i}"] = line_total(ln)
        for i, ln in enumerate(exp):
            v[f"t12.exp.line.{i}"] = line_total(ln)
        egi = sum(line_total(x) for x in rev)
        opex = sum(line_total(x) for x in exp)
        go, gt = groups(rev)
        for i, g in enumerate(go):
            v[f"t12.rev.grp.{i}"] = gt[g]
            v[f"t12.rev.grp.{i}.pct_egi"] = gt[g] / egi if egi else 0
        go, gt = groups(exp)
        for i, g in enumerate(go):
            v[f"t12.exp.grp.{i}"] = gt[g]
            v[f"t12.exp.grp.{i}.pct_egi"] = gt[g] / egi if egi else 0
            if v.get("p.units"):
                v[f"t12.exp.grp.{i}.per_unit"] = gt[g] / v["p.units"]
            if v.get("p.sf"):
                v[f"t12.exp.grp.{i}.per_sf"] = gt[g] / v["p.sf"]
        per("t12.egi", egi)
        per("t12.opex", opex)
        per("noi.reported", egi - opex)
        v["t12.opex_ratio"] = opex / egi if egi else 0
        nm = len(t.get("months", []))
        if nm and all(len(x.get("values", [])) == nm for x in rev + exp):
            for m in range(nm):
                r = sum(x["values"][m] for x in rev)
                e = sum(x["values"][m] for x in exp)
                v[f"t12.month.{m}.noi"] = r - e
            v["t12.months_noi_sum"] = sum(v[f"t12.month.{m}.noi"] for m in range(nm))
        rt = t.get("reported_totals") or {}
        for k in ("egi", "opex", "noi"):
            if rt.get(k) is not None:
                v[f"t12.src.{k}"] = rt[k]

    # adjustments
    asm = a.get("assumptions", {})
    adj_total = 0
    for i, adj in enumerate(asm.get("noi_adjustments", [])):
        amt = adj["amount"]
        v[f"adj.{i}"] = amt
        adj_total += amt
        ev = adj.get("evidence")
        if ev and t.get("months"):
            ln = next((x for x in exp if x["name"] == ev["line"]), None)
            mi = ev["month_index"]
            if ln and ln.get("values"):
                vals = ln["values"]
                v[f"adj.{i}.month_total"] = vals[mi]
                v[f"adj.{i}.month_ex"] = vals[mi] - abs(amt)
                v[f"adj.{i}.other_avg"] = (sum(vals) - vals[mi]) / (len(vals) - 1)
    res_rate = asm.get("reserves_rate", 0) or 0
    res_basis = asm.get("reserves_basis", "unit" if unit_asset else "sf")
    denom = v.get("p.units") if res_basis == "unit" else v.get("p.sf")
    v["adj.reserves"] = -res_rate * (denom or 0)
    v["adj.reserves_rate"] = res_rate
    v["adj.total"] = adj_total + v["adj.reserves"]
    if "noi.reported" in v:
        per("noi.adjusted", v["noi.reported"] + v["adj.total"])

    # rent roll
    asof = d(rr.get("as_of"))
    if rows:
        occ = [r for r in rows if str(r.get("status", "")).lower().startswith("occ")]
        vac = [r for r in rows if str(r.get("status", "")).lower().startswith("vac")]
        v["rr.occupied"] = len(occ)
        v["rr.vacant"] = len(vac)
        v["rr.occ_units"] = len(occ) / len(rows)
        osf = sum(r.get("sf") or 0 for r in occ)
        v["rr.occ_sf"] = osf
        v["rr.occ_sf_pct"] = osf / v["rr.sf"] if v["rr.sf"] else 0
        rent = sum(r.get("rent_monthly") or 0 for r in occ)
        v["rr.rent_monthly"] = rent
        v["rr.rent_annual"] = rent * 12
        mkt_vac = sum(r.get("market_rent_monthly") or 0 for r in vac)
        v["rr.vac_market_monthly"] = mkt_vac
        v["rr.gpr_monthly"] = rent + mkt_vac
        v["rr.gpr_annual"] = (rent + mkt_vac) * 12
        v["rr.avg_rent"] = rent / len(occ) if occ else 0
        v["rr.avg_rent_psf_month"] = rent / osf if osf else 0
        v["rr.avg_rent_psf_year"] = rent * 12 / osf if osf else 0
        if any(r.get("market_rent_monthly") for r in occ):
            mo = sum(r.get("market_rent_monthly") or 0 for r in occ)
            v["rr.ltl_monthly"] = mo - rent
            v["rr.ltl_pct"] = (mo - rent) / mo if mo else 0
        for ri, r in enumerate(rows):
            if str(r.get("status", "")).lower().startswith("occ") and (r.get("rent_monthly") or 0) > 0 and (r.get("sf") or 0) > 0:
                v[f"rr.row.{ri}.psf_yr"] = r["rent_monthly"] * 12 / r["sf"]
        v["rr.other_monthly"] = sum(r.get("other_monthly") or 0 for r in rows)
        v["rr.renewal_flags"] = sum(1 for r in rows if "renew" in str(r.get("notes", "")).lower())
        if occ:
            v["rr.top_share"] = max(r.get("rent_monthly") or 0 for r in occ) / rent if rent else 0
        if asof:
            b = {"0_3": 0, "4_6": 0, "7_12": 0, "gt12": 0}
            nodate = 0
            wnum = 0
            for r in occ:
                e = d(r.get("lease_end"))
                if not e:
                    nodate += 1
                    continue
                m = months_between(e, asof)
                if m <= 3: b["0_3"] += 1
                elif m <= 6: b["4_6"] += 1
                elif m <= 12: b["7_12"] += 1
                else: b["gt12"] += 1
                wnum += (r.get("rent_monthly") or 0) * max(m, 0)
            for k, x in b.items():
                v[f"rr.exp.{k}"] = x
            v["rr.exp.nodate"] = nodate
            v["rr.exp.within6"] = b["0_3"] + b["4_6"]
            v["rr.walt_years"] = wnum / rent / 12 if rent else 0
            ends = [d(x.get("lease_end")) for x in occ if d(x.get("lease_end"))]
            if ends:
                v["src.rr.first_expiry"] = min(ends)
                v["rr.exp.first_count"] = sum(1 for e in ends if e == min(ends))
            # SF expiring by year (commercial)
            for k in range(6):
                yr = asof.year + k
                v[f"rr.expyr.{k}.sf"] = sum(r.get("sf") or 0 for r in occ
                                           if d(r.get("lease_end")) and d(r.get("lease_end")).year == yr)
        # type mix
        types = []
        for r in rows:
            if r.get("type") not in types:
                types.append(r.get("type"))
        for i, ty in enumerate(types):
            tr = [r for r in rows if r.get("type") == ty]
            to = [r for r in tr if str(r.get("status", "")).lower().startswith("occ")]
            v[f"rr.type.{i}.count"] = len(tr)
            v[f"rr.type.{i}.avg_sf"] = sum(r.get("sf") or 0 for r in tr) / len(tr)
            v[f"rr.type.{i}.avg_rent"] = (sum(r.get("rent_monthly") or 0 for r in to) / len(to)) if to else 0
            if any(r.get("market_rent_monthly") for r in tr):
                v[f"rr.type.{i}.avg_market"] = sum(r.get("market_rent_monthly") or 0 for r in tr) / len(tr)

    # comps
    comps = a.get("comps", [])
    ppu, psf, cap, dates = [], [], [], []
    for i, c in enumerate(comps):
        inc = comp_include_flag(c)
        v[f"comp.{i}.price"] = c.get("price") or 0
        if inc and unit_asset and c.get("units"):
            v[f"comp.{i}.ppu"] = c["price"] / c["units"]; ppu.append(v[f"comp.{i}.ppu"])
        if inc and c.get("sf"):
            v[f"comp.{i}.psf"] = c["price"] / c["sf"]; psf.append(v[f"comp.{i}.psf"])
        if inc and c.get("noi"):
            v[f"comp.{i}.cap"] = c["noi"] / c["price"]; cap.append(v[f"comp.{i}.cap"])
        if inc:
            dates.append(d(c["sale_date"]))
    for name, arr in (("ppu", ppu), ("psf", psf), ("cap", cap)):
        v[f"comps.{name}.count"] = len(arr)
        if arr:
            v[f"comps.{name}.min"] = min(arr)
            v[f"comps.{name}.median"] = statistics.median(arr)
            v[f"comps.{name}.avg"] = sum(arr) / len(arr)
            v[f"comps.{name}.max"] = max(arr)
    v["comps.count"] = len(dates)
    if dates:
        v["src.comps.date_min"] = min(dates)
        v["src.comps.date_max"] = max(dates)
    if v.get("p.units") and ppu:
        for s in ("min", "median", "max"):
            v[f"ci.ppu.{s}"] = v[f"comps.ppu.{s}"] * v["p.units"]
    if v.get("p.sf") and psf:
        for s in ("min", "median", "max"):
            v[f"ci.psf.{s}"] = v[f"comps.psf.{s}"] * v["p.sf"]

    # valuation
    for i, cr in enumerate(asm.get("cap_rates", [])):
        r = cr["rate"]
        v[f"cap.{i}.rate"] = r
        if r and r > 0:
            if "noi.reported" in v:
                v[f"val.rep.{i}"] = v["noi.reported"] / r
            if "noi.adjusted" in v:
                v[f"val.adj.{i}"] = v["noi.adjusted"] / r
                if v.get("p.units"):
                    v[f"val.adj.{i}.per_unit"] = v[f"val.adj.{i}"] / v["p.units"]
                if v.get("p.sf"):
                    v[f"val.adj.{i}.per_sf"] = v[f"val.adj.{i}"] / v["p.sf"]
                if f"val.rep.{i}" in v:
                    v[f"val.addback.{i}"] = v[f"val.adj.{i}"] - v[f"val.rep.{i}"]
    n = len(asm.get("cap_rates", []))
    for i in range(n - 1):
        if f"val.adj.{i}" in v and f"val.adj.{i+1}" in v:
            v[f"val.adj.step.{i}"] = v[f"val.adj.{i}"] - v[f"val.adj.{i+1}"]
            v[f"cap.step_bp.{i}"] = round((v[f"cap.{i+1}.rate"] - v[f"cap.{i}.rate"]) * 10000, 6)
    g = asm.get("guidance")
    if g:
        for s in ("low", "high"):
            x = g[s]
            v[f"g.{s}"] = x
            if v.get("p.units"):
                v[f"g.{s}.per_unit"] = x / v["p.units"]
            if v.get("p.sf"):
                v[f"g.{s}.per_sf"] = x / v["p.sf"]
            if "noi.reported" in v:
                v[f"g.{s}.cap_rep"] = v["noi.reported"] / x
            if "noi.adjusted" in v:
                v[f"g.{s}.cap_adj"] = v["noi.adjusted"] / x
    return v


# --------------------------------------------------------------------------
# VALIDATION / PREFLIGHT
# --------------------------------------------------------------------------
def validate(a):
    """Return (mode, issues). issues: list of dicts severity/code/message."""
    iss = []
    def add(sev, code, msg):
        iss.append({"severity": sev, "code": code, "message": msg})

    p = a.get("property") or {}
    if not p.get("name"):
        add("BLOCKER", "no_identity", "Subject property name/identity not established.")
    ac = str(p.get("asset_class", "")).lower()
    if ac not in ASSET_CLASSES:
        add("BLOCKER", "asset_class", f"Asset class '{ac}' not supported or not confirmed "
            "(multifamily, industrial, retail, office, mixed-use).")
    if not (p.get("units") or p.get("rentable_sf") or (a.get("rent_roll") or {}).get("rows")):
        add("BLOCKER", "no_size", "No unit count or square footage supplied.")
    t = a.get("t12") or {}
    if not (t.get("revenue") and t.get("expenses")):
        add("BLOCKER", "no_financials", "No usable operating statement (revenue and expenses). "
            "Ask for a T-12; a scenario-only draft needs explicit broker instruction.")
    if t.get("basis") and "annualiz" in t["basis"].lower():
        add("HIGH", "annualized", "Financial basis is annualized, not actual T-12; label every figure accordingly.")
    if t.get("months") and any(not str(x or "").strip() or str(x).lower() == "none" for x in t["months"]):
        add("BLOCKER", "month_labels", "Some T-12 month labels are blank - the header row was probably misread. Re-read the statement header.")
    if t.get("months"):
        for ln in t.get("revenue", []) + t.get("expenses", []):
            if ln.get("values") and len(ln["values"]) != len(t["months"]):
                add("BLOCKER", "month_count", f"Line '{ln['name']}' has {len(ln['values'])} months, expected {len(t['months'])}.")
    v = compute(a) if not any(i["code"] in ("no_financials", "month_count") for i in iss) else {}
    rt = t.get("reported_totals") or {}
    tol = rt.get("tolerance", 1)
    for k, key in (("egi", "t12.egi"), ("opex", "t12.opex"), ("noi", "noi.reported")):
        if rt.get(k) is not None and key in v and abs(v[key] - rt[k]) > tol:
            res = (t.get("resolution") or "").strip()
            add("HIGH" if res else "BLOCKER", "t12_tie",
                f"T-12 {k.upper()} recomputed {v[key]:,.0f} vs source-reported {rt[k]:,.0f} "
                f"(diff {v[key]-rt[k]:,.0f}). " + (f"Broker resolution: {res}" if res else
                "Do not choose a number; ask the broker to resolve."))
    rr = a.get("rent_roll") or {}
    unit_asset = is_unit_asset(a)
    if rr.get("rows"):
        if unit_asset and p.get("units") and len(rr["rows"]) != p["units"]:
            add("HIGH", "unit_count", f"Rent roll lists {len(rr['rows'])} units; property overview states {p['units']}.")
        if p.get("rentable_sf") and abs(v.get("rr.sf", 0) - p["rentable_sf"]) > 1:
            add("MEDIUM", "sf_mismatch", f"Rent roll SF {v.get('rr.sf',0):,.0f} vs stated {p['rentable_sf']:,.0f}.")
        if not rr.get("as_of"):
            add("MEDIUM", "rr_date", "Rent roll as-of date missing.")
        if rr.get("as_of") and t.get("period_end") and rr["as_of"] != t["period_end"]:
            add("LOW", "date_gap", f"Rent roll as of {rr['as_of']} vs T-12 end {t['period_end']}; acknowledge timing difference.")
        if not unit_asset and any(not r.get("lease_type") for r in rr["rows"]
                                  if str(r.get("status", "")).lower().startswith("occ")):
            add("MEDIUM", "lease_basis", "Lease basis (NNN / modified gross / gross) not stated for every lease; do not assume NNN.")
    else:
        add("MEDIUM", "no_rent_roll", "No rent roll supplied; occupancy and rollover exhibits will be omitted.")
    comps = a.get("comps", [])
    closed = [c for c in comps if comp_status(c) == "closed"]
    if not comps:
        add("HIGH", "no_comps", "No sales comps supplied. Do not invent comps; analysis is PRELIMINARY / LIMITED.")
    for c in comps:
        st = comp_status(c)
        cid = c.get("id") or c.get("name")
        if st == "listing":
            add("MEDIUM", "listing", f"Comp {cid} is a listing/asking price ({c.get('status')}); shown separately, excluded from sold-comp statistics.")
        elif st == "unknown":
            add("HIGH", "comp_status", f"Comp {cid} transaction status unclear ('{c.get('status')}'); excluded until confirmed as closed.")
        if st == "closed" and not c.get("sale_date"):
            add("HIGH", "comp_date", f"Comp {cid} has no sale date; excluded from metrics until supplied.")
        if st == "closed" and not c.get("price"):
            add("HIGH", "comp_price", f"Comp {cid} has no sale price; excluded.")
        if st == "closed" and unit_asset and not c.get("units"):
            add("MEDIUM", "comp_units", f"Comp {cid} has no unit count; excluded from $/unit.")
        if st == "closed" and not c.get("sf"):
            add("LOW", "comp_sf", f"Comp {cid} has no building SF; excluded from $/SF.")
        if c.get("noi") and not c.get("noi_basis_verified"):
            add("MEDIUM", "comp_noi_basis", f"Comp {cid} NOI basis unverified; its cap rate is reference only.")
        if c.get("asset_class") and ac and c["asset_class"].lower().split()[0] not in ac and ac not in c["asset_class"].lower():
            add("MEDIUM", "comp_asset", f"Comp {cid} asset class '{c['asset_class']}' differs from subject '{ac}'.")
    if comps and not [c for c in closed if comp_include_flag(c)]:
        add("HIGH", "no_valid_comps", "No closed, dated comps remain after validation.")
    asm = a.get("assumptions", {})
    caps = asm.get("cap_rates", [])
    if not caps:
        add("HIGH", "no_cap", "No cap rate supplied or approved. Ask the broker; never use a market rate from memory. "
            "Without one, income values are scenario-only.")
    for c in caps:
        r = c.get("rate")
        if not isinstance(r, (int, float)) or r <= 0 or r >= 0.25:
            add("BLOCKER", "bad_cap", f"Invalid cap rate {r!r}; must be a decimal between 0 and 0.25 (e.g. 0.0525).")
        if c.get("source", "").lower().startswith(("market", "claude", "model")):
            add("BLOCKER", "cap_source", "Cap rate source must be the broker, not model memory or 'market'.")
    if caps and not asm.get("cap_rates_market_supported"):
        add("HIGH", "cap_support", "Cap rates are not stated as market-supported by broker evidence; label as hypothetical/broker scenarios.")
    if str(p.get("state", "")).upper() in ("CA", "CALIFORNIA"):
        add("MEDIUM", "ca_tax", "California asset: property taxes may be reassessed on transfer (Prop 13). "
            "No broker estimate supplied - flag, do not model.")
    for ph in (a.get("deck") or {}).get("photos", []):
        if ph.get("synthetic"):
            add("LOW", "synthetic_photo", f"Photo {ph.get('path','')} is AI-generated/illustrative; label on slide and replace before distribution.")
            break
    if ac == "office":
        add("MEDIUM", "office_tilc", "Office: TI/LC exposure and rollover are not modeled; flag unless broker supplies lease cost data.")
    if ac == "retail":
        rec = [l for l in t.get("revenue", []) if "recover" in (l.get("group", "") + l["name"]).lower()
               or "reimburs" in (l.get("group", "") + l["name"]).lower()]
        if not rec:
            add("MEDIUM", "retail_recoveries", "Retail: no expense-recovery income identified; confirm lease structure.")
        add("LOW", "retail_pct_rent", "Retail: percentage rent, co-tenancy and anchor terms not evaluated unless supplied.")
    if ac == "mixed-use" and not a.get("segments"):
        add("HIGH", "mixed_segments", "Mixed-use: income/area not segmented; combined view is provisional.")
    if ac in ("industrial", "retail", "office") and rr.get("rows"):
        if v.get("rr.top_share", 0) >= 0.4:
            add("MEDIUM", "concentration", f"Largest lease is {v['rr.top_share']:.0%} of in-place rent; tenant concentration risk.")
    for ex in a.get("exceptions", []):
        if ex.get("severity", "").upper() == "BLOCKER" and ex.get("status", "").upper().startswith("UNRESOLVED"):
            add("BLOCKER", "custom", ex["issue"])

    blockers = [i for i in iss if i["severity"] == "BLOCKER"]
    if blockers:
        mode = "BLOCKED"
    elif any(i["code"] in ("no_comps", "no_valid_comps", "no_cap") for i in iss):
        mode = "PRELIMINARY / LIMITED"
    else:
        mode = "READY FOR BROKER APPROVAL"
    return mode, iss


def status_label(a):
    """Human-readable status for checklist / workbook, distinguishing pre- and post-approval."""
    mode, _ = validate(a)
    ap = a.get("approval") or {}
    if not approval_ok(a):
        return mode + " (assumptions NOT yet approved)"
    basis = ("cap rates market-supported per broker" if a.get("assumptions", {}).get("cap_rates_market_supported")
             else "valuation rests on broker-approved scenario cap rates, not market-supported evidence")
    pre = "PRELIMINARY / LIMITED draft" if mode.startswith("PRELIMINARY") else "Broker-approved draft"
    return f"{pre} - assumptions approved by {ap.get('approved_by')} on {ap.get('date')}; {basis}"


# ---------------------------------------------------------------- approval gate
# V1.2.1 keeps every V1.2 requirement and adds: the broker's words must actually
# express approval (not "ok"/"thanks"/the original request), and every cap rate
# and the guidance range must appear in the broker's own words (user_response, or
# approval.cap_rate_quote when the broker gave the rates in an earlier message).
_APPROVE = re.compile(r"\b(approve[sd]?|approval|proceed|go ahead|confirmed?|green light|build (it|the bov|the deck))\b", re.I)
_NEGATE = re.compile(r"\b(do not|don't|dont|not|no|never|cannot|can't|hold off|wait)\b[^.;!?]{0,25}\b(approve[sd]?|proceed|go ahead|build|yet)\b|\bhold off\b|\bnot yet\b", re.I)


def _quote_numbers(text):
    """Numbers stated in the broker's words: ({rates as decimals}, {dollar amounts})."""
    t = (text or "").replace(",", "")
    rates, money = set(), set()
    for m in re.finditer(r"(\d+(?:\.\d+)?)\s*(%|percent|bps?|basis points)?", t, re.I):
        x, unit = float(m.group(1)), (m.group(2) or "").lower()
        if unit.startswith("b"):
            rates.add(round(x / 10000, 6))
        elif unit in ("%", "percent") or 1 <= x <= 15:
            rates.add(round(x / 100, 6))
    for m in re.finditer(r"\$?\s*(\d+(?:\.\d+)?)\s*(k|thousand|m|mm|mil|million|b|bn|billion)?\b", t, re.I):
        x, unit = float(m.group(1)), (m.group(2) or "").lower()
        mult = {"k": 1e3, "thousand": 1e3, "m": 1e6, "mm": 1e6, "mil": 1e6, "million": 1e6, "b": 1e9, "bn": 1e9, "billion": 1e9}.get(unit, 1)
        money.add(round(x * mult))
    return rates, money


def approval_problems(a):
    ap = a.get("approval") or {}
    probs = []
    resp = str(ap.get("user_response", "")).strip()
    if ap.get("approved") is not True:
        probs.append("approval.approved is not true")
    if not resp:
        probs.append("approval.user_response is empty - it must hold the broker's own words")
    if not ap.get("date") or not ap.get("approved_by"):
        probs.append("approval.date / approval.approved_by missing")
    if resp:
        if not _APPROVE.search(resp):
            probs.append(f"broker reply does not state approval (\"{resp[:60]}\"); a vague acknowledgment is not approval")
        if _NEGATE.search(resp):
            probs.append(f"broker reply contains a negation/hold (\"{_NEGATE.search(resp).group(0)}\") - ask again")
    quote = resp + " " + str(ap.get("cap_rate_quote", ""))
    rates, money = _quote_numbers(quote)
    asm = a.get("assumptions", {})
    for c in asm.get("cap_rates", []):
        if isinstance(c.get("rate"), (int, float)) and round(c["rate"], 6) not in rates:
            probs.append(f"cap rate {c['rate']:.2%} does not appear in the broker's words (user_response or cap_rate_quote)")
    g = asm.get("guidance")
    if g:
        for k in ("low", "high"):
            v = g.get(k)
            if isinstance(v, (int, float)) and not any(abs(v - m) <= max(1, abs(v) * 0.0005) for m in money):
                probs.append(f"guidance {k} {v:,.0f} does not appear in the broker's words")
    return probs


def approval_ok(a):
    return not approval_problems(a)


# ---------------------------------------------------------------- escalation tiers
APPROVAL_CODES = {"no_cap", "cap_support"}


def issue_tier(i):
    if i.get("severity") == "BLOCKER":
        return "BLOCKING"
    if i.get("code") in APPROVAL_CODES:
        return "REQUIRES APPROVAL"
    return "NON-BLOCKING REVIEW"


def exception_tier(e):
    sev, st = str(e.get("severity", "")).upper(), str(e.get("status", "")).upper()
    if sev == "BLOCKER" and st.startswith("UNRESOLVED"):
        return "BLOCKING"
    if st.startswith("APPROVED") or "APPROV" in str(e.get("action", "")).upper() and st.startswith("UNRESOLVED"):
        return "REQUIRES APPROVAL"
    return "NON-BLOCKING REVIEW"
