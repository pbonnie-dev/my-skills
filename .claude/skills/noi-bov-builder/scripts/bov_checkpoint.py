"""Short, action-first broker approval checkpoint (V1.2.1).

Produces the message Claude sends at the approval pause. Numbers come from the
same independent calculation as preflight (bov_model.compute), never retyped.
Ordinary case: ~100-200 words. A BLOCKING case is never shortened: every
blocker is shown with both values and what resolves it, and nothing is asked
for approval until it is resolved.

Adapts to what the broker has already supplied:
  * cap rates already given  -> shown as "yours", not asked for again
  * guidance absent          -> optional
  * several adjustments      -> each listed with amount and short reason
  * reserves                 -> shown only when proposed (non-zero)
"""
import re
import bov_model as M


def _usd(x):
    return ("−" if x < 0 else "") + f"${abs(x):,.0f}"


def _signed(x):
    return ("+" if x >= 0 else "−") + f"${abs(x):,.0f}"


def _short(text, n=70):
    t = re.split(r"[;.]\s", str(text or ""))[0].strip()
    return t if len(t) <= n else t[: n - 1].rsplit(" ", 1)[0] + "…"


def _flag_line(e):
    t = e.get("client_facing") or e.get("short") or _short(e.get("issue", ""), 110)
    return t[0].upper() + t[1:] if t else ""


def build(a):
    mode, iss = M.validate(a)
    p = a["property"]
    L = []
    w = L.append
    blockers = [i for i in iss if i["severity"] == "BLOCKER"]
    blk_ex = [e for e in a.get("exceptions", []) if M.exception_tier(e) == "BLOCKING"]
    if blockers or blk_ex:
        w("## ACTION REQUIRED: Resolve before I can value this")
        w(f"**{p.get('name','Subject property')}** — analysis is **BLOCKED**. Nothing will be built until these are resolved:\n")
        for k, i in enumerate(blockers, 1):
            w(f"{k}. {i['message']}")
        for k, e in enumerate(blk_ex, len(blockers) + 1):
            w(f"{k}. {e.get('issue')} — *Evidence:* {e.get('evidence','')}. *Resolves it:* {e.get('action','')}")
        w("\nReply with the correct figure or source for each item (or tell me which file is authoritative).")
        return "\n".join(L)

    v = M.compute(a)
    asm = a.get("assumptions", {})
    adjs = asm.get("noi_adjustments", [])
    caps = asm.get("cap_rates", [])
    g = asm.get("guidance")
    t = a.get("t12") or {}
    w("## ACTION REQUIRED: Approve BOV assumptions")
    size = []
    if M.is_unit_asset(a) and p.get("units"):
        size.append(f"{p['units']:,} units")
    if p.get("rentable_sf"):
        size.append(f"{p['rentable_sf']:,.0f} SF")
    w(f"**{p.get('name')}**" + (f" · {' · '.join(size)}" if size else "") + (f" · {mode}" if mode.startswith("PRELIMINARY") else ""))
    w("")
    w(f"Reported NOI ({t.get('basis','T-12')}): **{_usd(v['noi.reported'])}**  ")
    if len(adjs) == 1:
        ad = adjs[0]
        w(f"Proposed adjustment: **{_signed(ad['amount'])}** {_short(ad.get('short') or ad['label'], 60)}  ")
    elif adjs:
        w("Proposed adjustments:  ")
        for ad in adjs:
            w(f"- **{_signed(ad['amount'])}** {_short(ad.get('short') or ad['label'], 60)}")
    res = v.get("adj.reserves", 0)
    if abs(res) > 0.5:
        w(f"Reserves: **{_signed(res)}** ({asm.get('reserves_rate')} per {asm.get('reserves_basis','unit')})  ")
    if adjs or abs(res) > 0.5:
        w(f"Adjusted NOI: **{_usd(v['noi.adjusted'])}**")
    w("")
    w("**Please provide:**")
    n = 1
    if caps:
        rates = " / ".join(f"{c['rate']:.2%}" + (" base" if c.get("base") else "") for c in sorted(caps, key=lambda c: c["rate"]))
        lo_i = max(range(len(caps)), key=lambda i: caps[i]["rate"]); hi_i = min(range(len(caps)), key=lambda i: caps[i]["rate"])
        w(f"Cap rates (yours): {rates} → {_usd(v[f'val.adj.{lo_i}'])} – {_usd(v[f'val.adj.{hi_i}'])} on {'adjusted' if adjs or abs(res) > 0.5 else 'reported'} NOI")
    else:
        ref = ""
        if "comps.cap.min" in v:
            ref = (f" (supplied comps show {v['comps.cap.min']:.2%}–{v['comps.cap.max']:.2%}, "
                   + ("NOI basis unverified - reference only" if any(c.get("noi") and not c.get("noi_basis_verified") for c in a.get("comps", [])) else "reference only") + ")")
        w(f"**{n}. Cap rates:** Low / Base / High{ref}.")
        n += 1
    what = "the proposed NOI adjustment" + ("s" if len(adjs) > 1 else "") if adjs else "the underwriting"
    rest = []
    rest.append("reserves " + ("as shown" if abs(res) > 0.5 else "none"))
    rest.append("mgmt fee as reported")
    if a.get("comps"):
        inc = sum(1 for c in a["comps"] if M.comp_include_flag(c))
        rest.append(f"{inc} of {len(a['comps'])} comps used")
    w(f"**{n}. Approval:** Approve or change {what} and remaining assumptions ({'; '.join(rest)}).")
    if not g:
        w("\nPricing guidance: optional.")
    flags = [e for e in a.get("exceptions", []) if M.exception_tier(e) == "NON-BLOCKING REVIEW"
             and str(e.get("status", "")).upper().startswith("UNRESOLVED") and str(e.get("severity", "")).upper() in ("HIGH", "MEDIUM")]
    auto = [i for i in iss if i["code"] in ("ca_tax", "unit_count", "sf_mismatch", "date_gap", "no_comps", "no_valid_comps")]
    lines = [_flag_line(e) for e in flags][:3] + [i["message"].split(".")[0] for i in auto][: max(0, 3 - len(flags))]
    if lines:
        w("\n**Items flagged** (full detail in the QA checklist):")
        for x in lines:
            w(f"- {x}")
    ex = "Approved."
    if not caps:
        ex += " Cap rates X.XX% / X.XX% (base) / X.XX%."
    if not g:
        ex += " Guidance $X.XM–$X.XM."
    w(f"\n**Example reply** *(format only — the figures are placeholders, not a suggestion)*: \"{ex}\"")
    return "\n".join(L)


def word_count(md):
    return len(re.findall(r"[A-Za-z0-9$%][^\s]*", re.sub(r"[*#_`]", "", md)))
