# Approval checkpoint (V1.2.1) and handoff

The checkpoint is a user-interface step on top of an enforced gate. Short does not mean weaker: `bov.py build` still refuses to run without a valid explicit approval (see "Enforcement" below).

## Privacy line (once, first reply only, above the checkpoint)
> Only use files you're permitted to share with your firm's approved AI tools.

## Normal checkpoint (send the CHECKPOINT DRAFT from `bov.py preflight`)
Target 100–200 words. Action first. A broker should understand it in 10–15 seconds and answer in one sentence.

```
## ACTION REQUIRED: Approve BOV assumptions
**[Property]** · [units] · [SF] · [mode if PRELIMINARY]

Reported NOI ([basis]): **$X**
Proposed adjustment: **+$Y** [short reason]        (several → one line each, never only a net figure)
Adjusted NOI: **$Z**

**Please provide:**
**1. Cap rates:** Low / Base / High (comp reference + basis, if any).   ← omit if the broker already gave rates
**2. Approval:** Approve or change [the adjustment(s)] and remaining assumptions ([reserves; mgmt fee; comps used]).

Pricing guidance: optional.                         ← omit if already given

**Items flagged** (full detail in the QA checklist):
- [max 3 one-line, unresolved, material items]

**Example reply** (format only — figures are placeholders): "Approved. Cap rates X.XX% / X.XX% (base) / X.XX%."
```

Rules:
- Use the numbers exactly as preflight printed them. Never retype or round differently.
- Do not include: a file inventory, an eight-row assumption table, the full discrepancy list, image detail, or repeated warnings. They belong in the QA checklist.
- Ask only for what is missing. Cap rates already supplied → show them as "Cap rates (yours)" with the resulting range; do not ask again. Earlier explicit approval in the same conversation → respect its scope and ask only about what changed.
- Do not ask the broker to approve irrelevant assumptions or to answer item by item.
- Example values are placeholders and must be labeled; never treat an example as the broker's rates.

## Escalation tiers
| Tier | Meaning | Where it goes |
|---|---|---|
| **BLOCKING** | Missing or conflicting data that prevents a reliable calculation or would need an unsupported assumption (T-12 does not tie to its own totals, no financials, unreadable key table, unit count conflict that changes the math). | Checkpoint, in full, with both values and what resolves it. No approval is requested until resolved. Never shortened, never deferred to the checklist. |
| **REQUIRES APPROVAL** | Broker decisions: NOI adjustments, reserves, cap rates, guidance, normalization choices. | The two "Please provide" lines. |
| **NON-BLOCKING REVIEW** | Disclosable matters: conflicting notes that do not change the math, synthetic photos, CA reassessment, unverified comp NOI basis, image resolution. | Up to three one-line "Items flagged"; full detail in the QA checklist. |

## BLOCKED checkpoint
```
## ACTION REQUIRED: Resolve before I can value this
**[Property]** — analysis is **BLOCKED**. Nothing will be built until these are resolved:
1. [issue with both values and both sources]
Reply with the correct figure or source for each item (or tell me which file is authoritative).
```

## Enforcement (application-level, unchanged in strength)
`build` refuses unless `approval` has `approved: true`, `approved_by`, `date`, and `user_response` = the broker's words, AND (new in V1.2.1):
- the words state approval ("approve", "approved", "proceed", "go ahead", "confirm"), with no negation or hold ("not yet", "don't proceed", "wait");
- every cap rate and both guidance figures appear in the broker's own words (`user_response`, or `approval.cap_rate_quote` holding the earlier message where the broker supplied them).
"OK", "thanks", "looks good", silence, or the original "make a BOV" request do not pass.

## Handoff message (after a passing build)
```
Built [Property] BOV package — [mode], assumptions approved by you on [date].
Key figures: reported NOI $… → adjusted $…; income range $…–$…; guidance $…–$…
Checks: workbook [x]/[x] vs independent calc; deck [y]/[y] numbers traced; visual QA [n] checks, 0 FAIL.
Review first: [top 3 open items] · Images: [one line if any SOFT/POOR or framed cover]
The deck does not update when you edit the workbook. Not opened in Microsoft PowerPoint/Excel; chart labels were verified by geometry modelling and LibreOffice rendering only.
```
