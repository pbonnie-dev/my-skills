"""Build the seven-sheet, formula-driven BOV valuation workbook from analysis.json.

Returns a cell map {oracle_key: "SHEET!$C$12"} so every figure the deck shows can
be read back from a specific recalculated workbook cell.
"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
import bov_model as M

FONT = "Arial"
F_TITLE = Font(name=FONT, size=14, bold=True, color="1A1D21")
F_NOTE = Font(name=FONT, size=9, italic=True, color="6E737A")
F_HDR = Font(name=FONT, size=10, bold=True, color="1A1D21")
F_BODY = Font(name=FONT, size=10, color="1A1D21")
F_BOLD = Font(name=FONT, size=10, bold=True, color="1A1D21")
F_SRC = Font(name=FONT, size=10, color="0000FF")
F_INP = Font(name=FONT, size=10, color="0000FF", bold=True)
F_LINK = Font(name=FONT, size=10, color="00803C")
FILL_HDR = PatternFill("solid", fgColor="EDEBE6")
FILL_SRC = PatternFill("solid", fgColor="F2F2F2")
FILL_INP = PatternFill("solid", fgColor="FFF4C2")
THIN = Border(bottom=Side(style="thin", color="D9D6D0"))
USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
PCT1 = "0.0%"
PCT2 = "0.00%"
DATE = "yyyy-mm-dd"


class WB:
    def __init__(self, analysis):
        self.a = analysis
        self.wb = Workbook()
        self.map = {}
        self.unit = M.is_unit_asset(analysis)

    def sheet(self, name, title, note, widths):
        ws = self.wb.create_sheet(name)
        ws["A1"] = title; ws["A1"].font = F_TITLE
        ws["A2"] = note; ws["A2"].font = F_NOTE
        for i, w in enumerate(widths):
            ws.column_dimensions[L(i + 1)].width = w
        ws.sheet_view.showGridLines = False
        return ws

    def put(self, ws, r, c, val, font=F_BODY, fmt=None, fill=None, key=None, bold=False, wrap=False):
        cell = ws.cell(r, c, val)
        cell.font = F_BOLD if bold and font is F_BODY else font
        if fmt: cell.number_format = fmt
        if fill: cell.fill = fill
        if wrap: cell.alignment = Alignment(wrap_text=True, vertical="top")
        if key: self.map[key] = f"{ws.title}!${L(c)}${r}"
        return cell

    def ref(self, key):
        """Absolute reference string for a mapped key, for use inside formulas."""
        return self.map[key].replace("!", "!")

    def hdr(self, ws, r, labels, c0=1):
        for i, h in enumerate(labels):
            cell = ws.cell(r, c0 + i, h); cell.font = F_HDR; cell.fill = FILL_HDR
            cell.alignment = Alignment(wrap_text=True, vertical="bottom")


def build(a, path):
    W = WB(a)
    wb = W.wb
    wb.remove(wb.active)
    p, t = a["property"], a.get("t12") or {}
    rr = a.get("rent_roll") or {}
    asm = a.get("assumptions", {})
    fict = " | FICTIONAL TEST DATA" if a.get("fictional") else ""
    unit = W.unit

    # ---------------- START_HERE (filled last, created first for tab order) -------
    st = W.sheet("START_HERE", f"{p['name'].upper()} - BOV VALUATION WORKBOOK",
                 "DRAFT - BROKER REVIEW REQUIRED | Not an appraisal" + fict, [44, 70])

    # ---------------- SOURCE_FINANCIALS ----------------
    months = t.get("months", [])
    nm = len(months)
    sf = W.sheet("SOURCE_FINANCIALS", "SOURCE FINANCIALS - untouched figures copied from supplied files",
                 "Blue text on grey = SOURCE FACT copied from the broker's files. Do not edit; make changes on ASSUMPTIONS." + fict,
                 [34, 26] + [11] * nm + [13, 60, 14])
    sf["A3"] = f"T-12 source: {t.get('source','')} | Period {t.get('period_start','')} to {t.get('period_end','')} | Basis: {t.get('basis','')}"
    sf["A3"].font = F_NOTE
    TC = 3 + nm  # total column
    W.hdr(sf, 5, ["Account", "Category (deck group)"] + list(months) + ["T-12 Total", "Source reference", "Status"])
    r = 6
    rev_rows, exp_rows = [], []

    def tline(ln, r, key):
        W.put(sf, r, 1, ln["name"]); W.put(sf, r, 2, ln.get("group") or ln["name"])
        if ln.get("values"):
            for j, x in enumerate(ln["values"]):
                W.put(sf, r, 3 + j, x, F_SRC, USD, FILL_SRC)
            W.put(sf, r, TC, f"=SUM({L(3)}{r}:{L(2+nm)}{r})", fmt=USD, key=key)
        else:
            W.put(sf, r, TC, M.line_total(ln), F_SRC, USD, FILL_SRC, key=key)
        W.put(sf, r, TC + 1, ln.get("source", ""), F_NOTE)
        W.put(sf, r, TC + 2, "SOURCE FACT", F_NOTE)

    for i, ln in enumerate(t.get("revenue", [])):
        tline(ln, r, f"src.rev.{i}"); rev_rows.append(r); r += 1
    egi_r = r
    W.put(sf, r, 1, "EFFECTIVE GROSS INCOME", bold=True)
    for c in list(range(3, 3 + nm)) + [TC]:
        W.put(sf, r, c, f"=SUM({L(c)}{rev_rows[0]}:{L(c)}{rev_rows[-1]})", fmt=USD, bold=True)
    W.put(sf, r, TC + 2, "CALCULATED", F_NOTE)
    r += 2
    W.put(sf, r, 1, "PROPERTY OPERATING EXPENSES", bold=True); r += 1
    for i, ln in enumerate(t.get("expenses", [])):
        tline(ln, r, f"src.exp.{i}"); exp_rows.append(r); r += 1
    opx_r = r
    W.put(sf, r, 1, "TOTAL OPERATING EXPENSES", bold=True)
    for c in list(range(3, 3 + nm)) + [TC]:
        W.put(sf, r, c, f"=SUM({L(c)}{exp_rows[0]}:{L(c)}{exp_rows[-1]})", fmt=USD, bold=True)
    W.put(sf, r, TC + 2, "CALCULATED", F_NOTE)
    r += 2
    noi_r = r
    W.put(sf, r, 1, "REPORTED PROPERTY NOI", bold=True)
    for j, c in enumerate(list(range(3, 3 + nm)) + [TC]):
        W.put(sf, r, c, f"={L(c)}{egi_r}-{L(c)}{opx_r}", fmt=USD, bold=True,
              key=(f"t12.month.{j}.noi" if j < nm else None))
    W.put(sf, r, TC + 1, "Actual basis, no adjustments. Excludes debt service, income taxes, depreciation, reserves.", F_NOTE)
    r += 2
    rt = t.get("reported_totals") or {}
    W.put(sf, r, 1, "Totals as reported in the source file (for tie-out)", bold=True); r += 1
    for k, lab in (("egi", "Source-reported EGI"), ("opex", "Source-reported total OpEx"), ("noi", "Source-reported NOI")):
        W.put(sf, r, 1, lab)
        if rt.get(k) is not None:
            W.put(sf, r, TC, rt[k], F_SRC, USD, FILL_SRC, key=f"t12.src.{k}")
            W.put(sf, r, TC + 1, rt.get("source", ""), F_NOTE)
        else:
            W.put(sf, r, TC + 1, "Not stated in source", F_NOTE)
        r += 1
    sf.freeze_panes = "C6"

    # Rent roll
    rows = rr.get("rows", [])
    RR = {}
    if rows:
        r += 2
        W.put(sf, r, 1, f"RENT ROLL - {rr.get('source','')}", bold=True); r += 1
        W.put(sf, r, 1, "Run-rate snapshot, NOT historical T-12 collections. " + (rr.get("market_rent_label") or ""), F_NOTE); r += 1
        W.put(sf, r, 1, "As-of date"); W.put(sf, r, 3, M.d(rr.get("as_of")), F_SRC, DATE, FILL_SRC, key="src.rr.as_of")
        asof = f"$C${r}"; r += 2
        W.hdr(sf, r, ["Unit / suite", "Type / plan", "Rentable SF", "Status", "Contract rent ($/mo)", "Market rent ($/mo)",
                      "Lease start", "Lease end", "Lease type", "Other income ($/mo)", "Notes", "Occupied rent ($/mo)",
                      "Months to expiry", "Lease end year", "WALT weight", "Source row", "Occupied lease end", "Rent $/SF/yr"])
        r += 1
        r0 = r
        for x in rows:
            vals = [x.get("id"), x.get("type"), x.get("sf"), x.get("status"), x.get("rent_monthly") or None,
                    x.get("market_rent_monthly"), M.d(x.get("lease_start")), M.d(x.get("lease_end")),
                    x.get("lease_type"), x.get("other_monthly"), x.get("notes")]
            for j, v in enumerate(vals):
                if v is None or v == "":
                    continue
                W.put(sf, r, 1 + j, v, F_SRC, DATE if isinstance(v, dt.date) else (USD if j in (4, 5, 9) else None), FILL_SRC)
            W.put(sf, r, 12, f'=IF(LEFT(D{r},3)="Occ",E{r},0)', fmt=USD)
            W.put(sf, r, 13, f'=IF(H{r}="","",(YEAR(H{r})-YEAR({asof}))*12+MONTH(H{r})-MONTH({asof}))')
            W.put(sf, r, 14, f'=IF(H{r}="","",YEAR(H{r}))')
            W.put(sf, r, 15, f'=IF(AND(L{r}>0,ISNUMBER(M{r})),L{r}*MAX(M{r},0),0)', fmt=USD)
            W.put(sf, r, 16, x.get("source", ""), F_NOTE)
            W.put(sf, r, 17, f'=IF(AND(LEFT(D{r},3)="Occ",ISNUMBER(H{r})),H{r},"")', fmt=DATE)
            W.put(sf, r, 18, f'=IF(AND(L{r}>0,C{r}>0),L{r}*12/C{r},"")', fmt=USD2, key=f"rr.row.{r-r0}.psf_yr")
            r += 1
        r1 = r - 1
        rg = lambda c: f"${c}${r0}:${c}${r1}"
        r += 1
        W.put(sf, r, 1, "Rent roll summary (formulas)", bold=True); r += 1

        def s(label, formula, key, fmt=None):
            nonlocal r
            W.put(sf, r, 1, label); W.put(sf, r, 3, formula, fmt=fmt, key=key); W.put(sf, r, 4, "CALCULATED", F_NOTE); r += 1

        s("Total units / suites", f"=COUNTA({rg('A')})", "rr.units")
        s("Occupied", f'=COUNTIF({rg("D")},"Occ*")', "rr.occupied")
        s("Vacant", f'=COUNTIF({rg("D")},"Vac*")', "rr.vacant")
        s("Occupancy (by count)", f"=IFERROR({W.map['rr.occupied'].split('!')[1]}/{W.map['rr.units'].split('!')[1]},0)", "rr.occ_units", PCT1)
        s("Total rentable SF", f"=SUM({rg('C')})", "rr.sf", "#,##0")
        s("Occupied SF", f'=SUMIF({rg("D")},"Occ*",{rg("C")})', "rr.occ_sf", "#,##0")
        c = lambda k: W.map[k].split("!")[1]
        s("Occupancy (by SF)", f"=IFERROR({c('rr.occ_sf')}/{c('rr.sf')},0)", "rr.occ_sf_pct", PCT1)
        s("Monthly occupied contract rent", f"=SUM({rg('L')})", "rr.rent_monthly", USD)
        s("Annualized occupied contract rent (run-rate, NOT T-12)", f"={c('rr.rent_monthly')}*12", "rr.rent_annual", USD)
        s("Monthly market rent on vacant units (estimate)", f'=SUMIF({rg("D")},"Vac*",{rg("F")})', "rr.vac_market_monthly", USD)
        s("Monthly GPR incl. vacant at market (run-rate)", f"={c('rr.rent_monthly')}+{c('rr.vac_market_monthly')}", "rr.gpr_monthly", USD)
        s("Annualized GPR run-rate (NOT T-12 income)", f"={c('rr.gpr_monthly')}*12", "rr.gpr_annual", USD)
        s("Average occupied rent ($/mo)", f"=IFERROR({c('rr.rent_monthly')}/{c('rr.occupied')},0)", "rr.avg_rent", USD)
        s("Average occupied rent ($/SF/mo)", f"=IFERROR({c('rr.rent_monthly')}/{c('rr.occ_sf')},0)", "rr.avg_rent_psf_month", USD2)
        s("Average occupied rent ($/SF/yr)", f"=IFERROR({c('rr.rent_monthly')}*12/{c('rr.occ_sf')},0)", "rr.avg_rent_psf_year", USD2)
        if any(x.get("market_rent_monthly") for x in rows if str(x.get("status", "")).lower().startswith("occ")):
            s("Loss-to-lease, occupied ($/mo, vs. stated market)", f'=SUMIF({rg("D")},"Occ*",{rg("F")})-{c("rr.rent_monthly")}', "rr.ltl_monthly", USD)
            s("Loss-to-lease % of occupied market rent", f'=IFERROR({c("rr.ltl_monthly")}/SUMIF({rg("D")},"Occ*",{rg("F")}),0)', "rr.ltl_pct", PCT1)
        s("Other income in rent roll ($/mo)", f"=SUM({rg('J')})", "rr.other_monthly", USD)
        s("Rows with 'renew' in notes", f'=COUNTIF({rg("K")},"*renew*")', "rr.renewal_flags")
        s("Largest single lease share of in-place rent", f"=IFERROR(MAX({rg('L')})/{c('rr.rent_monthly')},0)", "rr.top_share", PCT1)
        if rr.get("as_of"):
            s("Occupied leases expiring 0-3 months", f'=COUNTIFS({rg("D")},"Occ*",{rg("M")},"<=3")', "rr.exp.0_3")
            s("Occupied leases expiring 4-6 months", f'=COUNTIFS({rg("D")},"Occ*",{rg("M")},">=4",{rg("M")},"<=6")', "rr.exp.4_6")
            s("Occupied leases expiring 7-12 months", f'=COUNTIFS({rg("D")},"Occ*",{rg("M")},">=7",{rg("M")},"<=12")', "rr.exp.7_12")
            s("Occupied leases expiring >12 months", f'=COUNTIFS({rg("D")},"Occ*",{rg("M")},">12")', "rr.exp.gt12")
            s("Occupied leases with no end date (MTM/unknown)", f'=COUNTIFS({rg("D")},"Occ*",{rg("H")},"")', "rr.exp.nodate")
            s("Occupied leases expiring within 6 months", f"={c('rr.exp.0_3')}+{c('rr.exp.4_6')}", "rr.exp.within6")
            s("Weighted avg remaining lease term (yrs, by rent)", f"=IFERROR(SUM({rg('O')})/{c('rr.rent_monthly')}/12,0)", "rr.walt_years", "0.0")
            s("Earliest occupied lease end", f'=IF(COUNT({rg("Q")})=0,"",MIN({rg("Q")}))', "src.rr.first_expiry", DATE)
            s("Leases ending on that earliest date", f'=COUNTIF({rg("Q")},{c("src.rr.first_expiry")})', "rr.exp.first_count")
            for k in range(6):
                s(f"Occupied SF expiring in year {k+1} (calendar)", f'=SUMIFS({rg("C")},{rg("D")},"Occ*",{rg("N")},YEAR({asof})+{k})', f"rr.expyr.{k}.sf", "#,##0")
        types = []
        for x in rows:
            if x.get("type") not in types:
                types.append(x.get("type"))
        r += 1
        W.hdr(sf, r, ["Type / plan", "Count", "Avg SF", "Avg occupied rent", "Avg market rent"]); r += 1
        for i, ty in enumerate(types):
            W.put(sf, r, 1, ty)
            W.put(sf, r, 2, f'=COUNTIF({rg("B")},A{r})', key=f"rr.type.{i}.count")
            W.put(sf, r, 3, f'=AVERAGEIF({rg("B")},A{r},{rg("C")})', fmt="#,##0", key=f"rr.type.{i}.avg_sf")
            W.put(sf, r, 4, f'=IFERROR(AVERAGEIFS({rg("E")},{rg("B")},A{r},{rg("D")},"Occ*"),0)', fmt=USD, key=f"rr.type.{i}.avg_rent")
            if any(x.get("market_rent_monthly") for x in rows if x.get("type") == ty):
                W.put(sf, r, 5, f'=AVERAGEIF({rg("B")},A{r},{rg("F")})', fmt=USD, key=f"rr.type.{i}.avg_market")
            r += 1

    # ---------------- ASSUMPTIONS ----------------
    asw = W.sheet("ASSUMPTIONS", "ASSUMPTIONS - broker-approved inputs (edit yellow cells; formulas downstream recalculate)",
                  "Cap rates and pricing here are BROKER assumptions, not observed market rates unless the broker documented market support." + fict,
                  [48, 26, 30, 70, 34])
    W.hdr(asw, 4, ["Item", "Value", "Status", "Basis / source", "Approved by / date"])
    ap = a.get("approval") or {}
    appr = f"{ap.get('approved_by','')} - {ap.get('date','')}" if ap.get("approved") else "NOT APPROVED"
    r = 5
    for lab, val in (("Property name", p.get("name")), ("Address", p.get("address")), ("Asset class", p.get("asset_description") or p.get("asset_class")),
                     ("Year built", p.get("year_built")), ("Renovated", p.get("renovated")), ("Site", p.get("site")), ("Parking", p.get("parking")),
                     ("Units (as stated in property overview)", p.get("units")), ("Rentable SF (as stated)", p.get("rentable_sf"))):
        if val in (None, ""):
            continue
        W.put(asw, r, 1, lab); W.put(asw, r, 2, val, F_SRC, "#,##0" if isinstance(val, (int, float)) else None, FILL_SRC,
                                    key={"Units (as stated in property overview)": "p.units_stated", "Rentable SF (as stated)": "p.sf_stated"}.get(lab))
        W.put(asw, r, 3, "SOURCE FACT", F_NOTE); W.put(asw, r, 4, p.get("source", ""), F_NOTE); r += 1
    if unit:
        W.put(asw, r, 1, "Units used in valuation")
        if "rr.units" in W.map:
            W.put(asw, r, 2, f"={W.map['rr.units']}", F_LINK, "#,##0", key="p.units"); W.put(asw, r, 4, "Count of rent-roll units", F_NOTE)
        else:
            W.put(asw, r, 2, p.get("units"), F_INP, "#,##0", FILL_INP, key="p.units")
        W.put(asw, r, 3, "CALCULATED" if "rr.units" in W.map else "SOURCE FACT", F_NOTE); r += 1
    W.put(asw, r, 1, "Rentable SF used in valuation")
    if "rr.sf" in W.map and M.compute(a).get("rr.sf"):
        W.put(asw, r, 2, f"={W.map['rr.sf']}", F_LINK, "#,##0", key="p.sf"); W.put(asw, r, 4, "Sum of rent-roll SF", F_NOTE)
    else:
        W.put(asw, r, 2, p.get("rentable_sf"), F_INP, "#,##0", FILL_INP, key="p.sf")
    W.put(asw, r, 3, "CALCULATED", F_NOTE); r += 1
    W.put(asw, r, 1, "Valuation / analysis date"); W.put(asw, r, 2, M.d(a.get("valuation_date")), F_INP, DATE, FILL_INP)
    W.put(asw, r, 3, "BROKER-APPROVED ASSUMPTION", F_NOTE); W.put(asw, r, 5, appr, F_NOTE); r += 2

    W.put(asw, r, 1, "NOI normalization adjustments (+ add / - deduct)", bold=True); r += 1
    adj_cells = []
    for i, adj in enumerate(asm.get("noi_adjustments", [])):
        W.put(asw, r, 1, adj["label"]); W.put(asw, r, 2, adj["amount"], F_INP, USD, FILL_INP, key=f"adj.{i}")
        W.put(asw, r, 3, "BROKER-APPROVED ADJUSTMENT" if ap.get("approved") else "PROPOSED - NOT APPROVED", F_NOTE)
        W.put(asw, r, 4, adj.get("basis", ""), F_NOTE, wrap=True); W.put(asw, r, 5, appr, F_NOTE)
        adj_cells.append(f"$B${r}"); r += 1
    if not adj_cells:
        W.put(asw, r, 1, "(no adjustments)"); W.put(asw, r, 2, 0, F_INP, USD, FILL_INP); adj_cells.append(f"$B${r}"); r += 1
    rb = asm.get("reserves_basis", "unit" if unit else "sf")
    W.put(asw, r, 1, f"Replacement reserves deducted ($/{'unit' if rb=='unit' else 'SF'}/yr)")
    W.put(asw, r, 2, asm.get("reserves_rate", 0) or 0, F_INP, USD2, FILL_INP, key="adj.reserves_rate")
    W.put(asw, r, 3, "BROKER-APPROVED ASSUMPTION", F_NOTE); W.put(asw, r, 4, asm.get("reserves_note", ""), F_NOTE); W.put(asw, r, 5, appr, F_NOTE); r += 1
    for lab, k in (("Management fee treatment", "management_fee"), ("Occupancy / vacancy treatment", "occupancy")):
        if asm.get(k):
            W.put(asw, r, 1, lab); W.put(asw, r, 2, asm[k], F_INP, None, FILL_INP, wrap=True)
            W.put(asw, r, 3, "BROKER-APPROVED ASSUMPTION", F_NOTE); W.put(asw, r, 5, appr, F_NOTE); r += 1
    r += 1
    W.put(asw, r, 1, "Capitalization rates (decimal, > 0)", bold=True)
    W.put(asw, r, 4, asm.get("cap_rate_basis", ""), F_NOTE, wrap=True); r += 1
    dv = DataValidation(type="decimal", operator="between", formula1="0.0001", formula2="0.25",
                        showErrorMessage=True, errorTitle="Invalid cap rate", error="Enter a decimal between 0.0001 and 0.25 (e.g. 0.0525)")
    asw.add_data_validation(dv)
    for i, cr in enumerate(asm.get("cap_rates", [])):
        W.put(asw, r, 1, cr.get("label", f"Scenario {i+1}")); W.put(asw, r, 2, cr["rate"], F_INP, PCT2, FILL_INP, key=f"cap.{i}.rate")
        dv.add(f"B{r}")
        W.put(asw, r, 3, cr.get("source", "broker-supplied").upper(), F_NOTE); W.put(asw, r, 5, appr, F_NOTE); r += 1
    if not asm.get("cap_rates"):
        W.put(asw, r, 1, "No cap rate supplied - income valuation not computed"); r += 1
    r += 1
    g = asm.get("guidance")
    if g:
        for s_ in ("low", "high"):
            W.put(asw, r, 1, f"{g.get('label','Pricing guidance')} - {s_}"); W.put(asw, r, 2, g[s_], F_INP, USD, FILL_INP, key=f"g.{s_}")
            W.put(asw, r, 3, "BROKER-APPROVED ASSUMPTION", F_NOTE); W.put(asw, r, 4, g.get("basis", ""), F_NOTE); W.put(asw, r, 5, appr, F_NOTE); r += 1
    r += 1
    W.put(asw, r, 1, "Approval record", bold=True); r += 1
    for lab, val in (("Approved", "YES" if ap.get("approved") else "NO"), ("Approved by", ap.get("approved_by", "")),
                     ("Date", ap.get("date", "")), ("Broker response", ap.get("user_response", ""))):
        W.put(asw, r, 1, lab); W.put(asw, r, 2, val, wrap=True); r += 1
    asw.freeze_panes = "A5"

    # ---------------- NOI_BRIDGE ----------------
    nb = W.sheet("NOI_BRIDGE", "NOI BRIDGE - reported T-12 to adjusted NOI",
                 f"Green = link to SOURCE_FINANCIALS / ASSUMPTIONS. Period {t.get('period_start','')} to {t.get('period_end','')} ({t.get('basis','')})." + fict,
                 [46, 30, 15, 13, 11, 10, 30])
    W.hdr(nb, 4, ["Line item", "Category", "T-12 amount", "Per unit" if unit else "", "Per SF", "% of EGI", "Status"])
    U = W.map.get("p.units"); S = W.map.get("p.sf")
    r = 5

    def nrow(label, cat, formula, key=None, bold=False, status="", font=F_LINK, egi=None):
        nonlocal r
        W.put(nb, r, 1, label, bold=bold); W.put(nb, r, 2, cat or "", F_NOTE)
        W.put(nb, r, 3, formula, F_BODY if bold or font is None else font, USD, key=key, bold=bold)
        if U: W.put(nb, r, 4, f"=IFERROR(C{r}/{U},0)", fmt=USD, key=(key + ".per_unit") if key else None)
        if S: W.put(nb, r, 5, f"=IFERROR(C{r}/{S},0)", fmt=USD2, key=(key + ".per_sf") if key else None)
        if egi: W.put(nb, r, 6, f"=IFERROR(C{r}/{egi},0)", fmt=PCT1)
        W.put(nb, r, 7, status, F_NOTE)
        r += 1
        return r - 1

    W.put(nb, r, 1, "Operating revenue", bold=True); r += 1
    rl = []
    for i, ln in enumerate(t.get("revenue", [])):
        rl.append(nrow(ln["name"], ln.get("group"), f"={W.map[f'src.rev.{i}']}", key=f"t12.rev.line.{i}", status="SOURCE FACT (linked)"))
    egi_row = r
    nrow("Effective gross income (EGI)", "", f"=SUM(C{rl[0]}:C{rl[-1]})", key="t12.egi", bold=True, status="CALCULATED", egi=f"$C${egi_row}")
    for x in rl:
        nb.cell(x, 6, f"=IFERROR(C{x}/$C${egi_row},0)").number_format = PCT1
    r += 1
    W.put(nb, r, 1, "Property operating expenses", bold=True); r += 1
    el = []
    for i, ln in enumerate(t.get("expenses", [])):
        el.append(nrow(ln["name"], ln.get("group"), f"={W.map[f'src.exp.{i}']}", key=f"t12.exp.line.{i}", status="SOURCE FACT (linked)", egi=f"$C${egi_row}"))
    nrow("Total operating expenses", "", f"=SUM(C{el[0]}:C{el[-1]})", key="t12.opex", bold=True, status="CALCULATED", egi=f"$C${egi_row}")
    r += 1
    nrow("REPORTED T-12 NOI", "", f"=$C${egi_row}-{W.map['t12.opex'].split('!')[1]}", key="noi.reported", bold=True, status="CALCULATED", egi=f"$C${egi_row}")
    r += 1
    W.put(nb, r, 1, "Normalization adjustments", bold=True); r += 1
    ar = []
    for i, adj in enumerate(asm.get("noi_adjustments", [])):
        ar.append(nrow(("(+) " if adj["amount"] >= 0 else "(-) ") + adj["label"], "", f"={W.map[f'adj.{i}']}", key=f"adj.{i}.bridge",
                       status="BROKER-APPROVED" if ap.get("approved") else "PROPOSED"))
    den = U if rb == "unit" and U else S
    nrow("(-) Replacement reserves (rate x " + ("units" if den == U else "SF") + ")", "", f"=-{W.map['adj.reserves_rate']}*{den}", key="adj.reserves",
         status="BROKER-APPROVED ASSUMPTION")
    res_row = r - 1
    adj_sum = "+".join(f"C{x}" for x in ar) if ar else "0"
    nrow("Total adjustments", "", f"={adj_sum}+C{res_row}", key="adj.total", status="CALCULATED")
    nrow("ADJUSTED NOI (valuation basis)", "", f"={W.map['noi.reported'].split('!')[1]}+{W.map['adj.total'].split('!')[1]}", key="noi.adjusted",
         bold=True, status="CALCULATED", egi=f"$C${egi_row}")
    r += 1
    W.put(nb, r, 1, "Summary by category (feeds the deck's T-12 summary)", bold=True); r += 1
    go, _ = M.groups(t.get("revenue", []))
    for i, gname in enumerate(go):
        W.put(nb, r, 1, gname); W.put(nb, r, 3, f'=SUMIF($B${rl[0]}:$B${rl[-1]},A{r},$C${rl[0]}:$C${rl[-1]})', fmt=USD, key=f"t12.rev.grp.{i}")
        W.put(nb, r, 6, f"=IFERROR(C{r}/$C${egi_row},0)", fmt=PCT1, key=f"t12.rev.grp.{i}.pct_egi"); r += 1
    go, _ = M.groups(t.get("expenses", []))
    for i, gname in enumerate(go):
        W.put(nb, r, 1, gname); W.put(nb, r, 3, f'=SUMIF($B${el[0]}:$B${el[-1]},A{r},$C${el[0]}:$C${el[-1]})', fmt=USD, key=f"t12.exp.grp.{i}")
        if U: W.put(nb, r, 4, f"=IFERROR(C{r}/{U},0)", fmt=USD, key=f"t12.exp.grp.{i}.per_unit")
        if S: W.put(nb, r, 5, f"=IFERROR(C{r}/{S},0)", fmt=USD2, key=f"t12.exp.grp.{i}.per_sf")
        W.put(nb, r, 6, f"=IFERROR(C{r}/$C${egi_row},0)", fmt=PCT1, key=f"t12.exp.grp.{i}.pct_egi"); r += 1
    r += 1
    W.put(nb, r, 1, "Key ratios", bold=True); r += 1
    W.put(nb, r, 1, "Operating expense ratio (OpEx / EGI)"); W.put(nb, r, 3, f"=IFERROR({W.map['t12.opex']}/{W.map['t12.egi']},0)", fmt=PCT1, key="t12.opex_ratio"); r += 1
    if nm:
        W.put(nb, r, 1, "Sum of monthly NOIs"); W.put(nb, r, 3, f"=SUM(SOURCE_FINANCIALS!$C${noi_r}:${L(2+nm)}${noi_r})", fmt=USD, key="t12.months_noi_sum"); r += 1
    # adjustment evidence
    for i, adj in enumerate(asm.get("noi_adjustments", [])):
        ev = adj.get("evidence")
        if not (ev and nm):
            continue
        li = next((k for k, x in enumerate(t.get("expenses", [])) if x["name"] == ev["line"]), None)
        if li is None:
            continue
        srow = exp_rows[li]; mc = L(3 + ev["month_index"])
        r += 1
        W.put(nb, r, 1, f"Evidence for adjustment: {adj['label']}", bold=True); r += 1
        W.put(nb, r, 1, f"{ev['line']} in {months[ev['month_index']]}"); W.put(nb, r, 3, f"=SOURCE_FINANCIALS!${mc}${srow}", F_LINK, USD, key=f"adj.{i}.month_total"); r += 1
        W.put(nb, r, 1, "  excluding the adjusted item"); W.put(nb, r, 3, f"=C{r-1}-ABS({W.map[f'adj.{i}']})", fmt=USD, key=f"adj.{i}.month_ex"); r += 1
        W.put(nb, r, 1, f"  average of the other {nm-1} months")
        W.put(nb, r, 3, f"=(SUM(SOURCE_FINANCIALS!$C${srow}:${L(2+nm)}${srow})-C{r-2})/{nm-1}", fmt=USD, key=f"adj.{i}.other_avg"); r += 1
    r += 1
    W.put(nb, r, 1, "Bridge identity: Reported NOI + approved positive adjustments - approved negative adjustments = Adjusted NOI. Source figures are never overwritten.", F_NOTE)
    nb.freeze_panes = "B5"

    # ---------------- SALES_COMPS ----------------
    sc = W.sheet("SALES_COMPS", "SALES COMPARABLES - broker-supplied transactions only",
                 "No comps are sourced by Claude. Metrics compute only when Include = Y and the denominator > 0. Listings are shown separately and never enter statistics." + fict,
                 [11, 26, 34, 14, 16, 12, 12, 14, 8, 10, 8, 12, 9, 13, 11, 11, 36, 34, 40])
    W.hdr(sc, 4, ["Comp ID", "Property", "Address", "Asset class", "Status (as supplied)", "Classified", "Sale date", "Sale price", "Units",
                  "Rentable SF", "Year built", "Sale NOI", "Include? (Y/N)", "Price / unit", "Price / SF", "Cap rate (ref.)", "Cap-rate qualification", "Source", "Notes", "Included sale date"])
    comps = a.get("comps", [])
    closed = [(i, c) for i, c in enumerate(comps) if M.comp_status(c) != "listing"]
    listings = [(i, c) for i, c in enumerate(comps) if M.comp_status(c) == "listing"]
    incv = DataValidation(type="list", formula1='"Y,N"', showErrorMessage=True)
    sc.add_data_validation(incv)
    r = 5

    def crow(i, c, r, is_listing):
        vals = [c.get("id"), c.get("name"), c.get("address"), c.get("asset_class"), c.get("status"),
                {"closed": "Closed sale", "listing": "LISTING / ASKING", "unknown": "UNCLEAR"}[M.comp_status(c)],
                M.d(c.get("sale_date")), c.get("price"), c.get("units"), c.get("sf"), c.get("year_built"), c.get("noi")]
        for j, v in enumerate(vals):
            if v in (None, ""):
                continue
            W.put(sc, r, 1 + j, v, F_SRC if j != 5 else F_BODY, DATE if j == 6 else (USD if j in (7, 11) else ("#,##0" if j in (8, 9) else None)),
                  FILL_SRC if j != 5 else None, key=(f"comp.{i}.price" if j == 7 else None))
        if is_listing:
            W.put(sc, r, 13, "N (listing)")
        else:
            W.put(sc, r, 13, "Y" if M.comp_include_flag(c) else "N", F_INP, None, FILL_INP); incv.add(f"M{r}")
            if unit:
                W.put(sc, r, 14, f'=IF(AND(M{r}="Y",ISNUMBER(I{r}),I{r}>0,ISNUMBER(G{r})),H{r}/I{r},"")', fmt=USD, key=f"comp.{i}.ppu")
            else:
                W.put(sc, r, 14, "n/a", F_NOTE)
            W.put(sc, r, 15, f'=IF(AND(M{r}="Y",ISNUMBER(J{r}),J{r}>0,ISNUMBER(G{r})),H{r}/J{r},"")', fmt=USD2, key=f"comp.{i}.psf")
            W.put(sc, r, 16, f'=IF(AND(M{r}="Y",ISNUMBER(L{r}),L{r}>0,H{r}>0),L{r}/H{r},"")', fmt=PCT2, key=f"comp.{i}.cap")
            W.put(sc, r, 17, f'=IF(P{r}="","Not computed (no NOI or excluded)","{"Reference only - NOI basis unverified" if not c.get("noi_basis_verified") else "NOI basis verified by broker"}")', F_NOTE)
        W.put(sc, r, 18, c.get("source", ""), F_NOTE); W.put(sc, r, 19, c.get("notes", "") or c.get("exclude_reason", ""), F_NOTE)
        if not is_listing:
            W.put(sc, r, 20, f'=IF(AND(M{r}="Y",ISNUMBER(G{r})),G{r},"")', fmt=DATE)

    for i, c in closed:
        crow(i, c, r, False); r += 1
    c0, c1 = 5, max(r - 1, 5)
    r += 1
    W.hdr(sc, r, ["Statistic (included closed sales)", "", "", "", "", "", "", "", "", "", "", "", "", "Price / unit", "Price / SF", "Cap rate (ref.)"]); r += 1
    for lab, fn, sfx in (("Low", "MIN", "min"), ("Median", "MEDIAN", "median"), ("Average", "AVERAGE", "avg"), ("High", "MAX", "max"), ("Count", "COUNT", "count")):
        W.put(sc, r, 1, lab, bold=True)
        for col, nmk, fmt in (("N", "ppu", USD), ("O", "psf", USD2), ("P", "cap", PCT2)):
            if nmk == "ppu" and not unit:
                continue
            f = f"={fn}({col}{c0}:{col}{c1})" if sfx == "count" else f"=IF(COUNT({col}{c0}:{col}{c1})=0,\"\",{fn}({col}{c0}:{col}{c1}))"
            W.put(sc, r, {"N": 14, "O": 15, "P": 16}[col], f, fmt=None if sfx == "count" else fmt, key=f"comps.{nmk}.{sfx}")
        r += 1
    W.put(sc, r, 1, "Included sales", bold=True); W.put(sc, r, 7, f'=COUNTIF(M{c0}:M{c1},"Y")', key="comps.count"); r += 1
    W.put(sc, r, 1, "Sale dates from", bold=True)
    W.put(sc, r, 7, f'=IF(COUNT(T{c0}:T{c1})=0,"",MIN(T{c0}:T{c1}))', fmt=DATE, key="src.comps.date_min")
    W.put(sc, r, 8, "to"); W.put(sc, r, 9, f'=IF(COUNT(T{c0}:T{c1})=0,"",MAX(T{c0}:T{c1}))', fmt=DATE, key="src.comps.date_max"); r += 2
    if listings:
        W.put(sc, r, 1, "LISTINGS / ASKING PRICES - not closed sales; excluded from all statistics", bold=True); r += 1
        for i, c in listings:
            crow(i, c, r, True); r += 1
        r += 1
    W.put(sc, r, 1, "Rules: price/unit and price/SF only when Include = Y, a sale date exists and the denominator > 0; comp cap rate only when sale NOI is supplied. "
                    "Comp cap rates are reference only unless the broker verified the NOI basis.", F_NOTE)
    sc.freeze_panes = "C5"

    # ---------------- VALUATION ----------------
    va = W.sheet("VALUATION", "VALUATION - preliminary scenarios (DRAFT - BROKER REVIEW REQUIRED)",
                 "Value = NOI / cap rate. Cap rates and guidance are broker assumptions; not an appraisal." + fict,
                 [44, 12, 20, 20, 15, 13, 17])
    r = 4
    W.put(va, r, 1, "A. Income capitalization - scenario grid", bold=True); r += 1
    W.hdr(va, r, ["Scenario", "Cap rate", "Value on reported NOI", "Value on adjusted NOI", "Adj. $ / unit" if unit else "", "Adj. $ / SF", "Adjustment effect"]); r += 1
    W.put(va, r, 1, "NOI basis"); W.put(va, r, 3, f"={W.map['noi.reported']}", F_LINK, USD); W.put(va, r, 4, f"={W.map['noi.adjusted']}", F_LINK, USD)
    nbr = r; r += 1
    caps = asm.get("cap_rates", [])
    for i, cr in enumerate(caps):
        W.put(va, r, 1, cr.get("label", f"Scenario {i+1}"), bold=bool(cr.get("base")))
        W.put(va, r, 2, f"={W.map[f'cap.{i}.rate']}", F_LINK, PCT2)
        W.put(va, r, 3, f'=IF(B{r}>0,$C${nbr}/B{r},"INVALID CAP")', fmt=USD, key=f"val.rep.{i}")
        W.put(va, r, 4, f'=IF(B{r}>0,$D${nbr}/B{r},"INVALID CAP")', fmt=USD, key=f"val.adj.{i}", bold=bool(cr.get("base")))
        if U: W.put(va, r, 5, f"=IFERROR(D{r}/{U},0)", fmt=USD, key=f"val.adj.{i}.per_unit")
        if S: W.put(va, r, 6, f"=IFERROR(D{r}/{S},0)", fmt=USD2, key=f"val.adj.{i}.per_sf")
        W.put(va, r, 7, f"=IFERROR(D{r}-C{r},0)", fmt=USD, key=f"val.addback.{i}")
        r += 1
    first = r - len(caps)
    for i in range(len(caps) - 1):
        W.put(va, r, 1, f"Value change {caps[i].get('label')} to {caps[i+1].get('label')} (adjusted NOI)")
        W.put(va, r, 2, f"=ROUND((B{first+i+1}-B{first+i})*10000,6)", fmt='0" bp"', key=f"cap.step_bp.{i}")
        W.put(va, r, 4, f"=D{first+i}-D{first+i+1}", fmt=USD, key=f"val.adj.step.{i}"); r += 1
    r += 1
    W.put(va, r, 1, "B. Comparable-sales reference range (included closed sales)", bold=True); r += 1
    W.hdr(va, r, ["Metric", "Subject denominator", "Low", "Median", "High"]); r += 1
    for nmk, lab, den_ in (("ppu", "Price / unit x subject units", U), ("psf", "Price / SF x subject SF", S)):
        if not den_ or f"comps.{nmk}.min" not in W.map:
            continue
        W.put(va, r, 1, lab); W.put(va, r, 2, f"={den_}", F_LINK, "#,##0")
        for j, sfx in enumerate(("min", "median", "max")):
            W.put(va, r, 3 + j, f'=IFERROR({W.map[f"comps.{nmk}.{sfx}"]}*$B{r},"")', fmt=USD, key=f"ci.{nmk}.{sfx}")
        r += 1
    W.put(va, r, 1, "Comp cap rates are reference only and are not used to set value unless the broker verified their NOI basis.", F_NOTE); r += 2
    if g:
        W.put(va, r, 1, "C. Preliminary pricing guidance", bold=True); r += 1
        W.hdr(va, r, ["Guidance", "", "Price", "Implied cap - reported NOI", "$ / unit" if unit else "", "$ / SF", "Implied cap - adjusted NOI"]); r += 1
        for s_ in ("low", "high"):
            W.put(va, r, 1, s_.title()); W.put(va, r, 3, f"={W.map[f'g.{s_}']}", F_LINK, USD)
            W.put(va, r, 4, f"=IFERROR($C${nbr}/C{r},0)", fmt=PCT2, key=f"g.{s_}.cap_rep")
            if U: W.put(va, r, 5, f"=IFERROR(C{r}/{U},0)", fmt=USD, key=f"g.{s_}.per_unit")
            if S: W.put(va, r, 6, f"=IFERROR(C{r}/{S},0)", fmt=USD2, key=f"g.{s_}.per_sf")
            W.put(va, r, 7, f"=IFERROR($D${nbr}/C{r},0)", fmt=PCT2, key=f"g.{s_}.cap_adj"); r += 1
        r += 1
    W.put(va, r, 1, "Valuation is a preliminary scenario analysis, not an appraisal. The PowerPoint reflects these values at generation time only.", F_NOTE)
    va.freeze_panes = "A4"

    # ---------------- QA_EXCEPTIONS ----------------
    qa = W.sheet("QA_EXCEPTIONS", "QA & EXCEPTIONS - automated tie-outs and open issues",
                 "Tie-outs are live formulas. Open issues require broker resolution before any client distribution.", [58, 16, 16, 13, 10, 48])
    W.hdr(qa, 4, ["Check", "Value A", "Value B", "Difference", "Result", "Note"])
    r = 5

    def chk(label, A, B, tol=0.5, note=""):
        nonlocal r
        W.put(qa, r, 1, label); W.put(qa, r, 2, A, F_LINK, "#,##0.00"); W.put(qa, r, 3, B, F_LINK, "#,##0.00")
        W.put(qa, r, 4, f"=B{r}-C{r}", fmt="#,##0.00"); W.put(qa, r, 5, f'=IF(ABS(D{r})<={tol},"PASS","FAIL")', key=f"qa.{r}")
        W.put(qa, r, 6, note, F_NOTE); r += 1

    for k, key in (("egi", "t12.egi"), ("opex", "t12.opex"), ("noi", "noi.reported")):
        if f"t12.src.{k}" in W.map:
            chk(f"T-12 {k.upper()} recomputed vs source-reported", f"={W.map[key]}", f"={W.map[f't12.src.{k}']}", rt.get("tolerance", 0.5))
    if "t12.months_noi_sum" in W.map:
        chk("Sum of monthly NOIs vs T-12 NOI", f"={W.map['t12.months_noi_sum']}", f"={W.map['noi.reported']}")
    if "rr.units" in W.map:
        chk("Occupied + vacant = total rows", f"={W.map['rr.occupied']}+{W.map['rr.vacant']}", f"={W.map['rr.units']}")
        if unit and "p.units_stated" in W.map:
            chk("Rent-roll unit count vs property overview", f"={W.map['rr.units']}", f"={W.map['p.units_stated']}")
        if "p.sf_stated" in W.map:
            chk("Rent-roll SF vs stated rentable SF", f"={W.map['rr.sf']}", f"={W.map['p.sf_stated']}")
        if unit and nm and rr.get("as_of") == t.get("period_end"):
            gi = next((k for k, x in enumerate(t.get("revenue", [])) if "potential" in (x.get("group", "") + x["name"]).lower()), None)
            if gi is not None:
                chk("Last-month T-12 GPR vs rent-roll GPR (incl. vacant at market)",
                    f"=SOURCE_FINANCIALS!${L(2+nm)}${rev_rows[gi]}", f"={W.map['rr.gpr_monthly']}", 0.5, "Same date: T-12 end = rent-roll date")
    chk("Adjusted NOI - reported NOI = total adjustments", f"={W.map['noi.adjusted']}-{W.map['noi.reported']}", f"={W.map['adj.total']}")
    r += 1
    W.hdr(qa, r, ["ID / severity", "Issue", "", "", "Status", "Required action / evidence"]); r += 1
    for ex in a.get("exceptions", []):
        W.put(qa, r, 1, f"{ex.get('id','')} {ex.get('severity','')}", bold=True); W.put(qa, r, 2, ex.get("issue", ""), wrap=True)
        qa.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        W.put(qa, r, 5, ex.get("status", ""), F_NOTE, wrap=True)
        W.put(qa, r, 6, f"{ex.get('action','')} Evidence: {ex.get('evidence','')}", F_NOTE, wrap=True)
        qa.row_dimensions[r].height = 42; r += 1
    r += 1
    W.put(qa, r, 1, "Automated preflight flags", bold=True); r += 1
    _, iss = M.validate(a)
    for i_ in iss:
        W.put(qa, r, 1, i_["severity"]); W.put(qa, r, 2, i_["message"], F_NOTE); r += 1
    qa.freeze_panes = "A5"

    # ---------------- START_HERE content ----------------
    r = 4
    rows_ = [("Property", p.get("name")), ("Address", p.get("address", "")), ("Asset class", p.get("asset_description") or p.get("asset_class")),
             ("Financial period", f"{t.get('basis','')}: {t.get('period_start','')} to {t.get('period_end','')}"),
             ("Rent roll as of", rr.get("as_of", "Not supplied")), ("Valuation date", a.get("valuation_date", "")),
             ("Status", M.status_label(a)), ("Assumptions approved", appr)]
    for lab, val in rows_:
        W.put(st, r, 1, lab, bold=True); W.put(st, r, 2, val); r += 1
    r += 1
    W.put(st, r, 1, "KEY OUTPUTS (live formulas)", bold=True); r += 1
    for lab, key in (("Reported T-12 NOI", "noi.reported"), ("Adjusted NOI (valuation basis)", "noi.adjusted")):
        W.put(st, r, 1, lab); W.put(st, r, 2, f"={W.map[key]}", F_LINK, USD); r += 1
    for i, cr in enumerate(caps):
        W.put(st, r, 1, f"Value at {cr['rate']:.2%} on adjusted NOI ({cr.get('label','')})")
        W.put(st, r, 2, f"={W.map[f'val.adj.{i}']}", F_LINK, USD); r += 1
    if g:
        for s_ in ("low", "high"):
            W.put(st, r, 1, f"Pricing guidance - {s_}"); W.put(st, r, 2, f"={W.map[f'g.{s_}']}", F_LINK, USD); r += 1
    r += 1
    W.put(st, r, 1, "SOURCE FILES", bold=True); r += 1
    for s_ in a.get("sources", []):
        W.put(st, r, 1, s_.get("file")); W.put(st, r, 2, f"{s_.get('used_for','')} | read: {s_.get('read','')}"); r += 1
    r += 1
    W.put(st, r, 1, "SHEET GUIDE", bold=True); r += 1
    for lab, val in (("SOURCE_FINANCIALS", "Untouched T-12 and rent roll with source references; rent-roll summary formulas"),
                     ("ASSUMPTIONS", "Broker-approved inputs - the ONLY place to change assumptions (yellow cells)"),
                     ("NOI_BRIDGE", "Reported T-12 to adjusted NOI; category summary used in the deck"),
                     ("SALES_COMPS", "Supplied comps with formula-derived metrics; listings separated"),
                     ("VALUATION", "Cap-rate scenarios, comp reference range, pricing guidance"),
                     ("QA_EXCEPTIONS", "Automated tie-outs (PASS/FAIL) and open issues")):
        W.put(st, r, 1, lab); W.put(st, r, 2, val); r += 1
    r += 1
    W.put(st, r, 1, "COLOR LEGEND", bold=True); r += 1
    W.put(st, r, 1, "Source fact", F_SRC, fill=FILL_SRC); W.put(st, r, 2, "Copied from a supplied file - do not edit"); r += 1
    W.put(st, r, 1, "Editable assumption", F_INP, fill=FILL_INP); W.put(st, r, 2, "Broker input - edit to re-run scenarios"); r += 1
    W.put(st, r, 1, "Link", F_LINK); W.put(st, r, 2, "Pulls a value from another sheet"); r += 1
    W.put(st, r, 1, "Calculation"); W.put(st, r, 2, "Formula"); r += 2
    W.put(st, r, 1, "LIMITATIONS", bold=True); r += 1
    for txt in ("No live link to the PowerPoint: if you change ASSUMPTIONS, the deck does NOT update - regenerate or edit slides manually.",
                "Excluded from NOI: debt service, income taxes, depreciation, acquisition costs. Reserves per ASSUMPTIONS.",
                "Not modeled: property-tax reassessment, DCF, rent growth, TI/LC budgets.",
                "Review QA_EXCEPTIONS and the separate review checklist before any client distribution."):
        W.put(st, r, 1, "- " + txt); r += 1
    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr = None
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return W.map
