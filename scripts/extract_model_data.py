#!/usr/bin/env python3
"""Extract everything the quarterly report needs from the AAC Corporate & Capital Model (.xlsm).

Usage:  python3 -I extract_model_data.py <model.xlsm> <out_data.json> [model_version e.g. 1.39]

READ-ONLY.  The workbook is opened with openpyxl read_only=True / data_only=True (cached values);
it is never saved, so the VBA / formulas of the live model are untouched.  Never round-trip the live
model through openpyxl.

All locations are found by LABEL (column B text) and by DATE HEADERS (row 5), not by fixed cell
addresses, so inserted rows/columns in a new model version do not break the extraction.
Anything that cannot be found is recorded in data["warnings"] instead of failing silently.
"""
import sys, json, re, datetime as dt, warnings
import openpyxl

warnings.filterwarnings("ignore")

def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower() if s is not None else ""

class Sheet:
    """Dense in-memory copy of one worksheet's cached values: cells[(row, col)] -> value."""
    def __init__(self, wb, name):
        self.name = name
        self.cells = {}
        for row in wb[name].iter_rows():
            for c in row:
                if c.value is not None:
                    self.cells[(c.row, c.column)] = c.value
        self.maxr = max((r for r, _ in self.cells), default=0)
        self.maxc = max((c for _, c in self.cells), default=0)

    def v(self, r, c, default=None):
        return self.cells.get((r, c), default)

    def find_row(self, label, col=2, start=1, end=None, occurrence=1, exact=True):
        """Row whose text in `col` equals (exact) / contains (not exact) `label` (case/space-insensitive)."""
        want, n = norm(label), 0
        for r in range(start, (end or self.maxr) + 1):
            t = norm(self.v(r, col))
            if t and ((t == want) if exact else (want in t)):
                n += 1
                if n == occurrence:
                    return r
        return None

    def row_values(self, r, cols):
        return [self.v(r, c) for c in cols]


def year_columns(sh, date_row=5, header_row=4, first_year_cols=1):
    """Return (proforma_col, {year: col}) using the date header row.
    proforma_col = first column whose row-4 header contains 'pro forma'.
    year_cols    = column of the 12/31 date for each year (annual and Q4 columns)."""
    pro = None
    for c in range(1, sh.maxc + 1):
        if "pro forma" in norm(sh.v(header_row, c)):
            pro = c
            break
    ycols = {}
    for c in range(1, sh.maxc + 1):
        d = sh.v(date_row, c)
        if isinstance(d, dt.datetime) and d.month == 12 and d.day == 31 and c not in ycols.values():
            ycols.setdefault(d.year, c)
    return pro, ycols


def series(sh, row, pro, ycols, years, asof_year):
    """[value at as-of (pro forma) column for asof_year] + [12/31 value for each later year]."""
    out = []
    for y in years:
        c = pro if y == asof_year else ycols.get(y)
        val = sh.v(row, c) if c else None
        out.append(float(val) if isinstance(val, (int, float)) else None)
    return out


def main(path, out, version=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_vba=False)
    warn = []
    D = {"source_file": path.split("/")[-1], "warnings": warn}
    m = re.search(r"v(\d+\.\d+)", path.split("/")[-1])
    D["model_version"] = version or (m.group(1) if m else "")
    if not D["model_version"]:
        warn.append("model version not found in file name - pass it as 3rd argument (e.g. 1.39)")

    A = Sheet(wb, "Assumptions")
    V = Sheet(wb, "Assumptions Vectors")
    T = Sheet(wb, "ATBV")
    S = Sheet(wb, "ASBV")
    C = Sheet(wb, "AAC Capital")

    # ---------------- Assumptions (label in col C, active value in col D; valuation block F/H) -------------
    def a(label, col=4, occ=1, start=1, end=None):
        r = A.find_row(label, col=3, occurrence=occ, start=start, end=end)
        if r is None:
            warn.append(f"Assumptions: label not found: {label}")
            return None
        return A.v(r, col)

    def av(label, col=8, occ=1):           # valuation / IRR / portfolio blocks are label in F, value in H
        r = A.find_row(label, col=6, occurrence=occ)
        if r is None:
            warn.append(f"Assumptions (F/H block): label not found: {label}")
            return None
        return A.v(r, col)

    asof = a("As of Date")
    D["as_of"] = asof.strftime("%Y-%m-%d")
    D["acq_date"] = a("Acquisition Date").strftime("%Y-%m-%d")
    q = (asof.month - 1) // 3 + 1
    D["quarter_label"] = f"Q{q} {asof.year}"
    D["case_name"] = a("Active Case:")
    D["case_number"] = A.v(A.find_row("Case Selector", col=3), 4)
    D["n_cases"] = len([1 for c in range(5, 10) if isinstance(A.v(A.find_row("Case Number", col=3), c), (int, float))])

    ass = {
        "start_year_annual": a("Start year annual reporting"), "cadence": a("Initial Cadence"),
        "first_year_months": a("First Year Months"),
        "sn_interest": a("Surplus Notes - Interest"), "amps_liq": a("AMPS Capital (Liquidation Value)"),
        "amps_payoff": a("AMPS ASBV assumed pay-off date"), "amps_yield": a("AMPS ASBV assumed yield"),
        "phoenix_par": a("Phoenix Note par value (USD)"),
        "non_ahydo": a("Non-AHYDO Interest"), "limit_382": a("Annual 382 Limit (tax-effected)"),
        "min_auk_surplus": a("Minimum AUK Surplus Requirement"),
        "deferred_gain_runoff": a("AAC Deferred Gain Run-Off assumption (Date)"),
        "deferred_fees_runoff_yrs": a("AAC Deferred Fees Run-Off assumption (Years)"),
        "asbv_bbb_rate": a("ASBV BBB Loss Discount Rate"),
    }
    for k in ("amps_payoff", "deferred_gain_runoff"):
        if isinstance(ass[k], dt.datetime):
            ass[k] = ass[k].strftime("%Y-%m-%d")
    # scenario block: first occurrence = AAC section, second = AUK section (labels repeat)
    sc0 = A.find_row("Scenario Assumptions", col=3)
    aac0 = A.find_row("AAC", col=3, start=sc0)
    auk0 = A.find_row("AUK", col=3, start=sc0)
    own0 = A.find_row("AUK Ownership", col=3, start=sc0)
    def blk(label, start, end):
        r = A.find_row(label, col=3, start=start, end=end)
        return A.v(r, 4) if r else (warn.append(f"Assumptions scenario block: {label} missing") or None)
    ass["scen"] = {
        "repay_amps": blk("Repay AMPS", sc0, aac0), "amps_div_rate": blk("AMPS Dividend Rate", sc0, aac0),
        "final_dividend": blk("Final Dividend", sc0, aac0), "repay_sn": blk("Repay Remaining Surplus Notes", sc0, aac0),
        "inv_mgmt_fee": blk("AAC Investment Mgmt Fee", sc0, aac0),
        "aac": {
            "cash_yield": blk("Cash Reinvestment Yield", aac0, auk0), "reinv_gross": blk("Reinvestment Yield (Gross)", aac0, auk0),
            "ssn_rate": blk("Interest Rate (SSN)", aac0, auk0), "ssn_toggle": blk("Senior Surplus Note Automatic Payoff Toggle", aac0, auk0),
            "div_toggle": blk("AAC Dividend Automatic (Excess Capital)", aac0, auk0),
            "min_xs": blk("Min XS Capital to pay debt/dividend", aac0, auk0), "loss_rate": blk("Loss Reserve Discount Rate", aac0, auk0),
            "tax": blk("Tax Rate", aac0, auk0), "muni_tax": blk("Muni Interest Tax Rate", aac0, auk0),
            "sale_toggle": blk("AUK Sale Toggle", aac0, auk0), "sale_price": blk("AUK Sale Price", aac0, auk0),
            "sale_date": (blk("AUK Sale Date", aac0, auk0) or dt.datetime(1900, 1, 1)).strftime("%Y-%m-%d"),
        },
        "auk": {
            "cash_yield": blk("Cash Reinvestment Yield", auk0, own0), "reinv_net": blk("Reinvestment Yield (Net)", auk0, own0),
            "ssn_rate": blk("Interest Rate (SSN/Phoenix)", auk0, own0), "loss_rate": blk("Loss Reserve Discount Rate", auk0, own0),
            "tax": blk("Tax Rate", auk0, own0), "leverage": blk("AUK Target Leverage", auk0, own0),
            "div_scenario": blk("AUK Dividend Scenario", auk0, own0), "div_toggle": blk("Dividend Toggle", auk0, own0),
            "reins_toggle": blk("Reinsurance Scenario", auk0, own0),
            "on_bs_from": blk("Include on BS from", own0, None), "liq_date": blk("Liquidation Date", own0, None),
        },
        "aac_reins_toggle": blk("Reinsurance Scenario", A.find_row("AAC Reinsurance", col=3), None),
    }
    D["assumptions"] = ass
    D["valuation"] = {
        "purchase_price": av("Total Purchase Price"), "txn_exp": av("Transaction Expenses"),
        "warrant": av("Less: Warrant Value"), "acorn": av("Less: Value of Acorn Services"),
        "value_aac": av("Value of AAC (9/2025)"), "atbv_close": av("ATBV at Closing (9/2025)"),
        "net_par_close": av("Net Par at Closing (9/2025)"),
        "sell_year": av("Sell In Year"), "sell_pct": av("Sell at % of ATBV"), "irr": av("IRR"), "moic": av("MOIC"),
    }
    # investment portfolio (F/H/I block under 'Segment')
    r0 = A.find_row("Segment", col=6)
    port = []
    r = r0 + 1
    while A.v(r, 6) is not None:
        port.append({"segment": str(A.v(r, 6)), "carry": A.v(r, 8), "market": A.v(r, 9)})
        r += 1
    D["portfolio"] = port

    # ---------------- Assumptions Vectors (years in row 5, cols E..) ----------------
    vy = {}
    for c in range(5, V.maxc + 1):
        y = V.v(5, c)
        if isinstance(y, (int, float)):
            vy[int(y)] = c
    pro_col_v = 4  # 'Pro Forma' column D
    def vrow(label, **kw):
        r = V.find_row(label, **kw)
        if r is None:
            warn.append(f"Vectors: label not found: {label}")
        return r
    def vseries(r):
        return {y: V.v(r, c) for y, c in vy.items()} if r else {}
    vec = {}
    # Active-scenario rows are the first row of each block (label in B, scenario name in C)
    vec["sn_repaid_par"] = vseries(vrow("% of Surplus Notes Repaid at Par"))
    vec["sn_repurchased"] = vseries(vrow("% of Surplus Notes Par Balance Repurchased at Discount"))
    vec["sn_disc_price"] = vseries(vrow("Surplus Note Discounted Purchase Price"))
    vec["aac_dividend"] = vseries(vrow("AAC Dividend", exact=True))
    rdiv = vrow("AUK Dividends", exact=True)
    vec["auk_dividends_active"] = vseries(rdiv)
    vec["auk_dividends_backended"] = vseries(vrow("AUK Dividends Back-ended"))
    vec["auk_dividends_solvency2"] = vseries(vrow("AUK Dividends Solvency II"))
    vec["opex"] = vseries(vrow("Opex (negotiated)"))
    vec["invmgmt"] = vseries(vrow("Investment Management (negotiated)"))
    vec["lae"] = vseries(vrow("LAE (negotiated)"))
    vec["rapl"] = vseries(vrow("RAPL", exact=True, start=70))
    vec["rapl_base"] = vseries(vrow("RAPL (Base Case)"))
    vec["rapl_mh_lower"] = vseries(vrow("RAPL (MH Lower, 3 years to 4%)"))
    npar = {}
    for cur, lab in (("USD", "Net Par Outstanding - USD"), ("GBP", "Net Par Outstanding - GBP"),
                     ("EUR", "Net Par Outstanding - Euro"), ("AUD", "Net Par Outstanding - AUD")):
        r = vrow(lab, start=70)
        s = vseries(r)
        s["pro_forma"] = V.v(r, pro_col_v) if r else None
        npar[cur] = s
    vec["net_par"] = npar
    rpf = vrow("RAPL (Base Case)")
    vec["rapl_pro_forma"] = V.v(rpf, pro_col_v) if rpf else None
    # minimum cash table: label col B = year, D = AAC, E = AUK  (rows after 'Minimum Cash')
    rm = vrow("Minimum Cash")
    mc = []
    r = rm + 1
    while isinstance(V.v(r, 2), (int, float)):
        mc.append({"year": int(V.v(r, 2)), "aac": V.v(r, 4), "auk": V.v(r, 5)})
        r += 1
    vec["min_cash"] = mc
    # dividend analysis NPV by scenario
    rn = vrow("AAC Dividend Analysis Results")
    npv = []
    r = rn + 2
    while V.v(r, 3) is not None and str(V.v(r, 3)).lower().startswith(("scenario", "comp")):
        npv.append({"scenario": str(V.v(r, 3)), "number": V.v(r, 2), "npv": V.v(r, 4)})
        r += 1
    vec["div_npv"] = npv
    D["vectors"] = {k: ({str(y): v for y, v in val.items()} if isinstance(val, dict) else val)
                    for k, val in vec.items()}

    # ---------------- Time series: ATBV / ASBV / AAC Capital -------------------------------------
    pro_t, yc_t = year_columns(T)
    pro_s, yc_s = year_columns(S)
    pro_c, yc_c = year_columns(C)
    asof_year = asof.year
    last_year = max(y for y in yc_t if y <= 2040)
    years = [asof_year] + [y for y in range(asof_year + 1, 2041) if y in yc_t]
    D["years"] = years

    def need(sh, label, **kw):
        r = sh.find_row(label, **kw)
        if r is None:
            warn.append(f"{sh.name}: label not found: {label}")
        return r

    ser = {}
    r_aac = need(T, "Adjusted tangible book value", occurrence=1, start=6)  # row 2 is the sheet title
    r_auk = need(T, "Adjusted tangible book value", occurrence=2, start=6)
    r_tot = need(T, "Total adjusted tangible book value", occurrence=1)
    ser["atbv_aac"] = series(T, r_aac, pro_t, yc_t, years, asof_year)
    ser["atbv_auk"] = series(T, r_auk, pro_t, yc_t, years, asof_year)
    ser["atbv_total"] = series(T, r_tot, pro_t, yc_t, years, asof_year)
    ser["asbv_aac"] = series(S, need(S, "AAC ASBV"), pro_s, yc_s, years, asof_year)
    ser["asbv_auk"] = series(S, need(S, "AUK ASBV"), pro_s, yc_s, years, asof_year)
    ser["asbv_total"] = series(S, need(S, "Total ASBV", occurrence=1), pro_s, yc_s, years, asof_year)
    ser["raa"] = series(C, need(C, "Total RAA"), pro_c, yc_c, years, asof_year)
    ser["rapl"] = series(C, need(C, "Total RAPL"), pro_c, yc_c, years, asof_year)
    ser["xs_capital"] = series(C, need(C, "Excess Capital"), pro_c, yc_c, years, asof_year)
    ser["xs_pct_sn"] = series(C, need(C, "XS Capital as % of SN Liability"), pro_c, yc_c, years, asof_year)
    ser["sn_balance"] = series(C, need(C, "Surplus Notes Balance (P&I)"), pro_c, yc_c, years, asof_year)
    ser["surplus_pct"] = series(C, need(C, "Surplus %"), pro_c, yc_c, years, asof_year)
    D["series"] = ser

    # ATBV bridge items (as-of column) for commentary
    D["atbv_asof"] = {
        "aac_equity": T.v(need(T, "AAC Equity book value"), pro_t),
        "sn_par": T.v(need(T, "Less: Par value of surplus notes", occurrence=1), pro_t),
        "sn_int": T.v(need(T, "Less: Surplus notes accrued and unpaid interest", occurrence=1), pro_t),
    }
    D["atbv_qoq"] = {
        "total_this": T.v(need(T, "Total adjusted tangible book value this Quarter"), pro_t),
        "total_last": T.v(need(T, "Total adjusted tangible book value last Quarter"), pro_t),
        "aac_this": T.v(need(T, "AAC Adjusted tangible book value this Quarter"), pro_t),
        "aac_last": T.v(need(T, "AAC Adjusted tangible book value last Quarter"), pro_t),
        "auk_this": T.v(need(T, "AUK Adjusted tangible book value this Quarter"), pro_t),
        "auk_last": T.v(need(T, "AUK Adjusted tangible book value last Quarter"), pro_t),
    }

    # ---------------- sanity checks --------------------------------------------------------------
    for k, s in ser.items():
        if k != "xs_pct_sn" and any(v is None for v in s):   # xs % is n/a once the Surplus Notes are repaid
            warn.append(f"series {k} has gaps: {s}")
    tot_chk = [round(a + b - t, 3) for a, b, t in zip(ser["atbv_aac"], ser["atbv_auk"], ser["atbv_total"]) if None not in (a, b, t)]
    if any(abs(x) > 0.5 for x in tot_chk):
        warn.append(f"ATBV AAC+AUK != total in some years: {tot_chk}")
    cap_chk = [round(r - p - x, 3) for r, p, x in zip(ser["raa"], ser["rapl"], ser["xs_capital"]) if None not in (r, p, x)]
    if any(abs(x) > 0.5 for x in cap_chk):
        warn.append(f"RAA - RAPL != Excess Capital in some years: {cap_chk}")
    if D["vectors"]["auk_dividends_active"] != D["vectors"]["auk_dividends_" + ("backended" if str(ass['scen']['auk']['div_scenario']).lower().startswith("back") else "solvency2")]:
        warn.append("Active AUK dividend row (Vectors row 'AUK Dividends') does not equal the row named by Assumptions 'AUK Dividend Scenario' - check which is live")

    json.dump(D, open(out, "w"), indent=1, default=str)
    print(f"OK -> {out}  | {D['quarter_label']} | years {years[0]}..{years[-1]} | warnings: {len(warn)}")
    for w in warn:
        print("  WARNING:", w)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
