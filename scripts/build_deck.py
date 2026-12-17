#!/usr/bin/env python3
"""Build the quarterly AAC Corporate & Capital Model Review deck by EDITING the shipped house-style template.

Usage:
  python3 -I build_deck.py <data.json> <charts_dir> <template.pptx> <out.pptx> [--report-date "October 2026"] [--overrides overrides.json]

The template (assets/template_q2_2026.pptx) is the approved Q2-2026 deck.  Shapes are addressed by their
names ("Text 4", "Table 1", "Image 0") on a fixed 14-slide layout, so fonts / colours / geometry are
inherited and cannot drift.  Every number and every sentence is computed from data.json (the model
extract) - nothing from the Q2 deck survives except static labels.  overrides.json can replace any
generated narrative: {"s8_bullets": ["...", "..."], "s13_cards": [["title","body"],...], ...}.
"""
import sys, json, copy, datetime as dt, argparse
from pptx import Presentation
from pptx.util import Emu
from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
A = "{%s}" % NS["a"]

# ------------------------------------------------------------------ formatting helpers
def M(v, dp=0):               # $1,234M style (en-dash minus)
    s = f"${abs(v):,.{dp}f}M"
    return ("–" + s) if v < 0 else s
def D(v, dp=0):               # $1,234 style
    s = f"${abs(v):,.{dp}f}"
    return ("–" + s) if v < 0 else s
def DP(v, dp=1):              # accounting style: ($0.0)
    s = f"${abs(v):,.{dp}f}"
    return f"({s})" if round(v, dp) < 0 or (v < 0 and round(v, dp) == 0) else s
def pct(v, min_dp=0, max_dp=2):
    s = f"{v*100:.{max_dp}f}"
    if "." in s:
        s = s.rstrip("0")
        if len(s.split(".")[1]) < min_dp:
            s = s + "0" * (min_dp - len(s.split(".")[1]))
        s = s.rstrip(".")
    return s + "%"
def mdy(iso):                 # 2026-06-30 -> June 30, 2026
    d = dt.datetime.strptime(iso[:10], "%Y-%m-%d")
    return d.strftime("%B %-d, %Y")
def mdy_short(iso):           # 9/29/2032
    d = dt.datetime.strptime(iso[:10], "%Y-%m-%d")
    return f"{d.month}/{d.day}/{d.year}"
def onoff(x):
    return str(x).strip().capitalize()

# ------------------------------------------------------------------ pptx editing helpers
def shape(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(name)

def _runs(txBody):
    return txBody.findall(".//" + A + "r")

def set_text(sh, text):
    """Replace all text with `text`, keeping the first run's formatting (single paragraph)."""
    tb = sh._element.txBody
    ps = tb.findall(A + "p")
    for p in ps[1:]:
        tb.remove(p)
    p = ps[0]
    rs = p.findall(A + "r")
    for r in rs[1:]:
        p.remove(r)
    for b in p.findall(A + "br"):
        p.remove(b)
    rs[0].find(A + "t").text = text

def set_bullets(sh, items):
    """Template paragraph 0 is cloned once per item (bullets or plain paragraphs)."""
    tb = sh._element.txBody
    ps = tb.findall(A + "p")
    proto = copy.deepcopy(ps[0])
    for p in ps:
        tb.remove(p)
    for it in items:
        p = copy.deepcopy(proto)
        rs = p.findall(A + "r")
        for r in rs[1:]:
            p.remove(r)
        rs[0].find(A + "t").text = it
        tb.append(p)

def set_pairs(sh, pairs):
    """Rebuild a 'bold label + grey value' block: one paragraph, one line per pair (<a:br/>), blank line for ('','').
    Run formats are taken from the template's first bold run and first regular run; the template's own
    (sometimes malformed) paragraph XML is replaced by a clean <a:p>."""
    tb = sh._element.txBody
    ps = tb.findall(A + "p")
    p0 = ps[0]
    pPr = copy.deepcopy(p0.find(A + "pPr"))
    bold = reg = None
    for r in tb.iter(A + "r"):
        rp = r.find(A + "rPr")
        if rp.get("b") == "1" and bold is None:
            bold = copy.deepcopy(rp)
        if rp.get("b") != "1" and reg is None:
            reg = copy.deepcopy(rp)
    if bold is None:
        bold = copy.deepcopy(reg); bold.set("b", "1")
    if reg is None:
        reg = copy.deepcopy(bold); reg.attrib.pop("b", None)
    for p in ps:
        tb.remove(p)
    p = etree.SubElement(tb, A + "p")
    if pPr is not None:
        p.append(pPr)
    def run(rpr, text):
        r = etree.SubElement(p, A + "r")
        r.append(copy.deepcopy(rpr))
        etree.SubElement(r, A + "t").text = text
    def br():
        b = etree.SubElement(p, A + "br")
        b.append(copy.deepcopy(reg))
    for i, (lab, val) in enumerate(pairs):
        if lab == "" and val == "":
            br()                       # blank separator line (the previous pair already ended with a break)
            continue
        run(bold, lab)
        run(reg, val)
        if i < len(pairs) - 1:
            br()

def set_cell(cell, text):
    tf = cell.text_frame
    ps = tf.paragraphs
    runs = ps[0].runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        ps[0].text = text

def fit_rows(table, n_rows):
    """Add/remove body rows (clone of the last row) so the table has n_rows rows."""
    tbl = table._tbl
    trs = tbl.findall(A + "tr")
    while len(trs) > n_rows:
        tbl.remove(trs[-1]); trs = tbl.findall(A + "tr")
    while len(trs) < n_rows:
        tbl.append(copy.deepcopy(trs[-1])); trs = tbl.findall(A + "tr")

def set_table(table, rows):
    fit_rows(table, len(rows))
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            set_cell(table.cell(r, c), val)

def swap_picture(slide, name, png_path):
    pic = shape(slide, name)
    rid = pic._element.xpath(".//a:blip/@r:embed")[0]
    part = slide.part.related_part(rid)
    part._blob = open(png_path, "rb").read()

def replace_everywhere(prs, old, new):
    for s in prs.slides:
        for r in s._element.iter(A + "t"):
            if r.text and old in r.text:
                r.text = r.text.replace(old, new)

# ------------------------------------------------------------------ facts derived from the model extract
class Facts:
    def __init__(self, d):
        self.d = d
        self.yrs = d["years"]
        self.S = d["series"]
        self.ass = d["assumptions"]
        self.sc = self.ass["scen"]
        self.v = d["vectors"]
        self.i = {y: k for k, y in enumerate(self.yrs)}
        self.y0, self.yN = self.yrs[0], self.yrs[-1]
        sn = self.S["sn_balance"]
        self.payoff = next((self.yrs[k] for k in range(1, len(sn)) if sn[k - 1] > 1 and sn[k] <= 0.5), None)
        self.pre = (self.payoff - 1) if self.payoff else None
        div = {int(k): x for k, x in self.v["auk_dividends_active"].items() if x}
        self.div = div
        self.div_peak_y = max(div, key=div.get) if div else None
        self.div_top = sorted(div, key=div.get, reverse=True)[:2]
        sii = {int(k): x for k, x in self.v["auk_dividends_solvency2"].items() if x}
        self.sii_peak_y = max(sii, key=sii.get) if sii else None
        self.sii = sii
        a = self.S["atbv_aac"]
        self.jumps = [self.yrs[k] for k in range(1, len(a)) if a[k] - a[k - 1] > 250]
        self.liq = self.sc["auk"]["liq_date"]
        q = (dt.datetime.strptime(d["as_of"], "%Y-%m-%d").month - 1) // 3 + 1
        y = int(d["as_of"][:4])
        self.q, self.year = q, y
        self.qlabel = d["quarter_label"]
        self.next_q = f"Q{q % 4 + 1} {y + (1 if q == 4 else 0)}"
        self.case = d["case_name"]
        self.case_no = d["case_number"]
        self.ver = d["model_version"]
    def s(self, key, y):
        return self.S[key][self.i[y]]
    def first(self, key):
        return self.S[key][0]
    def last(self, key):
        return self.S[key][-1]
    def growth(self, key):
        return self.last(key) / self.first(key) - 1

def pay_phrase(F):
    return f"{F.payoff}" if F.payoff else "(no pay-off in horizon)"

# ------------------------------------------------------------------ narrative generation
def narrative(F):
    S, yrs = F.S, F.yrs
    N = {}
    y0, yN, pay, pre = F.y0, F.yN, F.payoff, F.pre
    jumps = F.jumps
    jtxt = " and ".join(str(j) for j in jumps) if jumps else None
    # ---- slide 3 intro
    step = (f", then stepping sharply higher in {jtxt}" if jtxt else "")
    divtxt = ""
    if F.div_peak_y and F.div[F.div_peak_y] > 100:
        divtxt = f" as AUK dividends are up-streamed (peak {M(F.div[F.div_peak_y])} in {F.div_peak_y}) and"
    N["s3_intro"] = (f"The {F.qlabel} model ({F.case}, active case) shows combined AAC + AUK book value building steadily "
                     f"through {pre or yN}{step}{divtxt if divtxt else ' as'} the AAC Surplus Notes are modeled to be repaid in full at par in "
                     f"{pay_phrase(F)}. AUK's contribution winds down over the same window as its insured portfolio runs off toward its "
                     f"{F.liq} liquidation date.")
    # ---- slide 8: ATBV
    a, k = S["atbv_aac"], S["atbv_auk"]
    ak_pk = max(range(len(k)), key=lambda t: k[t])
    eq = F.d["atbv_asof"]["aac_equity"]; snp = -(F.d["atbv_asof"]["sn_par"] + F.d["atbv_asof"]["sn_int"])
    near = "near breakeven " if abs(a[0]) < 75 else ""
    b = [f"AAC ATBV starts {near}({M(a[0])}) because Surplus Note par and accrued interest ({M(snp)}) offset most of AAC's equity book value ({M(eq)}) at the as-of date."]
    b.append(f"AUK ATBV grows from {M(k[0])} to a peak of {M(k[ak_pk])} in {yrs[ak_pk]} as its insured book earns through, then declines to {M(k[-1])} by {yN} "
             f"as dividends are paid up and the MHPI portfolio runs off toward AUK's {F.liq} liquidation.")
    if jumps:
        j0 = jumps[0]
        prev = F.s("atbv_aac", j0 - 1)
        extra = (f" and reaches {M(F.s('atbv_aac', pay))} by {pay} once the Surplus Notes are repaid at par" if pay and pay != j0 else "")
        b.append(f"AAC ATBV steps from {M(prev)} ({j0 - 1}) to {M(F.s('atbv_aac', j0))} ({j0}){extra}; the step coincides with the "
                 f"{M(F.div[F.div_peak_y])} AUK dividend in {F.div_peak_y}." if F.div_peak_y == j0 else
                 f"AAC ATBV steps from {M(prev)} ({j0 - 1}) to {M(F.s('atbv_aac', j0))} ({j0}){extra}.")
    cagr = ((a[-1] / a[F.i[pay]]) ** (1 / (yN - pay)) - 1) if pay and a[F.i[pay]] > 0 and yN > pay else None
    if cagr is not None:
        b.append(f"After {pay}, AAC ATBV compounds at roughly {pct(cagr, max_dp=1)} per year to {M(a[-1])} in {yN}, while AUK ATBV drifts lower to {M(k[-1])}.")
    N["s8_bullets"] = b
    # ---- slide 9: ASBV
    ca, ck = S["asbv_aac"], S["asbv_auk"]
    neg_last = max((yrs[t] for t in range(len(ca)) if ca[t] < 0), default=None)
    lo_t = min(range(len(ca)), key=lambda t: ca[t])
    ck_pk = max(range(len(ck)), key=lambda t: ck[t])
    b = []
    if neg_last and neg_last < yN:
        b.append(f"AAC ASBV is negative through {neg_last} (as low as {M(ca[lo_t])}) — the statutory view strips out several ATBV add-backs "
                 f"(e.g., contingency reserves, PV of installment premiums) while still subtracting Surplus Note par and interest.")
    else:
        b.append(f"AAC ASBV starts at {M(ca[0])} — the statutory view strips out several ATBV add-backs while still subtracting Surplus Note par and interest.")
    b.append(f"AUK ASBV grows from {M(ck[0])} to a peak of {M(ck[ck_pk])} in {yrs[ck_pk]}, then runs off in step with its insured exposure and dividends to {M(ck[-1])} by {yN}.")
    if neg_last and neg_last < yN:
        fp = neg_last + 1
        b.append(f"AAC ASBV turns positive in {fp}: from {M(F.s('asbv_aac', neg_last))} ({neg_last}) to {M(F.s('asbv_aac', fp))} ({fp})"
                 + (f" and {M(F.s('asbv_aac', pay))} by {pay}" if pay and pay > fp else "")
                 + (f", driven by the {M(F.div[fp])} AUK dividend and, from {pay}, the Surplus Note pay-off." if fp in F.div and pay else "."))
    N["s9_bullets"] = b
    # ---- slide 10: combined
    ta, ts = S["atbv_total"], S["asbv_total"]
    gap0, gapN = ta[0] - ts[0], ta[-1] - ts[-1]
    N["s10_bullets"] = [
        f"Total ATBV grows from {M(ta[0])} to {M(ta[-1])} ({'+' if F.growth('atbv_total')>=0 else ''}{F.growth('atbv_total')*100:.0f}%) and Total ASBV from {M(ts[0])} to {M(ts[-1])} "
        f"({'+' if F.growth('asbv_total')>=0 else ''}{F.growth('asbv_total')*100:.0f}%) over the {yN - y0}-year horizon.",
        f"ATBV consistently sits above ASBV — the gap ({M(gap0)} in {y0}, {'narrowing' if gapN < gap0 else 'widening'} to {M(gapN)} by {yN}) reflects ASBV's more conservative "
        f"treatment of loss reserves and the exclusion of some ATBV add-backs.",
        f"Both measures compound gradually through {pre or yN} on reinvestment income and premium earn-through"
        + (f"; the combined path is smooth because AUK dividends and the Surplus Note pay-off move value between AAC and AUK rather than creating it." if jumps else ".")]
    # ---- slide 11: capital
    raa, rapl, xs = S["raa"], S["rapl"], S["xs_capital"]
    raa_pk = max(range(len(raa)), key=lambda t: raa[t]); xs_pk = max(range(len(xs)), key=lambda t: xs[t])
    rlo = min(rapl[:F.i[pay]] if pay else rapl); rhi = max(rapl[:F.i[pay]] if pay else rapl)
    b = [f"Total RAA grows from {M(raa[0])} to a modeled peak of {M(raa[raa_pk])} in {yrs[raa_pk]} as invested assets build ahead of the Surplus Note pay-off"
         + (f", then resets to {M(F.s('raa', pay))} in {pay} once those assets fund it." if pay else ".")]
    if pay:
        b.append(f"Total RAPL stays roughly flat near {M(rlo)} – {M(rhi)} through {pre}, drops to {M(F.s('rapl', pay))} in {pay}, and settles near {M(F.s('rapl', min(pay + 1, yN)))} by {min(pay + 1, yN)} as the insured MHPI portfolio runs off.")
        b.append(f"Excess Capital (RAA less RAPL) builds from {M(xs[0])} to a peak of {M(xs[xs_pk])} in {yrs[xs_pk]}, steps down to {M(F.s('xs_capital', pay))} in {pay} and rebuilds to {M(xs[-1])} by {yN}.")
    else:
        b.append(f"Total RAPL ranges between {M(min(rapl))} and {M(max(rapl))}.")
        b.append(f"Excess Capital (RAA less RAPL) builds from {M(xs[0])} to {M(xs[-1])} by {yN}.")
    N["s11_bullets"] = b
    # ---- slide 12: XS vs SN
    sn, pc = S["sn_balance"], S["xs_pct_sn"]
    rate = F.sc["aac"]["ssn_rate"]
    b = []
    if pay:
        cover = pc[F.i[pre]]
        b.append(f"The Surplus Notes balance (principal + accrued interest) grows from {M(sn[0])} to {M(sn[F.i[pre]])} by {pre} at the current {pct(rate)} accrual rate — the last year-end balance before pay-off.")
        b.append(f"Excess Capital as a % of the Surplus Notes liability rises from {pct(pc[0], max_dp=0)} ({y0}) to {pct(cover, max_dp=0)} ({pre}) — "
                 + ("the year before pay-off, it already fully covers the balance." if cover >= 1 else "the year before pay-off, it covers nearly all of the balance." if cover >= .9 else "the year before pay-off, it covers part of the balance."))
        b.append(f"The active case repays 100% of Surplus Notes at par in {pay} (reflected as a {M(sn[F.i[pre]])} paydown), leaving {M(F.s('xs_capital', pay))} of Excess Capital that rebuilds to {M(xs[-1])} by {yN}.")
    else:
        b.append(f"The Surplus Notes balance grows from {M(sn[0])} to {M(sn[-1])} by {yN} at {pct(rate)}.")
    N["s12_bullets"] = b
    # ---- slide 13: observations
    cards = []
    cards.append((f"{pay} Surplus Note pay-off is a single point of concentration risk" if pay else "Surplus Note repayment timing",
                  f"Much of the modeled ATBV, ASBV and Excess Capital path through {yN} depends on the Assumptions Vectors input that repays 100% of Surplus Notes at par in {pay}. "
                  f"Sensitivity runs around the timing and size of this pay-off would help quantify management's exposure to that single assumption."))
    basis = str(F.sc["auk"]["div_scenario"])
    if F.div_top:
        t = sorted(F.div_top)
        dv = " and ".join(f"{M(F.div[y])} ({y})" for y in t)
        sii_txt = (f" The Solvency II basis row shows a different profile (peak {M(F.sii[F.sii_peak_y])} in {F.sii_peak_y})." if F.sii_peak_y else "")
        cards.append(("AUK dividends concentrate value transfer in a few years",
                      f"The active AUK dividend case ({basis}) up-streams {dv}, and the Surplus Note pay-off lands in {pay}. Confirm the dividend timing is supportable "
                      f"on AUK's capital basis and is modeled independently of the AAC-level note repayment.{sii_txt}"))
    npv = [x for x in F.v["div_npv"] if x["npv"]]
    best = max(npv, key=lambda x: x["npv"]); act = next((x for x in npv if x["number"] == F.case_no), None)
    if act and best["number"] != act["number"]:
        cards.append((f"{best['scenario']} shows higher dividend NPV than the active {act['scenario']}",
                      f"AAC Dividend Analysis NPV @ 10% is {M(best['npv'], 1)} under {best['scenario']} vs. {M(act['npv'], 1)} under the active {act['scenario']} — worth revisiting scenario selection as part of the next quarterly refresh."))
    elif act:
        cards.append((f"{act['scenario']} (active) has the highest dividend NPV",
                      f"AAC Dividend Analysis NPV @ 10% is {M(act['npv'], 1)} under the active {act['scenario']}, the highest of the modeled cases."))
    yb = F.y0 + 2
    rb = F.v["rapl_base"].get(str(yb)); rm = F.v["rapl_mh_lower"].get(str(yb))
    if rb and rm:
        cards.append(("RAPL sensitivity to MHPI growth is material",
                      f"The \"MH Lower\" sensitivity shows RAPL roughly {abs(1 - rm / rb) * 100:.0f}% below the Base Case by {yb} ({M(rm, 1)} vs. {M(rb, 1)}) — a reminder that net par run-off assumptions "
                      f"materially affect the capital and Excess Capital outlook even before the {pay} Surplus Note transition."))
    N["s13_cards"] = cards
    # ---- slide 14
    N["s14_takeaway"] = (f"The {F.qlabel} model continues to show AAC and AUK building book value and capital steadily, with the largest drivers of the {y0} – {yN} outlook being "
                         f"the AUK dividend profile and the active case's assumption that AAC's Surplus Notes are repaid in full at par in {pay}. Management should treat this update as a check-in on those "
                         f"assumptions' continued reasonableness, not just a roll-forward of prior quarters' figures.")
    nv = F.ver.split(".")
    nxt_ver = f"{nv[0]}.{int(nv[1]) + 1}" if len(nv) == 2 else "next"
    steps = [f"Refresh all figures once {F.next_q} actuals and the updated model (v{nxt_ver}+) are available.",
             f"Sensitize the {pay} Surplus Note pay-off timing (e.g., partial or delayed repayment) and compare resulting ATBV / ASBV / Excess Capital paths.",
             (f"Revisit the active scenario selection given {best['scenario']}'s higher AAC dividend NPV." if act and best['number'] != act['number']
              else f"Confirm {act['scenario'] if act else 'the active case'} remains the preferred scenario."),
             f"Send the {F.next_q} input requests on schedule (first request ~10 days before inputs are due, reminder at 5 days) so the refresh starts on time."]
    N["s14_steps"] = steps
    return N

# ------------------------------------------------------------------ main build
def build(data_path, charts_dir, template, out, report_date, overrides):
    d = json.load(open(data_path))
    F = Facts(d)
    N = narrative(F)
    N.update(overrides or {})
    S, yrs, ass, sc, V = F.S, F.yrs, F.ass, F.sc, F.v
    prs = Presentation(template)
    sl = prs.slides
    y0, yN, pay = F.y0, F.yN, F.payoff

    # ---- 1 title
    s = sl[0]
    set_text(shape(s, "Text 2"), f"Assumptions, ATBV / ASBV Outlook & AAC Capital Position — {y0} through {yN}")
    set_text(shape(s, "Text 3"), f"{F.case} (Active Case)   •   Pro Forma as of {mdy(d['as_of'])}   •   Source: {F.year} Q{F.q} AAC Financial Model v{F.ver}")
    set_text(shape(s, "Text 4"), f"Quarterly Management Update  |  {report_date}")

    # ---- 3 executive summary
    s = sl[2]
    set_text(shape(s, "Text 2"), N["s3_intro"])
    ta, ts = S["atbv_total"], S["asbv_total"]
    xs, pc = S["xs_capital"], S["xs_pct_sn"]
    kp = [
        ("Text 4", "Text 5", M(ta[0]), f"Total ATBV, {F.qlabel} (AAC {M(S['atbv_aac'][0])} + AUK {M(S['atbv_auk'][0])})"),
        ("Text 7", "Text 8", M(ta[-1]), f"Total ATBV projected for {yN} ({F.growth('atbv_total')*100:+.0f}% vs. {y0})"),
        ("Text 10", "Text 11", M(ts[0]), f"Total ASBV, {F.qlabel} (AAC {M(S['asbv_aac'][0])} + AUK {M(S['asbv_auk'][0])})"),
        ("Text 13", "Text 14", M(ts[-1]), f"Total ASBV projected for {yN} ({F.growth('asbv_total')*100:+.0f}% vs. {y0})"),
        ("Text 16", "Text 17", M(xs[0]), f"AAC Excess Capital, {F.qlabel} ({pct(pc[0], max_dp=0)} of Surplus Notes)"),
        ("Text 19", "Text 20", M(xs[-1]), f"AAC Excess Capital projected for {yN} ({xs[-1] / xs[0]:.1f}x {y0})"),
        ("Text 22", "Text 23", str(pay or "n/a"), f"Year {F.case} assumes Surplus Notes repaid at par"),
        ("Text 25", "Text 26", f"{d['valuation']['irr'] * 100:.1f}% / {d['valuation']['moic']:.2f}x",
         f"AAC acquisition IRR / MOIC at modeled {d['valuation']['sell_year']} exit"),
    ]
    for big, cap, v, c in kp:
        set_text(shape(s, big), v); set_text(shape(s, cap), c)

    # ---- 4 case, dates & valuation
    s = sl[3]
    cad = {"Q": "Quarterly", "A": "Annual", "M": "Monthly"}.get(str(ass["cadence"]).upper(), str(ass["cadence"]))
    set_table(shape(s, "Table 0").table, [
        ["Active case", f"{F.case} (of {d['n_cases']} modeled cases)"], ["As of date", mdy(d["as_of"])],
        ["Acquisition date", mdy(d["acq_date"])], ["Start year — annual reporting", str(ass["start_year_annual"])],
        ["Initial reporting cadence", cad], ["First-year months modeled", str(ass["first_year_months"])]])
    va = d["valuation"]
    acq = dt.datetime.strptime(d["acq_date"], "%Y-%m-%d")
    lab = f"{acq.month}/{acq.year}"
    set_table(shape(s, "Table 1").table, [
        ["Total purchase price", D(va["purchase_price"], 1)], ["Transaction expenses", D(va["txn_exp"], 1)],
        ["Less: warrant value", DP(va["warrant"])], ["Less: value of Acorn Services", DP(va["acorn"])],
        [f"Value of AAC ({lab})", D(va["value_aac"], 1)], [f"ATBV at closing ({lab})", D(va["atbv_close"], 1)],
        [f"Net par at closing ({lab})", D(va["net_par_close"])]])
    set_pairs(shape(s, "Text 6"), [("Sell in year: ", str(va["sell_year"])), ("Sell at % of ATBV: ", pct(va["sell_pct"])),
                                   ("IRR: ", f"{va['irr'] * 100:.1f}%   MOIC: {va['moic']:.2f}x")])
    set_pairs(shape(s, "Text 9"), [("Min. AUK surplus requirement: ", M(ass["min_auk_surplus"], 1)),
                                   ("AAC deferred-gain run-off date: ", mdy_short(ass["deferred_gain_runoff"])),
                                   ("AAC deferred fees run-off: ", f"{ass['deferred_fees_runoff_yrs']} years"),
                                   ("ASBV BBB loss discount rate: ", pct(ass["asbv_bbb_rate"]))])
    name = {"ABS": "ABS", "CORPORATE OBLIGORS": "Corporate", "GOVERNMENT OBLIGORS": "Government", "MUNICIPAL OBLIGORS": "Municipal",
            "ALTERNATIVE INVESTMENTS": "Alternatives", "AAC INSURED": "AAC Insured", "PUBLIC EQUITY": "Public Equity", "TOTAL": "Total"}
    port = "  •  ".join(f"{name.get(p['segment'].upper(), p['segment'].title())} {D(p['carry'], 1)}/{D(p['market'], 1)}" for p in d["portfolio"])
    set_text(shape(s, "Text 10"), f"Investment portfolio (current, carry / market, $M): {port}")

    # ---- 5 capital, tax & operating
    s = sl[4]
    ac, ak = sc["aac"], sc["auk"]
    set_pairs(shape(s, "Text 4"), [
        ("Surplus Notes — accrued interest: ", M(ass["sn_interest"], 1)), ("AMPS liquidation value: ", M(ass["amps_liq"], 1)),
        ("AMPS ASBV pay-off date: ", mdy_short(ass["amps_payoff"])), ("AMPS ASBV assumed yield: ", pct(ass["amps_yield"], 1)),
        ("Phoenix Note par value: ", M(ass["phoenix_par"], 1)), ("", ""),
        ("AAC tax rate: ", pct(ac["tax"])), ("Muni interest tax rate: ", pct(ac["muni_tax"])),
        ("Non-AHYDO interest: ", M(ass["non_ahydo"])), ("Annual 382 limit (tax-effected): ", M(ass["limit_382"], 2))])
    sale = f"{onoff(ac['sale_toggle'])} ({M(ac['sale_price'])} / {mdy_short(ac['sale_date']).replace('/', '·')})"
    set_pairs(shape(s, "Text 7"), [
        ("Cash reinvestment yield: ", pct(ac["cash_yield"], 1)), ("Reinvestment yield (gross): ", pct(ac["reinv_gross"], 1)),
        ("Interest rate (SSN): ", pct(ac["ssn_rate"], 1)), ("Loss reserve discount rate: ", pct(ac["loss_rate"], 1)),
        ("Investment mgmt. fee: ", pct(sc["inv_mgmt_fee"], 2)), ("Min. XS capital to pay debt/dividend: ", M(ac["min_xs"])),
        ("SSN automatic pay-off toggle: ", onoff(ac["ssn_toggle"])), ("AAC dividend automatic toggle: ", onoff(ac["div_toggle"])),
        ("AUK sale toggle: ", sale)])
    set_pairs(shape(s, "Text 10"), [
        ("Cash reinvestment yield: ", pct(ak["cash_yield"], 2)), ("Reinvestment yield (net): ", pct(ak["reinv_net"], 2)),
        ("Interest rate (SSN / Phoenix): ", pct(ak["ssn_rate"], 2)), ("Loss reserve discount rate: ", pct(ak["loss_rate"], 1)),
        ("Tax rate: ", pct(ak["tax"])), ("Target leverage: ", f"{ak['leverage']:.1f}x"),
        ("Dividend toggle: ", f"{onoff(ak['div_toggle'])} ({ak['div_scenario']} profile)"), ("", ""),
        ("On balance sheet from: ", str(ak["on_bs_from"])), ("AUK liquidation date: ", str(ak["liq_date"])),
        ("AAC / AUK reinsurance toggles: ", f"{onoff(sc['aac_reins_toggle'])} / {onoff(ak['reins_toggle'])}")])
    set_text(shape(s, "Text 11"),
             f"{F.case} terminal assumptions: Repay AMPS {sc['repay_amps']}  •  AMPS dividend rate {pct(sc['amps_div_rate'], 1)}  •  Final dividend {sc['final_dividend']}  •  "
             f"Repay remaining Surplus Notes {sc['repay_sn']}. The Assumptions Vectors schedule nonetheless repays 100% of the Surplus Notes balance at par in {pay} — see next slide.")

    # ---- 6 vectors
    s = sl[5]
    rep = {int(k): x for k, x in V["sn_repaid_par"].items()}
    nz = [y for y, x in rep.items() if x]
    rp = V["sn_repurchased"]; rp_nz = [y for y, x in rp.items() if x]
    dp = {int(k): x for k, x in V["sn_disc_price"].items() if x}
    dpk = sorted(dp)
    first_dp, last_dp = dp[dpk[0]], dp[dpk[-1]]
    full = next((y for y in sorted(dp) if dp[y] == last_dp), dpk[-1])
    pairs = [("% of Surplus Notes repaid at par: ",
              (f"0% every year through {nz[0] - 1}, then {rep[nz[0]] * 100:.0f}% in {nz[0]}" if nz else "0% in every modeled year") +
              (" — the single largest driver of the ATBV / ASBV / Excess Capital step-up modeled for that year." if nz else ".")),
             ("", ""),
             ("% of par repurchased at a discount: ", "0% in every modeled year (not utilized in the active case)." if not rp_nz else f"non-zero in {', '.join(map(str, rp_nz))}."),
             ("", ""),
             ("Surplus Note discounted purchase price input: ", f"ramps from {first_dp * 100:.0f}% ({dpk[0]}) to {last_dp * 100:.0f}% ({full} onward) — held in reserve for a repurchase-at-discount case.")]
    set_pairs(shape(s, "Text 4"), pairs)
    ys = [y0, y0 + 1, y0 + 2]
    g = lambda key, y: V[key][str(y)]
    set_table(shape(s, "Table 0").table, [[""] + [str(y) for y in ys],
              ["Opex (negotiated)"] + [DP(g("opex", y)) for y in ys], ["Investment mgmt. (negotiated)"] + [DP(g("invmgmt", y)) for y in ys],
              ["LAE (negotiated)"] + [DP(g("lae", y)) for y in ys], ["RAPL"] + [DP(g("rapl", y)) for y in ys]])
    mc = V["min_cash"]; rows = []
    k = 0
    while k < len(mc):                                   # merge consecutive identical (aac, auk) regimes
        j = k
        while j + 1 < len(mc) and (mc[j + 1]["aac"], mc[j + 1]["auk"]) == (mc[k]["aac"], mc[k]["auk"]):
            j += 1
        start = mc[k]["year"]
        end = (mc[j + 1]["year"] - 1) if j + 1 < len(mc) else None
        label = f"{start} onward" if end is None else (f"{start}" if end == start else f"{start} – {end}")
        rows.append([label, D(mc[k]["aac"]), D(mc[k]["auk"])])
        k = j + 1
    set_table(shape(s, "Table 1").table, [["Year", "AAC", "AUK"]] + rows)

    # ---- 7 run-off & dividends
    s = sl[6]
    sym = {"USD": "$", "GBP": "£", "EUR": "€", "AUD": "A$"}
    np_ = V["net_par"]
    set_table(shape(s, "Table 0").table, [["Currency", "Pro forma"] + [str(y) for y in ys]] +
              [[c, f"{sym[c]}{np_[c]['pro_forma']:,.0f}"] + [f"{sym[c]}{np_[c][str(y)]:,.0f}" for y in ys] for c in ("USD", "GBP", "EUR", "AUD")])
    dec = 1 - np_["USD"][str(ys[-1])] / np_["USD"]["pro_forma"]
    rapl = S["rapl"]
    drop = next((yrs[t] for t in range(1, len(rapl)) if rapl[t] < 0.8 * rapl[t - 1]), None)
    set_text(shape(s, "Text 4"), f"USD net par outstanding is modeled to decline roughly {dec * 100:.0f}% from the pro-forma balance to year-end {ys[-1]} as the insured MHPI portfolio amortizes and matures"
             + (f" — the same run-off that ultimately pulls RAPL down after {drop - 1}." if drop else "."))
    ys2 = [y0 + 1, y0 + 2, y0 + 3]          # sensitivity table aligned BY YEAR (Q2 deck had the MH-Lower row shifted one year)
    set_table(shape(s, "Table 1").table, [[""] + [str(y) for y in ys2],
              ["Base Case"] + [D(V["rapl_base"][str(y)], 1) for y in ys2], ["MH Lower (3 yrs to 4%)"] + [D(V["rapl_mh_lower"][str(y)], 1) for y in ys2]])
    npv = [x for x in V["div_npv"] if x["npv"]]
    t2 = shape(s, "Table 2").table
    red = [copy.deepcopy(t2.cell(3, c).text_frame.paragraphs[0].runs[0]._r.find(A + "rPr")) for c in range(2)]
    nrm = [copy.deepcopy(t2.cell(1, c).text_frame.paragraphs[0].runs[0]._r.find(A + "rPr")) for c in range(2)]
    set_table(t2, [["Scenario", "NPV @ 10%"]] + [[f"{x['number']}" + ("  (Active Case)" if x["number"] == F.case_no else ""), M(x["npv"], 1)] for x in npv])
    for r_i, x in enumerate(npv, start=1):               # red = active case (template highlights row 3 by position)
        for c in range(2):
            run = t2.cell(r_i, c).text_frame.paragraphs[0].runs[0]._r
            run.replace(run.find(A + "rPr"), copy.deepcopy((red if x["number"] == F.case_no else nrm)[c]))
    best = max(npv, key=lambda x: x["npv"])
    set_text(shape(s, "Text 8"), (f"{best['scenario']} shows the highest NPV of dividend capacity of the {len(npv)} modeled cases — worth revisiting relative to the currently active {F.case} as part of the next capital-planning cycle."
                                  if best["number"] != F.case_no else f"{F.case} (active) shows the highest NPV of dividend capacity of the {len(npv)} modeled cases."))
    div = F.div; basis = str(ak["div_scenario"])
    dnz = sorted(div)
    if dnz:
        top2 = sorted(F.div_top)
        small = [x for y, x in div.items() if y not in top2]
        rng = f"smaller distributions of {M(min(small))} – {M(max(small))} in the other years" if small else ""
        set_pairs(shape(s, "Text 10"), [(f"AUK Dividends ({basis} profile, active): ",
                  f"modeled from {dnz[0]} to {dnz[-1]}, with large distributions of " + " and ".join(f"{M(div[y])} ({y})" for y in top2) +
                  (f", with {rng}" if rng else "") + f"; the Surplus Notes pay-off year is {pay}.")])
    else:
        set_pairs(shape(s, "Text 10"), [("AUK Dividends: ", "none modeled in the active profile.")])

    # ---- 8-12 chart slides
    for idx, png, key in ((7, "chart_atbv.png", "s8_bullets"), (8, "chart_asbv.png", "s9_bullets"), (9, "chart_combined.png", "s10_bullets"),
                          (10, "chart_capital.png", "s11_bullets"), (11, "chart_xs_vs_sn.png", "s12_bullets")):
        swap_picture(sl[idx], "Image 0", f"{charts_dir}/{png}")
        set_bullets(shape(sl[idx], "Text 4"), N[key])

    # ---- 13 observations
    s = sl[12]
    slots = [("Text 3", "Text 4"), ("Text 6", "Text 7"), ("Text 9", "Text 10"), ("Text 12", "Text 13")]
    for (t, b), (title, body) in zip(slots, N["s13_cards"]):
        set_text(shape(s, t), title); set_text(shape(s, b), body)

    # ---- 14 next steps
    s = sl[13]
    set_text(shape(s, "Text 4"), N["s14_takeaway"])
    for nm, txt in zip(("Text 7", "Text 10", "Text 13", "Text 16"), N["s14_steps"]):
        set_text(shape(s, nm), txt)
    set_text(shape(s, "Text 17"), f"Next Scheduled Model Update: {F.next_q}")

    # ---- footers on every slide
    replace_everywhere(prs, "Q2 2026  |  Confidential", f"{F.qlabel}  |  Confidential")
    replace_everywhere(prs, "Q2 2026 | Confidential", f"{F.qlabel} | Confidential")
    prs.save(out)
    print("saved", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("data"); ap.add_argument("charts"); ap.add_argument("template"); ap.add_argument("out")
    ap.add_argument("--report-date", default=dt.date.today().strftime("%B %Y"))
    ap.add_argument("--overrides")
    a = ap.parse_args()
    build(a.data, a.charts, a.template, a.out, a.report_date, json.load(open(a.overrides)) if a.overrides else None)
