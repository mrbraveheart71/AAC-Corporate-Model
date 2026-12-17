#!/usr/bin/env python3
"""model_checks.py - READ-ONLY checks on the AAC Corporate Model workbook.

    python -I scripts/model_checks.py tracker --model m.xlsm --inputs <Inputs dir> --qend 2026-09-30 --out tracker.json
    python -I scripts/model_checks.py checks  --model m.xlsm [--prior p.xlsm] --inputs <Inputs dir> --qend 2026-09-30 --out checks.json
                                              [--data cur.json] [--prior-data prior.json]

The workbook is only ever opened with openpyxl read_only=True (cached values; formulas for one cell). Nothing here can save it.
The console hands this script a temporary COPY, so the OneDrive file is never opened by these scripts at all.
Statuses: pass / fail / warn / info. A 'fail' stops the report build.
"""
import argparse, datetime as dt, hashlib, json, os, re, sys
import openpyxl

ERRS = ("#REF!", "#VALUE!", "#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!")
FILE_EXT = (".xlsx", ".xlsm", ".xls", ".msg", ".pdf", ".html", ".csv")
# tabs the update list says are loaded whole; value = (prior-quarter tab name template, True if unchanged by design is expected)
WHOLE_TABS = {"CORE": False, "USD Curve": False, "AUK Balance Sheet": False, "AAC_STAT_VAL": False, "Opex AAC": True, "Opex AUK": True,
              "AAC_{Y}Q{Q}_ASSETS": False, "AAC_{Y}Q{Q}_ASSETSW": False, "AAC_{Y}Q{Q}_ASSETS_IN": False, "AAC_{Y}Q{Q}_LIAB": False, "AAC_{Y}Q{Q}_LIABW": False}


def open_ro(path):
    return openpyxl.load_workbook(path, read_only=True, data_only=True, keep_vba=False)


def d(x):
    return x.date() if isinstance(x, dt.datetime) else x


def prev_q(y, q):
    return (y, q - 1) if q > 1 else (y - 1, 4)


def tracker(model, inputs_dir, qend):
    wb = open_ro(model); ws = wb["Model Update"]; rows = []
    for i, r in enumerate(ws.iter_rows(min_row=3, max_col=8, values_only=True), start=3):
        if not r[0] or str(r[0]).strip().lower() == "worksheet":
            continue
        sheet, loc, src, asof, rec, com, fn, st = r
        issues, notes = [], []
        if d(asof) != qend:
            issues.append(f"as-of is {d(asof) or 'blank'}, not {qend}")
        if not rec:
            issues.append("no received date")
        if not st or str(st).strip().lower() in ("", "waiting", "todo"):
            issues.append(f"status '{st or ''}'")
        found = None
        if fn and str(fn).lower().endswith(FILE_EXT):
            found = os.path.exists(os.path.join(inputs_dir, str(fn))) if inputs_dir else None
            if found is False:
                notes.append("file not in the Inputs folder")
        rows.append({"row": i, "sheet": sheet, "location": loc, "source": src, "as_of": str(d(asof) or ""), "received": str(d(rec) or ""), "comment": com, "file": fn, "status": st, "file_found": found, "issues": issues, "notes": notes, "ok": not issues})
    wb.close()
    return rows


def sheet_fingerprint(ws):
    h = hashlib.sha256(); n = 0
    for r in ws.iter_rows(values_only=True):
        h.update(repr(r).encode()); n += 1
    return h.hexdigest(), n


def error_counts(wb):
    out = {}
    for ws in wb.worksheets:
        n = sum(1 for r in ws.iter_rows(values_only=True) for c in r if isinstance(c, str) and c in ERRS)
        if n:
            out[ws.title] = n
    return out


def check_rows(ws):
    """rows whose label starts with 'check' (balance checks): returns (row, max abs value)"""
    out = []
    for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
        lab = next((c for c in r[:4] if isinstance(c, str)), "")
        if lab.strip().lower().startswith("check:"):
            nums = [c for c in r if isinstance(c, (int, float)) and not isinstance(c, bool)]
            out.append((i, max((abs(x) for x in nums), default=0.0), len(nums)))
    return out


def checks(model, prior, inputs_dir, qend, cur_data=None, prior_data=None):
    res = []
    add = lambda cid, name, status, detail: res.append({"id": cid, "name": name, "status": status, "detail": detail})
    wb = open_ro(model); pw = open_ro(prior) if prior else None
    y, q = qend.year, (qend.month - 1) // 3 + 1; py, pq = prev_q(y, q)

    # C1 Model Update rows
    tr = tracker(model, inputs_dir, qend); bad = [t for t in tr if t["issues"]]
    add("C1", "Every Model Update row has the quarter-end as-of date, a received date and a status", "pass" if not bad else "fail",
        f"{len(tr)} rows, all current" if not bad else "; ".join(f"row {t['row']} {t['sheet']}: {', '.join(t['issues'])}" for t in bad))

    nf = [t for t in tr if t["notes"]]
    if nf:
        add("C1", "Files named on the Model Update sheet are in the Inputs folder", "warn", "; ".join(f"row {t['row']} {t['sheet']}: {t['file']}" for t in nf))

    # C2 balance checks
    for sh in ("AAC Stat BS", "AAC Eco BS", "AUK Eco BS", "AUK GAAP BS"):
        cr = check_rows(wb[sh]); worst = max((c[1] for c in cr), default=None)
        add("C2", f"{sh}: balance check rows are zero", "fail" if worst is None else ("pass" if worst < 0.001 else "fail"),
            "no check row found (label changed?)" if worst is None else f"{len(cr)} check row(s), largest absolute value {worst:.6f}")

    # C3 stale values vs prior quarter
    if pw:
        for tpl, by_design in WHOLE_TABS.items():
            cn, pn = tpl.format(Y=y, Q=q), tpl.format(Y=py, Q=pq)
            if cn not in wb.sheetnames:
                add("C3", f"{cn}: present in the model", "fail", "tab not found (not renamed?)"); continue
            if pn not in pw.sheetnames:
                add("C3", f"{cn}: compared with prior", "info", f"prior tab '{pn}' not found"); continue
            (a, na), (b, nb) = sheet_fingerprint(wb[cn]), sheet_fingerprint(pw[pn])
            if a == b:
                add("C3", f"{cn}: not identical to prior quarter's {pn}", "info" if by_design else "fail", "identical (unchanged by design per the update tracker)" if by_design else "IDENTICAL to the prior quarter: stale 6/30-type data not replaced?")
            else:
                add("C3", f"{cn}: not identical to prior quarter's {pn}", "pass", f"{na} rows now vs {nb} rows prior")
    else:
        add("C3", "Stale-data comparison with the prior quarter", "warn", "no prior-quarter model chosen: skipped")

    # C4 periods: first date is the quarter end, next is +1 quarter
    ws = wb["Periods"]; dates = None
    for r in ws.iter_rows(min_row=1, max_row=8, values_only=True):
        if len(r) > 1 and isinstance(r[1], str) and r[1].strip().lower() == "date":
            dates = [d(c) for c in r[3:12] if isinstance(c, dt.datetime)]
    if not dates:
        add("C4", "Periods dates", "fail", "date row not found")
    else:
        nxt = (qend.replace(day=1) + dt.timedelta(days=95)).replace(day=1) - dt.timedelta(days=1)
        add("C4", "Periods: GAAP/pro-forma column is the quarter-end, first projection is the next quarter-end", "pass" if dates[0] == qend and dates[1] == qend and dates[2] > qend else "fail", f"first dates {[str(x) for x in dates[:4]]}")

    # C5 Excel errors vs prior, circular-reference marker
    ec = error_counts(wb); pe = error_counts(pw) if pw else None
    if pe is None:
        add("C5", "Excel error cells (#REF!, #VALUE!...)", "warn" if ec else "pass", f"{sum(ec.values())} error cells {ec}; no prior to compare")
    else:
        new = {k: v for k, v in ec.items() if v > pe.get(k, 0)}
        add("C5", "No new Excel error cells vs the prior quarter", "fail" if new else "pass", f"new or more errors: {new}" if new else f"now {sum(ec.values())} (prior {sum(pe.values())}); same sheets as before: {ec}")
    try:
        wf = openpyxl.load_workbook(model, read_only=True, data_only=False, keep_vba=False)
        f = wf["AAH BS and IRR"]["C44"].value; wf.close()
        okf = isinstance(f, str) and "YEARFRAC" in f.upper()
        add("C5", "'AAH BS and IRR'!C44 is the closed-form (non-circular) formula", "pass" if okf else "warn", str(f)[:160])
    except Exception as e:
        add("C5", "'AAH BS and IRR'!C44 formula", "warn", f"could not read: {e}")
    add("C5", "No circular references (Excel: Formulas > Error Checking > Circular References)", "info", "cannot be proven from cached values: confirm once in Excel (iterative calculation OFF)")

    # C6 headline movement
    if cur_data:
        s = cur_data["series"]; v = cur_data["valuation"]
        def head(dd):
            s2, v2 = dd["series"], dd["valuation"]
            return {"ATBV total (as-of)": s2["atbv_total"][0], "ASBV total (as-of)": s2["asbv_total"][0], "Excess capital (as-of)": s2["xs_capital"][0], "IRR": v2.get("irr"), "MOIC": v2.get("moic")}
        c = head(cur_data); p = head(prior_data) if prior_data else {}
        for k, val in c.items():
            pv = p.get(k)
            add("C6", f"Headline: {k}", "info", f"{val:,.4g}" + (f" vs prior {pv:,.4g} (change {val - pv:+,.4g})" if isinstance(pv, (int, float)) and isinstance(val, (int, float)) else ""))
        for w in cur_data.get("warnings", []):
            add("C6", "Extractor warning", "warn", w)
    else:
        add("C6", "Headline movement vs prior quarter", "warn", "report data not extracted yet")
    wb.close(); pw and pw.close()
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cmd", choices=["tracker", "checks"]); ap.add_argument("--model", required=True); ap.add_argument("--prior"); ap.add_argument("--inputs", default="")
    ap.add_argument("--qend", required=True); ap.add_argument("--out", required=True); ap.add_argument("--data"); ap.add_argument("--prior-data")
    a = ap.parse_args(); qend = dt.date.fromisoformat(a.qend)
    if a.cmd == "tracker":
        out = tracker(a.model, a.inputs, qend)
    else:
        ld = lambda p: json.load(open(p, encoding="utf-8")) if p and os.path.exists(p) else None
        out = checks(a.model, a.prior, a.inputs, qend, ld(a.data), ld(a.prior_data))
    json.dump(out, open(a.out, "w", encoding="utf-8"), indent=1, default=str)
    if a.cmd == "checks":
        bad = [c for c in out if c["status"] == "fail"]
        for c in out:
            print(f"[{c['status'].upper():4}] {c['id']} {c['name']}: {c['detail']}")
        print(f"{len(out)} checks, {len(bad)} failed"); sys.exit(1 if bad else 0)
    print(f"{len(out)} Model Update rows, {sum(1 for r in out if r['issues'])} with issues")


if __name__ == "__main__":
    main()
