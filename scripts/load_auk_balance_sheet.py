#!/usr/bin/env python3
"""load_auk_balance_sheet.py - load the 'AUK Balance Sheet' sheet of the Corporate Model from the AUK CFO file, into a NEW copy.

    python -I scripts/load_auk_balance_sheet.py --model <corporate model.xlsm> --source <AUK Balance Sheet Sep 26.xlsx> --out-dir <dir> --quarter Q3-2026 --report <report.json> [--excel-check]

Writes only column E rows 3-44 (current quarter: date, unit line, every figure and total) of sheet 'AUK Balance Sheet'.
Labels (col B) and the prior year-end column (G) are not written; they are CHECKED against the source (label match, prior-year figures within 0.01, same date).
The sheet holds values only (no formulas), so totals come from the source and are re-added here as a check.
Same safety as the USD Curve loader: new copy '<name>_w<n>', XML-level edit, diff guard, independent read-back, optional Excel open check, source hashes before/after.
STATUS: backtested on Q3-2026 only. Not proven until it has run on the real Q4 files.
"""
import argparse, datetime as dt, json, os, pathlib, sys, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xlsx_input_writer as W
import load_usd_curve as U

ROOT = pathlib.Path(__file__).resolve().parent.parent
MAP = json.loads((ROOT / "config" / "input_map.json").read_text(encoding="utf-8"))["loaders"]["auk_balance_sheet"]
TOL = 0.01   # GBP 000s


def d(x):
    return x.date() if isinstance(x, dt.datetime) else x


def norm(s):
    return " ".join(str(s or "").lower().replace(" and loans", "").replace("'", "").replace("\u2019", "").split())


def num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def validate(src, mdl, qend):
    """src: rows of the source sheet (A..F); mdl: rows of the model sheet (A..G). returns problems, rows to write (42 values)"""
    p = []; f = MAP["source_first_row"] - 1; n = MAP["source_rows"]; sv = MAP["source_value_col"] - 1; sc = MAP["source_comparative_col"] - 1
    if len(src) < f + n:
        p.append(f"source sheet has {len(src)} rows; expected at least {f + n}"); return p, None
    blk = src[f:f + n]; vals = []
    # label check: source row r (1-based) -> model row r+1
    lab = {}
    for i, r in enumerate(blk):
        mrow = MAP["first_data_row"] + i; ml = mdl[mrow - 1][MAP["label_col"] - 1] if mrow - 1 < len(mdl) else None
        sl = r[0]
        if (sl is None) != (ml is None) or (sl is not None and norm(sl) != norm(ml)):
            p.append(f"label at model row {mrow}: source '{sl}' vs model '{ml}'")
        lab[norm(sl)] = r
        cv = r[sv]
        vals.append([cv])
    if p:
        return p, None
    # date and unit rows (first two rows of the block)
    if d(blk[0][sv]) != qend: p.append(f"source current-quarter date {d(blk[0][sv])} is not the quarter-end {qend}")
    pd_src, pd_mdl = d(blk[0][sc]), d(mdl[MAP["first_data_row"] - 1][MAP["comparative_col"] - 1])
    if pd_src != pd_mdl: p.append(f"prior column date: source {pd_src} vs model {pd_mdl}")
    if str(blk[1][sv]) != str(mdl[MAP["first_data_row"]][MAP["first_col"] - 1]) and str(blk[1][sv]) != str(blk[1][sc]):
        p.append("unit line differs between the columns of the source")
    old_d = d(mdl[MAP["first_data_row"] - 1][MAP["first_col"] - 1])
    if old_d and old_d >= qend: p.append(f"the model's current column is already dated {old_d} (not older than {qend}); nothing to load")
    # prior year-end column unchanged (values)
    for i, r in enumerate(blk):
        a, b = num(r[sc]), num(mdl[MAP["first_data_row"] - 1 + i][MAP["comparative_col"] - 1])
        if a is not None and (b is None or abs(a - b) > TOL):
            p.append(f"prior-year figure '{r[0]}': source {a} vs model {b} (differs by more than {TOL})")
    # internal ties of the source (GBP 000s)
    def g(label):
        r = lab.get(norm(label)); return num(r[sv]) if r else None
    def rng(first, last):
        names = [norm(r[0]) for r in blk]; i, j = names.index(norm(first)), names.index(norm(last)); return sum(num(r[sv]) or 0 for r in blk[i:j + 1])
    try:
        checks = [
            ("Total investments", rng("Bonds and Loans, at amortized cost", "Short term investments, at market value")),
            ("Total Other Assets", rng("Premiums receivable", "Current tax")),
            ("Total Assets", g("Total investments") + g("Total Other Assets")),
            ("Total Liabilities", rng("Unearned premium reserves", "Interest bearing loans and borrowings")),
            ("Total Liabilities and Shareholder's Equity", g("Total Liabilities") + g("Total Shareholder's Equity")),
        ]
        for name, calc in checks:
            if abs(calc - g(name)) > TOL: p.append(f"source does not foot: {name} = {g(name)} but its parts add to {calc}")
        if abs(g("Total Assets") - g("Total Liabilities and Shareholder's Equity")) > TOL: p.append("source balance sheet does not balance (assets vs liabilities + equity)")
    except Exception as e:
        p.append(f"could not run the footing checks ({type(e).__name__}: {e}); layout of the source differs")
    return p, vals


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for a in ("--model", "--source", "--out-dir", "--quarter", "--report"): ap.add_argument(a, required=True)
    ap.add_argument("--excel-check", action="store_true")
    a = ap.parse_args(); qend = U.quarter_end(a.quarter); model = pathlib.Path(a.model); srcf = pathlib.Path(a.source); out = pathlib.Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    rep = {"loader": "auk_balance_sheet", "quarter": a.quarter, "started": dt.datetime.now().isoformat(timespec="seconds"), "status": "failed", "problems": [],
           "validation_status": MAP.get("status")}

    def done(code):
        rep["finished"] = dt.datetime.now().isoformat(timespec="seconds"); pathlib.Path(a.report).write_text(json.dumps(rep, indent=2, default=str), encoding="utf-8")
        print(json.dumps({k: rep.get(k) for k in ("status", "problems", "new_model", "summary", "guard", "excel_check")}, indent=2, default=str)); sys.exit(code)

    mh, sh_ = U.sha(model), U.sha(srcf); rep["model"] = {"path": str(model), "sha256": mh}; rep["source"] = {"path": str(srcf), "sha256": sh_}
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        try:
            src = U.read_sheet(srcf, MAP["source_sheet"], 6, tmp); mdl = U.read_sheet(model, MAP["sheet"], 7, tmp)
        except KeyError as e:
            rep["problems"].append(f"{e} - wrong source file? (expected the AUK CFO file with sheet '{MAP['source_sheet']}', not the 7 BS pack)"); done(1)
        probs, vals = validate(src, mdl, qend); rep["problems"] += probs
        if probs: done(1)
        i0 = MAP["first_data_row"] - 1
        def mv(label):
            for r in mdl[i0:i0 + MAP["rows"]]:
                if norm(r[1]) == norm(label): return r[MAP["first_col"] - 1]
        def sv(label):
            for r, v in zip(src[MAP["source_first_row"] - 1:], vals):
                if norm(r[0]) == norm(label): return v[0]
        labels = ["Total investments", "Total Assets", "Total Liabilities", "Total Shareholder's Equity"]
        rep["summary"] = {l: {"old": mv(l), "new": sv(l)} for l in labels}
        old_bytes = model.read_bytes()
        try:
            new_bytes, wrep = W.write_block(old_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], vals, expect_rows=MAP["rows"], skip_blank_missing=True)
        except ValueError as e:
            rep["problems"].append(str(e)); done(1)
        ok, g = W.diff_guard(old_bytes, new_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], MAP["rows"], 1); rep["guard"] = {"ok": ok, **g, "cells_changed": wrep["cells_changed"]}
        if not ok:
            rep["problems"].append("diff guard failed: " + "; ".join(g["problems"])); done(1)
        n = 1
        while (out / f"{model.stem}_w{n}{model.suffix}").exists(): n += 1
        target = out / f"{model.stem}_w{n}{model.suffix}"; target.write_bytes(new_bytes)
        chk = U.read_sheet(target, MAP["sheet"], 7, tmp); bad = []
        for i, v in enumerate(vals):
            got = chk[i0 + i][MAP["first_col"] - 1]; exp = v[0]
            if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
                if abs(got - exp) > 1e-9: bad.append((i0 + i + 1, exp, got))
            elif d(got) != d(exp) and str(got) != str(exp): bad.append((i0 + i + 1, exp, got))
        # untouched columns equal to the original
        for i in range(len(mdl)):
            for c in range(7):
                if c == MAP["first_col"] - 1 and i0 <= i < i0 + MAP["rows"]: continue
                if (i < len(chk) and chk[i][c]) != mdl[i][c]: bad.append((i + 1, c + 1, "changed outside the block"))
        if bad:
            rep["problems"].append(f"the new copy does not read back equal to the source: {bad[:5]}"); done(1)
    rep["new_model"] = {"path": str(target), "sha256": U.sha(target)}
    if a.excel_check:
        try:
            import win32com.client as wc, win32process, subprocess
            app = wc.DispatchEx("Excel.Application"); pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
            try:
                app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AskToUpdateLinks = False; app.AutomationSecurity = 1
                wb = app.Workbooks.Open(str(target), UpdateLinks=0, ReadOnly=True); ws = wb.Worksheets(MAP["sheet"])
                ta = ws.Cells(26, 5).Value; wb.Close(SaveChanges=False)
                rep["excel_check"] = {"opened": True, "total_assets_E26": ta, "ok": abs(ta - rep["summary"]["Total Assets"]["new"]) < 1e-6}
            finally:
                try: app.Quit()
                except Exception: pass
                subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
        except Exception as e:
            rep["excel_check"] = {"opened": False, "error": f"{type(e).__name__}: {e}"}
        if not rep["excel_check"].get("ok"): rep["problems"].append("Excel could not open the new copy cleanly"); done(1)
    if U.sha(model) != mh or U.sha(srcf) != sh_:
        rep["problems"].append("A SOURCE FILE CHANGED during the run"); done(1)
    rep["source_unchanged"] = True; rep["status"] = "ok"
    rep["next"] = "Open the new copy in Excel, let it recalculate, confirm the AUK Eco BS / AUK GAAP BS balance checks tie, and save it as the next version yourself."
    done(0)


if __name__ == "__main__":
    main()
