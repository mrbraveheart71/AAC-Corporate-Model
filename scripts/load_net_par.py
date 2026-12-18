#!/usr/bin/env python3
"""load_net_par.py - load Net Par Outstanding by currency (Assumptions Vectors D78:AL81) of the Corporate Model from the Net-Par-Runoff file, into a NEW copy.

    python -I scripts/load_net_par.py --model <corporate model.xlsm> --source "<Net-Par-Runoff 2026 Q3.xlsx>" --out-dir <dir> --quarter Q3-2026 --report <report.json> [--excel-check]

The source has one row per policy (id, name, currency) and one column per quarter, in currency units. The loader sums by currency, divides by 1e6 ($mm / GBP mm / EUR mm / AUD mm):
  D  = the source column '<yyyy> Q<n>' of the quarter being loaded; E..AL = the Q4 column of each following model year (E = quarter-end year, +1 if the quarter is Q4).
Refuses: unknown currency, non-numeric cell, quarter columns not consecutive or not starting at the loaded quarter, rows not adding to the Grand Total row, years beyond the source horizon with par still outstanding, model already at or after the quarter-end.
Warns (does not stop): par left in the last source quarter (under 1% of opening par) that the model's later years set to zero (same as the hand load); a currency's opening par moving more than 20% from the model's current figure.
Same safety as the other loaders: new copy '<name>_w<n>', XML-level edit, diff guard, independent read-back, optional Excel open check, hashes before/after.
STATUS: backtested on Q3-2026 only. Not proven until it has run on the real Q4 files.
"""
import argparse, datetime as dt, json, os, pathlib, sys, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xlsx_input_writer as W
import load_usd_curve as U

ROOT = pathlib.Path(__file__).resolve().parent.parent
MAP = json.loads((ROOT / "config" / "input_map.json").read_text(encoding="utf-8"))["loaders"]["net_par"]


def d(x):
    return x.date() if isinstance(x, dt.datetime) else x


def aggregate(src, qend):
    """returns problems, matrix 4 x 35, info"""
    p = []; q = (qend.month - 1) // 3 + 1; y0 = qend.year
    hdr = src[0]; c0 = MAP["source_first_quarter_col"] - 1
    labels = [str(h) for h in hdr[c0:] if h is not None]
    expect = []; yy, qq = y0, q
    for _ in labels:
        expect.append(f"{yy} Q{qq}"); qq += 1
        if qq == 5: yy, qq = yy + 1, 1
    if labels[:1] != [f"{y0} Q{q}"]: p.append(f"first quarter column of the source is '{labels[:1]}', expected '{y0} Q{q}'")
    if labels != expect: p.append("source quarter columns are not consecutive quarters")
    if p: return p, None, None
    ncol = len(labels); cur = MAP["row_currency"]
    body = [r for r in src[1:] if r[0] is not None and str(r[0]).strip().lower() != "grand total"]
    gt = [r for r in src[1:] if r[0] is not None and str(r[0]).strip().lower() == "grand total"]
    unknown = sorted({str(r[2]) for r in body if r[2] not in cur})
    if unknown: p.append(f"currencies in the source that the model has no row for: {unknown}")
    sums = {c: [0.0] * ncol for c in cur}; tot = [0.0] * ncol; bad = []
    for r in body:
        for j in range(ncol):
            v = r[c0 + j] if c0 + j < len(r) else None
            if v is None: continue
            if not isinstance(v, (int, float)) or isinstance(v, bool): bad.append((r[0], labels[j], v)); continue
            tot[j] += v
            if r[2] in sums: sums[r[2]][j] += v
    if bad: p.append(f"non-numeric cells in the source: {bad[:5]}")
    if len(gt) != 1: p.append(f"{len(gt)} 'Grand Total' rows in the source (expected 1)")
    else:
        for j in range(ncol):
            g = gt[0][c0 + j]
            if not isinstance(g, (int, float)) or abs(g - tot[j]) > max(1.0, abs(g) * 1e-9): p.append(f"rows do not add to the Grand Total in column {labels[j]}: {tot[j]} vs {g}"); break
    if p: return p, None, None
    # model columns: D = first quarter; E.. = Q4 of years starting at year_e
    year_e = y0 + 1 if q == 4 else y0; nyears = MAP["cols"] - 1; div = MAP["units_divisor"]; last_year_in_src = int(labels[-1][:4]); last_q = int(labels[-1][-1])
    mat = [[] for _ in cur]; beyond = []; tail = []
    for k, c in enumerate(cur):
        mat[k].append(sums[c][0] / div)
        for t in range(nyears):
            lab = f"{year_e + t} Q4"
            if lab in labels: mat[k].append(sums[c][labels.index(lab)] / div)
            else:
                if sums[c][-1] > 0.01 * sums[c][0]: beyond.append((c, lab, sums[c][-1] / div))
                elif sums[c][-1] / div > 1e-6: tail.append((c, round(sums[c][-1] / div, 3)))
                mat[k].append(0.0)
    if tail: info_tail = sorted(set(tail))
    else: info_tail = []
    if beyond: p.append(f"model years past the source horizon ({labels[-1]}) with par still outstanding in the last source quarter: {beyond[:4]}")
    info = {"source_policies": len(body), "source_quarters": ncol, "currencies": {c: sum(1 for r in body if r[2] == c) for c in cur}, "first_model_year": year_e, "last_model_year": year_e + nyears - 1, "residual_beyond_horizon_set_to_zero": info_tail}
    return p, mat, info


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for a in ("--model", "--source", "--out-dir", "--quarter", "--report"): ap.add_argument(a, required=True)
    ap.add_argument("--excel-check", action="store_true")
    a = ap.parse_args(); qend = U.quarter_end(a.quarter); model = pathlib.Path(a.model); srcf = pathlib.Path(a.source); out = pathlib.Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    rep = {"loader": "net_par", "quarter": a.quarter, "started": dt.datetime.now().isoformat(timespec="seconds"), "status": "failed", "problems": [], "warnings": [], "validation_status": MAP.get("status")}

    def done(code):
        rep["finished"] = dt.datetime.now().isoformat(timespec="seconds"); pathlib.Path(a.report).write_text(json.dumps(rep, indent=2, default=str), encoding="utf-8")
        print(json.dumps({k: rep.get(k) for k in ("status", "problems", "warnings", "new_model", "summary", "guard", "excel_check")}, indent=2, default=str)); sys.exit(code)

    mh, sh_ = U.sha(model), U.sha(srcf); rep["model"] = {"path": str(model), "sha256": mh}; rep["source"] = {"path": str(srcf), "sha256": sh_}
    ncols_model = MAP["first_col"] - 1 + MAP["cols"]
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        try:
            import openpyxl, shutil
            cp = pathlib.Path(tmp) / srcf.name; shutil.copyfile(srcf, cp)
            wb = openpyxl.load_workbook(cp, read_only=True, data_only=True)
            try: src = [list(r) for r in wb[MAP["source_sheet"]].iter_rows(values_only=True)]
            finally: wb.close()
            mdl = U.read_sheet(model, MAP["sheet"], ncols_model, tmp)
        except KeyError as e:
            rep["problems"].append(f"{e} - wrong source or model file?"); done(1)
        p, mat, info = aggregate(src, qend); rep["problems"] += p
        r0 = MAP["first_data_row"] - 1
        for k, lab in enumerate(MAP["row_labels"]):
            ml = mdl[r0 + k][MAP["label_col"] - 1]
            if str(ml).strip() != lab: rep["problems"].append(f"model row {r0 + k + 1} is '{ml}', expected '{lab}'")
        d0 = d(mdl[MAP["year_row"] - 1 + 0][MAP["first_col"] - 1])
        if d0 and d0 >= qend: rep["problems"].append(f"the model's pro-forma date is already {d0} (not older than {qend}); nothing to load")
        if rep["problems"]: done(1)
        rep["source_info"] = info; summ = {}
        if info["residual_beyond_horizon_set_to_zero"]: rep["warnings"].append(f"par left in the last source quarter, set to 0 in later model years (under 1% of opening par): {info['residual_beyond_horizon_set_to_zero']}")
        for k, c in enumerate(MAP["row_currency"]):
            old = mdl[r0 + k][MAP["first_col"] - 1]; new = mat[k][0]
            summ[c] = {"old_first": old, "new_first": new, "new_last_nonzero_year": next((info["first_model_year"] + i - 1 for i in range(len(mat[k]) - 1, 0, -1) if mat[k][i] > 0), None)}
            if isinstance(old, (int, float)) and old > 0 and abs(new / old - 1) > 0.2: rep["warnings"].append(f"{c} opening par moved {new / old - 1:+.0%} (model {old:,.1f} -> {new:,.1f})")
        rep["summary"] = summ
        old_bytes = model.read_bytes()
        try:
            new_bytes, wrep = W.write_block(old_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], mat, expect_rows=MAP["rows"])
        except ValueError as e:
            rep["problems"].append(str(e)); done(1)
        ok, g = W.diff_guard(old_bytes, new_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], MAP["rows"], MAP["cols"]); rep["guard"] = {"ok": ok, **g, "cells_changed": wrep["cells_changed"]}
        if not ok:
            rep["problems"].append("diff guard failed: " + "; ".join(g["problems"])); done(1)
        n = 1
        while (out / f"{model.stem}_w{n}{model.suffix}").exists(): n += 1
        target = out / f"{model.stem}_w{n}{model.suffix}"; target.write_bytes(new_bytes)
        chk = U.read_sheet(target, MAP["sheet"], ncols_model, tmp); bad = []
        for i in range(len(mdl)):
            for c in range(ncols_model):
                inblk = r0 <= i < r0 + MAP["rows"] and MAP["first_col"] - 1 <= c < MAP["first_col"] - 1 + MAP["cols"]
                got = chk[i][c] if i < len(chk) else None
                if inblk:
                    exp = mat[i - r0][c - (MAP["first_col"] - 1)]
                    if not isinstance(got, (int, float)) or abs(got - exp) > 1e-9: bad.append((i + 1, c + 1, exp, got))
                elif got != mdl[i][c]: bad.append((i + 1, c + 1, "changed outside the block"))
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
                v = ws.Cells(MAP["first_data_row"], MAP["first_col"]).Value; wb.Close(SaveChanges=False)
                rep["excel_check"] = {"opened": True, "D78": v, "ok": abs(v - mat[0][0]) < 1e-6}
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
    rep["next"] = "Open the new copy in Excel, let it recalculate, check the exposure run-off against the source file, and save it as the next version yourself."
    done(0)


if __name__ == "__main__":
    main()
