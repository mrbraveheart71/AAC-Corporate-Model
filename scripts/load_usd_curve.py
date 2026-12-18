#!/usr/bin/env python3
"""load_usd_curve.py - load the USD Curve sheet of the Corporate Model from the OCI Capital Framework model, into a NEW copy.

    python -I scripts/load_usd_curve.py --model <corporate model.xlsm> --curve-source <OCI model.xlsx> --out-dir <dir> --quarter Q3-2026 --report <report.json> [--excel-check]

What it does (rule adopted 2026-12-18: inputs only, new copies only)
  * reads sheet 'USD Curve' columns A:E of the OCI model (the whole sheet, values only; column G there is a helper and is not copied);
  * validates the curve (header, one currency, one curve id, one load date = the quarter-end, months 3.., rates numeric, extent = the input map's 359 rows, load date newer than the model's);
  * writes the values into a NEW copy of the Corporate Model ('<name>_w<n>.xlsm' in --out-dir, never overwriting) at XML level, nothing else changed;
  * diff guard: every other part of the file is byte-identical; the sheet is identical outside A2:E360; workbook.xml differs only by fullCalcOnLoad;
  * re-reads the new copy with an independent reader and ties it to the source; optionally opens it once in a private Excel (read-only, not saved) to prove it opens cleanly;
  * writes a report (hashes, old and new curve id / load date, rates, guard result). The original model and the OCI file are only read (hashed before and after).
You then open the new copy in Excel, let it recalculate, and save it as the next model version yourself.
"""
import argparse, datetime as dt, hashlib, json, os, pathlib, shutil, sys, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # `python -I` does not add the script folder
import xlsx_input_writer as W

ROOT = pathlib.Path(__file__).resolve().parent.parent
MAP = json.loads((ROOT / "config" / "input_map.json").read_text(encoding="utf-8"))["loaders"]["usd_curve"]


def sha(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def read_sheet(path, sheet, ncols, tmp):
    import openpyxl
    cp = pathlib.Path(tmp) / pathlib.Path(path).name
    shutil.copyfile(path, cp)
    wb = openpyxl.load_workbook(cp, read_only=True, data_only=True)
    try:
        return [list(r[:ncols]) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()


def quarter_end(q):
    n, y = int(q[1]), int(q[3:]); return {1: dt.date(y, 3, 31), 2: dt.date(y, 6, 30), 3: dt.date(y, 9, 30), 4: dt.date(y, 12, 31)}[n]


def validate(src_rows, model_rows, qend):
    p = []
    hdr = [str(x) for x in src_rows[0]]
    if hdr != MAP["header"]:
        p.append(f"source header {hdr} differs from {MAP['header']}")
    body = [r for r in src_rows[1:] if any(v is not None for v in r)]
    if len(body) != MAP["rows"]:
        p.append(f"source has {len(body)} curve rows; the input map (and the named range {MAP['named_range']}) expects {MAP['rows']}")
    if {r[0] for r in body} != {"USD"}: p.append(f"currencies in the source: {sorted({str(r[0]) for r in body})}")
    ids = {r[1] for r in body}
    if len(ids) != 1: p.append(f"{len(ids)} curve ids in the source")
    ld = {(r[4].date() if isinstance(r[4], dt.datetime) else r[4]) for r in body}
    if ld != {qend}: p.append(f"load date(s) in the source {sorted(str(x) for x in ld)} are not the quarter-end {qend}")
    months = [r[2] for r in body]
    if months != list(range(months[0], months[0] + len(months))) or months[0] != 3: p.append("period_in_months is not 3, 4, 5, ... without gaps")
    if not all(isinstance(r[3], (int, float)) and 0 <= r[3] < 0.2 for r in body): p.append("a rate is not a number between 0 and 20%")
    old = [r for r in model_rows[1:] if any(v is not None for v in r)]
    old_ld = {(r[4].date() if isinstance(r[4], dt.datetime) else r[4]) for r in old}
    if old_ld and max(old_ld) >= qend: p.append(f"the model's current curve is already dated {max(old_ld)} (not older than {qend}); nothing to load")
    return p, body, old


def excel_open_check(path, n_rows):
    import win32com.client as wc, win32process, subprocess
    app = wc.DispatchEx("Excel.Application"); pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    try:
        app.Visible = False; app.DisplayAlerts = False; app.EnableEvents = False; app.AskToUpdateLinks = False; app.AutomationSecurity = 1
        wb = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
        vals = wb.Names("USDRate").RefersToRange.Value; n = len(vals)
        c = wb.Worksheets("USD Curve"); first = (c.Range("B2").Value, c.Range("D2").Value, str(c.Range("E2").Value)[:10])
        wb.Close(SaveChanges=False)
        return {"opened": True, "named_range_rows": n, "first_row": first, "ok": n == n_rows}
    finally:
        try: app.Quit()
        except Exception: pass
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for a in ("--model", "--curve-source", "--out-dir", "--quarter", "--report"): ap.add_argument(a, required=True)
    ap.add_argument("--excel-check", action="store_true")
    a = ap.parse_args(); qend = quarter_end(a.quarter); model = pathlib.Path(a.model); srcf = pathlib.Path(a.curve_source); out = pathlib.Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    rep = {"loader": "usd_curve", "quarter": a.quarter, "started": dt.datetime.now().isoformat(timespec="seconds"), "status": "failed", "problems": []}

    def done(code):
        rep["finished"] = dt.datetime.now().isoformat(timespec="seconds"); pathlib.Path(a.report).write_text(json.dumps(rep, indent=2, default=str), encoding="utf-8")
        print(json.dumps({k: rep.get(k) for k in ("status", "problems", "new_model", "old_curve", "new_curve", "guard", "excel_check")}, indent=2, default=str)); sys.exit(code)

    mh, sh_ = sha(model), sha(srcf); rep["model"] = {"path": str(model), "sha256": mh}; rep["curve_source"] = {"path": str(srcf), "sha256": sh_}
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        src_rows = read_sheet(srcf, MAP["sheet"], 5, tmp); mdl_rows = read_sheet(model, MAP["sheet"], 5, tmp)
        probs, body, old = validate(src_rows, mdl_rows, qend)
        rep["problems"] += probs
        if probs: done(1)
        rep["old_curve"] = {"curve_id": old[0][1], "load_date": str(old[0][4])[:10], "rows": len(old), "rate_3m": old[0][3], "rate_last": old[-1][3]}
        rep["new_curve"] = {"curve_id": body[0][1], "load_date": str(body[0][4])[:10], "rows": len(body), "rate_3m": body[0][3], "rate_last": body[-1][3]}
        old_bytes = model.read_bytes()
        try:
            new_bytes, wrep = W.write_block(old_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], [list(r) for r in body], expect_rows=MAP["rows"])
        except ValueError as e:
            rep["problems"].append(str(e)); done(1)
        ok, g = W.diff_guard(old_bytes, new_bytes, MAP["sheet"], MAP["first_data_row"], MAP["first_col"], len(body), 5); rep["guard"] = {"ok": ok, **g, "cells_changed": wrep["cells_changed"]}
        if not ok:
            rep["problems"].append("diff guard failed: " + "; ".join(g["problems"])); done(1)
        n = 1
        while (out / f"{model.stem}_w{n}{model.suffix}").exists(): n += 1
        target = out / f"{model.stem}_w{n}{model.suffix}"; target.write_bytes(new_bytes)
        # independent re-read of the new copy, tied to the source
        chk = read_sheet(target, MAP["sheet"], 5, tmp)
        tie = [list(r) for r in chk[1:] if any(v is not None for v in r)]
        def norm(r): return [r[0], r[1], r[2], r[3], (r[4].date() if isinstance(r[4], dt.datetime) else r[4])]
        if [norm(x) for x in tie] != [norm(x) for x in body] or [str(x) for x in chk[0]] != MAP["header"]:
            rep["problems"].append("the new copy does not read back equal to the source"); done(1)
    rep["new_model"] = {"path": str(target), "sha256": sha(target)}
    if a.excel_check:
        try: rep["excel_check"] = excel_open_check(target, MAP["rows"])
        except Exception as e: rep["excel_check"] = {"opened": False, "error": f"{type(e).__name__}: {e}"}
        if not rep["excel_check"].get("ok"): rep["problems"].append("Excel could not open the new copy cleanly"); done(1)
    if sha(model) != mh or sha(srcf) != sh_:
        rep["problems"].append("A SOURCE FILE CHANGED during the run"); done(1)
    rep["source_unchanged"] = True; rep["status"] = "ok"
    rep["next"] = "Open the new copy in Excel, let it recalculate (fullCalcOnLoad is set), check the model, and save it as the next version yourself."
    done(0)


if __name__ == "__main__":
    main()
