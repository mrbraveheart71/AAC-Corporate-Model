"""Tests xlsx_input_writer on a SYNTHETIC workbook (made-up numbers, tests only): values land, everything else is untouched, and the guards catch misuse.
Run: python -I tests/test_input_writer.py"""
import datetime as dt, io, os, sys, tempfile, zipfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "scripts"))
import openpyxl, xlsx_input_writer as W

def make(path, formula_in_block=False):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "USD Curve"
    ws.append(["CURRENCY_SYM", "CURVE_ID", "PERIOD_IN_MONTHS", "INTERPOLATED_RATE", "LOAD_DATE"])
    for i in range(5): ws.append(["USD", 1, 3 + i, 0.01 + i / 1000, dt.datetime(2026, 6, 30)])
    if formula_in_block: ws["D4"] = "=1+1"
    o = wb.create_sheet("Other"); o["A1"] = 5; o["A2"] = "=A1*2"; o["A3"] = "keep me"
    wb.save(path)

fails = []
def check(name, cond):
    print(("PASS " if cond else "FAIL ") + name); cond or fails.append(name)

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
    p = os.path.join(d, "m.xlsx"); make(p); old = open(p, "rb").read()
    rows = [["USD", 2, 3 + i, 0.02 + i / 1000, dt.datetime(2026, 9, 30)] for i in range(5)]
    new, rep = W.write_block(old, "USD Curve", 2, 1, rows, expect_rows=5)
    ok, g = W.diff_guard(old, new, "USD Curve", 2, 1, 5, 5)
    check("values written and the guard passes", ok and rep["cells_changed"] > 0)
    wb = openpyxl.load_workbook(io.BytesIO(new), data_only=False); u = wb["USD Curve"]; o = wb["Other"]
    check("new values read back", [c.value for c in u[2]][:4] == ["USD", 2, 3, 0.02] and u["E2"].value == dt.datetime(2026, 9, 30))
    check("other sheet and its formula untouched", o["A1"].value == 5 and o["A2"].value == "=A1*2" and o["A3"].value == "keep me")
    # a wrong extent is refused
    try: W.write_block(old, "USD Curve", 2, 1, rows[:4], expect_rows=5); check("wrong extent refused", False)
    except ValueError: check("wrong extent refused", True)
    # a formula inside the block is refused
    pf = os.path.join(d, "f.xlsx"); make(pf, True)
    try: W.write_block(open(pf, "rb").read(), "USD Curve", 2, 1, rows, expect_rows=5); check("formula in the block refused", False)
    except ValueError: check("formula in the block refused", True)
    # tampering with another sheet is caught by the guard
    zi = zipfile.ZipFile(io.BytesIO(new)); out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zo:
        for info in zi.infolist():
            data = zi.read(info.filename)
            if info.filename == "xl/worksheets/sheet2.xml": data = data.replace(b"keep me", b"changed")
            zo.writestr(info, data)
    ok2, g2 = W.diff_guard(old, out.getvalue(), "USD Curve", 2, 1, 5, 5)
    check("a change elsewhere is caught", (not ok2) and any("sheet2" in x for x in g2["problems"]))
    # a changed cell outside the block (same sheet) is caught
    zi = zipfile.ZipFile(io.BytesIO(new)); out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zo:
        for info in zi.infolist():
            data = zi.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml": data = data.replace(b"<v>3</v>", b"<v>3</v>", 1).replace(b'r="A1"', b'r="A1" x="1"', 1)
            zo.writestr(info, data)
    ok3, g3 = W.diff_guard(old, out.getvalue(), "USD Curve", 2, 1, 5, 5)
    check("a change outside the block on the same sheet is caught", not ok3)
sys.exit(1 if fails else 0)
