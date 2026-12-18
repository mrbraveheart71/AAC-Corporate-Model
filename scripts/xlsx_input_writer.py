"""xlsx_input_writer.py - write INPUT values into a NEW copy of an .xlsx/.xlsm, changing nothing else.

Rule (adopted 2026-12-18): code may write input data into a new copy of a model workbook, only into ranges listed in config/input_map.json.
The original is never touched or overwritten. The result is checked by a diff guard before it is reported usable:
  * every zip part other than the edited sheet and workbook.xml is byte-identical to the original;
  * in the edited sheet every cell outside the target block, and every non-cell element, is identical;
  * in workbook.xml the only change is fullCalcOnLoad="1" (so Excel recalculates when the copy is opened; recalculation and saving are done in Excel).
Edited at XML level, so VBA, charts, styles, names and formulas elsewhere are preserved. Never uses openpyxl to save.
Formulas inside the target block are never overwritten (refused).
"""
import datetime as dt, hashlib, io, re, zipfile
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; N = "{%s}" % NS
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def sha256_bytes(b):
    return hashlib.sha256(b).hexdigest()


def col2n(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s


def serial(d):
    if isinstance(d, dt.datetime):
        d0 = d - dt.datetime(1899, 12, 30)
        return d0.days + d0.seconds / 86400
    return (d - dt.date(1899, 12, 30)).days


def sheet_part(z, sheet_name):
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rid = None
    for s in wb.find(N + "sheets"):
        if s.get("name") == sheet_name:
            rid = s.get("{%s}id" % RNS)
    if rid is None:
        raise ValueError(f"sheet '{sheet_name}' not found")
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for r in rels:
        if r.get("Id") == rid:
            t = r.get("Target"); return t.lstrip("/") if t.startswith("/") else "xl/" + t
    raise ValueError("relationship not found")


def shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = etree.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(N + "t")) for si in root.findall(N + "si")]


def cell_ref(c):
    m = re.fullmatch(r"([A-Z]+)(\d+)", c.get("r")); return col2n(m.group(1)), int(m.group(2))


def write_block(src_bytes, sheet_name, first_row, first_col, rows, expect_rows=None, skip_blank_missing=False):
    """returns (new_bytes, report). rows = list of lists (str / int / float / date / datetime / None)."""
    zin = zipfile.ZipFile(io.BytesIO(src_bytes)); part = sheet_part(zin, sheet_name)
    ss = shared_strings(zin); ssi = {}
    for i, t in enumerate(ss):
        ssi.setdefault(t, i)
    sx = etree.fromstring(zin.read(part)); sd = sx.find(N + "sheetData")
    nrows = len(rows); ncols = max(len(r) for r in rows)
    if expect_rows is not None and nrows != expect_rows:
        raise ValueError(f"{nrows} rows to write but the input map expects {expect_rows} (a different extent needs a decision: the named range / formulas depend on it)")
    rowmap = {int(r.get("r")): r for r in sd.findall(N + "row")}
    changed = 0
    for i, vals in enumerate(rows):
        rn = first_row + i; rowel = rowmap.get(rn)
        if rowel is None and skip_blank_missing and all(v is None for v in vals):
            continue
        if rowel is None:
            raise ValueError(f"row {rn} does not exist in the sheet (this writer only fills existing rows)")
        cells = {cell_ref(c)[0]: c for c in rowel.findall(N + "c")}
        for j in range(ncols):
            v = vals[j] if j < len(vals) else None; cn = first_col + j; c = cells.get(cn)
            if c is None and v is None and skip_blank_missing:
                continue   # nothing to write into a cell that does not exist (blank spacer row)
            if c is None:
                raise ValueError(f"cell {n2col(cn)}{rn} does not exist (this writer only overwrites existing input cells)")
            if c.find(N + "f") is not None:
                raise ValueError(f"cell {n2col(cn)}{rn} holds a formula; formulas are never overwritten")
            old = etree.tostring(c)
            for ch in list(c):
                c.remove(ch)
            if "t" in c.attrib:
                del c.attrib["t"]
            if v is None:
                pass
            elif isinstance(v, bool):
                raise ValueError("booleans are not supported")
            elif isinstance(v, (int, float)):
                e = etree.SubElement(c, N + "v"); e.text = repr(float(v)) if isinstance(v, float) else str(v)
            elif isinstance(v, (dt.date, dt.datetime)):
                s = serial(v); e = etree.SubElement(c, N + "v"); e.text = str(int(s)) if float(s).is_integer() else repr(float(s))
            else:
                v = str(v)
                if v in ssi:
                    c.set("t", "s"); e = etree.SubElement(c, N + "v"); e.text = str(ssi[v])
                else:
                    c.set("t", "inlineStr"); is_ = etree.SubElement(c, N + "is"); t = etree.SubElement(is_, N + "t"); t.text = v
            changed += etree.tostring(c) != old
    wbx = etree.fromstring(zin.read("xl/workbook.xml")); cp = wbx.find(N + "calcPr")
    if cp is None:
        cp = etree.SubElement(wbx, N + "calcPr")
    cp.set("fullCalcOnLoad", "1")
    new_parts = {part: etree.tostring(sx, xml_declaration=True, encoding="UTF-8", standalone=True), "xl/workbook.xml": etree.tostring(wbx, xml_declaration=True, encoding="UTF-8", standalone=True)}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            data = new_parts.get(info.filename, zin.read(info.filename))
            zi = zipfile.ZipInfo(info.filename, info.date_time); zi.compress_type = info.compress_type; zi.external_attr = info.external_attr
            zout.writestr(zi, data)
    return out.getvalue(), {"sheet": sheet_name, "part": part, "first_row": first_row, "first_col": first_col, "rows": nrows, "cols": ncols, "cells_changed": changed}


def diff_guard(old_bytes, new_bytes, sheet_name, first_row, first_col, nrows, ncols):
    """returns (ok, details). Nothing outside the target block (and the recalc flag) may differ."""
    zo, zn = zipfile.ZipFile(io.BytesIO(old_bytes)), zipfile.ZipFile(io.BytesIO(new_bytes)); problems = []
    if zo.namelist() != zn.namelist():
        problems.append("the list of parts in the package differs")
    part = sheet_part(zo, sheet_name); ident = 0
    for n in zo.namelist():
        if n in (part, "xl/workbook.xml"):
            continue
        if zo.read(n) != zn.read(n):
            problems.append(f"part changed: {n}")
        else:
            ident += 1
    # workbook.xml: only fullCalcOnLoad may differ
    wo, wn = etree.fromstring(zo.read("xl/workbook.xml")), etree.fromstring(zn.read("xl/workbook.xml"))
    cpn = wn.find(N + "calcPr")
    if cpn is not None and "fullCalcOnLoad" in cpn.attrib:
        del cpn.attrib["fullCalcOnLoad"]
    cpo = wo.find(N + "calcPr")
    if cpo is not None and "fullCalcOnLoad" in cpo.attrib:
        del cpo.attrib["fullCalcOnLoad"]
    if etree.tostring(wo, method="c14n") != etree.tostring(wn, method="c14n"):
        problems.append("workbook.xml differs beyond the recalculation flag")
    # sheet: everything outside the block identical
    so, sn = etree.fromstring(zo.read(part)), etree.fromstring(zn.read(part)); lo, hi = first_col, first_col + ncols - 1; r0, r1 = first_row, first_row + nrows - 1
    def strip(root):
        sd = root.find(N + "sheetData")
        inside = {}
        for row in sd.findall(N + "row"):
            rn = int(row.get("r"))
            for c in list(row.findall(N + "c")):
                cn, rr = cell_ref(c)
                if lo <= cn <= hi and r0 <= rr <= r1:
                    inside[(cn, rr)] = c; row.remove(c)
        return inside
    io_, in_ = strip(so), strip(sn)
    if set(io_) != set(in_):
        problems.append("the set of cells in the target block differs")
    if etree.tostring(so, method="c14n") != etree.tostring(sn, method="c14n"):
        problems.append("the sheet differs outside the target block")
    # inside the block: styles and attributes (other than value type) unchanged
    for k, co in io_.items():
        cn_ = in_.get(k)
        if cn_ is not None and co.get("s") != cn_.get("s"):
            problems.append(f"style changed at {n2col(k[0])}{k[1]}")
    return (not problems), {"parts_identical": ident, "problems": problems}
