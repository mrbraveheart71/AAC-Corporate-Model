#!/usr/bin/env python3
"""corp_console.py - local control page for the quarterly AAC Corporate Model update.

    python scripts/corp_console.py [--quarter Q4-2026] [--port 8771] [--no-browser]

127.0.0.1 only, one-time token, Host header checked. THE EXCEL MODEL IS NEVER TOUCHED:
  * the console and its scripts never open the model for writing, never save, move, rename or delete it (it is your OneDrive file);
  * to read it, the console copies the file to a temporary folder and the scripts open only that copy (read-only, cached values);
  * the model's SHA-256 is recorded before and after every step; if it changed while a step ran, the page shows a red alarm;
  * all outputs go to quarters/<Quarter>/ (outside OneDrive). Unlike the OCI console there is no upload: the model stays where you keep it.
Status: quarters/<Q>/console_state.json (steps, manual confirmations, model fingerprints); logs: quarters/<Q>/console_logs/.
"""
import argparse, datetime as dt, hashlib, json, os, pathlib, re, secrets, shutil, string, subprocess, sys, tempfile, threading, time, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

ROOT = pathlib.Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
PY = sys.executable
TOKEN = os.environ.get("CORP_CONSOLE_TOKEN") or secrets.token_urlsafe(18)
LOCK = threading.Lock()
RUN = {"step": None, "proc": None}
BASE = pathlib.Path(os.environ.get("CORP_SOURCE_BASE") or pathlib.Path.home() / "OneDrive - Ambac Assurance Corp" / "AAC Risk Department - Documents" / "Oaktree and OCI Reporting" / "Corporate Model")
TEMPLATE = ROOT / "assets" / "template_q2_2026.pptx"
STATE = {}

STEPS = [  # id, label, depends on, manual
    ("setup", "1. Quarter, model and Inputs folder", [], False),
    ("load_usd", "2a. Load the USD Curve into a NEW copy (inputs only; optional, replaces the paste)", ["setup"], False),
    ("load_auk", "2b. Load the AUK Balance Sheet into a NEW copy (inputs only; optional; untested until Q4)", ["setup"], False),
    ("load_par", "2c. Load Net Par run-off (Assumptions Vectors 78-81) into a NEW copy (inputs only; optional; untested until Q4)", ["setup"], False),
    ("tracker", "2. Read the Model Update sheet (inputs received?)", ["setup"], False),
    ("manual", "3. Roll-forward items inside the workbook (you confirm)", ["setup"], True),
    ("extract", "4. Extract report data from the model (read-only copy)", ["setup"], False),
    ("checks", "5. End-of-update checks C1-C6 (read-only copy)", ["extract"], False),
    ("deck", "6. Charts and the 14-slide deck", ["checks", "manual"], False),
]
SID = {s[0]: s for s in STEPS}
OPTIONAL = {"load_usd", "load_auk", "load_par"}


def curve_source():
    """newest OCI Capital Framework model in the Inputs folder carrying this quarter's date (the loader checks the curve's own load date)"""
    d = STATE.get("inputs_dir")
    if not d or not os.path.isdir(d):
        return None
    qi = qinfo(STATE["quarter"]); y, m, dd = qi["y"], int(qi["end"][5:7]), int(qi["end"][8:10])
    toks = (f"{m}.{dd}.{y}", f"{m:02d}.{dd:02d}.{y}", f"{y}{m:02d}{dd:02d}")
    hits = [p for p in pathlib.Path(d).glob("OCI_Capital_Framework_*_OCI_*.xls*") if not p.name.startswith("~$") and any(t in p.name for t in toks)]
    return str(max(hits, key=lambda p: p.stat().st_mtime)) if hits else None


def auk_source():
    """newest 'AUK Balance Sheet <Mon> <yy>.xlsx' (the AUK CFO file, sheet Sheet1) in the Inputs folder for this quarter; not the AUK_BSheet pack"""
    d = STATE.get("inputs_dir")
    if not d or not os.path.isdir(d):
        return None
    qi = qinfo(STATE["quarter"]); mon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][int(qi["end"][5:7]) - 1]; tok = f"{mon} {str(qi['y'])[2:]}".lower()
    hits = [p for p in pathlib.Path(d).glob("AUK Balance Sheet*.xls*") if not p.name.startswith("~$") and tok in p.name.lower()]
    return str(max(hits, key=lambda p: p.stat().st_mtime)) if hits else None


def par_source():
    """newest 'Net-Par-Runoff <yyyy> Q<n>*.xlsx' in the Inputs folder"""
    d = STATE.get("inputs_dir")
    if not d or not os.path.isdir(d):
        return None
    qi = qinfo(STATE["quarter"]); tok = f"{qi['y']} q{qi['n']}"
    hits = [p for p in pathlib.Path(d).glob("Net*Par*Run*off*.xls*") if not p.name.startswith("~$") and tok in p.name.lower()]
    return str(max(hits, key=lambda p: p.stat().st_mtime)) if hits else None


def manual_items(q):
    y, n = q["y"], q["n"]
    return [("m1", f"Assumptions: as-of date {q['end']}, initial cadence and first-year months set for Q{n} {y}"),
            ("m2", "Assumptions FX table: quarter-end rates added (GBP, EUR, AUD)"),
            ("m3", "Investment table and unrealized gains / deferred fees (C20:C25) updated from Gordian and the ATBV dashboard"),
            ("m4", "Assumptions C38 (AAH SN price and ownership) and C34 (minimum AUK surplus) re-checked"),
            ("m5", f"AAC_{y}Q{n}_* tabs renamed and every formula follows"),
            ("m6", "Model Update sheet current: dates, received dates, file names, status"),
            ("m7", "Q-end actuals replace the projection in AAC IS / CF / AUK IS / CF; projections start next quarter"),
            ("m8", "Recalculated and saved in Excel, iterative calculation OFF, Circular References list empty")]


def qinfo(qid):
    m = re.fullmatch(r"Q([1-4])-(\d{4})", qid)
    if not m:
        raise ValueError("Quarter must look like Q4-2026")
    n, y = int(m.group(1)), int(m.group(2))
    end = {1: (3, 31), 2: (6, 30), 3: (9, 30), 4: (12, 31)}[n]
    return {"id": qid, "n": n, "y": y, "end": dt.date(y, *end).isoformat(), "folder": f"Q{n} {y}", "py": y if n > 1 else y - 1, "pn": n - 1 if n > 1 else 4}


def qdir(qid):
    return ROOT / "quarters" / qid


def sha(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:                 # read-only open
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def pick_model(folder, prefer_final=False):
    c = [p for p in pathlib.Path(folder).glob("*AAC financial model*.xlsm") if not re.search(r"notching|external", p.name, re.I)] if pathlib.Path(folder).exists() else []
    if prefer_final:
        f = [p for p in c if "final" in p.name.lower()]
        c = f or c
    return str(max(c, key=lambda p: p.stat().st_mtime)) if c else ""


def default_paths(qid):
    qi = qinfo(qid); qf = BASE / qi["folder"]; pf = BASE / f"Q{qi['pn']} {qi['py']}"
    return {"model": pick_model(qf), "inputs_dir": str(qf / "Inputs") if (qf / "Inputs").exists() else "", "prior": pick_model(pf, True)}


def state_path(qid):
    return qdir(qid) / "console_state.json"


def load_state(qid):
    p = state_path(qid)
    st = json.load(open(p, encoding="utf-8")) if p.exists() else {}
    d = default_paths(qid)
    st.setdefault("quarter", qid)
    for k in ("model", "inputs_dir", "prior"):
        st.setdefault(k, d[k])
    st.setdefault("steps", {}); st.setdefault("manual", {}); st.setdefault("guard", {})
    return st


def save_state():
    qdir(STATE["quarter"]).mkdir(parents=True, exist_ok=True)
    json.dump(STATE, open(state_path(STATE["quarter"]), "w", encoding="utf-8"), indent=1)


def out_dir(qid):
    d = qdir(qid) / "outputs"; d.mkdir(parents=True, exist_ok=True); return d


def result(name):
    p = out_dir(STATE["quarter"]) / name
    return json.load(open(p, encoding="utf-8")) if p.exists() else None


def model_info():
    m = STATE.get("model")
    if not m or not os.path.exists(m):
        return {"path": m, "exists": False}
    s = os.stat(m)
    return {"path": m, "exists": True, "size": s.st_size, "mtime": dt.datetime.fromtimestamp(s.st_mtime).strftime("%Y-%m-%d %H:%M:%S"), "sha_known": STATE["guard"].get("sha", "")[:12], "sha_time": STATE["guard"].get("time", "")}


def step_status(step):
    return STATE["steps"].get(step, {}).get("status", "todo")


def readiness():
    out = {}
    items = manual_items(qinfo(STATE["quarter"]))
    for sid, label, deps, manual in STEPS:
        miss = []
        if sid != "setup":
            if not (STATE.get("model") and os.path.exists(STATE["model"])): miss.append("model file not found")
        if sid == "load_usd":
            if not curve_source(): miss.append("no OCI_Capital_Framework_<date>_OCI_Draft/Final file for this quarter in the Inputs folder")
            if not (STATE.get("inputs_dir") and os.path.isdir(STATE["inputs_dir"])): miss.append("Inputs folder not set")
        if sid == "load_auk":
            if not auk_source(): miss.append("no 'AUK Balance Sheet <Mon> <yy>.xlsx' for this quarter in the Inputs folder")
            if not (STATE.get("inputs_dir") and os.path.isdir(STATE["inputs_dir"])): miss.append("Inputs folder not set")
        if sid == "load_par":
            if not par_source(): miss.append("no 'Net-Par-Runoff <yyyy> Q<n>.xlsx' for this quarter in the Inputs folder")
            if not (STATE.get("inputs_dir") and os.path.isdir(STATE["inputs_dir"])): miss.append("Inputs folder not set")
        if sid in ("tracker", "checks") and not (STATE.get("inputs_dir") and os.path.isdir(STATE["inputs_dir"])): miss.append("Inputs folder not set")
        if sid == "deck" and not TEMPLATE.exists(): miss.append("assets/template_q2_2026.pptx (approved house-style template) is not in the project yet")
        miss += [f"step: {SID[d][1]}" for d in deps if step_status(d) != "ok" and d != "manual"]
        if sid == "deck" and not all(STATE["manual"].get(k) for k, _ in items): miss.append("step: roll-forward items confirmed")
        if sid == "manual":
            done = sum(1 for k, _ in items if STATE["manual"].get(k)); st = "ok" if done == len(items) else ("todo" if not done else "partial")
        else:
            st = step_status(sid)
        out[sid] = {"label": label, "manual": manual, "status": st, "missing": miss, "ready": not miss, "when": STATE["steps"].get(sid, {}).get("finished"), "rc": STATE["steps"].get(sid, {}).get("rc"), "optional": sid in OPTIONAL}
    return out


def full_state():
    qi = qinfo(STATE["quarter"]); items = manual_items(qi)
    return {"quarter": STATE["quarter"], "info": qi, "model": model_info(), "inputs_dir": STATE.get("inputs_dir", ""), "prior": STATE.get("prior", ""), "template": TEMPLATE.exists(), "base": str(BASE),
            "steps": readiness(), "running": RUN["step"], "manual": [{"id": k, "text": t, "done": bool(STATE["manual"].get(k))} for k, t in items],
            "tracker": result("tracker.json"), "checks": result("checks.json"), "guard": STATE["guard"], "steps_total": len(STEPS) - len(OPTIONAL), "loaded_copy": STATE.get("loaded_copy"), "curve_source": curve_source(), "auk_source": auk_source(), "par_source": par_source(),
            "outputs": sorted(p.name for p in out_dir(STATE["quarter"]).glob("*.pptx"))}


# --------------------------------------------------------------- running steps (each on a temporary COPY of the model)
def copy_model(src, name):
    d = pathlib.Path(tempfile.gettempdir()) / "corp_console" / STATE["quarter"]; d.mkdir(parents=True, exist_ok=True)
    dst = d / name
    shutil.copyfile(src, dst)                        # the source is only read
    return str(dst)


def commands(step, mc, pc):
    q = STATE["quarter"]; qi = qinfo(q); o = out_dir(q); S = str(SCRIPTS)
    ver = (re.search(r"_v(\d+\.\d+)", os.path.basename(STATE["model"])) or [None, "0"])[1]
    pver = (re.search(r"_v(\d+\.\d+)", os.path.basename(STATE["prior"] or "")) or [None, "0"])[1]
    ck = [PY, "-I", f"{S}/model_checks.py"]
    if step == "load_par":      # inputs only, into a NEW copy; chains on the latest copy
        base = (STATE.get("loaded_copy") or {}).get("path") or STATE["model"]
        return [[PY, "-I", f"{S}/load_net_par.py", "--model", base, "--source", par_source(), "--out-dir", str(qdir(q) / "work"), "--quarter", q, "--report", str(qdir(q) / "load_par.json"), "--excel-check"]]
    if step == "load_auk":      # inputs only, into a NEW copy; chains on the latest copy
        base = (STATE.get("loaded_copy") or {}).get("path") or STATE["model"]
        return [[PY, "-I", f"{S}/load_auk_balance_sheet.py", "--model", base, "--source", auk_source(), "--out-dir", str(qdir(q) / "work"), "--quarter", q, "--report", str(qdir(q) / "load_auk.json"), "--excel-check"]]
    if step == "load_usd":      # inputs only, into a NEW copy; chains on the latest copy if one exists; the original model is never written
        base = (STATE.get("loaded_copy") or {}).get("path") or STATE["model"]
        return [[PY, "-I", f"{S}/load_usd_curve.py", "--model", base, "--curve-source", curve_source(), "--out-dir", str(qdir(q) / "work"), "--quarter", q, "--report", str(qdir(q) / "load_usd.json"), "--excel-check"]]
    if step == "tracker":
        return [ck + ["tracker", "--model", mc, "--inputs", STATE["inputs_dir"], "--qend", qi["end"], "--out", str(o / "tracker.json")]]
    if step == "extract":
        cmds = [[PY, "-I", f"{S}/extract_model_data.py", mc, str(o / "data.json"), ver]]
        if pc:
            cmds.append([PY, "-I", f"{S}/extract_model_data.py", pc, str(o / "prior_data.json"), pver])
        return cmds
    if step == "checks":
        c = ck + ["checks", "--model", mc, "--inputs", STATE["inputs_dir"], "--qend", qi["end"], "--out", str(o / "checks.json"), "--data", str(o / "data.json")]
        if pc:
            c += ["--prior", pc, "--prior-data", str(o / "prior_data.json")]
        return [c]
    if step == "deck":
        n = f"AAC_Corporate_Capital_Model_Review_Q{qi['n']}_{qi['y']}.pptx"
        return [[PY, "-I", f"{S}/make_charts.py", str(o / "data.json"), str(o / "charts")],
                [PY, "-I", f"{S}/build_deck.py", str(o / "data.json"), str(o / "charts"), str(TEMPLATE), str(o / n), "--report-date", dt.date.fromisoformat(qi["end"]).strftime("%B %Y")]]


def run_step(step):
    q = STATE["quarter"]; logd = qdir(q) / "console_logs"; logd.mkdir(parents=True, exist_ok=True); logf = logd / f"{step}.log"
    rc = 1
    try:
        before = sha(STATE["model"])
        with open(logf, "w", encoding="utf-8") as lf:
            lf.write(f"[{time.strftime('%H:%M:%S')}] model sha256 before: {before}\n"); lf.flush()
            mc = copy_model(STATE["model"], "model.xlsm")
            pc = copy_model(STATE["prior"], "prior.xlsm") if STATE.get("prior") and os.path.exists(STATE["prior"]) else None
            rc = 0
            for cmd in commands(step, mc, pc):
                lf.write("$ " + " ".join(os.path.basename(c) if os.sep in c else c for c in cmd) + "\n"); lf.flush()
                p = subprocess.Popen(cmd, cwd=str(ROOT), stdout=lf, stderr=subprocess.STDOUT, env={**os.environ, "PYTHONUTF8": "1"}); RUN["proc"] = p
                r = p.wait(); rc = rc or r
                if r:
                    break
            after = sha(STATE["model"]); same = before == after
            lf.write(f"[{time.strftime('%H:%M:%S')}] model sha256 after:  {after}  -> {'UNCHANGED' if same else 'CHANGED DURING THE STEP (not by the console: another program or you saved it)'}\n")
            STATE["guard"] = {"sha": after, "time": time.strftime("%Y-%m-%d %H:%M:%S"), "unchanged_during_step": same, "step": step}
    except Exception as e:
        with open(logf, "a", encoding="utf-8") as lf:
            lf.write(f"ERROR: {e}\n")
        rc = 1
    finally:
        STATE["steps"][step] = {"status": "ok" if rc == 0 else "failed", "rc": rc, "finished": time.strftime("%Y-%m-%d %H:%M:%S")}
        if step in ("load_usd", "load_auk", "load_par") and rc == 0:
            try:
                rr = json.loads((qdir(q) / (step + ".json")).read_text(encoding="utf-8"))
                if rr.get("status") == "ok":
                    prev = (STATE.get("loaded_copy") or {}).get("loader"); nm = {"load_usd": "usd_curve", "load_auk": "auk_balance_sheet", "load_par": "net_par"}[step]
                    STATE["loaded_copy"] = {"path": rr["new_model"]["path"], "sha256": rr["new_model"]["sha256"], "loader": (prev + " + " + nm) if prev and nm not in prev else nm, "when": rr["finished"]}
                else: STATE["steps"][step] = {"status": "failed", "rc": 1, "finished": time.strftime("%Y-%m-%d %H:%M:%S")}
            except Exception:
                STATE["steps"][step] = {"status": "failed", "rc": 1, "finished": time.strftime("%Y-%m-%d %H:%M:%S")}
        if step == "extract" and rc == 0:
            for s in ("checks", "deck"): STATE["steps"].pop(s, None)       # report data changed: later steps are stale
        save_state(); RUN["step"] = None; RUN["proc"] = None


def browse(path):
    if not path:
        try:
            import ctypes
            mask = ctypes.windll.kernel32.GetLogicalDrives()
            drives = [f"{c}:\\" for i, c in enumerate(string.ascii_uppercase) if mask & (1 << i)]
        except Exception:
            drives = ["C:\\"]
        return {"path": "", "parent": None, "dirs": [{"name": d, "path": d} for d in drives], "files": []}
    p = pathlib.Path(path)
    if p.is_file():
        p = p.parent
    dirs, files = [], []
    try:
        for e in sorted(p.iterdir(), key=lambda e: e.name.lower()):
            try:
                if e.is_dir():
                    dirs.append({"name": e.name, "path": str(e)})
                elif e.is_file() and e.suffix.lower() in (".xlsm", ".xlsx"):
                    st = e.stat(); files.append({"name": e.name, "path": str(e), "size": st.st_size, "mtime": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")})
            except OSError:
                pass
    except OSError as ex:
        return {"path": str(p), "parent": str(p.parent), "dirs": [], "files": [], "error": str(ex)}
    return {"path": str(p), "parent": str(p.parent) if p.parent != p else "", "dirs": dirs, "files": files}


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _ok(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        tok = self.headers.get("X-Token") or (parse_qs(urlparse(self.path).query).get("t") or [""])[0]
        return host in ("127.0.0.1", "localhost") and secrets.compare_digest(tok, TOKEN)

    def _send(self, code, body, ctype="application/json"):
        b = body if isinstance(body, bytes) else json.dumps(body, default=str).encode("utf-8")
        self.send_response(code); self.send_header("Content-Type", ctype + "; charset=utf-8"); self.send_header("Content-Length", str(len(b))); self.send_header("Cache-Control", "no-store"); self.end_headers(); self.wfile.write(b)

    def do_GET(self):
        if not self._ok():
            return self._send(403, {"error": "forbidden"})
        u = urlparse(self.path); q = parse_qs(u.query)
        try:
            if u.path == "/":
                return self._send(200, (SCRIPTS / "corp_console.html").read_bytes().replace(b"__TOKEN__", TOKEN.encode()), "text/html")
            if u.path == "/api/state":
                return self._send(200, full_state())
            if u.path == "/api/browse":
                return self._send(200, browse((q.get("path") or [""])[0]))
            if u.path == "/api/log":
                p = qdir(STATE["quarter"]) / "console_logs" / (re.sub(r"\W", "", (q.get("step") or [""])[0]) + ".log")
                return self._send(200, {"text": p.read_text(encoding="utf-8", errors="replace")[-60000:] if p.exists() else ""})
            return self._send(404, {"error": "not found"})
        except Exception as e:
            return self._send(500, {"error": str(e)})

    def do_POST(self):
        global STATE
        if not self._ok():
            return self._send(403, {"error": "forbidden"})
        u = urlparse(self.path)
        try:
            body = json.loads(self.rfile.read(int(self.headers.get("Content-Length") or 0)) or b"{}")
            if u.path == "/api/setup":
                qq = body["quarter"].strip(); qinfo(qq)
                if qq != STATE.get("quarter"):
                    STATE = load_state(qq)
                for k in ("model", "inputs_dir", "prior"):
                    if body.get(k) is not None:
                        v = body[k].strip()
                        if k == "model" and v and not v.lower().endswith((".xlsm", ".xlsx")):
                            return self._send(400, {"error": "The model must be an .xlsm or .xlsx file"})
                        if k == "inputs_dir" and v and not os.path.isdir(v):
                            return self._send(400, {"error": "Inputs folder not found"})
                        if k == "model" and v != STATE.get("model"):      # a newly chosen model replaces any copy written by the loaders
                            STATE.pop("loaded_copy", None); STATE["steps"].pop("load_usd", None); STATE["steps"].pop("load_auk", None); STATE["steps"].pop("load_par", None)
                        STATE[k] = v
                if STATE["model"] and os.path.exists(STATE["model"]):
                    STATE["guard"] = {"sha": sha(STATE["model"]), "time": time.strftime("%Y-%m-%d %H:%M:%S"), "step": "setup", "unchanged_during_step": True}
                for s in ("tracker", "extract", "checks", "deck"): STATE["steps"].pop(s, None)
                STATE["steps"]["setup"] = {"status": "ok" if STATE["model"] and os.path.exists(STATE["model"]) else "todo", "finished": time.strftime("%Y-%m-%d %H:%M:%S")}
                save_state(); return self._send(200, full_state())
            if u.path == "/api/manual":
                items = dict(manual_items(qinfo(STATE["quarter"])))
                if body.get("id") not in items:
                    return self._send(400, {"error": "unknown item"})
                STATE["manual"][body["id"]] = bool(body.get("value")); save_state(); return self._send(200, full_state())
            if u.path == "/api/run":
                step = body.get("step")
                if step not in SID or SID[step][3] or step == "setup":
                    return self._send(400, {"error": "unknown or manual step"})
                with LOCK:
                    if RUN["step"]:
                        return self._send(409, {"error": f"'{RUN['step']}' is still running"})
                    rd = readiness()[step]
                    if not rd["ready"]:
                        return self._send(400, {"error": "Not ready: " + "; ".join(rd["missing"])})
                    RUN["step"] = step
                threading.Thread(target=run_step, args=(step,), daemon=True).start()
                return self._send(200, full_state())
            if u.path == "/api/stop":
                p = RUN.get("proc")
                if p: p.terminate()
                return self._send(200, full_state())
            return self._send(404, {"error": "not found"})
        except Exception as e:
            return self._send(400, {"error": str(e)})


def main():
    global STATE
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--quarter"); ap.add_argument("--port", type=int, default=8771); ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args(); q = a.quarter
    if not q:
        qs = sorted((p for p in (ROOT / "quarters").glob("Q?-????") if (p / "console_state.json").exists()), key=lambda p: (int(p.name[-4:]), int(p.name[1]))) if (ROOT / "quarters").exists() else []
        if qs:
            q = qs[-1].name
        else:
            ex = sorted(((int(m.group(2)), int(m.group(1))) for p in BASE.glob("Q? ????") if (m := re.fullmatch(r"Q(\d) (\d{4})", p.name))), key=lambda t: t) if BASE.exists() else []
            y, n = ex[-1] if ex else (dt.date.today().year, 0)
            n += 1
            if n == 5: y, n = y + 1, 1
            q = f"Q{n}-{y}"
    qinfo(q); STATE = load_state(q)
    srv = ThreadingHTTPServer(("127.0.0.1", a.port), H)
    url = f"http://127.0.0.1:{a.port}/?t={TOKEN}"
    print(f"Corporate Model console for {q}\n  {url}\n  (only this PC can open it; the Excel model is never written; Ctrl+C to stop)")
    if not a.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("stopped")


if __name__ == "__main__":
    main()
