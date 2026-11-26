"""
MCH Nursing Tracer Summary Tool - web application

Run locally:  double-click run.bat   (or:  python app.py)
On Render:    gunicorn app:app --workers 1 --threads 4 --timeout 120

Workflow:  Upload one or MANY Excel workbooks (each may hold many unit tracer worksheets)
           -> File Name -> EXPORT -> Download the Tracer Summary .xlsx

All Excel work happens in Python with openpyxl:
    tracer_processor.py  - finds the tracer worksheets and extracts unit, final score, 0/1 findings
    summary_writer.py    - fills a COPY of the internal Tracer Summary template
    validator.py         - re-opens the output and checks it
The Tracer Summary template is part of the project:
    templates/tracer_summary_template.xlsx   (read only - never modified)
"""
import hashlib
import os
import re
import shutil
import socket
import sys
import threading
import time
import traceback
import uuid
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

from excel_utils import fmt_pct
from tracer_processor import process_workbook
from summary_writer import LAYOUT_PER_UNIT, write_summary
from validator import validate_output

APP_NAME = "MCH Tracer Summary"
# All paths come from the project folder, never from the current working directory.
BASE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
DATA_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "templates" / "tracer_summary_template.xlsx"
UPLOAD_DIR = DATA_DIR / "uploads"
OUTPUT_DIR = DATA_DIR / "outputs"
# Create the working folders at import time too, so the app also works under
# Gunicorn (e.g. on Render), where the __main__ block below is not executed.
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
DEFAULT_DOWNLOAD_NAME = "TRACER SUMMARY"
INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|]')
PREFERRED_PORT = 5051  # the Chart Review tool uses 5050, so both can run together
CLEANUP_AFTER_SECONDS = 2 * 60 * 60  # temporary uploads/exports are deleted after 2 hours unused

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"), static_folder=str(BASE_DIR / "static"))
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024

# Single-user tool: in-memory state is enough (run with ONE worker).
BATCHES = {}   # batch_id -> {"workbooks": [record, ...], "touched": time}
JOBS = {}      # job_id   -> job dict
LOCK = threading.Lock()


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------
def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _safe_name(filename):
    base = os.path.basename(filename or "file.xlsx")
    return "".join(c for c in base if c.isalnum() or c in "._- ()&") or "file.xlsx"


def _sanitize_output_filename(raw):
    name = (raw or "").strip()
    name = re.sub(r"\.xlsx?$", "", name, flags=re.IGNORECASE)
    name = INVALID_FILENAME_CHARS.sub("", name)
    name = re.sub(r"\s+", " ", name).strip().rstrip(". ")[:150]
    return name or DEFAULT_DOWNLOAD_NAME


def _batch(batch_id=None, create=True):
    with LOCK:
        if batch_id and batch_id in BATCHES:
            BATCHES[batch_id]["touched"] = time.time()
            return batch_id, BATCHES[batch_id]
        if not create:
            return None, None
        bid = batch_id or uuid.uuid4().hex
        BATCHES[bid] = {"workbooks": [], "touched": time.time()}
        (UPLOAD_DIR / bid).mkdir(parents=True, exist_ok=True)
        return bid, BATCHES[bid]


def _remove_file(path):
    try:
        os.remove(path)
    except OSError:
        pass


def _sweep_old(max_age=CLEANUP_AFTER_SECONDS):
    """Delete uploaded workbooks and exported files that have not been used for a while,
    so temporary files never pile up (locally or on the server)."""
    now = time.time()
    with LOCK:
        for bid in [b for b, v in BATCHES.items() if now - v.get("touched", now) > max_age]:
            BATCHES.pop(bid, None)
            shutil.rmtree(UPLOAD_DIR / bid, ignore_errors=True)
        for jid in [j for j, v in JOBS.items() if v["status"] != "running" and now - v.get("created", now) > max_age]:
            JOBS.pop(jid, None)
            _remove_file(OUTPUT_DIR / ("%s.xlsx" % jid))


def _analyze_workbook(rec):
    """Scan one uploaded workbook so the page can show which worksheets are tracers."""
    wb = process_workbook(rec["path"], display_name=rec["filename"])
    rec.update({
        "error": wb.error,
        "tracers": [{
            "sheet": t.sheet_name, "unit": t.unit, "ok": t.ok,
            "score_text": fmt_pct(t.final_score) if t.final_score is not None else "",
            "findings": len(t.findings) if t.ok else 0,
            "errors": list(t.errors), "warnings": list(t.warnings),
        } for t in wb.tracers],
        "skipped": [{"sheet": n, "reason": why} for n, why in wb.skipped],
    })


def _refresh_flags(batch):
    """Identical files uploaded twice, and units that appear in more than one worksheet."""
    seen_hash, units = {}, {}
    for rec in batch["workbooks"]:
        rec["duplicate_of"] = seen_hash.get(rec["sha256"])
        seen_hash.setdefault(rec["sha256"], rec["filename"])
        for t in rec.get("tracers", []):
            if t["ok"] and t["unit"]:
                units.setdefault(t["unit"].strip().upper(), []).append("%s › %s" % (rec["filename"], t["sheet"]))
    for rec in batch["workbooks"]:
        for t in rec.get("tracers", []):
            where = units.get((t["unit"] or "").strip().upper(), []) if t["ok"] else []
            mine = "%s › %s" % (rec["filename"], t["sheet"])
            t["same_unit_in"] = [w for w in where if w != mine]


def _public(bid, batch):
    _refresh_flags(batch)
    keys = ("id", "filename", "error", "tracers", "skipped", "duplicate_of")
    return {"batch_id": bid, "workbooks": [{k: w.get(k) for k in keys} for w in batch["workbooks"]]}


# ---------------------------------------------------------------------------
# pages / API
# ---------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/workbooks", methods=["POST"])
def upload_workbooks():
    """Upload one or MANY .xlsx workbooks (form field "files", repeated).
    Each workbook may contain many tracer worksheets. New uploads are ADDED to the list."""
    _sweep_old()
    bid, batch = _batch(request.form.get("batch_id"))
    files = [f for f in request.files.getlist("files") if f and f.filename]
    if not files:
        return jsonify({"error": "No file received."}), 400
    rejected = []
    for f in files:
        name = os.path.basename(f.filename)
        if os.path.splitext(name)[1].lower() != ".xlsx":
            rejected.append("%s (not an .xlsx workbook)" % name)
            continue
        wid = uuid.uuid4().hex[:12]
        # unique temporary name per upload, so two files with the same name never overwrite each other
        path = UPLOAD_DIR / bid / ("%s__%s" % (wid, _safe_name(name)))
        f.save(str(path))
        rec = {"id": wid, "filename": name, "path": str(path), "sha256": _sha256(path)}
        try:
            _analyze_workbook(rec)
        except Exception as e:  # never crash the upload
            rec.update(error="Could not read the workbook: %s" % e, tracers=[], skipped=[])
        batch["workbooks"].append(rec)
    out = _public(bid, batch)
    out["rejected"] = rejected
    return jsonify(out)


@app.route("/api/workbooks/<bid>/<wid>", methods=["DELETE"])
def remove_workbook(bid, wid):
    bid, batch = _batch(bid, create=False)
    if not batch:
        return jsonify({"error": "Session expired - please reload the page."}), 404
    for rec in list(batch["workbooks"]):
        if rec["id"] == wid:
            batch["workbooks"].remove(rec)
            _remove_file(rec["path"])
    return jsonify(_public(bid, batch))


@app.route("/api/workbooks/<bid>/clear", methods=["POST"])
def clear_workbooks(bid):
    bid, batch = _batch(bid, create=False)
    if not batch:
        return jsonify({"error": "Session expired - please reload the page."}), 404
    for rec in batch["workbooks"]:
        _remove_file(rec["path"])
    batch["workbooks"] = []
    return jsonify(_public(bid, batch))


# ---------------------------------------------------------------------------
# EXPORT job (runs in a thread; the page polls /api/job/<id>)
# ---------------------------------------------------------------------------
@app.route("/api/export", methods=["POST"])
def export():
    _sweep_old()
    data = request.get_json(silent=True) or {}
    bid, batch = _batch(data.get("batch_id"), create=False)
    if not batch:
        return jsonify({"error": "Session expired - please reload the page."}), 404
    wbs = batch["workbooks"]
    if not wbs:
        return jsonify({"error": "Please upload at least one Excel workbook."}), 400
    if not any(t["ok"] for w in wbs for t in w.get("tracers", [])):
        return jsonify({"error": "No valid tracer worksheet was found in the uploaded workbooks."}), 400
    if not TEMPLATE_PATH.is_file():
        return jsonify({"error": "The internal Tracer Summary template is missing: %s" % TEMPLATE_PATH}), 500
    job_id = uuid.uuid4().hex
    job = {
        "id": job_id, "status": "running", "log": [], "current": 0, "total": 0, "created": time.time(),
        "current_file": "", "stage": "processing", "result": None,
        "download_name": _sanitize_output_filename(data.get("output_name")) + ".xlsx",
    }
    JOBS[job_id] = job
    files = [(w["filename"], w["path"]) for w in wbs]
    threading.Thread(target=_run_export, args=(job, files), daemon=True).start()
    return jsonify({"job_id": job_id})


def _run_export(job, files):
    """Loop over EVERY uploaded workbook and EVERY worksheet in it; all valid tracer
    worksheets from all workbooks go into ONE summary (one row per worksheet)."""
    def log(msg, kind="info"):
        job["log"].append({"t": kind, "m": msg})

    try:
        template_hash = _sha256(TEMPLATE_PATH)
        ok, failed, skipped = [], [], []
        workbooks_ok = 0
        # pass 1: open each workbook and find its tracer worksheets
        scanned = []
        for name, path in files:
            wbres = process_workbook(path, display_name=name)
            if wbres.error:
                log("ERROR: %s — %s" % (name, wbres.error), "err")
                failed.append({"filename": name, "errors": [wbres.error]})
                continue
            workbooks_ok += 1
            for sheet, why in wbres.skipped:
                skipped.append({"workbook": name, "sheet": sheet, "reason": why})
            scanned.append((name, wbres))
        total = sum(len(w.tracers) for _, w in scanned)
        job["total"] = total

        # pass 2: process every tracer worksheet of every workbook
        i = 0
        for name, wbres in scanned:
            log("Workbook: %s — %d tracer worksheet(s), %d skipped"
                % (name, len(wbres.tracers), len(wbres.skipped)), "head")
            for sheet, why in wbres.skipped:
                log("Skipped worksheet '%s' — %s" % (sheet, why), "info")
            for res in wbres.tracers:
                i += 1
                job.update(current=i, current_file="%s › %s" % (name, res.sheet_name))
                log("Processing %d of %d — %s › worksheet '%s'" % (i, total, name, res.sheet_name), "head")
                for w in res.warnings:
                    log("WARNING: " + w, "warn")
                if not res.ok:
                    for e in res.errors:
                        log("ERROR: %s › worksheet '%s' — %s" % (name, res.sheet_name, e), "err")
                    failed.append({"filename": "%s › worksheet '%s'" % (name, res.sheet_name), "errors": res.errors})
                    continue
                log("✓ Unit detected (C6): %s" % res.unit, "ok")
                log("✓ Final score detected: %s" % fmt_pct(res.final_score), "ok")
                log("✓ %d findings extracted  (score 0: %d · score 1: %d · excluded 2: %d · NA: %d)"
                    % (len(res.findings), res.count(0), res.count(1), res.count(2), res.count("NA")), "ok")
                res.display = "%s › %s" % (name, res.sheet_name)
                ok.append(res)

        counts = {"files_uploaded": len(files), "workbooks_processed": workbooks_ok,
                  "tracers_detected": total, "skipped": len(skipped), "skipped_list": skipped}
        if not ok:
            job.update(status="failed", stage="done")
            job["result"] = dict(counts, success=False, files_processed=0, findings=0,
                                 errors=len(failed), failed=failed, checks=[],
                                 message="No tracer worksheet could be processed.")
            return

        job.update(stage="writing", current_file="")
        log("Filling the internal Tracer Summary template with %d unit(s) from %d workbook(s)…"
            % (len(ok), workbooks_ok), "head")
        out_path = OUTPUT_DIR / ("%s.xlsx" % job["id"])
        info = write_summary(str(TEMPLATE_PATH), ok, str(out_path), layout=LAYOUT_PER_UNIT,
                             log=lambda m: log(m, "info"))
        job.update(stage="validating")
        log("Checking the exported workbook…", "head")
        checks = validate_output(str(out_path), str(TEMPLATE_PATH), ok, info)
        checks.append((_sha256(TEMPLATE_PATH) == template_hash,
                       "Internal template unchanged (templates/tracer_summary_template.xlsx)"))
        for passed, msg in checks:
            log(("✓ " if passed else "✗ FAILED: ") + msg, "ok" if passed else "err")
        n_fail = sum(1 for p, _ in checks if not p)
        job["result"] = dict(
            counts,
            success=n_fail == 0,
            files_processed=len(ok),
            findings=sum(len(r.findings) for r in ok),
            rows=len(info["rows"]),
            errors=len(failed),
            warnings=sum(1 for e in job["log"] if e["t"] == "warn"),
            failed=failed,
            checks_passed=len(checks) - n_fail,
            checks_total=len(checks),
            checks=[{"ok": p, "m": m} for p, m in checks],
            units=[{"unit": r.unit, "score": fmt_pct(r.final_score), "findings": len(r.findings),
                    "file": r.display} for r in ok],
            download_url="/api/download/%s" % job["id"],
            download_name=job["download_name"],
        )
        job.update(status="done", stage="done")
    except PermissionError:
        log("ERROR: could not save the exported file (permission denied).", "err")
        job.update(status="failed", stage="done", result={"success": False, "message": "Could not save the output."})
    except Exception as e:
        log("ERROR: " + str(e), "err")
        log(traceback.format_exc(), "err")
        job.update(status="failed", stage="done", result={"success": False, "message": str(e)})


@app.route("/api/job/<job_id>")
def job_status(job_id):
    job = JOBS.get(job_id)
    if not job:
        return jsonify({"error": "Unknown job."}), 404
    since = int(request.args.get("since", 0))
    out = {k: job[k] for k in ("status", "current", "total", "current_file", "stage", "result")}
    out.update(log=job["log"][since:], log_len=len(job["log"]))
    return jsonify(out)


@app.route("/api/download/<job_id>")
def download(job_id):
    job = JOBS.get(job_id)
    path = OUTPUT_DIR / ("%s.xlsx" % job_id)
    if not job or not path.exists():
        return jsonify({"error": "File not found - please click EXPORT again."}), 404
    return send_file(str(path), as_attachment=True, download_name=job["download_name"],
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# startup
# ---------------------------------------------------------------------------
def _clean_work_dirs():
    for d in (UPLOAD_DIR, OUTPUT_DIR):
        shutil.rmtree(d, ignore_errors=True)
        d.mkdir(parents=True, exist_ok=True)


def _free_port(preferred):
    for port in [preferred] + list(range(preferred + 1, preferred + 30)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    return 0


def _open_browser(url):
    """Open Google Chrome if installed, otherwise the default browser."""
    if os.environ.get("TRACER_NO_BROWSER"):
        return
    if sys.platform == "win32":
        candidates = [
            os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), r"Google\Chrome\Application\chrome.exe"),
            os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), r"Google\Chrome\Application\chrome.exe"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Google\Chrome\Application\chrome.exe"),
        ]
        for c in candidates:
            if c and os.path.isfile(c):
                import subprocess
                subprocess.Popen([c, url])
                return
    webbrowser.open(url)


if __name__ == "__main__":
    _clean_work_dirs()
    if os.environ.get("PORT"):
        # Started directly on a server (e.g. Render without Gunicorn): listen on all interfaces.
        app.run(host="0.0.0.0", port=int(os.environ["PORT"]), debug=False, threaded=True)
        sys.exit(0)
    port = _free_port(PREFERRED_PORT)
    url = "http://127.0.0.1:%d" % port
    print("=" * 64)
    print("  %s is running at  %s" % (APP_NAME, url))
    print("  Your browser will open automatically.")
    print("  Keep this window open while you use the tool.")
    print("  Close this window to stop the tool.")
    print("=" * 64)
    import logging
    import flask.cli
    logging.getLogger("werkzeug").setLevel(logging.ERROR)   # no request log / dev-server notice
    flask.cli.show_server_banner = lambda *a, **k: None
    threading.Timer(1.2, _open_browser, args=(url,)).start()
    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)
