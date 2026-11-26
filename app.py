"""
MCH Nursing Tracer Summary Tool - web application

Run locally:  double-click run.bat   (or:  python app.py)
On Render:    gunicorn app:app --workers 1 --threads 4 --timeout 120

Workflow:  Upload ONE Excel workbook (one worksheet per unit tracer)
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
import traceback
import uuid
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

from core import duplicate_units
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

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"), static_folder=str(BASE_DIR / "static"))
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024

# Single-user tool: in-memory state is enough (run with ONE worker).
BATCHES = {}   # batch_id -> {"workbook": record | None}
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
            return batch_id, BATCHES[batch_id]
        if not create:
            return None, None
        bid = batch_id or uuid.uuid4().hex
        BATCHES[bid] = {"workbook": None}
        (UPLOAD_DIR / bid).mkdir(parents=True, exist_ok=True)
        return bid, BATCHES[bid]


def _analyze_workbook(rec):
    """Scan the uploaded workbook so the page can show which worksheets are tracers."""
    wb = process_workbook(rec["path"], display_name=rec["filename"])
    dup = {r.unit.strip().upper() for rs in duplicate_units([t for t in wb.tracers if t.ok]).values() for r in rs}
    rec.update({
        "error": wb.error,
        "tracers": [{
            "sheet": t.sheet_name, "unit": t.unit, "ok": t.ok,
            "score_text": fmt_pct(t.final_score) if t.final_score is not None else "",
            "findings": len(t.findings) if t.ok else 0,
            "errors": list(t.errors), "warnings": list(t.warnings),
            "same_unit": bool(t.ok and t.unit.strip().upper() in dup),
        } for t in wb.tracers],
        "skipped": [{"sheet": n, "reason": why} for n, why in wb.skipped],
    })


def _public(bid, batch):
    wb = batch["workbook"]
    if not wb:
        return {"batch_id": bid, "workbook": None}
    return {"batch_id": bid, "workbook": {k: wb.get(k) for k in ("filename", "error", "tracers", "skipped")}}


# ---------------------------------------------------------------------------
# pages / API
# ---------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/workbook", methods=["POST"])
def upload_workbook():
    """Upload ONE .xlsx workbook. A new upload replaces the previous one."""
    bid, batch = _batch(request.form.get("batch_id"))
    files = request.files.getlist("file")
    if not files:
        return jsonify({"error": "No file received."}), 400
    if len(files) > 1:
        return jsonify({"error": "Please upload ONE Excel workbook (it can contain many tracer worksheets)."}), 400
    f = files[0]
    name = f.filename or "workbook.xlsx"
    if os.path.splitext(name)[1].lower() != ".xlsx":
        return jsonify({"error": "Please upload an Excel workbook (.xlsx)."}), 400
    old = batch["workbook"]
    if old:
        try:
            os.remove(old["path"])
        except OSError:
            pass
    path = UPLOAD_DIR / bid / ("%s__%s" % (uuid.uuid4().hex[:8], _safe_name(name)))
    f.save(str(path))
    rec = {"filename": os.path.basename(name), "path": str(path)}
    try:
        _analyze_workbook(rec)
    except Exception as e:  # never crash the upload
        rec.update(error="Could not read the workbook: %s" % e, tracers=[], skipped=[])
    batch["workbook"] = rec
    return jsonify(_public(bid, batch))


@app.route("/api/workbook/<bid>", methods=["DELETE"])
def remove_workbook(bid):
    bid, batch = _batch(bid, create=False)
    if not batch:
        return jsonify({"error": "Session expired - please reload the page."}), 404
    if batch["workbook"]:
        try:
            os.remove(batch["workbook"]["path"])
        except OSError:
            pass
    batch["workbook"] = None
    return jsonify(_public(bid, batch))


# ---------------------------------------------------------------------------
# EXPORT job (runs in a thread; the page polls /api/job/<id>)
# ---------------------------------------------------------------------------
@app.route("/api/export", methods=["POST"])
def export():
    data = request.get_json(silent=True) or {}
    bid, batch = _batch(data.get("batch_id"), create=False)
    if not batch:
        return jsonify({"error": "Session expired - please reload the page."}), 404
    wb = batch["workbook"]
    if not wb:
        return jsonify({"error": "Please upload the Excel workbook first."}), 400
    if wb.get("error"):
        return jsonify({"error": wb["error"]}), 400
    if not any(t["ok"] for t in wb["tracers"]):
        return jsonify({"error": "No valid tracer worksheet was found in this workbook."}), 400
    if not TEMPLATE_PATH.is_file():
        return jsonify({"error": "The internal Tracer Summary template is missing: %s" % TEMPLATE_PATH}), 500
    job_id = uuid.uuid4().hex
    job = {
        "id": job_id, "status": "running", "log": [], "current": 0, "total": len(wb["tracers"]),
        "current_file": "", "stage": "processing", "result": None,
        "download_name": _sanitize_output_filename(data.get("output_name")) + ".xlsx",
    }
    JOBS[job_id] = job
    threading.Thread(target=_run_export, args=(job, dict(wb)), daemon=True).start()
    return jsonify({"job_id": job_id})


def _run_export(job, wbrec):
    def log(msg, kind="info"):
        job["log"].append({"t": kind, "m": msg})

    try:
        template_hash = _sha256(TEMPLATE_PATH)
        log("Workbook: %s" % wbrec["filename"], "head")
        wbres = process_workbook(wbrec["path"], display_name=wbrec["filename"])
        if wbres.error:
            raise ValueError(wbres.error)
        for name, why in wbres.skipped:
            log("Skipped worksheet '%s' — %s" % (name, why), "info")

        ok, failed = [], []
        n = len(wbres.tracers)
        job["total"] = n
        for i, res in enumerate(wbres.tracers, 1):
            job.update(current=i, current_file=res.sheet_name)
            log("Processing %d of %d — worksheet '%s'" % (i, n, res.sheet_name), "head")
            for w in res.warnings:
                log("WARNING: " + w, "warn")
            if not res.ok:
                for e in res.errors:
                    log("ERROR: worksheet '%s' — %s" % (res.sheet_name, e), "err")
                failed.append({"filename": "Worksheet '%s'" % res.sheet_name, "errors": res.errors})
                continue
            log("✓ Unit detected (C6): %s" % res.unit, "ok")
            log("✓ Final score detected: %s" % fmt_pct(res.final_score), "ok")
            log("✓ %d findings extracted  (score 0: %d · score 1: %d · excluded 2: %d · NA: %d)"
                % (len(res.findings), res.count(0), res.count(1), res.count(2), res.count("NA")), "ok")
            ok.append(res)

        if not ok:
            job.update(status="failed", stage="done")
            job["result"] = {"success": False, "files_processed": 0, "findings": 0,
                             "errors": len(failed), "failed": failed, "checks": [],
                             "message": "No tracer worksheet could be processed."}
            return

        job.update(stage="writing", current_file="")
        log("Filling the internal Tracer Summary template…", "head")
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
        job["result"] = {
            "success": n_fail == 0,
            "files_processed": len(ok),
            "findings": sum(len(r.findings) for r in ok),
            "rows": len(info["rows"]),
            "errors": len(failed),
            "skipped": len(wbres.skipped),
            "warnings": sum(1 for e in job["log"] if e["t"] == "warn"),
            "failed": failed,
            "checks_passed": len(checks) - n_fail,
            "checks_total": len(checks),
            "checks": [{"ok": p, "m": m} for p, m in checks],
            "units": [{"unit": r.unit, "score": fmt_pct(r.final_score), "findings": len(r.findings),
                       "file": r.sheet_name} for r in ok],
            "download_url": "/api/download/%s" % job["id"],
            "download_name": job["download_name"],
        }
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
