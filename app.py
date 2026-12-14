"""OpenScan web app: upload scans/PDFs, OCR them, preview, and export PDF / DOCX / XLSX / TXT."""
import os
import re
import shutil
import threading
import time
import traceback
import uuid

from flask import Flask, abort, jsonify, render_template, request, send_file

import ocr_engine as eng

BASE = os.path.dirname(os.path.abspath(__file__))
JOBS_DIR = os.path.join(BASE, "jobs")
ALLOWED = {".pdf"} | eng.IMAGE_EXT
JOB_TTL = 2 * 3600

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 150 * 1024 * 1024
JOBS = {}
LOCK = threading.Lock()


def cleanup():
    now = time.time()
    with LOCK:
        for jid in [j for j, v in JOBS.items() if now - v["created"] > JOB_TTL]:
            JOBS.pop(jid, None)
            shutil.rmtree(os.path.join(JOBS_DIR, jid), ignore_errors=True)


def run_job(jid, path, langs, do_deskew, do_tables):
    job = JOBS[jid]

    def progress(done, total):
        job["done"], job["total"] = done, total

    try:
        job["state"] = "running"
        res = eng.process_document(path, os.path.join(JOBS_DIR, jid, "out"), langs,
                                   do_deskew, do_tables, progress)
        job["result"] = res
        job["state"] = "done"
    except Exception as e:  # surfaced to the UI
        traceback.print_exc()
        job["state"], job["error"] = "error", str(e)


@app.get("/")
def index():
    # Served as a static file (no Jinja), so CSS/JS braces like "{#" are never parsed as template syntax.
    return send_file(os.path.join(BASE, "templates", "index.html"), mimetype="text/html")


@app.get("/api/langs")
def langs():
    return jsonify(eng.available_languages())


@app.post("/api/jobs")
def create_job():
    cleanup()
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="No file uploaded"), 400
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in ALLOWED:
        return jsonify(error=f"Unsupported file type {ext or '(none)'}. Use PDF, PNG, JPG, TIFF, BMP or WebP."), 400
    jid = uuid.uuid4().hex[:12]
    jdir = os.path.join(JOBS_DIR, jid)
    os.makedirs(jdir)
    path = os.path.join(jdir, "input" + ext)
    f.save(path)
    try:
        total = eng.count_pages(path)
    except Exception:
        shutil.rmtree(jdir, ignore_errors=True)
        return jsonify(error="Could not read that file. It may be corrupt or password protected."), 400
    stem = re.sub(r"[^\w\- .]+", "_", os.path.splitext(os.path.basename(f.filename))[0]).strip() or "document"
    selected = [l for l in request.form.get("langs", "eng").split(",") if l]
    JOBS[jid] = {"created": time.time(), "state": "queued", "done": 0, "total": total, "stem": stem}
    threading.Thread(target=run_job, daemon=True, args=(
        jid, path, selected, request.form.get("deskew", "1") == "1", request.form.get("tables", "1") == "1")).start()
    return jsonify(id=jid, total=total)


def get_job(jid):
    job = JOBS.get(jid)
    if not job:
        abort(404)
    return job


@app.get("/api/jobs/<jid>")
def job_status(jid):
    job = get_job(jid)
    out = {k: job.get(k) for k in ("state", "done", "total", "error")}
    if job["state"] == "done":
        res = job["result"]
        out["langs"] = res["langs"]
        out["pages"] = [{
            "n": p["n"], "text": eng.page_text(p), "tables": len(p["tables"]), "angle": round(p["angle"], 1),
            "words": len(p["words"]),
            "conf": round(sum(w["conf"] for w in p["words"]) / len(p["words"]), 1) if p["words"] else 0,
        } for p in res["pages"]]
    return jsonify(out)


@app.get("/api/jobs/<jid>/pages/<int:n>")
def page_data(jid, n):
    job = get_job(jid)
    if job["state"] != "done" or not 1 <= n <= len(job["result"]["pages"]):
        abort(404)
    p = job["result"]["pages"][n - 1]
    return jsonify(width=p["size"][0], height=p["size"][1],
                   words=[[w["x"], w["y"], w["w"], w["h"], round(w["conf"]), w["text"]] for w in p["words"]],
                   tables=[list(t["bbox"]) for t in p["tables"]])


@app.get("/api/jobs/<jid>/pages/<int:n>.jpg")
def page_image(jid, n):
    get_job(jid)
    path = os.path.join(JOBS_DIR, jid, "out", f"page{n}.jpg")
    if not os.path.exists(path):
        abort(404)
    return send_file(path, mimetype="image/jpeg")


MIME = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "txt": "text/plain; charset=utf-8",
}


@app.get("/api/jobs/<jid>/download/<fmt>")
def download(jid, fmt):
    job = get_job(jid)
    if job["state"] != "done" or fmt not in MIME:
        abort(404)
    name = job["stem"] + (" (searchable)" if fmt == "pdf" else "") + "." + fmt
    return send_file(job["result"]["files"][fmt], mimetype=MIME[fmt], as_attachment=True, download_name=name)


if __name__ == "__main__":
    os.makedirs(JOBS_DIR, exist_ok=True)
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=int(os.environ.get("PORT", 5000)), threaded=True)
