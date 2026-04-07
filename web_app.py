"""
Elliot Systems — Resume Converter Web App
Flask web interface for HR to upload and convert resumes.
"""

import os
import sys
import uuid
import threading
import logging
from datetime import datetime
from io import BytesIO

from flask import (
    Flask, request, jsonify, render_template,
    send_file, abort
)

sys.path.insert(0, os.path.dirname(__file__))

from config.settings import OPENAI_API_KEY, SLACK_WEBHOOK_URL, OUTPUT_DIR, LOGO_PATH, validate
from pipeline.parser import parse_file
from pipeline.extractor import extract_resume_data
from pipeline.generator import generate_resume
from pipeline.pdf_generator import generate_resume_pdf
from pipeline.gdocs_generator import generate_resume_gdocs
from models.resume_schema import ResumeData

import tempfile
import json
import urllib.request

# ── Logging ──
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("resume-web")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max upload

SUPPORTED_EXTENSIONS = {".pdf", ".docx"}
TEMP_DIR = tempfile.mkdtemp(prefix="elliot_uploads_")

# In-memory job store: { job_id: { filename, status, message, output_bytes, candidate_name, ts } }
jobs: dict = {}
jobs_lock = threading.Lock()


# ══════════════════════════════════════════════════
# Helpers
# ══════════════════════════════════════════════════

def allowed_file(filename: str) -> bool:
    ext = os.path.splitext(filename)[1].lower()
    return ext in SUPPORTED_EXTENSIONS


def update_job(job_id: str, **kwargs):
    with jobs_lock:
        if job_id in jobs:
            jobs[job_id].update(kwargs)


def detect_gaps(data: ResumeData):
    TEMPLATE_SECTIONS = {
        "summary": "Summary",
        "experience": "Professional Experience",
        "education": "Education",
        "skills_and_certifications": "Skills and Certifications",
    }
    missing = []
    for field_name, display_name in TEMPLATE_SECTIONS.items():
        value = getattr(data, field_name, None)
        if value is None:
            missing.append(display_name)
        elif isinstance(value, str) and (value.strip() == "" or value.strip().upper() == "N/A"):
            missing.append(display_name)
        elif isinstance(value, list) and len(value) == 0:
            missing.append(display_name)

    extra = []
    if data.extra_sections:
        for section in data.extra_sections:
            if section.title.strip() and section.content:
                extra.append(section.title.strip())

    return extra, missing


def send_slack_notification(data, output_filename, extra, missing):
    if not SLACK_WEBHOOK_URL:
        return

    candidate = data.candidate_name or "Unknown Candidate"
    ts = datetime.now().strftime("%Y-%m-%d %H:%M")

    extra_text = "\n".join(f"• *{s}* — found in resume, NOT included in converted output" for s in extra) if extra else "✅ None"
    missing_text = "\n".join(f"• *{s}* — required by template, not provided by candidate" for s in missing) if missing else "✅ None"

    payload = {
        "blocks": [
            {"type": "header", "text": {"type": "plain_text", "text": "📄 Elliot Systems — Resume Processed", "emoji": True}},
            {"type": "section", "fields": [
                {"type": "mrkdwn", "text": f"*Candidate:*\n{candidate}"},
                {"type": "mrkdwn", "text": f"*Output File:*\n{output_filename}"},
                {"type": "mrkdwn", "text": f"*Processed At:*\n{ts}"},
                {"type": "mrkdwn", "text": f"*Extra (Dropped):* {len(extra)}  |  *Missing:* {len(missing)}"},
            ]},
            {"type": "divider"},
            {"type": "section", "text": {"type": "mrkdwn", "text": f"*📋 Extra Sections from Resume (not included in output):*\n{extra_text}"}},
            {"type": "divider"},
            {"type": "section", "text": {"type": "mrkdwn", "text": f"*⚠️ Missing Sections (required by template, not provided by candidate):*\n{missing_text}"}},
        ]
    }

    try:
        req = urllib.request.Request(
            SLACK_WEBHOOK_URL,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
        )
        urllib.request.urlopen(req, timeout=10)
    except Exception as e:
        log.warning(f"Slack notification failed: {e}")


# ══════════════════════════════════════════════════
# Background processing
# ══════════════════════════════════════════════════

def process_resume(job_id: str, input_path: str, original_filename: str):
    try:
        base_name = os.path.splitext(original_filename)[0]
        output_filename = f"{base_name}_converted.docx"

        update_job(job_id, status="parsing", message="Reading file...")
        log.info(f"[{job_id}] Parsing: {original_filename}")
        parse_result = parse_file(input_path)

        if not parse_result.has_enough_text and not parse_result.has_images:
            raise ValueError("Could not extract text or images — file may be empty or corrupted.")

        update_job(job_id, status="extracting", message="Extracting information with AI...")
        log.info(f"[{job_id}] AI extraction...")
        resume_data = extract_resume_data(parse_result, OPENAI_API_KEY)

        update_job(job_id, status="generating", message="Generating formatted resume...")
        log.info(f"[{job_id}] Generating DOCX...")

        # Generate to a BytesIO buffer
        tmp_output = os.path.join(TEMP_DIR, f"{job_id}_output.docx")
        logo = LOGO_PATH if os.path.exists(LOGO_PATH) else None
        generate_resume(resume_data, tmp_output, logo_path=logo)

        with open(tmp_output, "rb") as f:
            output_bytes = f.read()

        # Generate PDF (non-fatal if it fails)
        pdf_bytes = None
        try:
            tmp_pdf = os.path.join(TEMP_DIR, f"{job_id}_output.pdf")
            generate_resume_pdf(resume_data, tmp_pdf, logo_path=logo)
            with open(tmp_pdf, "rb") as f:
                pdf_bytes = f.read()
            log.info(f"[{job_id}] PDF generated successfully")
        except Exception as e:
            log.warning(f"[{job_id}] PDF generation failed: {e}")

        # Generate Google Docs DOCX (non-fatal if it fails)
        gdocs_bytes = None
        try:
            tmp_gdocs = os.path.join(TEMP_DIR, f"{job_id}_gdocs.docx")
            generate_resume_gdocs(resume_data, tmp_gdocs, logo_path=logo)
            with open(tmp_gdocs, "rb") as f:
                gdocs_bytes = f.read()
            log.info(f"[{job_id}] GDocs DOCX generated successfully")
        except Exception as e:
            log.warning(f"[{job_id}] GDocs generation failed: {e}")

        # Gap detection + Slack
        extra, missing = detect_gaps(resume_data)
        send_slack_notification(resume_data, output_filename, extra, missing)

        update_job(
            job_id,
            status="done",
            message="Conversion complete!",
            output_bytes=output_bytes,
            pdf_bytes=pdf_bytes,
            gdocs_bytes=gdocs_bytes,
            output_filename=output_filename,
            candidate_name=resume_data.candidate_name or base_name,
            extra_sections=extra,
            missing_sections=missing,
        )
        log.info(f"[{job_id}] Done: {original_filename} → {output_filename}")

    except Exception as e:
        log.error(f"[{job_id}] Failed: {e}", exc_info=True)
        update_job(job_id, status="error", message=str(e))
    finally:
        # Clean up temp input file
        try:
            os.remove(input_path)
        except Exception:
            pass


# ══════════════════════════════════════════════════
# Routes
# ══════════════════════════════════════════════════

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    files = request.files.getlist("resumes")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No files provided"}), 400

    created_jobs = []
    for file in files:
        if not file or file.filename == "":
            continue
        if not allowed_file(file.filename):
            continue

        job_id = str(uuid.uuid4())
        safe_filename = file.filename.replace("/", "_").replace("\\", "_")
        input_path = os.path.join(TEMP_DIR, f"{job_id}_{safe_filename}")
        file.save(input_path)

        with jobs_lock:
            jobs[job_id] = {
                "job_id": job_id,
                "filename": safe_filename,
                "status": "queued",
                "message": "Queued for processing...",
                "output_bytes": None,
                "pdf_bytes": None,
                "gdocs_bytes": None,
                "output_filename": None,
                "candidate_name": None,
                "extra_sections": [],
                "missing_sections": [],
                "ts": datetime.now().isoformat(),
            }

        t = threading.Thread(target=process_resume, args=(job_id, input_path, safe_filename), daemon=True)
        t.start()

        created_jobs.append({"job_id": job_id, "filename": safe_filename})
        log.info(f"Queued job {job_id} for {safe_filename}")

    if not created_jobs:
        return jsonify({"error": "No valid PDF or DOCX files found"}), 400

    return jsonify({"jobs": created_jobs})


@app.route("/status/<job_id>")
def status(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404

    return jsonify({
        "job_id": job["job_id"],
        "filename": job["filename"],
        "status": job["status"],
        "message": job["message"],
        "candidate_name": job.get("candidate_name"),
        "output_filename": job.get("output_filename"),
        "extra_sections": job.get("extra_sections", []),
        "missing_sections": job.get("missing_sections", []),
        "pdf_available": job.get("pdf_bytes") is not None,
        "gdocs_available": job.get("gdocs_bytes") is not None,
    })


@app.route("/download/<job_id>")
def download(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)

    if not job or job["status"] != "done" or not job.get("output_bytes"):
        abort(404)

    return send_file(
        BytesIO(job["output_bytes"]),
        as_attachment=True,
        download_name=job["output_filename"],
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/download/<job_id>/pdf")
def download_pdf(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)

    if not job or job["status"] != "done" or not job.get("pdf_bytes"):
        abort(404)

    pdf_filename = job["output_filename"].replace(".docx", ".pdf")
    return send_file(
        BytesIO(job["pdf_bytes"]),
        as_attachment=True,
        download_name=pdf_filename,
        mimetype="application/pdf",
    )


@app.route("/download/<job_id>/gdocs")
def download_gdocs(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)

    if not job or job["status"] != "done" or not job.get("gdocs_bytes"):
        abort(404)

    gdocs_filename = job["output_filename"].replace(".docx", "_gdocs.docx")
    return send_file(
        BytesIO(job["gdocs_bytes"]),
        as_attachment=True,
        download_name=gdocs_filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/health")
def health():
    return jsonify({"status": "ok"})


@app.route("/shutdown", methods=["POST"])
def shutdown():
    """Gracefully stop the server — called from the UI."""
    def _stop():
        import time
        time.sleep(0.5)
        os.kill(os.getpid(), 9)
    threading.Thread(target=_stop, daemon=True).start()
    return jsonify({"status": "shutting_down"})


# ══════════════════════════════════════════════════
# Main
# ══════════════════════════════════════════════════

if __name__ == "__main__":
    validate()
    port = int(os.environ.get("PORT", 8080))
    log.info(f"Starting on http://localhost:{port}")
    app.run(host="0.0.0.0", port=port, debug=False)
