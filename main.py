"""Flask web application for the ATS Resume Score Checker."""

import os
import tempfile
from flask import Flask, jsonify, render_template, request
from werkzeug.utils import secure_filename

from ats_scorer import (
    MAX_FILE_SIZE_BYTES,
    UnreadableResumeError,
    evaluate_resume,
    extract_resume_document,
    validate_resume_extension,
)


app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app.config["UPLOAD_FOLDER"] = os.path.join(BASE_DIR, "uploads")
app.config["MAX_CONTENT_LENGTH"] = MAX_FILE_SIZE_BYTES


def _ensure_upload_dir() -> str:
    upload_dir = os.path.abspath(app.config["UPLOAD_FOLDER"])
    os.makedirs(upload_dir, exist_ok=True)
    return upload_dir


@app.errorhandler(413)
def handle_file_too_large(_err):
    """Return a user-friendly error when upload exceeds MAX_CONTENT_LENGTH."""
    max_mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
    return (
        render_template(
            "matchresume.html",
            error=f"Uploaded file is too large. Maximum allowed size is {max_mb} MB.",
            job_description="",
            max_mb=max_mb,
        ),
        413,
    )


@app.route("/", methods=["GET", "POST"])
def index():
    """Render the ATS checker page and handle direct form submissions."""
    if request.method == "POST":
        return _process_ats_request()
    max_mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
    return render_template("matchresume.html", job_description="", max_mb=max_mb)


@app.route("/matcher", methods=["GET", "POST"])
def matcher():
    """Analyze one PDF/DOCX resume against a job description."""
    if request.method == "GET":
        max_mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
        return render_template("matchresume.html", job_description="", max_mb=max_mb)
    return _process_ats_request()


@app.route("/health", methods=["GET"])
def health():
    """Lightweight health check endpoint."""
    return jsonify({"status": "ok"}), 200


def _process_ats_request():
    max_mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
    job_description = (request.form.get("job_description") or "").strip()

    uploaded_files = [
        f for f in request.files.getlist("resume") if f and (f.filename or "").strip()
    ]
    if len(uploaded_files) > 1:
        return (
            render_template(
                "matchresume.html",
                error="Please upload only one resume file (PDF or DOCX).",
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )

    resume_file = uploaded_files[0] if uploaded_files else None
    if resume_file is None:
        return (
            render_template(
                "matchresume.html",
                error="Please upload a resume file (.pdf or .docx).",
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )

    if len(job_description) < 20 or len(job_description.split()) < 5:
        return (
            render_template(
                "matchresume.html",
                error="Please paste a complete job description (at least 5 words / 20 characters).",
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )

    raw_filename = resume_file.filename or ""
    safe_display_name = secure_filename(os.path.basename(raw_filename)) or "resume"

    try:
        ext = validate_resume_extension(raw_filename)
    except UnreadableResumeError as exc:
        return (
            render_template(
                "matchresume.html",
                error=str(exc),
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )

    upload_dir = _ensure_upload_dir()
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix="ats_",
            suffix=ext,
            dir=upload_dir,
            delete=False,
        ) as tmp:
            temp_path = tmp.name

        resume_file.save(temp_path)
        resume_doc = extract_resume_document(temp_path, original_filename=safe_display_name)
        result = evaluate_resume(
            resume_doc=resume_doc,
            job_description=job_description,
            resume_filename=safe_display_name,
        )
    except UnreadableResumeError as exc:
        return (
            render_template(
                "matchresume.html",
                error=str(exc),
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )
    except Exception:
        return (
            render_template(
                "matchresume.html",
                error="Unable to process this resume file. Please verify the file is a valid, uncorrupted PDF or DOCX.",
                job_description=job_description,
                max_mb=max_mb,
            ),
            400,
        )
    finally:
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass

    return render_template(
        "matchresume.html",
        result=result,
        job_description=job_description,
        max_mb=max_mb,
    )


if __name__ == "__main__":
    _ensure_upload_dir()
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
