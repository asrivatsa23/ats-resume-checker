# ATS Resume Score Checker

A local Python Flask web application that evaluates a single resume (`.pdf` or `.docx`) against a job description and produces an estimated ATS score out of 100 with transparent deductions, matched/missing skills, and prioritized improvements.

> **Important Estimate Notice:** Any score shown by this tool is an **estimate**. Real Applicant Tracking Systems (ATS) vary significantly between employers and configure different parsing engines, keyword weights, and screening questions.

## Features

- **100-Point Transparent ATS Rubric**
  - **Skills & Keywords Match (50 pts):** Evaluates canonical skill coverage (`35 pts`) and overall job-description terminology overlap (`15 pts`).
  - **Relevant Experience & Projects (20 pts):** Checks action verbs (`6 pts`), measurable metrics (`5 pts`), demonstration of matched skills inside Experience/Projects (`5 pts`), and date ranges/role alignment (`4 pts`).
  - **Resume Sections (15 pts):** Verifies Contact, Summary, Skills, Experience, and Education (`3 pts` each).
  - **Readability & Formatting (15 pts):** Evaluates bullet usage (`4 pts`), length/page count (`4 pts`), paragraph conciseness (`3 pts`), and ATS-safe text extraction (`4 pts`).
- **Skill Variant Normalization:** Treats variants such as `JS` and `JavaScript` (or `K8s` and `Kubernetes`, `Postgres` and `PostgreSQL`) as the same skill while keeping `C++`, `C#`, and `C` distinct and intact.
- **Prioritized "What to Change" List:** Ordered by importance (`High`, `Medium`, `Low` and point impact), showing for each item:
  1. **Problem**
  2. **Where it is**
  3. **How to fix it**
  4. **Example rewrite** (using `[placeholders]` for unknown figures—never inventing skills, experience, or numbers)
- **100% Local & Free:** Runs purely in Python with no paid APIs or external LLM calls.
- **Mobile-Friendly UI:** Clean responsive layout designed for both desktop and mobile screens.

## Upload Security & Privacy

- Accepts **one** `.pdf` or `.docx` resume per check.
- Enforces a **5 MB** upload size limit (`MAX_CONTENT_LENGTH`) and validates file headers/structure (`%PDF-` signature, ZIP/`word/document.xml` check, zip-bomb size limit).
- Uses `werkzeug.utils.secure_filename` for display names and stores uploads only under randomized temporary filenames inside `uploads/`.
- **Deletes uploaded resumes immediately** after processing (including on errors).
- Rejects empty, corrupted, password-protected, or image-only/scanned PDFs with clear error messages.

## Project Structure

- `main.py` — Flask routes, upload validation, temporary file cleanup, and error handling
- `ats_scorer.py` — Deterministic ATS extraction, skill canonicalization, scoring engine, and recommendation generator
- `templates/matchresume.html` — Mobile-friendly HTML template
- `static/styles.css` — Responsive stylesheet
- `tests/test_ats_checker.py` — Unit and Flask integration tests using generated made-up PDF and DOCX resumes

## Local Setup

```bash
python -m venv .venv
# On Windows PowerShell:
.\.venv\Scripts\Activate.ps1
# On macOS/Linux:
# source .venv/bin/activate

pip install -r requirements.txt
python main.py
```

By default the app runs on `http://127.0.0.1:10000` (or the `PORT` environment variable).

## Running Tests

```bash
python -m unittest discover -s tests -v
```

## Attribution

Upgraded from the original [resume-job-matcher](https://github.com/riddhitaharabadkar/resume-job-matcher) project.

