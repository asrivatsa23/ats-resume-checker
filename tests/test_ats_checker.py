"""Tests for the ATS Resume Score Checker using made-up PDF and DOCX resumes."""

import io
import os
import tempfile
import unittest
import xml.sax.saxutils as saxutils
import zipfile

from ats_scorer import (
    MAX_FILE_SIZE_BYTES,
    UnreadableResumeError,
    evaluate_resume,
    extract_resume_document,
    extract_skills,
)
import main as flask_app_module


def make_pdf_bytes(lines: list[str]) -> bytes:
    """Build a minimal valid single-page PDF containing selectable text lines."""
    escaped = []
    for idx, line in enumerate(lines):
        safe = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        y = 750 - (idx * 14)
        escaped.append(f"BT /F1 11 Tf 50 {y} Td ({safe}) Tj ET")
    stream_data = "\n".join(escaped).encode("latin-1", errors="replace")

    objects = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n",
        b"4 0 obj\n<< /Length " + str(len(stream_data)).encode("ascii") + b" >>\nstream\n" + stream_data + b"\nendstream\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
    ]

    buf = io.BytesIO()
    buf.write(b"%PDF-1.4\n")
    offsets = []
    for obj in objects:
        offsets.append(buf.tell())
        buf.write(obj)

    xref_pos = buf.tell()
    buf.write(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
    buf.write(b"0000000000 65535 f \n")
    for off in offsets:
        buf.write(f"{off:010d} 00000 n \n".encode("ascii"))
    buf.write(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return buf.getvalue()


def make_docx_bytes(lines: list[str], *, include_image: bool = False) -> bytes:
    """Build a minimal valid DOCX archive containing the given paragraph lines."""
    paragraphs = "".join(
        f"<w:p><w:r><w:t>{saxutils.escape(line)}</w:t></w:r></w:p>" for line in lines
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{paragraphs}</w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("word/document.xml", document_xml)
        if include_image:
            zf.writestr("word/media/photo.png", b"fakepng")
    return buf.getvalue()


SAMPLE_JD = """
Senior Backend & Full-Stack Engineer
We are looking for a Software Engineer with 3+ years of experience.
Required Skills:
- Proficiency in Python, JavaScript, C++, and C#
- Experience with Flask, PostgreSQL, Docker, and REST APIs
- Familiarity with Git, Automated Testing, and CI/CD pipelines
Responsibilities:
- Design and build scalable backend APIs and services
- Write unit tests and collaborate in Agile sprints
"""

STRONG_RESUME_LINES = [
    "Jordan Taylor",
    "jordan.taylor@example.com | +1-555-234-5678 | https://github.com/jordantaylor",
    "Summary",
    "Backend and Full-Stack Software Engineer with 4+ years of experience building scalable web APIs in Python, Flask, JS, and PostgreSQL.",
    "Skills",
    "Languages: Python, JS, C++, C#, SQL",
    "Frameworks & Cloud: Flask, REST API, PostgreSQL, Docker, Git, CI/CD, Agile",
    "Experience",
    "Software Engineer - Acme Cloud Labs | Jan 2022 - Present",
    "- Built REST API microservices in Python and Flask serving 120,000+ daily requests.",
    "- Optimized PostgreSQL queries and caching, reducing p95 API latency by 38%.",
    "- Containerized backend services with Docker and automated CI/CD pipelines via Git.",
    "- Built diagnostic tooling in C++ and C# integrations for legacy Windows agents.",
    "- Implemented JS dashboard widgets and expanded automated unit testing coverage to 92%.",
    "Projects",
    "OpenMetrics Collector | 2021 - 2022",
    "- Designed an open-source metrics exporter handling 15,000 events/min with 99.9% uptime.",
    "Education",
    "B.S. in Computer Science - State University (2020)",
    "Additional Notes",
    "Collaborated across Agile teams to deliver reliable API releases, conduct code reviews, mentor junior developers, and improve deployment velocity across multiple cloud environments.",
]

WEAK_RESUME_LINES = [
    "Alex Morgan",
    "Focused on learning software and helping teams.",
    "Worked on several coding assignments and fixed bugs in C# applications during college.",
    "Familiar with HTML and basic scripting.",
]


class TestATSScorer(unittest.TestCase):
    """Unit tests for skill normalization, scoring transparency, and recommendations."""

    def test_js_javascript_variant_and_cpp_csharp_preserved(self):
        jd_skills = extract_skills("Need JavaScript, C++, C#, Kubernetes, and PostgreSQL.")
        res_skills = extract_skills("Built web tools using JS, C#, K8s, and Postgres.")

        self.assertIn("JavaScript", jd_skills)
        self.assertIn("JavaScript", res_skills)
        self.assertIn("C++", jd_skills)
        self.assertIn("C#", jd_skills)
        self.assertIn("C#", res_skills)
        self.assertIn("Kubernetes", jd_skills)
        self.assertIn("Kubernetes", res_skills)
        self.assertNotIn("C++", res_skills)
        # Ensure C++ and C# did not falsely match standalone C
        self.assertNotIn("C", jd_skills)
        self.assertNotIn("C", res_skills)
        # Ensure Node.js does not falsely trigger standalone JS
        node_only = extract_skills("Built backend APIs in Node.js and .NET.")
        self.assertIn("Node.js", node_only)
        self.assertIn(".NET", node_only)
        self.assertNotIn("JavaScript", node_only)

    def test_encrypted_pdf_is_rejected(self):
        import PyPDF2

        raw_pdf = make_pdf_bytes(STRONG_RESUME_LINES)
        reader = PyPDF2.PdfReader(io.BytesIO(raw_pdf))
        writer = PyPDF2.PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        writer.encrypt("secret123")
        out = io.BytesIO()
        writer.write(out)

        with tempfile.TemporaryDirectory() as tmpdir:
            enc_path = os.path.join(tmpdir, "locked.pdf")
            with open(enc_path, "wb") as f:
                f.write(out.getvalue())
            with self.assertRaises(UnreadableResumeError):
                extract_resume_document(enc_path)

    def test_strong_pdf_beats_weak_docx_and_totals_reconcile(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            strong_path = os.path.join(tmpdir, "strong.pdf")
            weak_path = os.path.join(tmpdir, "weak.docx")
            with open(strong_path, "wb") as f:
                f.write(make_pdf_bytes(STRONG_RESUME_LINES))
            with open(weak_path, "wb") as f:
                f.write(make_docx_bytes(WEAK_RESUME_LINES))

            strong_doc = extract_resume_document(strong_path)
            weak_doc = extract_resume_document(weak_path)

            strong_res = evaluate_resume(strong_doc, SAMPLE_JD, "strong.pdf")
            weak_res = evaluate_resume(weak_doc, SAMPLE_JD, "weak.docx")

        self.assertGreater(strong_res.total_score, weak_res.total_score)
        self.assertGreaterEqual(strong_res.total_score, 75)
        self.assertLess(weak_res.total_score, 45)

        for res in (strong_res, weak_res):
            self.assertEqual([c.max_score for c in res.categories], [50, 20, 15, 15])
            self.assertEqual(res.total_score, sum(c.score for c in res.categories))
            for cat in res.categories:
                self.assertEqual(cat.score + cat.points_lost, cat.max_score)
                self.assertEqual(sum(d.points_lost for d in cat.deductions), cat.points_lost)

        # Verify JS in strong resume matched JavaScript from JD
        matched_names = {m.canonical for m in strong_res.matched_skills}
        self.assertIn("JavaScript", matched_names)
        self.assertIn("C++", matched_names)
        self.assertIn("C#", matched_names)

        # Verify C# matched in weak resume while C++ remained missing
        weak_matched = {m.canonical for m in weak_res.matched_skills}
        self.assertIn("C#", weak_matched)
        self.assertIn("C++", weak_res.missing_skills)

    def test_scoring_is_deterministic(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            docx_path = os.path.join(tmpdir, "resume.docx")
            with open(docx_path, "wb") as f:
                f.write(make_docx_bytes(STRONG_RESUME_LINES))
            doc = extract_resume_document(docx_path)
            r1 = evaluate_resume(doc, SAMPLE_JD, "resume.docx")
            r2 = evaluate_resume(doc, SAMPLE_JD, "resume.docx")
        self.assertEqual(r1.total_score, r2.total_score)
        self.assertEqual([c.score for c in r1.categories], [c.score for c in r2.categories])

    def test_what_to_change_ordered_and_honest_with_placeholders(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            weak_path = os.path.join(tmpdir, "weak.docx")
            with open(weak_path, "wb") as f:
                f.write(make_docx_bytes(WEAK_RESUME_LINES))
            doc = extract_resume_document(weak_path)
            res = evaluate_resume(doc, SAMPLE_JD, "weak.docx")

        self.assertTrue(res.what_to_change)
        rank = {"High": 0, "Medium": 1, "Low": 2}
        ordering_keys = [(rank[item.priority], -item.impact_points) for item in res.what_to_change]
        self.assertEqual(ordering_keys, sorted(ordering_keys))

        for item in res.what_to_change:
            self.assertTrue(item.problem.strip())
            self.assertTrue(item.where.strip())
            self.assertTrue(item.how_to_fix.strip())
            self.assertTrue(item.example_rewrite.strip())
            self.assertIn("[", item.example_rewrite)

        skills_change = next(i for i in res.what_to_change if i.category == "Skills & Keywords")
        self.assertIn("only if", skills_change.how_to_fix.lower())

    def test_unreadable_files_raise_clear_errors(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            corrupt_pdf = os.path.join(tmpdir, "corrupt.pdf")
            with open(corrupt_pdf, "wb") as f:
                f.write(b"not a real pdf")
            with self.assertRaises(UnreadableResumeError):
                extract_resume_document(corrupt_pdf)

            empty_pdf = os.path.join(tmpdir, "empty.pdf")
            with open(empty_pdf, "wb") as f:
                f.write(make_pdf_bytes([]))
            with self.assertRaises(UnreadableResumeError):
                extract_resume_document(empty_pdf)

            fake_docx = os.path.join(tmpdir, "fake.docx")
            with open(fake_docx, "wb") as f:
                f.write(b"plain text pretending to be docx")
            with self.assertRaises(UnreadableResumeError):
                extract_resume_document(fake_docx)

            zero_pdf = os.path.join(tmpdir, "zero.pdf")
            with open(zero_pdf, "wb") as f:
                f.write(b"")
            with self.assertRaises(UnreadableResumeError):
                extract_resume_document(zero_pdf)


class TestFlaskAppSecurityAndRoutes(unittest.TestCase):
    """Integration tests for Flask routes, upload security, and file cleanup."""

    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.orig_upload_folder = flask_app_module.app.config["UPLOAD_FOLDER"]
        flask_app_module.app.config["UPLOAD_FOLDER"] = self.tmpdir.name
        flask_app_module.app.config["TESTING"] = True
        self.client = flask_app_module.app.test_client()

    def tearDown(self):
        flask_app_module.app.config["UPLOAD_FOLDER"] = self.orig_upload_folder
        self.tmpdir.cleanup()

    def test_homepage_contains_estimate_disclaimer(self):
        resp = self.client.get("/")
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self.assertIn("estimate", html.lower())
        self.assertIn("real applicant tracking systems", html.lower())

    def test_pdf_upload_scores_and_deletes_file(self):
        pdf_bytes = make_pdf_bytes(STRONG_RESUME_LINES)
        resp = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": (io.BytesIO(pdf_bytes), "../../malicious_name.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self.assertIn("/ 100", html)
        self.assertIn("Skills &amp; Keywords Match", html)
        self.assertIn("Relevant Experience &amp; Projects", html)
        self.assertIn("Resume Sections", html)
        self.assertIn("Readability &amp; Formatting", html)
        self.assertIn("What to Change", html)
        self.assertIn("C++", html)
        self.assertIn("C#", html)
        # Uploaded temporary file must be deleted immediately after processing
        self.assertEqual(os.listdir(self.tmpdir.name), [])

    def test_docx_upload_scores_and_deletes_file(self):
        docx_bytes = make_docx_bytes(WEAK_RESUME_LINES)
        resp = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": (io.BytesIO(docx_bytes), "candidate_resume.docx"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        self.assertIn("Missing Skills", html)
        self.assertIn("Example rewrite", html)
        self.assertEqual(os.listdir(self.tmpdir.name), [])

    def test_rejects_unsupported_and_corrupted_uploads_and_cleans_up(self):
        bad_txt = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": (io.BytesIO(b"hello world"), "resume.txt"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(bad_txt.status_code, 400)
        self.assertIn("Unsupported file type", bad_txt.get_data(as_text=True))

        corrupt_pdf = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": (io.BytesIO(b"%PDF-1.4 broken bytes"), "broken.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(corrupt_pdf.status_code, 400)
        self.assertEqual(os.listdir(self.tmpdir.name), [])

    def test_rejects_oversized_upload(self):
        oversized = b"%PDF-1.4\n" + (b"A" * (MAX_FILE_SIZE_BYTES + 1024))
        resp = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": (io.BytesIO(oversized), "huge.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(resp.status_code, 413)
        self.assertIn("too large", resp.get_data(as_text=True).lower())
        self.assertEqual(os.listdir(self.tmpdir.name), [])

    def test_rejects_multiple_resumes_or_empty_jd(self):
        pdf_bytes = make_pdf_bytes(STRONG_RESUME_LINES)
        multi_resp = self.client.post(
            "/matcher",
            data={
                "job_description": SAMPLE_JD,
                "resume": [
                    (io.BytesIO(pdf_bytes), "one.pdf"),
                    (io.BytesIO(pdf_bytes), "two.pdf"),
                ],
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(multi_resp.status_code, 400)
        self.assertIn("one resume", multi_resp.get_data(as_text=True).lower())

        short_jd = self.client.post(
            "/matcher",
            data={
                "job_description": "short",
                "resume": (io.BytesIO(pdf_bytes), "one.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(short_jd.status_code, 400)
        self.assertEqual(os.listdir(self.tmpdir.name), [])


if __name__ == "__main__":
    unittest.main()
