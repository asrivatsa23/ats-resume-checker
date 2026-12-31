"""Deterministic, local Python ATS resume evaluation engine.

Extracts text safely from PDF and DOCX resumes, normalizes skill variants
(e.g., JS <-> JavaScript while keeping C++ and C# distinct), computes a
repeatable score out of 100 across four weighted categories, explains every
lost point, and generates a prioritized "What to change" action list.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import os
import re
import zipfile
from typing import Dict, List, Optional, Sequence, Tuple

import docx2txt
import PyPDF2


MAX_FILE_SIZE_BYTES = 5 * 1024 * 1024  # 5 MB upload limit
MAX_DOCX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024  # Zip-bomb guard
ALLOWED_EXTENSIONS = {".pdf", ".docx"}


class UnreadableResumeError(Exception):
    """Raised when an uploaded resume cannot be parsed or lacks readable text."""


@dataclass
class ResumeDocument:
    """Extracted text and structural metadata for a resume file."""

    text: str
    file_type: str
    page_count: int = 1
    has_embedded_images: bool = False
    has_tables: bool = False
    replacement_char_count: int = 0


@dataclass
class Deduction:
    """Single itemized reason why points were lost in a category."""

    points_lost: int
    reason: str


@dataclass
class CategoryScore:
    """Score breakdown for one of the four ATS evaluation categories."""

    key: str
    label: str
    score: int
    max_score: int
    points_lost: int
    deductions: List[Deduction] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)


@dataclass
class ChangeItem:
    """Actionable improvement recommendation ordered by importance."""

    priority: str  # "High", "Medium", "Low"
    impact_points: int
    category: str
    title: str
    problem: str
    where: str
    how_to_fix: str
    example_rewrite: str


@dataclass
class SkillMatch:
    """Matched skill along with the matched text/variant observed."""

    canonical: str
    jd_variants: List[str]
    resume_variants: List[str]


@dataclass
class ATSResult:
    """Full ATS evaluation result returned to the web UI or tests."""

    total_score: int
    score_band: str
    resume_filename: str
    word_count: int
    page_count: int
    categories: List[CategoryScore]
    matched_skills: List[SkillMatch]
    missing_skills: List[str]
    extra_resume_skills: List[str]
    sections_found: Dict[str, bool]
    what_to_change: List[ChangeItem]
    estimate_disclaimer: str


# ---------------------------------------------------------------------------
# Canonical Skill Taxonomy & Variant Mapping
# ---------------------------------------------------------------------------
# Each entry maps a canonical skill name to a list of regex patterns (matched
# with custom symbol-safe boundaries so C++, C#, .NET, Node.js work properly).
# Patterns starting with "(?s-case)" are matched case-sensitively.

SKILL_TAXONOMY: Dict[str, List[str]] = {
    # Programming languages (keep C, C++, C# completely distinct)
    "Python": [r"python(?:\s*3)?", r"py"],
    "JavaScript": [r"javascript", r"js", r"ecmascript", r"es6", r"es2015\+"],
    "TypeScript": [r"typescript", r"ts"],
    "Java": [r"java"],
    "C": [r"(?case)C"],
    "C++": [r"c\+\+", r"cpp"],
    "C#": [r"c#", r"c[\s-]?sharp"],
    "F#": [r"f#", r"f[\s-]?sharp"],
    "Go": [r"golang", r"(?case)Go(?!\s+(?:to|for|through|into|beyond|above|on|back|out|up|down|live|further)\b)"],
    "Rust": [r"rust"],
    "Ruby": [r"ruby"],
    "PHP": [r"php"],
    "Swift": [r"swift"],
    "Kotlin": [r"kotlin"],
    "Scala": [r"scala"],
    "R": [r"(?case)R(?=\s*(?:,|/|\)|programming|language|studio))", r"rstudio"],
    "SQL": [r"sql"],
    "Bash": [r"bash", r"shell\s+scripting"],
    "PowerShell": [r"powershell"],
    "HTML": [r"html5?", r"html"],
    "CSS": [r"css3?", r"css"],
    "Dart": [r"dart"],
    "MATLAB": [r"matlab"],
    "Objective-C": [r"objective-c"],

    # Frontend & Mobile
    "React": [r"react(?:\.js|js)?"],
    "Angular": [r"angular(?:\.js|js)?"],
    "Vue.js": [r"vue(?:\.js|js)?"],
    "Next.js": [r"next(?:\.js|js)?"],
    "Svelte": [r"svelte"],
    "Redux": [r"redux"],
    "Tailwind CSS": [r"tailwind(?:\s*css)?"],
    "Bootstrap": [r"bootstrap"],
    "jQuery": [r"jquery"],
    "Webpack": [r"webpack"],
    "Vite": [r"vite"],
    "Sass": [r"sass", r"scss"],
    "React Native": [r"react\s+native"],
    "Flutter": [r"flutter"],
    "Android": [r"android"],
    "iOS": [r"ios"],
    "UI/UX": [r"ui/ux", r"ux/ui", r"user\s+interface", r"user\s+experience"],

    # Backend & APIs
    "Node.js": [r"node(?:\.js|js)?"],
    "Express.js": [r"express(?:\.js|js)?"],
    "Django": [r"django"],
    "Flask": [r"flask"],
    "FastAPI": [r"fastapi"],
    "Spring Boot": [r"spring\s+boot", r"spring\s+framework"],
    ".NET": [r"\.net(?:\s+core)?", r"asp\.net(?:\s+core)?", r"dotnet"],
    "Ruby on Rails": [r"ruby\s+on\s+rails", r"rails"],
    "Laravel": [r"laravel"],
    "GraphQL": [r"graphql"],
    "REST API": [r"rest\s+apis?", r"restful\s+apis?", r"restful", r"rest"],
    "gRPC": [r"grpc"],
    "Microservices": [r"microservices?"],

    # Databases
    "PostgreSQL": [r"postgresql", r"postgres"],
    "MySQL": [r"mysql"],
    "SQLite": [r"sqlite"],
    "MongoDB": [r"mongodb", r"mongo"],
    "Redis": [r"redis"],
    "Elasticsearch": [r"elasticsearch"],
    "DynamoDB": [r"dynamodb"],
    "Oracle DB": [r"oracle\s*(?:db|database)?"],
    "SQL Server": [r"sql\s+server", r"ms\s*sql", r"mssql"],
    "Firebase": [r"firebase"],
    "Snowflake": [r"snowflake"],
    "BigQuery": [r"bigquery"],

    # Cloud & DevOps
    "AWS": [r"aws", r"amazon\s+web\s+services"],
    "Azure": [r"microsoft\s+azure", r"azure"],
    "Google Cloud (GCP)": [r"google\s+cloud(?:\s+platform)?", r"gcp"],
    "Docker": [r"docker"],
    "Kubernetes": [r"kubernetes", r"k8s"],
    "Terraform": [r"terraform"],
    "Ansible": [r"ansible"],
    "Jenkins": [r"jenkins"],
    "GitHub Actions": [r"github\s+actions"],
    "GitLab CI": [r"gitlab\s+ci(?:/cd)?"],
    "CI/CD": [r"ci/cd", r"ci-cd", r"continuous\s+integration", r"continuous\s+deployment"],
    "Linux": [r"linux", r"ubuntu"],
    "Nginx": [r"nginx"],

    # Data, ML & AI
    "Machine Learning": [r"machine\s+learning", r"(?case)ML"],
    "Deep Learning": [r"deep\s+learning"],
    "Artificial Intelligence": [r"artificial\s+intelligence", r"(?case)AI"],
    "Natural Language Processing": [r"natural\s+language\s+processing", r"(?case)NLP"],
    "Computer Vision": [r"computer\s+vision"],
    "PyTorch": [r"pytorch"],
    "TensorFlow": [r"tensorflow"],
    "scikit-learn": [r"scikit-learn", r"sklearn"],
    "Pandas": [r"pandas"],
    "NumPy": [r"numpy"],
    "Tableau": [r"tableau"],
    "Power BI": [r"power\s*bi"],
    "Apache Spark": [r"apache\s+spark", r"pyspark", r"spark"],
    "Kafka": [r"apache\s+kafka", r"kafka"],
    "Airflow": [r"apache\s+airflow", r"airflow"],
    "Data Analysis": [r"data\s+analysis", r"data\s+analytics"],
    "ETL": [r"etl"],
    "LLM": [r"large\s+language\s+models?", r"llms?"],
    "Generative AI": [r"generative\s+ai", r"genai"],

    # Testing & Engineering Practices
    "Unit Testing": [r"unit\s+testing", r"unit\s+tests?"],
    "Integration Testing": [r"integration\s+testing", r"integration\s+tests?"],
    "Pytest": [r"pytest"],
    "JUnit": [r"junit"],
    "Selenium": [r"selenium"],
    "Playwright": [r"playwright"],
    "Cypress": [r"cypress"],
    "Jest": [r"jest"],
    "TDD": [r"test-driven\s+development", r"tdd"],
    "QA": [r"quality\s+assurance", r"(?case)QA"],

    # Tools & Methodologies
    "Git": [r"git"],
    "GitHub": [r"github"],
    "GitLab": [r"gitlab"],
    "Jira": [r"jira"],
    "Agile": [r"agile"],
    "Scrum": [r"scrum"],
    "Kanban": [r"kanban"],
    "DevOps": [r"devops"],
    "OOP": [r"object-oriented\s+programming", r"object\s+oriented\s+programming", r"oop"],
    "Data Structures": [r"data\s+structures"],
    "Algorithms": [r"algorithms?"],
    "System Design": [r"system\s+design"],

    # Business, Design & General Domain Skills
    "Project Management": [r"project\s+management"],
    "Product Management": [r"product\s+management"],
    "Stakeholder Management": [r"stakeholder\s+management"],
    "Financial Analysis": [r"financial\s+analysis"],
    "Risk Management": [r"risk\s+management"],
    "Accounting": [r"accounting"],
    "Excel": [r"microsoft\s+excel", r"ms\s+excel", r"(?case)Excel"],
    "PowerPoint": [r"powerpoint"],
    "Figma": [r"figma"],
    "Adobe Photoshop": [r"adobe\s+photoshop", r"photoshop"],
    "Adobe Illustrator": [r"adobe\s+illustrator", r"illustrator"],
    "Adobe XD": [r"adobe\s+xd"],
    "Canva": [r"canva"],
    "SEO": [r"seo", r"search\s+engine\s+optimization"],
    "Digital Marketing": [r"digital\s+marketing"],
    "Salesforce": [r"salesforce"],
    "CRM": [r"crm"],
    "Customer Service": [r"customer\s+service"],
    "Communication": [r"communication(?:\s+skills)?"],
    "Leadership": [r"leadership"],
    "Teamwork": [r"teamwork", r"collaboration"],
    "Problem Solving": [r"problem[\s-]+solving"],
}

# Precompile regexes with symbol-safe boundaries so C++ != C# != C and .js != JS.
_LEFT_BOUNDARY = r"(?<![A-Za-z0-9_+#.-])"
_RIGHT_BOUNDARY = r"(?![A-Za-z0-9_+#-])"


def _compile_skill_patterns() -> Dict[str, List[re.Pattern[str]]]:
    compiled: Dict[str, List[re.Pattern[str]]] = {}
    for canonical, patterns in SKILL_TAXONOMY.items():
        compiled_list: List[re.Pattern[str]] = []
        for raw_pat in patterns:
            flags = 0
            pat = raw_pat
            if pat.startswith("(?case)"):
                pat = pat[len("(?case)"):]
            else:
                flags = re.IGNORECASE
            # Allow "." before ".net" while keeping "." out of normal left boundaries
            left = r"(?<![A-Za-z0-9_+#-])" if pat.startswith(r"\.") else _LEFT_BOUNDARY
            full_pat = f"{left}(?:{pat}){_RIGHT_BOUNDARY}"
            compiled_list.append(re.compile(full_pat, flags))
        compiled[canonical] = compiled_list
    return compiled


COMPILED_SKILLS = _compile_skill_patterns()

# Alias normalization map for general JD keyword alignment (Part 1B)
KEYWORD_ALIASES: Dict[str, str] = {
    "js": "javascript",
    "ecmascript": "javascript",
    "ts": "typescript",
    "py": "python",
    "cpp": "c++",
    "csharp": "c#",
    "c-sharp": "c#",
    "golang": "go",
    "postgres": "postgresql",
    "k8s": "kubernetes",
    "gcp": "google_cloud",
    "sklearn": "scikit-learn",
    "reactjs": "react",
    "react.js": "react",
    "nodejs": "node.js",
    "node": "node.js",
    "vuejs": "vue.js",
    "vue": "vue.js",
    "nextjs": "next.js",
    "expressjs": "express.js",
    "mongo": "mongodb",
    "dotnet": ".net",
    "asp.net": ".net",
    "ml": "machine_learning",
    "dl": "deep_learning",
    "nlp": "natural_language_processing",
    "genai": "generative_ai",
    "restful": "rest",
    "oop": "object_oriented_programming",
    "tdd": "test_driven_development",
    "mssql": "sql_server",
    "pyspark": "spark",
}

# Offline English stopwords + generic JD HR filler so keyword matching stays clean
STOPWORDS = {
    "a", "an", "and", "are", "as", "at", "be", "been", "being", "but", "by",
    "can", "could", "did", "do", "does", "doing", "done", "each", "either",
    "for", "from", "had", "has", "have", "having", "he", "her", "here", "hers",
    "him", "his", "how", "i", "if", "in", "into", "is", "it", "its", "just",
    "may", "might", "more", "most", "must", "my", "no", "nor", "not", "of",
    "off", "on", "or", "other", "our", "ours", "out", "over", "own", "per",
    "she", "should", "so", "some", "such", "than", "that", "the", "their",
    "theirs", "them", "then", "there", "these", "they", "this", "those",
    "through", "to", "too", "under", "until", "up", "very", "was", "we",
    "were", "what", "when", "where", "which", "while", "who", "whom", "why",
    "will", "with", "would", "you", "your", "yours",
    # Generic JD boilerplate words
    "ability", "able", "about", "across", "all", "also", "apply", "applying",
    "around", "available", "based", "benefits", "best", "both", "candidate",
    "candidates", "company", "competitive", "consider", "consideration",
    "contribute", "cover", "current", "day", "degree", "description",
    "desired", "dynamic", "eager", "effective", "effectively", "encourage",
    "environment", "equal", "etc", "excellent", "existing", "experience",
    "experienced", "familiarity", "fast", "fast-paced", "field", "following",
    "good", "great", "growing", "help", "high", "high-quality", "highly",
    "ideal", "including", "individual", "job", "join", "key", "knowledge",
    "learn", "learning", "letter", "like", "looking", "make", "motivated",
    "multiple", "need", "needed", "new", "one", "opportunity", "passionate",
    "people", "plus", "position", "preferred", "previous", "proficiency",
    "proficient", "qualifications", "qualified", "related", "relevant",
    "required", "requirements", "responsibilities", "responsibility", "resume",
    "role", "seeking", "several", "skills", "strong", "submit", "success",
    "successful", "support", "supporting", "team", "teams", "technologies",
    "technology", "understanding", "use", "using", "various", "well", "work",
    "working", "years", "year",
}

ACTION_VERBS = {
    "accelerated", "achieved", "administered", "analyzed", "architected",
    "audited", "automated", "built", "collaborated", "configured",
    "consolidated", "coordinated", "created", "decreased", "delivered",
    "deployed", "designed", "developed", "diagnosed", "directed", "drove",
    "engineered", "enhanced", "established", "evaluated", "executed",
    "expanded", "facilitated", "formulated", "generated", "guided",
    "implemented", "improved", "increased", "initiated", "integrated",
    "launched", "led", "maintained", "managed", "mentored", "migrated",
    "modeled", "modernized", "monitored", "negotiated", "operated",
    "optimized", "orchestrated", "organized", "oversaw", "partnered",
    "performed", "planned", "prepared", "presented", "produced", "programmed",
    "published", "rebuilt", "reduced", "refactored", "researched", "resolved",
    "restructured", "revamped", "scaled", "shipped", "simplified", "solved",
    "spearheaded", "standardized", "streamlined", "strengthened", "supervised",
    "taught", "tested", "trained", "transformed", "troubleshot", "upgraded",
    "validated", "wrote",
}

SECTION_PATTERNS: Dict[str, List[re.Pattern[str]]] = {
    "summary": [
        re.compile(r"^(?:professional\s+summary|career\s+summary|executive\s+summary|summary|profile|career\s+objective|objective|about\s+me)$", re.IGNORECASE),
    ],
    "skills": [
        re.compile(r"^(?:technical\s+skills|core\s+skills|key\s+skills|skills|core\s+competencies|competencies|technologies|tech\s+stack|tools\s*(?:&|and)\s*technologies|areas\s+of\s+expertise|skills\s*(?:&|and)\s*tools)$", re.IGNORECASE),
    ],
    "experience": [
        re.compile(r"^(?:work\s+experience|professional\s+experience|relevant\s+experience|experience|employment(?:\s+history)?|work\s+history|career\s+history|internships?)$", re.IGNORECASE),
    ],
    "projects": [
        re.compile(r"^(?:projects|key\s+projects|selected\s+projects|personal\s+projects|academic\s+projects|technical\s+projects)$", re.IGNORECASE),
    ],
    "education": [
        re.compile(r"^(?:education|academic\s+background|educational\s+background|academics|education\s*(?:&|and)\s*certifications|qualifications)$", re.IGNORECASE),
    ],
}


# ---------------------------------------------------------------------------
# File Validation & Extraction
# ---------------------------------------------------------------------------

def validate_resume_extension(filename: str) -> str:
    """Return lowercase extension (.pdf or .docx) or raise UnreadableResumeError."""
    ext = os.path.splitext(filename or "")[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise UnreadableResumeError(
            "Unsupported file type. Please upload a single PDF (.pdf) or Word (.docx) resume."
        )
    return ext


def extract_resume_document(file_path: str, original_filename: str = "") -> ResumeDocument:
    """Safely validate and extract text/metadata from a PDF or DOCX resume."""
    ext = validate_resume_extension(original_filename or file_path)

    if not os.path.exists(file_path):
        raise UnreadableResumeError("Uploaded resume file could not be found for processing.")

    file_size = os.path.getsize(file_path)
    if file_size == 0:
        raise UnreadableResumeError("The uploaded file is empty (0 bytes).")
    if file_size > MAX_FILE_SIZE_BYTES:
        raise UnreadableResumeError(
            f"The uploaded file exceeds the {MAX_FILE_SIZE_BYTES // (1024 * 1024)} MB limit."
        )

    if ext == ".pdf":
        return _extract_pdf(file_path)
    return _extract_docx(file_path)


def _extract_pdf(file_path: str) -> ResumeDocument:
    try:
        with open(file_path, "rb") as fh:
            header = fh.read(1024)
            if b"%PDF-" not in header:
                raise UnreadableResumeError(
                    "This file does not appear to be a valid PDF (missing PDF header)."
                )
            fh.seek(0)
            reader = PyPDF2.PdfReader(fh)

            if reader.is_encrypted:
                try:
                    decrypt_status = reader.decrypt("")
                    if decrypt_status == 0:
                        raise UnreadableResumeError(
                            "This PDF is password-protected. Please upload an unlocked PDF or DOCX."
                        )
                except UnreadableResumeError:
                    raise
                except Exception as exc:
                    raise UnreadableResumeError(
                        "This PDF is encrypted and cannot be read. Please upload an unlocked PDF or DOCX."
                    ) from exc

            page_count = len(reader.pages)
            if page_count == 0:
                raise UnreadableResumeError("This PDF contains zero pages.")

            pages_text: List[str] = []
            for page in reader.pages:
                page_txt = page.extract_text() or ""
                pages_text.append(page_txt)

            full_text = "\n".join(pages_text).strip()
    except UnreadableResumeError:
        raise
    except Exception as exc:
        raise UnreadableResumeError(
            "Could not read this PDF file. It may be corrupted or use an unsupported PDF format."
        ) from exc

    if not _has_meaningful_text(full_text):
        raise UnreadableResumeError(
            "No selectable text could be extracted from this PDF. It appears to be a scanned or image-only PDF. Please upload a text-based PDF or DOCX."
        )

    return ResumeDocument(
        text=full_text,
        file_type="pdf",
        page_count=page_count,
        replacement_char_count=full_text.count("\ufffd"),
    )


def _extract_docx(file_path: str) -> ResumeDocument:
    if not zipfile.is_zipfile(file_path):
        raise UnreadableResumeError(
            "This file does not appear to be a valid DOCX document."
        )

    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            names = zf.namelist()
            if "word/document.xml" not in names:
                raise UnreadableResumeError(
                    "Invalid DOCX structure (missing word/document.xml)."
                )
            total_uncompressed = sum(info.file_size for info in zf.infolist())
            if total_uncompressed > MAX_DOCX_UNCOMPRESSED_BYTES:
                raise UnreadableResumeError(
                    "DOCX archive expands beyond safe size limits and was rejected."
                )
            has_images = any(name.startswith("word/media/") for name in names)
            doc_xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
            has_tables = "<w:tbl" in doc_xml
    except UnreadableResumeError:
        raise
    except Exception as exc:
        raise UnreadableResumeError(
            "Could not open this DOCX file. It may be corrupted or password-protected."
        ) from exc

    try:
        full_text = (docx2txt.process(file_path) or "").strip()
    except Exception as exc:
        raise UnreadableResumeError(
            "Could not extract text from this DOCX file. It may be corrupted."
        ) from exc

    if not _has_meaningful_text(full_text):
        raise UnreadableResumeError(
            "No readable text could be extracted from this DOCX file."
        )

    # Approximate page count for DOCX (~450 words per page)
    approx_pages = max(1, (len(full_text.split()) + 449) // 450)
    return ResumeDocument(
        text=full_text,
        file_type="docx",
        page_count=approx_pages,
        has_embedded_images=has_images,
        has_tables=has_tables,
        replacement_char_count=full_text.count("\ufffd"),
    )


def _has_meaningful_text(text: str) -> bool:
    words = re.findall(r"[A-Za-z0-9]{2,}", text or "")
    return len(text.strip()) >= 30 and len(words) >= 5


# ---------------------------------------------------------------------------
# Skill & Keyword Extraction
# ---------------------------------------------------------------------------

def extract_skills(text: str) -> Dict[str, List[str]]:
    """Return {canonical_skill: [unique matched surface strings]} found in text."""
    found: Dict[str, List[str]] = {}
    if not text:
        return found

    for canonical, patterns in COMPILED_SKILLS.items():
        variants: List[str] = []
        seen_lower = set()
        for pat in patterns:
            for match in pat.finditer(text):
                surface = re.sub(r"\s+", " ", match.group(0).strip())
                # Guard against false C matches like "Vitamin C", "Grade C", "Section C"
                if canonical == "C":
                    start = match.start()
                    prefix = text[max(0, start - 15):start].lower()
                    if re.search(r"(?:vitamin|section|grade|appendix|part)\s+$", prefix):
                        continue
                if surface.lower() not in seen_lower:
                    seen_lower.add(surface.lower())
                    variants.append(surface)
        if variants:
            found[canonical] = variants
    return found


def tokenize_keywords(text: str) -> List[str]:
    """Extract normalized meaningful tokens while preserving C++, C#, .NET, etc."""
    if not text:
        return []
    # Keep alphanumeric tokens plus +, #, ., -, / inside tech tokens
    raw_tokens = re.findall(r"(?:\.net|[a-zA-Z0-9][a-zA-Z0-9+#._-]*[a-zA-Z0-9+#]|[a-zA-Z0-9])", text.lower())
    normalized: List[str] = []
    for tok in raw_tokens:
        tok = tok.strip("._-")
        if not tok:
            continue
        tok = KEYWORD_ALIASES.get(tok, tok)
        if tok in STOPWORDS:
            continue
        if tok.isdigit():
            continue
        if len(tok) == 1 and tok not in {"c", "r"}:
            continue
        normalized.append(tok)
    return normalized


# ---------------------------------------------------------------------------
# Section Segmentation & Contact Detection
# ---------------------------------------------------------------------------

def _clean_heading_candidate(line: str) -> str:
    cleaned = line.strip()
    cleaned = re.sub(r"^[\-\*•▪◦‣\d\.\)\s]+", "", cleaned)
    cleaned = cleaned.rstrip(":|-–— \t")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def parse_sections(text: str) -> Tuple[Dict[str, str], Dict[str, bool]]:
    """Split resume text into logical sections and report explicit heading presence."""
    lines = text.splitlines()
    buckets: Dict[str, List[str]] = {
        "header": [],
        "summary": [],
        "skills": [],
        "experience": [],
        "projects": [],
        "education": [],
        "other": [],
    }
    headings_found = {
        "summary": False,
        "skills": False,
        "experience": False,
        "projects": False,
        "education": False,
    }

    current_section = "header"
    for line in lines:
        candidate = _clean_heading_candidate(line)
        matched_section: Optional[str] = None
        if candidate and len(candidate) <= 45:
            for sec_name, patterns in SECTION_PATTERNS.items():
                if any(p.match(candidate) for p in patterns):
                    matched_section = sec_name
                    break

        if matched_section:
            headings_found[matched_section] = True
            current_section = matched_section
            continue

        buckets[current_section].append(line)

    section_texts = {k: "\n".join(v).strip() for k, v in buckets.items()}
    return section_texts, headings_found


def detect_contact_info(text: str) -> Dict[str, bool]:
    """Detect presence of email, phone number, and profile/portfolio links."""
    has_email = bool(re.search(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", text))
    has_phone = bool(
        re.search(r"(?:\+?\d{1,3}[\s\-.]?)?(?:\(?\d{3}\)?[\s\-.]?\d{3}[\s\-.]?\d{4}|\d{5}[\s\-]?\d{5})", text)
    )
    has_link = bool(
        re.search(r"(?:https?://|www\.|linkedin\.com/|github\.com/|gitlab\.com/|portfolio)", text, re.IGNORECASE)
    )
    return {
        "email": has_email,
        "phone": has_phone,
        "link": has_link,
    }


def _has_intro_summary_without_heading(header_text: str) -> bool:
    """Check if header contains a multi-line summary paragraph below contact lines."""
    lines = [ln.strip() for ln in header_text.splitlines() if ln.strip()]
    long_lines = [ln for ln in lines if len(ln.split()) >= 12]
    return len(long_lines) >= 1 and sum(len(ln.split()) for ln in long_lines) >= 20


def _has_degree_mention(text: str) -> bool:
    return bool(
        re.search(
            r"\b(?:bachelor(?:'s)?|master(?:'s)?|ph\.?d|b\.?tech|b\.?e\.?|b\.?s\.?|b\.?sc|m\.?tech|m\.?s\.?|m\.?sc|mba|associate(?:'s)?\s+degree|university|college)\b",
            text,
            re.IGNORECASE,
        )
    )


# ---------------------------------------------------------------------------
# Main ATS Evaluation Logic
# ---------------------------------------------------------------------------

def evaluate_resume(
    resume_doc: ResumeDocument,
    job_description: str,
    resume_filename: str = "resume",
) -> ATSResult:
    """Score a resume against a job description using transparent, repeatable rules."""
    resume_text = resume_doc.text.strip()
    jd_text = (job_description or "").strip()

    section_texts, headings_found = parse_sections(resume_text)
    contact = detect_contact_info(resume_text)

    # Skills extraction
    jd_skills = extract_skills(jd_text)
    resume_skills = extract_skills(resume_text)

    matched_skills: List[SkillMatch] = []
    missing_skills: List[str] = []
    for canonical, jd_vars in jd_skills.items():
        if canonical in resume_skills:
            matched_skills.append(
                SkillMatch(
                    canonical=canonical,
                    jd_variants=jd_vars,
                    resume_variants=resume_skills[canonical],
                )
            )
        else:
            missing_skills.append(canonical)

    extra_resume_skills = [s for s in resume_skills if s not in jd_skills]

    # -----------------------------------------------------------------------
    # 1. Skills and Keywords Match (50 pts)
    # -----------------------------------------------------------------------
    skills_deductions: List[Deduction] = []
    skills_notes: List[str] = []

    if jd_skills:
        skill_ratio = len(matched_skills) / len(jd_skills)
        skill_coverage_pts = round(35 * skill_ratio)
        skill_coverage_lost = 35 - skill_coverage_pts
        if skill_coverage_lost > 0:
            missing_preview = ", ".join(missing_skills[:8])
            if len(missing_skills) > 8:
                missing_preview += f", +{len(missing_skills) - 8} more"
            skills_deductions.append(
                Deduction(
                    points_lost=skill_coverage_lost,
                    reason=(
                        f"Missing {len(missing_skills)} of {len(jd_skills)} detected JD skills "
                        f"({missing_preview})."
                    ),
                )
            )
    else:
        # Fallback if JD mentions no skills in taxonomy
        jd_tokens = set(tokenize_keywords(jd_text))
        res_tokens = set(tokenize_keywords(resume_text))
        overlap = len(jd_tokens & res_tokens) / max(1, len(jd_tokens))
        skill_coverage_pts = round(35 * min(1.0, overlap / 0.55))
        skill_coverage_lost = 35 - skill_coverage_pts
        skills_notes.append(
            "The job description did not list recognized named skills; scored using general keyword overlap."
        )
        if skill_coverage_lost > 0:
            skills_deductions.append(
                Deduction(
                    points_lost=skill_coverage_lost,
                    reason="Low overlap with core terminology in the job description.",
                )
            )

    # Part 1B: Overall JD terminology alignment (15 pts)
    jd_kw_set = set(tokenize_keywords(jd_text))
    res_kw_set = set(tokenize_keywords(resume_text))
    matched_kw = jd_kw_set & res_kw_set
    unmatched_kw = sorted(jd_kw_set - res_kw_set)
    kw_ratio = len(matched_kw) / max(1, len(jd_kw_set))
    kw_align_pts = round(15 * min(1.0, kw_ratio / 0.65))
    kw_align_lost = 15 - kw_align_pts
    if kw_align_lost > 0:
        skills_deductions.append(
            Deduction(
                points_lost=kw_align_lost,
                reason=(
                    f"Job-description keyword overlap is {len(matched_kw)}/{len(jd_kw_set)} "
                    f"terms ({round(kw_ratio * 100)}%; target >= 65% for full points)."
                ),
            )
        )

    skills_score = skill_coverage_pts + kw_align_pts
    skills_category = CategoryScore(
        key="skills",
        label="Skills & Keywords Match",
        score=skills_score,
        max_score=50,
        points_lost=50 - skills_score,
        deductions=skills_deductions,
        notes=skills_notes,
    )

    # -----------------------------------------------------------------------
    # 2. Relevant Experience and Projects (20 pts)
    # -----------------------------------------------------------------------
    exp_proj_text = "\n".join(
        part for part in (section_texts["experience"], section_texts["projects"]) if part
    ).strip()
    # Fallback when resume lacks explicit Experience/Projects headings
    exp_eval_text = exp_proj_text if exp_proj_text else resume_text

    exp_deductions: List[Deduction] = []

    # 2A: Action verbs & substance (6 pts)
    exp_words = re.findall(r"[A-Za-z]+", exp_eval_text)
    found_verbs = {w.lower() for w in exp_words if w.lower() in ACTION_VERBS}
    if not exp_proj_text and not headings_found["experience"] and not headings_found["projects"]:
        verb_pts = 0
        exp_deductions.append(
            Deduction(
                points_lost=6,
                reason="No Experience or Projects section detected to evaluate work delivery.",
            )
        )
    elif len(exp_words) < 30 or len(found_verbs) < 2:
        verb_pts = 3
        exp_deductions.append(
            Deduction(
                points_lost=3,
                reason="Experience/Projects section is brief or uses few strong action verbs.",
            )
        )
    elif len(found_verbs) < 3:
        verb_pts = 4
        exp_deductions.append(
            Deduction(
                points_lost=2,
                reason="Only 2 action verbs found in Experience/Projects; aim for 3+ distinct action verbs.",
            )
        )
    else:
        verb_pts = 6

    # 2B: Quantified impact / metrics (5 pts)
    # Exclude standalone 4-digit years (1980-2039) so dates aren't mistaken for impact metrics
    metric_matches = re.findall(
        r"(?:\$\s?\d+(?:[.,]\d+)?[kKmMbB]?|\d+(?:\.\d+)?\s?%|\d+(?:\.\d+)?x\b|\b(?!19\d{2}\b|20[0-3]\d\b)\d+(?:,\d{3})*\+?\b)",
        exp_eval_text,
    )
    metric_count = len(metric_matches)
    if metric_count >= 3:
        metrics_pts = 5
    elif metric_count >= 1:
        metrics_pts = 3
        exp_deductions.append(
            Deduction(
                points_lost=2,
                reason=f"Only {metric_count} measurable figure(s) found in Experience/Projects (aim for 3+).",
            )
        )
    else:
        metrics_pts = 0
        exp_deductions.append(
            Deduction(
                points_lost=5,
                reason="No measurable numbers, percentages, or scale metrics found in Experience/Projects.",
            )
        )

    # 2C: Matched JD skills demonstrated inside Experience/Projects (5 pts)
    exp_skills = extract_skills(exp_eval_text)
    if matched_skills:
        skills_in_exp = [m.canonical for m in matched_skills if m.canonical in exp_skills]
        skills_only_elsewhere = [m.canonical for m in matched_skills if m.canonical not in exp_skills]
        exp_skill_pts = round(5 * len(skills_in_exp) / len(matched_skills))
        exp_skill_lost = 5 - exp_skill_pts
        if exp_skill_lost > 0:
            exp_deductions.append(
                Deduction(
                    points_lost=exp_skill_lost,
                    reason=(
                        "Some matched skills appear in your Skills/Summary list but are not "
                        f"demonstrated in Experience/Projects ({', '.join(skills_only_elsewhere[:5])})."
                    ),
                )
            )
    else:
        exp_skill_pts = 0
        exp_deductions.append(
            Deduction(
                points_lost=5,
                reason="No matched job-description skills were found inside Experience or Projects.",
            )
        )

    # 2D: Timeline dates & JD role/years alignment (4 pts)
    has_dates = bool(
        re.search(
            r"(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{4}|(?:19|20)\d{2}\s*[-–—to]+\s*(?:(?:19|20)\d{2}|present|current))",
            exp_eval_text,
            re.IGNORECASE,
        )
    )
    date_pts = 2 if has_dates else 0
    if not has_dates:
        exp_deductions.append(
            Deduction(
                points_lost=2,
                reason="No clear date ranges (e.g., 2022 - Present) detected in Experience/Projects.",
            )
        )

    # Check JD years requirement & core role words
    jd_first_lines = " ".join(jd_text.splitlines()[:4])
    role_tokens = [t for t in tokenize_keywords(jd_first_lines) if len(t) >= 3][:6]
    role_hits = sum(1 for tok in role_tokens if tok in set(tokenize_keywords(exp_eval_text)))
    jd_years_req = _extract_required_years(jd_text)
    resume_years = _estimate_resume_years(resume_text)

    if jd_years_req and resume_years is not None and resume_years < jd_years_req:
        align_pts = 1
        exp_deductions.append(
            Deduction(
                points_lost=1,
                reason=(
                    f"Job asks for {jd_years_req}+ years of experience; resume dates/text indicate "
                    f"~{resume_years} year(s)."
                ),
            )
        )
    elif role_tokens and role_hits == 0:
        align_pts = 1
        exp_deductions.append(
            Deduction(
                points_lost=1,
                reason="Target job title/domain terms from the opening of the JD do not appear in Experience/Projects.",
            )
        )
    else:
        align_pts = 2

    experience_score = verb_pts + metrics_pts + exp_skill_pts + date_pts + align_pts
    experience_category = CategoryScore(
        key="experience",
        label="Relevant Experience & Projects",
        score=experience_score,
        max_score=20,
        points_lost=20 - experience_score,
        deductions=exp_deductions,
    )

    # -----------------------------------------------------------------------
    # 3. Resume Sections (15 pts: 3 pts each for Contact, Summary, Skills, Experience, Education)
    # -----------------------------------------------------------------------
    sec_deductions: List[Deduction] = []

    # Contact (3 pts)
    contact_pts = 0
    if contact["email"]:
        contact_pts += 2
    else:
        sec_deductions.append(Deduction(points_lost=2, reason="Contact: No email address detected."))
    if contact["phone"] or contact["link"]:
        contact_pts += 1
    else:
        sec_deductions.append(
            Deduction(points_lost=1, reason="Contact: No phone number or LinkedIn/GitHub link detected.")
        )

    # Summary (3 pts)
    has_summary_section = headings_found["summary"] or _has_intro_summary_without_heading(
        section_texts["header"]
    )
    if headings_found["summary"]:
        summary_pts = 3
    elif has_summary_section:
        summary_pts = 2
        sec_deductions.append(
            Deduction(points_lost=1, reason="Summary: Intro paragraph found, but lacks a clear 'Summary' heading.")
        )
    else:
        summary_pts = 0
        sec_deductions.append(Deduction(points_lost=3, reason="Summary: No Summary or Objective section detected."))

    # Skills (3 pts)
    if headings_found["skills"]:
        skills_sec_pts = 3
    else:
        skills_sec_pts = 0
        sec_deductions.append(Deduction(points_lost=3, reason="Skills: No dedicated 'Skills' section heading detected."))

    # Experience (3 pts)
    if headings_found["experience"]:
        exp_sec_pts = 3
    elif headings_found["projects"]:
        exp_sec_pts = 2
        sec_deductions.append(
            Deduction(
                points_lost=1,
                reason="Experience: Projects section found, but no dedicated 'Experience' heading.",
            )
        )
    else:
        exp_sec_pts = 0
        sec_deductions.append(
            Deduction(points_lost=3, reason="Experience: No 'Experience' or 'Work Experience' heading detected.")
        )

    # Education (3 pts)
    if headings_found["education"]:
        edu_sec_pts = 3
    elif _has_degree_mention(resume_text):
        edu_sec_pts = 2
        sec_deductions.append(
            Deduction(points_lost=1, reason="Education: Degree mentioned, but lacks a clear 'Education' heading.")
        )
    else:
        edu_sec_pts = 0
        sec_deductions.append(Deduction(points_lost=3, reason="Education: No Education section or degree detected."))

    sections_found = {
        "contact": contact["email"] and (contact["phone"] or contact["link"]),
        "summary": has_summary_section,
        "skills": headings_found["skills"],
        "experience": headings_found["experience"],
        "education": headings_found["education"] or _has_degree_mention(resume_text),
    }

    sections_score = contact_pts + summary_pts + skills_sec_pts + exp_sec_pts + edu_sec_pts
    sections_category = CategoryScore(
        key="sections",
        label="Resume Sections",
        score=sections_score,
        max_score=15,
        points_lost=15 - sections_score,
        deductions=sec_deductions,
    )

    # -----------------------------------------------------------------------
    # 4. Readability and Formatting (15 pts)
    # -----------------------------------------------------------------------
    fmt_deductions: List[Deduction] = []
    lines = [ln.strip() for ln in resume_text.splitlines() if ln.strip()]
    words = resume_text.split()
    word_count = len(words)

    # 4A: Bullet points (4 pts)
    bullet_lines = [
        ln for ln in lines if re.match(r"^(?:[\-\*•▪◦‣–]|(?:\d{1,2}[\.\)]))\s+\S", ln)
    ]
    if len(bullet_lines) >= 5:
        bullet_pts = 4
    elif len(bullet_lines) >= 2:
        bullet_pts = 2
        fmt_deductions.append(
            Deduction(
                points_lost=2,
                reason=f"Only {len(bullet_lines)} bullet points detected; use concise bullets for accomplishments.",
            )
        )
    else:
        bullet_pts = 0
        fmt_deductions.append(
            Deduction(
                points_lost=4,
                reason="Very few or no bullet points detected; plain paragraphs are harder for ATS and recruiters to scan.",
            )
        )

    # 4B: Length / Page Count (4 pts)
    if 250 <= word_count <= 950 and resume_doc.page_count <= 2:
        length_pts = 4
    elif (150 <= word_count < 250 or 950 < word_count <= 1300) and resume_doc.page_count <= 3:
        length_pts = 2
        if word_count < 250:
            fmt_deductions.append(
                Deduction(
                    points_lost=2,
                    reason=f"Resume is fairly short ({word_count} words); target 250–950 words with concrete details.",
                )
            )
        else:
            fmt_deductions.append(
                Deduction(
                    points_lost=2,
                    reason=f"Resume is slightly long ({word_count} words, {resume_doc.page_count} page(s)); aim for 1–2 pages.",
                )
            )
    else:
        length_pts = 0
        if word_count < 150:
            fmt_deductions.append(
                Deduction(
                    points_lost=4,
                    reason=f"Resume is too sparse ({word_count} words) for reliable ATS evaluation.",
                )
            )
        else:
            fmt_deductions.append(
                Deduction(
                    points_lost=4,
                    reason=f"Resume is overly long ({word_count} words, {resume_doc.page_count} pages); condense to 1–2 pages.",
                )
            )

    # 4C: Dense walls of text (3 pts)
    long_blocks = [ln for ln in lines if len(ln.split()) > 80]
    if len(long_blocks) == 0:
        concise_pts = 3
    elif len(long_blocks) <= 2:
        concise_pts = 2
        fmt_deductions.append(
            Deduction(
                points_lost=1,
                reason=f"Found {len(long_blocks)} dense block(s) exceeding 80 words; split into crisp bullets.",
            )
        )
    else:
        concise_pts = 0
        fmt_deductions.append(
            Deduction(
                points_lost=3,
                reason=f"Found {len(long_blocks)} dense paragraphs (>80 words each); break text into short bullets.",
            )
        )

    # 4D: Clean ATS parsing & layout signals (4 pts)
    parse_lost = 0
    if resume_doc.replacement_char_count > 0:
        parse_lost += 2
        fmt_deductions.append(
            Deduction(
                points_lost=2,
                reason="Garbled or unsupported Unicode replacement characters detected during text extraction.",
            )
        )

    fragmented_lines = sum(1 for ln in lines if len(ln.split()) <= 2)
    frag_ratio = fragmented_lines / max(1, len(lines))
    if len(lines) >= 12 and frag_ratio > 0.60 and parse_lost < 4:
        loss = min(2, 4 - parse_lost)
        parse_lost += loss
        fmt_deductions.append(
            Deduction(
                points_lost=loss,
                reason=(
                    f"{round(frag_ratio * 100)}% of extracted lines have <= 2 words, suggesting multi-column "
                    "or sidebar formatting that some ATS parsers split awkwardly."
                ),
            )
        )

    if resume_doc.has_embedded_images and parse_lost < 4:
        loss = min(1, 4 - parse_lost)
        parse_lost += loss
        fmt_deductions.append(
            Deduction(
                points_lost=loss,
                reason="DOCX contains embedded image(s); ATS parsers cannot read text inside images.",
            )
        )

    if resume_doc.has_tables and parse_lost < 4:
        loss = min(1, 4 - parse_lost)
        parse_lost += loss
        fmt_deductions.append(
            Deduction(
                points_lost=loss,
                reason="DOCX uses layout tables; older ATS parsers can scramble text inside tables.",
            )
        )

    clean_pts = 4 - parse_lost
    readability_score = bullet_pts + length_pts + concise_pts + clean_pts
    readability_category = CategoryScore(
        key="readability",
        label="Readability & Formatting",
        score=readability_score,
        max_score=15,
        points_lost=15 - readability_score,
        deductions=fmt_deductions,
    )

    categories = [
        skills_category,
        experience_category,
        sections_category,
        readability_category,
    ]
    total_score = sum(cat.score for cat in categories)

    if total_score >= 80:
        score_band = "Strong ATS Match"
    elif total_score >= 60:
        score_band = "Moderate ATS Match"
    else:
        score_band = "Needs Improvement"

    what_to_change = _build_what_to_change(
        categories=categories,
        missing_skills=missing_skills,
        unmatched_kw=unmatched_kw,
        contact=contact,
        headings_found=headings_found,
        has_summary_section=has_summary_section,
        metric_count=metric_count,
        bullet_count=len(bullet_lines),
        word_count=word_count,
        page_count=resume_doc.page_count,
        matched_skills=matched_skills,
        exp_eval_text=exp_eval_text,
        resume_doc=resume_doc,
        frag_ratio=frag_ratio,
        has_dates=has_dates,
    )

    return ATSResult(
        total_score=total_score,
        score_band=score_band,
        resume_filename=resume_filename,
        word_count=word_count,
        page_count=resume_doc.page_count,
        categories=categories,
        matched_skills=matched_skills,
        missing_skills=missing_skills,
        extra_resume_skills=extra_resume_skills,
        sections_found=sections_found,
        what_to_change=what_to_change,
        estimate_disclaimer=(
            "This ATS score is an estimate based on transparent keyword, section, experience, "
            "and formatting rules. Real Applicant Tracking Systems vary between employers and "
            "may parse, weight, or filter resumes differently."
        ),
    )


def _extract_required_years(jd_text: str) -> Optional[int]:
    matches = re.findall(r"\b(\d{1,2})\s*\+?\s*years?\s+(?:of\s+)?experience\b", jd_text, re.IGNORECASE)
    if not matches:
        return None
    nums = [int(m) for m in matches if 1 <= int(m) <= 20]
    return min(nums) if nums else None


def _estimate_resume_years(resume_text: str) -> Optional[int]:
    explicit = re.findall(r"\b(\d{1,2})\s*\+?\s*years?\s+(?:of\s+)?experience\b", resume_text, re.IGNORECASE)
    if explicit:
        nums = [int(m) for m in explicit if 0 <= int(m) <= 40]
        if nums:
            return max(nums)
    year_ranges = re.findall(r"\b((?:19|20)\d{2})\s*[-–—to]+\s*((?:19|20)\d{2}|present|current)\b", resume_text, re.IGNORECASE)
    if not year_ranges:
        return None
    starts = []
    ends = []
    for start_s, end_s in year_ranges:
        start_y = int(start_s)
        end_y = 2026 if end_s.lower() in {"present", "current"} else int(end_s)
        if 1975 <= start_y <= end_y <= 2030:
            starts.append(start_y)
            ends.append(end_y)
    if not starts:
        return None
    return max(1, max(ends) - min(starts))


def _priority_for_impact(points: int, critical: bool = False) -> str:
    if critical or points >= 5:
        return "High"
    if points >= 3:
        return "Medium"
    return "Low"


def _build_what_to_change(
    *,
    categories: List[CategoryScore],
    missing_skills: List[str],
    unmatched_kw: List[str],
    contact: Dict[str, bool],
    headings_found: Dict[str, bool],
    has_summary_section: bool,
    metric_count: int,
    bullet_count: int,
    word_count: int,
    page_count: int,
    matched_skills: List[SkillMatch],
    exp_eval_text: str,
    resume_doc: ResumeDocument,
    frag_ratio: float,
    has_dates: bool,
) -> List[ChangeItem]:
    """Generate prioritized, honest, placeholder-safe improvement items."""
    items: List[ChangeItem] = []

    skills_cat = next(c for c in categories if c.key == "skills")
    exp_cat = next(c for c in categories if c.key == "experience")

    # 1. Missing skills from JD
    if missing_skills:
        impact = max(1, skills_cat.deductions[0].points_lost if skills_cat.deductions else 5)
        skill_list_str = ", ".join(missing_skills[:8])
        if len(missing_skills) > 8:
            skill_list_str += f" (+{len(missing_skills) - 8} more)"
        first_two = ", ".join(missing_skills[:2])
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Skills & Keywords",
                title="Add genuine matching skills from the job description",
                problem=f"The job description lists {len(missing_skills)} skill(s) not detected in your resume: {skill_list_str}.",
                where="Skills section and relevant Experience / Projects bullets",
                how_to_fix=(
                    "Add a missing skill ONLY if you truly have experience with it—never invent skills you do not know. "
                    "Use the exact spelling from the job description alongside common variants if helpful."
                ),
                example_rewrite=(
                    f"Skills: [Your existing skills], [Only if you actually use them: {first_two}]\n"
                    f"Project bullet: Built [project or feature name] using [{missing_skills[0]} if applicable], "
                    "handling [N] [requests/records/users]."
                ),
            )
        )

    # 2. Missing contact email / phone / link
    if not contact["email"]:
        items.append(
            ChangeItem(
                priority="High",
                impact_points=2,
                category="Resume Sections",
                title="Add a plain-text email address in the contact header",
                problem="No email address was detected in your resume text.",
                where="Top of resume (Contact Header, inside the main document body)",
                how_to_fix=(
                    "Include a clear plain-text email address at the top of the page body. "
                    "Avoid putting contact details inside images or Word/PDF header boxes that ATS parsers can miss."
                ),
                example_rewrite="[Your Full Name]\n[City, State] | [your.email@example.com] | [+1-XXX-XXX-XXXX] | [linkedin.com/in/your-handle]",
            )
        )
    elif not (contact["phone"] or contact["link"]):
        items.append(
            ChangeItem(
                priority="Low",
                impact_points=1,
                category="Resume Sections",
                title="Add a phone number or professional profile link",
                problem="No phone number or LinkedIn/GitHub/portfolio link was detected.",
                where="Top of resume (Contact Header)",
                how_to_fix="Add your real phone number and/or LinkedIn, GitHub, or portfolio URL on the contact line.",
                example_rewrite="[your.email@example.com] | [+1-XXX-XXX-XXXX] | [linkedin.com/in/your-handle]",
            )
        )

    # 3. Quantified metrics in Experience / Projects
    if metric_count < 3:
        impact = 5 if metric_count == 0 else 2
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Relevant Experience & Projects",
                title="Include real measurable figures in Experience/Projects bullets",
                problem=(
                    "No measurable metrics (numbers, percentages, or scale) were found in Experience/Projects."
                    if metric_count == 0
                    else f"Only {metric_count} measurable figure(s) found in Experience/Projects; strong resumes usually include 3+."
                ),
                where="Experience and Projects bullet points",
                how_to_fix=(
                    "Add real, verifiable numbers from your actual work (e.g., team size, latency reduction, uptime, "
                    "users served, or test coverage). Replace placeholders below only with your real figures."
                ),
                example_rewrite=(
                    "Before: Improved backend service performance and maintained APIs.\n"
                    "After: Optimized [service/API name] queries using [technology used], reducing response time by [X%] for [N] users."
                ),
            )
        )

    # 4. Matched skills not demonstrated inside Experience / Projects
    exp_skills = extract_skills(exp_eval_text)
    skills_not_in_exp = [m.canonical for m in matched_skills if m.canonical not in exp_skills]
    if matched_skills and skills_not_in_exp:
        lost = 5 - round(5 * (len(matched_skills) - len(skills_not_in_exp)) / len(matched_skills))
        if lost > 0:
            preview = ", ".join(skills_not_in_exp[:4])
            items.append(
                ChangeItem(
                    priority=_priority_for_impact(lost),
                    impact_points=lost,
                    category="Relevant Experience & Projects",
                    title="Show where you applied your listed skills in Experience or Projects",
                    problem=f"Matched skill(s) ({preview}) appear in your Skills/Summary list but not in Experience or Projects.",
                    where="Experience or Projects section bullets",
                    how_to_fix=(
                        "For skills you genuinely used on a job or project, mention them inside the bullet points "
                        "explaining what you built or delivered with them."
                    ),
                    example_rewrite=(
                        f"Developed [feature/module name] using [{skills_not_in_exp[0]}] to [real outcome], "
                        "cutting [manual step/error rate] by [X%]."
                    ),
                )
            )

    # 5. Missing standard section headings
    if not headings_found["experience"]:
        impact = 1 if headings_found["projects"] else 3
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact, critical=not headings_found["projects"]),
                impact_points=impact,
                category="Resume Sections",
                title="Add a standard 'Experience' section heading",
                problem=(
                    "A Projects section was found, but no dedicated 'Experience' heading."
                    if headings_found["projects"]
                    else "No Experience or Work Experience section heading was detected."
                ),
                where="Main body of resume (Experience section)",
                how_to_fix=(
                    "Use a standard ATS-friendly heading such as 'Experience' or 'Work Experience' "
                    "(or 'Internships & Experience' if applicable) above your roles."
                ),
                example_rewrite=(
                    "Experience\n"
                    "[Role Title] — [Company / Organization] ([Month Year] – [Month Year or Present])\n"
                    "- [Action verb] [what you built/did] using [real tools], achieving [real result or metric]."
                ),
            )
        )

    if not headings_found["skills"]:
        items.append(
            ChangeItem(
                priority="Medium",
                impact_points=3,
                category="Resume Sections",
                title="Add a dedicated 'Skills' section heading",
                problem="No dedicated 'Skills' or 'Technical Skills' heading was detected.",
                where="Near the top or bottom of the resume under a clear heading",
                how_to_fix="Group your verified tools, languages, and domain skills under a plain-text 'Skills' heading.",
                example_rewrite=(
                    "Skills\n"
                    "Languages: [Your real languages]\n"
                    "Frameworks & Tools: [Your real tools]"
                ),
            )
        )

    if not has_summary_section or not headings_found["summary"]:
        impact = 3 if not has_summary_section else 1
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Resume Sections",
                title="Add a concise 'Summary' section tailored to the role",
                problem=(
                    "No Summary or Objective section was detected."
                    if not has_summary_section
                    else "An intro paragraph was found, but it lacks a clear 'Summary' heading."
                ),
                where="Directly below your contact header",
                how_to_fix=(
                    "Add a 2–3 sentence Summary heading highlighting your real background and the role's key requirements you actually meet."
                ),
                example_rewrite=(
                    "Summary\n"
                    "[Target Role] with [X] years of experience in [Skill 1] and [Skill 2]. "
                    "Delivered [project/system type] focused on [domain or measurable outcome]."
                ),
            )
        )

    if not headings_found["education"]:
        impact = 1 if _has_degree_mention(exp_eval_text) else 3
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Resume Sections",
                title="Include a clear 'Education' section",
                problem="No standard 'Education' heading was detected.",
                where="Lower section of the resume",
                how_to_fix="Add an 'Education' heading listing your real degree, institution, and graduation year.",
                example_rewrite=(
                    "Education\n"
                    "[Degree Name, e.g., B.S. in Computer Science] — [University Name] ([Graduation Year])"
                ),
            )
        )

    # 6. Action verbs / weak bullets / formatting
    if bullet_count < 5:
        impact = 4 if bullet_count <= 1 else 2
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Readability & Formatting",
                title="Format accomplishments as concise bullet points",
                problem=f"Only {bullet_count} bullet point(s) were detected across the resume.",
                where="Experience and Projects sections",
                how_to_fix="Convert narrative paragraphs into standard bullet points ('-' or '•') starting with strong action verbs.",
                example_rewrite=(
                    "- Built [module/feature] in [language/tool], enabling [user or business outcome].\n"
                    "- Automated [workflow/test suite], saving [X hours/week]."
                ),
            )
        )

    if not has_dates:
        items.append(
            ChangeItem(
                priority="Low",
                impact_points=2,
                category="Relevant Experience & Projects",
                title="Add clear date ranges to roles and projects",
                problem="No clear start–end date ranges were detected in Experience/Projects.",
                where="Right-aligned or next to each role/project title",
                how_to_fix="Use consistent Month Year – Month Year (or Present) date formatting so ATS timeline parsers calculate experience accurately.",
                example_rewrite="[Job Title], [Company Name] | [MMM YYYY] – [MMM YYYY or Present]",
            )
        )

    if word_count < 250 or word_count > 950 or page_count > 2:
        impact = 4 if (word_count < 150 or word_count > 1300 or page_count >= 4) else 2
        if word_count < 250:
            prob = f"Resume has only {word_count} words, which may leave relevant work under-explained."
            fix = "Expand your genuine project scope, technical stack used, and verified outcomes to around 300–700 words."
            ex = "- Designed [component] using [your real tool] to handle [N] [items/day], verified by [unit/integration tests]."
        else:
            prob = f"Resume is {word_count} words across {page_count} page(s), which is longer than typical 1–2 page ATS targets."
            fix = "Trim older or repetitive bullets so each role has 3–5 high-impact bullets and total length stays within 1–2 pages."
            ex = "Keep 3–5 concise bullets per recent role; summarize older roles into [1–2] lines with [key achievement]."
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Readability & Formatting",
                title="Adjust resume length to an ATS-friendly 1–2 pages",
                problem=prob,
                where="Overall resume length and bullet density",
                how_to_fix=fix,
                example_rewrite=ex,
            )
        )

    if resume_doc.has_embedded_images or resume_doc.has_tables or frag_ratio > 0.60 or resume_doc.replacement_char_count > 0:
        items.append(
            ChangeItem(
                priority="Medium",
                impact_points=2,
                category="Readability & Formatting",
                title="Simplify layout to a single-column, text-only structure",
                problem="Layout signals (tables, embedded images, fragmented multi-column lines, or garbled characters) can disrupt ATS parsing.",
                where="Overall document layout and template",
                how_to_fix="Export a clean single-column PDF or DOCX without text boxes, graphics, or multi-column tables.",
                example_rewrite="Use standard headings (Summary, Skills, Experience, Education) in a single top-to-bottom column.",
            )
        )

    if (not missing_skills and skills_cat.points_lost > 0 and unmatched_kw) or (unmatched_kw and len(items) == 0):
        kw_preview = ", ".join(unmatched_kw[:6])
        impact = max(1, skills_cat.points_lost if not missing_skills else 1)
        items.append(
            ChangeItem(
                priority=_priority_for_impact(impact),
                impact_points=impact,
                category="Skills & Keywords",
                title="Align phrasing with job-description terminology where truthful",
                problem=f"Some job-description terms did not appear verbatim (e.g., {kw_preview}).",
                where="Summary or Experience bullets",
                how_to_fix="Where your actual experience matches those concepts, mirror the job description's phrasing naturally without exaggerating.",
                example_rewrite="Collaborated with [team/stakeholders] on [matching workflow/domain] to deliver [outcome].",
            )
        )

    priority_rank = {"High": 0, "Medium": 1, "Low": 2}
    items.sort(key=lambda item: (priority_rank.get(item.priority, 3), -item.impact_points))
    return items
