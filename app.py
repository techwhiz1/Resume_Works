import json
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

# Load .env file if python-dotenv is available
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass  # python-dotenv not installed, skip loading .env

from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from functools import wraps
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Pt
from openai import OpenAI

BASE_DIR = Path(__file__).resolve().parent
PROFILES_ROOT = BASE_DIR / "profiles"
RESUME_ROOT = PROFILES_ROOT
DEFAULT_PERSON = "Michael_Hammonds"
BASE_TEMPLATE = RESUME_ROOT / DEFAULT_PERSON / "Michael Hammonds.docx"
EXCLUDED_FOLDERS = {"templates", "static", "__pycache__"}
PROFILES_FILE = PROFILES_ROOT / "profiles.json"

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
openai_client = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY else None

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("FLASK_SECRET_KEY", "dev-secret")

# User to profile mapping from environment variable
# Format: JSON string like: {"user_01": ["Mike_Fernandez"], "user_02": ["Kyle_Gantz"], "user_03": ["Mike_Fernandez", "Kyle_Gantz"]}
USER_PROFILE_MAPPING_JSON = os.getenv("USER_PROFILE_MAPPING", "{}")
try:
    USER_PROFILE_MAPPING = json.loads(USER_PROFILE_MAPPING_JSON) if USER_PROFILE_MAPPING_JSON else {}
except json.JSONDecodeError:
    USER_PROFILE_MAPPING = {}


def login_required(f):
    """Decorator to require login for routes"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session:
            flash('Please log in to access this page.', 'error')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function


def get_user_profiles(username: str) -> List[str]:
    """Get list of profiles available for a user"""
    if not username:
        return []
    username_lower = username.lower().strip()
    # Check exact match first
    if username_lower in USER_PROFILE_MAPPING:
        return USER_PROFILE_MAPPING[username_lower]
    # Check case-insensitive match
    for key, profiles in USER_PROFILE_MAPPING.items():
        if key.lower() == username_lower:
            return profiles
    return []

# Typography
NAME_FONT = 28
CONTACT_FONT = 11
HEADING_FONT = 13
BODY_FONT = 11

NAME = "Michael Hammonds"
CONTACT = "Avenue, New York, United States • michaelhammonds130@gmail.com"
MAX_STACKS = 12
CATEGORY_STOPWORDS = {"need", "with", "and", "engineer", "building", "experience", "solutions", "dashboards", "pipelines"}
CUSTOM_STACK_BULLETS = [
    ("docker", "Containerized {context} microservices with Docker and Compose to standardize releases and shrink deployment windows by 40%."),
    ("kafka", "Implemented Kafka streaming buses to ingest and enrich high-volume telemetry, unlocking near real-time analytics for {context}."),
    ("fastapi", "Exposed low-latency FastAPI services that orchestrated {context} workflows, cutting API response times under 120 ms."),
    ("flask", "Refactored Flask APIs into modular blueprints with JWT authentication to harden {context} integrations."),
    ("redis", "Introduced Redis caching and distributed locks to stabilize {context} workloads and absorb burst traffic without latency spikes."),
    ("django", "Extended Django-based back-office tools with DRF serializers and Celery tasks to automate {context} operations."),
    ("elasticsearch", "Modeled Elasticsearch indices and aggregations to surface instant insights over {context} datasets."),
    ("terraform", "Codified AWS networking and IAM for {context} stacks via Terraform, enabling repeatable, reviewable infra changes."),
    ("kubernetes", "Scheduled GPU/CPU workloads on Kubernetes, applying HPA policies that kept {context} services resilient under load."),
    ("langchain", "Orchestrated LangChain agents that fused enterprise knowledge bases with GPT tooling to automate {context} decision paths."),
]
CATEGORY_KEYWORDS = {
    "GenAI & LLMs": ["gpt", "llm", "langchain", "rag", "huggingface", "bert", "t5", "clip", "whisper", "agent", "prompt", "chatgpt"],
    "MLOps & Cloud": ["aws", "azure", "gcp", "terraform", "sagemaker", "mlops", "databricks", "bedrock", "lambda", "kubernetes", "mlflow"],
    "Backend": ["python", "java", "c#", "spring", "django", "flask", "node", "fastapi", "api", "microservice"],
    "Data & ML": ["spark", "pandas", "numpy", "data", "etl", "sql", "warehouse", "analytics", "ml", "model", "feature"],
    "Web & APIs": ["react", "angular", "web", "frontend", "graphql", "rest", "ui", "javascript", "typescript"],
    "Healthcare": ["ehr", "hl7", "fhir", "hipaa", "clinical", "dicom", "payer", "patient"],
    "DevOps": ["docker", "git", "ci", "cd", "jenkins", "github", "gitlab", "monitoring", "observability", "devops"],
}
TEMPLATE_SKILL_LINES = [
    "GenAI & LLMs: GPT-4, LangChain, RAG, Pinecone, OpenAI API, HuggingFace, BERT, T5, CLIP, Whisper, RNNs, Agentic AI",
    "MLOps & Cloud: AWS (Lambda, S3, API Gateway), GCP, Azure, Terraform, SageMaker, GitLab CI/CD, Jenkins",
    "Backend: Python, Java, FastAPI, Flask, Django, Spring Boot",
    "Data & ML: Pandas, NumPy, Scikit-learn, TensorFlow, Matplotlib, Plotly",
    "Web & APIs: REST, GraphQL, OpenAPI",
    "Healthcare: FHIR, HL7, EMR/EHR (Epic, Cerner), HIPAA, DICOM pipelines",
    "DevOps: Docker, Git, GitHub, GitLab, CI/CD",
]
CATEGORY_NAMES = [line.split(':', 1)[0].strip() for line in TEMPLATE_SKILL_LINES]
CATEGORY_SLUG_MAP = {"".join(re.findall(r"[a-z0-9]+", name.lower())): name for name in CATEGORY_NAMES}
JOB_TITLE_KEYWORDS = ("developer", "engineer", "architect", "consultant", "manager", "lead", "specialist", "scientist", "analyst", "director")

STACK_PROMPT = (
    "You analyze job descriptions and summarize the concrete technologies mentioned.\n"
    "Return ONLY valid JSON with two keys:\n"
    '  \"sentence\": one sentence under 216 characters that begins with \"Tech stack:\" and lists the most important '
    "technologies, tools, and frameworks separated by commas.\n"
    '  \"keywords\": an array of 8-12 concise technology keywords extracted from the job description (examples: '
    '"python\", \"ros2\", \"linux\", \"cloud apis\").\n'
    "Do not include any explanatory text before or after the JSON.\n\n"
    "Job description:\n{job_desc}"
)

CATEGORY_PROMPT_TEMPLATE = (
    "You organize technical keywords into the fixed resume skill categories listed below. "
    "Return ONLY valid JSON where each key is one of the categories and each value is an array of keywords "
    "from the provided list that belong in that category. Use each keyword at most once and ignore items "
    "that do not fit. Categories:\n{categories}\n\nKeywords:\n{keywords}"
)


def dedupe_preserve_order(items: List[str]) -> List[str]:
    seen: Set[str] = set()
    ordered: List[str] = []
    for item in items:
        key = item.lower()
        if key in seen:
            continue
        seen.add(key)
        ordered.append(item)
    return ordered


def load_profiles() -> Dict[str, Any]:
    if not PROFILES_FILE.exists():
        return {}
    try:
        return json.loads(PROFILES_FILE.read_text(encoding="utf-8") or "{}")
    except json.JSONDecodeError:
        return {}


def save_profiles(data: Dict[str, Any]):
    PROFILES_FILE.parent.mkdir(parents=True, exist_ok=True)
    PROFILES_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def person_display_name(person: str) -> str:
    return person.replace('_', ' ').strip() or person


def person_template_doc(person: str) -> Optional[Path]:
    candidate_path = person_profile_doc(person)
    if candidate_path and candidate_path.exists():
        return candidate_path
    if BASE_TEMPLATE.exists():
        return BASE_TEMPLATE
    return None


def person_doc_filename(person: str) -> str:
    return f"{person_display_name(person)}.docx"


def person_profile_doc(person: str) -> Optional[Path]:
    candidate = RESUME_ROOT / person / person_doc_filename(person)
    if candidate.exists():
        return candidate
    person_dir = RESUME_ROOT / person
    if not person_dir.exists():
        return None
    for path in person_dir.glob("*.docx"):
        return path
    for path in person_dir.rglob("*.docx"):
        return path
    return None


def profile_contact_line(profile: Optional[Dict[str, Any]]) -> str:
    if not profile:
        return CONTACT
    if profile.get('contact_line'):
        return profile['contact_line']
    parts = []
    if profile.get('address'):
        parts.append(profile['address'])
    if profile.get('phone'):
        parts.append(profile['phone'])
    if profile.get('email'):
        parts.append(profile['email'])
    return " • ".join(parts) if parts else CONTACT


def profile_to_content(profile: Dict[str, Any]) -> Dict[str, Any]:
    education = normalize_education(profile.get('education', []))
    experience_entries = profile_experience_entries(profile)
    if not experience_entries:
        experience_entries = ensure_experience_defaults([])
    return {
        'summary': '',
        'skills': list(TEMPLATE_SKILL_LINES),
        'education': education,
        'licenses': list(LICENSE_LINES),
        'experience': experience_entries,
    }


def extract_profile_from_template(person: str) -> Dict[str, Any]:
    template = person_profile_doc(person)
    if not template or not template.exists():
        return {}
    try:
        doc = Document(template)
        lines = [para.text.strip() for para in doc.paragraphs if para.text.strip()]
    except Exception:
        lines = []
        doc = None
    display_name = lines[0] if lines else person_display_name(person)
    contact_line = lines[1] if len(lines) > 1 else CONTACT
    contact_info = parse_contact_details(contact_line)
    resume_data = parse_resume(template)
    education = resume_data.get('education', [])
    experience_entries = extract_experience_summary(doc) if doc else []
    profile = {
        'display_name': display_name,
        'contact_line': contact_line,
        'education': education,
        'experience': experience_entries,
    }
    profile.update(contact_info)
    return profile


def ensure_profile(person: str) -> Dict[str, Any]:
    profiles = load_profiles()
    if person in profiles:
        return profiles[person]
    profile = extract_profile_from_template(person)
    if profile:
        profiles[person] = profile
        save_profiles(profiles)
    return profile


def parse_contact_details(contact_line: str) -> Dict[str, str]:
    if not contact_line:
        return {}
    email_match = re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", contact_line)
    email = email_match.group(0) if email_match else ""
    phone_match = re.search(r"\(?\+?\d[\d\s()\-\+]{6,}\)?", contact_line)
    phone = phone_match.group(0).strip() if phone_match else ""
    remaining = contact_line
    if email:
        remaining = remaining.replace(email, " ")
    if phone:
        remaining = remaining.replace(phone, " ")
    remaining = re.sub(r"[•|]", " ", remaining)
    address = re.sub(r"\s+", " ", remaining).strip(" -•|")
    return {
        "contact_line": contact_line.strip(),
        "email": email,
        "phone": phone,
        "address": address,
    }


def profile_experience_entries(profile: Dict[str, Any]) -> List[Dict[str, Any]]:
    entries: List[Dict[str, Any]] = []
    for entry in profile.get('experience', []):
        if not entry:
            continue
        entries.append({
            'company': entry.get('company', '').strip(),
            'dates': entry.get('dates', '').strip(),
            'title': entry.get('title', '').strip(),
            'bullets': [],
        })
    return entries


def extract_experience_summary(doc: Optional[Document]) -> List[Dict[str, str]]:
    if not doc:
        return []
    entries: List[Dict[str, str]] = []
    in_experience = False
    current: Optional[Dict[str, str]] = None
    expect_title = False
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        header_key = text.lower().rstrip(':')
        if header_key in SECTION_MAP and header_key != 'professional experience':
            if in_experience:
                break
        if header_key == 'professional experience':
            in_experience = True
            continue
        if not in_experience:
            continue
        style_name = para.style.name if para.style else ''
        is_bullet = 'List' in style_name
        if expect_title and not is_bullet:
            if current:
                current['title'] = text.strip()
            expect_title = False
            continue
        if ' | ' in text and not is_bullet:
            if current and current.get('company'):
                entries.append(current)
            company, _, dates = text.partition('|')
            current = {
                'company': company.strip(),
                'dates': dates.strip(),
                'title': '',
            }
            expect_title = True
    if current and current.get('company'):
        entries.append(current)
    return entries


def resolve_person_header(person: str, profile: Optional[Dict[str, Any]] = None) -> Dict[str, str]:
    if profile is None:
        profile = ensure_profile(person)
    name = (profile or {}).get('display_name') or person_display_name(person) or NAME
    contact = profile_contact_line(profile)
    return {'name': name or NAME, 'contact': contact or CONTACT}


def parse_skill_keywords(lines: List[str]) -> List[str]:
    keywords: List[str] = []
    for line in lines or []:
        text = line.strip()
        if not text:
            continue
        _, _, remainder = text.partition(':')
        target = remainder if remainder else text
        fragments = re.split(r",|/|\||•", target)
        for fragment in fragments:
            token = fragment.strip()
            if token and len(token) > 1:
                keywords.append(token)
    return keywords


def append_keyword_to_line(line: str, keyword: str) -> str:
    cleaned_keyword = keyword.strip()
    if not cleaned_keyword:
        return line
    prefix, sep, remainder = line.partition(':')
    if sep:
        items = [item.strip() for item in remainder.split(',') if item.strip()]
        lowered = {item.lower() for item in items}
        if cleaned_keyword.lower() in lowered:
            return f"{prefix}: {', '.join(items)}" if items else line
        items.append(cleaned_keyword)
        items = dedupe_preserve_order(items)
        return f"{prefix}: {', '.join(items)}"
    existing_tokens = [token.strip() for token in re.split(r",|/|\||•", line) if token.strip()]
    if cleaned_keyword.lower() in {token.lower() for token in existing_tokens}:
        return line
    connector = ", " if line and not line.endswith('.') else " "
    return f"{line.rstrip('.')} {connector}{cleaned_keyword}".strip()


def inject_keywords_into_template(template_lines: List[str], keywords: List[str]) -> List[str]:
    if not template_lines:
        template_lines = list(TEMPLATE_SKILL_LINES)
    updated = [line.strip() for line in template_lines if line.strip()]
    if not updated:
        updated = list(TEMPLATE_SKILL_LINES)
    existing = {kw.lower() for kw in parse_skill_keywords(updated)}
    organized = organize_keywords_by_category(keywords)
    consumed: Set[str] = set()
    for idx, line in enumerate(updated):
        category = line.split(':', 1)[0].strip()
        additions = organized.get(category, [])
        for keyword in additions:
            lower = keyword.lower()
            if not keyword.strip() or lower in existing:
                continue
            updated[idx] = append_keyword_to_line(updated[idx], keyword)
            existing.add(lower)
            consumed.add(lower)
    index = 0
    for keyword in keywords or []:
        lower = keyword.lower()
        if not keyword.strip() or lower in existing:
            continue
        target_idx = index % len(updated)
        updated[target_idx] = append_keyword_to_line(updated[target_idx], keyword)
        existing.add(lower)
        index += 1
    return updated[:MAX_SKILL_LINES]


def keywords_from_sentence(sentence: str) -> List[str]:
    if not sentence:
        return []
    cleaned = sentence.replace("•", ",").replace(";", ",").replace("|", ",")
    parts = re.split(r",| and ", cleaned)
    keywords = []
    for part in parts:
        token = re.sub(r"[^A-Za-z0-9\+#\/\.\s-]", "", part).strip()
        if not token:
            continue
        words = [w for w in token.split() if len(w) > 1 or w.upper() in {"AI", "ML"}]
        normalized = ' '.join(words)
        if normalized and normalized.lower() not in CATEGORY_STOPWORDS:
            keywords.append(normalized)
    return keywords


def merge_resume_content(
    base_content: Dict[str, Any],
    generated_content: Dict[str, Any],
    stacks: List[str],
    stack_sentence: str,
    job_desc: str,
    profile: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    summary = generated_content.get('summary') or stack_sentence or fallback_summary(job_desc, stacks)
    summary = ensure_summary_mentions_stacks(summary, stacks)
    base_skill_template = select_skill_template(base_content.get('skills'))
    generated_skill_lines = generated_content.get('skills') or []
    skills = normalize_skills(generated_skill_lines, stacks, base_skill_template)
    education_source = profile.get('education') if profile else None
    if not education_source:
        education_source = base_content.get('education') or generated_content.get('education') or list(EDUCATION_DEGREES)
    licenses_source = profile.get('licenses') if profile else None
    if not licenses_source:
        licenses_source = base_content.get('licenses') or generated_content.get('licenses') or list(LICENSE_LINES)

    content = {
        'summary': summary,
        'skills': skills,
        'education': education_source,
        'licenses': licenses_source,
        'experience': (
            base_content.get('experience')
            if (profile and base_content.get('experience'))
            else generated_content.get('experience') or base_content.get('experience') or ensure_experience_defaults([])
        ),
        'stacks': stacks,
    }
    content['experience'] = enhance_experience_bullets(content.get('experience', []), job_desc, stacks)
    return content


def safe_folder_name(text: str) -> str:
    if not text:
        return "custom"
    sanitized = text.replace("/", "-").replace("\0", "").strip()
    sanitized = re.sub(r'\s+', ' ', sanitized)
    return sanitized or "custom"


def strip_stack_prefix(text: str) -> str:
    if not text:
        return ""
    trimmed = text.strip()
    match = re.match(r"(?i)^tech stack:\s*(.*)$", trimmed)
    if match:
        return match.group(1).strip()
    return trimmed


def resume_titles_path(person: str) -> Path:
    return RESUME_ROOT / person / "resume_titles.txt"


def load_resume_titles(person: str) -> List[str]:
    path = resume_titles_path(person)
    if not path.exists():
        return []
    lines = []
    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = strip_stack_prefix(line.strip())
        if stripped:
            lines.append(stripped)
    return lines


def append_resume_title(person: str, title: str):
    path = resume_titles_path(person)
    path.parent.mkdir(parents=True, exist_ok=True)
    clean_title = strip_stack_prefix(title)
    if not clean_title:
        return
    titles = load_resume_titles(person)
    if clean_title in titles:
        return
    titles.append(clean_title)
    path.write_text("\n".join(titles), encoding="utf-8")


def tokenize_terms(values: List[str]) -> Set[str]:
    tokens: Set[str] = set()
    for value in values:
        for token in re.findall(r"[a-z0-9\+#]+", value.lower()):
            if token:
                tokens.add(token)
    return tokens


def match_resume_title(person: str, stacks: List[str], threshold: float = 0.85) -> Optional[str]:
    stack_tokens = tokenize_terms(stacks)
    if not stack_tokens:
        return None
    titles = load_resume_titles(person)
    best_title = None
    best_score = 0.0
    for title in titles:
        title_tokens = tokenize_terms([title])
        if not title_tokens:
            continue
        overlap = len(stack_tokens & title_tokens)
        score = overlap / max(len(stack_tokens), 1)
        if score > best_score:
            best_score = score
            best_title = title
    if best_score >= threshold:
        return best_title
    return None


def score_folder_tokens(name: str, stack_tokens: Set[str]) -> float:
    folder_tokens = tokenize_terms([name])
    if not folder_tokens or not stack_tokens:
        return 0.0
    return len(folder_tokens & stack_tokens) / len(stack_tokens)


def find_best_folder(person: str, stacks: List[str]) -> Optional[Path]:
    stack_tokens = tokenize_terms(stacks)
    if not stack_tokens:
        return None
    person_dir = RESUME_ROOT / person
    if not person_dir.exists():
        return None
    best_folder = None
    best_score = 0.0
    for child in person_dir.iterdir():
        if not child.is_dir():
            continue
        score = score_folder_tokens(child.name, stack_tokens)
        if score > best_score:
            best_score = score
            best_folder = child
    return best_folder


EDUCATION_DEGREES = [
    {
        "degree": "Bachelor's degree, Computer Software Engineering",
        "school": "Florida Atlantic University",
        "dates": "Sep 2009 - May 2013",
    },
]

LICENSE_LINES = [
    "CS50's Web Programming with Python and JavaScript - Florida Atlantic University",
    "Microsoft Technology Associate (MTA) - Microsoft",
]

COMPANY_META = [
    {
        "company": "SGS Technologie",
        "dates": "Feb 2023 - Present",
        "title": "Senior Software Engineer",
    },
    {
        "company": "MojoTech",
        "dates": "Jun 2021 - Jan 2023",
        "title": "Full Stack Engineer",
    },
    {
        "company": "BlueLabel",
        "dates": "Sep 2019 - May 2021",
        "title": "Software Engineer",
    },
    {
        "company": "HedgePay",
        "dates": "Apr 2017 - Aug 2019",
        "title": "Software Engineer",
    },
    {
        "company": "OneBridge Infotech Pvt Ltd",
        "dates": "Feb 2014 - Oct 2016",
        "title": "Web Developer",
    },
]

DEFAULT_BULLETS = {
    "SGS Technologie": [
        "Led the adoption of Agile Development, primarily using JavaScript/TypeScript and Python, to craft bespoke solutions for various businesses around the US.",
        "Engineered a FastAPI backend with Python, AWS microservices, enhancing transactional processes with AWS DynamoDB for optimized data storage.",
        "Pioneered a social media platform for global celebrities using a tech stack that included React, React Native, GraphQL, Python and Django.",
        "Used AWS extensively, from data storage solutions like DynamoDB to computing resources like ECS and Lambda, ensuring optimal performance and scalability.",
    ],
    "MojoTech": [
        "Led the design and development of web and mobile applications using React, Angular and React Native.",
        "Spearheaded a large-scale project harnessing React, React Native and TailwindCSS with Django and Flask.",
        "Directed a dynamic team of developers, with a focus on timely deliveries and the implementation of advanced technologies, including TypeScript, JavaScript, Python and AWS ECS.",
        "Established strict code review standards, guaranteeing our software always met or exceeded industry best practices.",
    ],
    "BlueLabel": [
        "Led the development of sophisticated web applications, harnessing the power of Python frameworks including Django, FastAPI, and Flask.",
        "Seamlessly integrated these Python backends with JavaScript front-end frameworks like React and Angular, ensuring a cohesive and responsive user experience.",
        "Leveraged Django's ORM and Flask's SQLAlchemy for efficient database interactions, while exploring asynchronous capabilities with FastAPI for high-performance API endpoints.",
        "Employed various Python libraries to enhance functionality, improve performance, and ensure security across all applications.",
    ],
    "HedgePay": [
        "Led the design and development of sophisticated workforce management tools, utilizing the interactive capabilities of React and TypeScript, enhanced by Material UI, all anchored by a Django-driven backend.",
        "Orchestrated and launched e-commerce platforms powered by Angular, with Flask serving as the robust backend, and MongoDB ensuring agile data operations.",
        "Pioneered a user-centric invoice web application, capitalizing on React's dynamic features, enriched by Antd, and supported by a FastAPI backend.",
        "Engineered dynamic frontend dashboards, translating intricate data into visual insights using Highcharts, D3.js, Konva, and ApexCharts.",
    ],
    "OneBridge Infotech Pvt Ltd": [
        "Accurately translated detailed Figma and XD mock-ups into interactive web platforms showcasing meticulous frontend expertise.",
        "Employed AWS's cloud solutions to architect scalable infrastructures, guaranteeing consistent system performance and uptime.",
        "Designed interactive dashboards with React.js, React Native, TypeScript, Material UI, TailwindCSS, granting users a visually compelling data analysis interface.",
        "Skillfully utilized React, Angular, and Material UI to craft responsive interfaces that balance aesthetic appeal with top-tier functionality.",
    ],
}

SECTION_MAP = {
    "summary": "summary",
    "summary:": "summary",
    "technical skills": "skills",
    "technical skills:": "skills",
    "education": "education",
    "education:": "education",
    "licenses & certifications": "licenses",
    "licenses & certifications:": "licenses",
    "professional experience": "experience",
    "professional experience:": "experience",
}

SPLIT_TOKEN = "<->"
MAX_SKILL_LINES = 7


def list_people(username: Optional[str] = None) -> List[str]:
    """List available people/profiles, optionally filtered by username"""
    all_people = []
    
    # First, get profiles from folders
    if RESUME_ROOT.exists():
        for path in RESUME_ROOT.iterdir():
            if not path.is_dir():
                continue
            name = path.name
            if name in EXCLUDED_FOLDERS or name.startswith('.'):
                continue
            if name not in all_people:
                all_people.append(name)
    
    # Also include profiles from profiles.json that may not have folders yet
    profiles_data = load_profiles()
    for profile_name in profiles_data.keys():
        if profile_name not in all_people:
            all_people.append(profile_name)
    
    # If username provided, filter by user's allowed profiles
    if username:
        allowed_profiles = get_user_profiles(username)
        if allowed_profiles:
            # Filter to only allowed profiles that exist in all_people or profiles.json
            filtered = [p for p in all_people if p in allowed_profiles]
            # Also include allowed profiles that are in profiles.json (even if folder doesn't exist)
            for profile in allowed_profiles:
                if profile in profiles_data and profile not in filtered:
                    filtered.append(profile)
            return sorted(filtered) if filtered else []
    
    return sorted(all_people)


def clean_sentence(text: str) -> str:
    cleaned = re.sub(r"^[\u2022\-•]+", "", text or "").strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    if cleaned and not cleaned.endswith('.'):
        cleaned += '.'
    return cleaned


def call_openai(prompt: str, json_expected: bool = False) -> Optional[str]:
    if not openai_client:
        return None
    try:
        response = openai_client.chat.completions.create(
            model="gpt-4.1",
            temperature=0,
            messages=[
                {"role": "system", "content": (
                        "You are an expert resume-tech parser that extracts technical stacks "
                        "exactly like ChatGPT. You ignore fluff, soft skills, and HR language. "
                        "You only output clean, accurate technical content with zero noise.")
                },
                {"role": "user", "content": prompt},
            ],
        )
        content = response.choices[0].message.content.strip()
        if json_expected:
            if content.startswith("```"):
                content = content.strip('`')
                if '\n' in content:
                    _, _, content = content.partition('\n')
            start_positions = [pos for pos in (content.find('['), content.find('{')) if pos != -1]
            if start_positions:
                content = content[min(start_positions):]
        return content
    except Exception:
        return None


def call_openai_json(prompt: str) -> Optional[dict]:
    if not openai_client:
        return None
    try:
        response = openai_client.chat.completions.create(
            model="gpt-4.1",
            temperature=0,
            messages=[
                {"role": "system", "content": "You output strict JSON for resume tech extraction."},
                {"role": "user", "content": prompt},
            ],
        )
        content = response.choices[0].message.content.strip()
        start = content.find("{")
        if start != -1:
            content = content[start:]
        return json.loads(content)
    except Exception:
        return None




def first_meaningful_sentence(job_desc: str) -> str:
    sentences = re.split(r"(?<=[.!?])\s+", job_desc.strip())
    for sentence in sentences:
        cleaned = re.sub(r"^[\-•]+", "", sentence).strip()
        if not cleaned:
            continue
        lower = cleaned.lower()
        if lower.startswith('full job description'):
            continue
        if lower.startswith('who we') or lower.startswith("who we're"):
            continue
        if lower.startswith('what you') or lower.startswith('why '):
            continue
        if lower.startswith('compensation') or lower.startswith('benefits'):
            continue
        if len(cleaned.split()) < 4:
            continue
        return cleaned
    words = re.findall(r"[A-Za-z0-9#\+]+", job_desc)
    return ' '.join(words[:20])


def fallback_summary(job_desc: str, stacks: List[str]) -> str:
    base_sentence = first_meaningful_sentence(job_desc)
    if not base_sentence:
        base_sentence = "Experienced technology professional delivering reliable, scalable solutions."
    if not base_sentence.endswith('.'):
        base_sentence += '.'
    if stacks:
        highlights = ', '.join(stacks[:4])
        return f"{base_sentence.rstrip('.')} focusing on {highlights}."
    return base_sentence


def ensure_summary_mentions_stacks(summary: str, stacks: List[str]) -> str:
    if not summary:
        return summary
    if not stacks:
        return summary
    lower_summary = summary.lower()
    missing: List[str] = []
    for stack in stacks[:3]:
        token = stack.strip()
        if not token:
            continue
        if token.lower() not in lower_summary:
            missing.append(token)
    if not missing:
        return summary if summary.endswith('.') else summary + '.'
    trimmed = summary.rstrip('.').strip()
    return f"{trimmed}. Core stack: {', '.join(missing)}."


def summarize_context(job_desc: str) -> str:
    sentence = first_meaningful_sentence(job_desc)
    if sentence:
        return sentence.rstrip('.').strip()
    return "the target platform"


def stack_bullet_for(stack: str, context: str) -> str:
    token = stack.lower()
    for keyword, template in CUSTOM_STACK_BULLETS:
        if keyword in token:
            return clean_sentence(template.format(context=context or "core workloads"))
    return clean_sentence(
        f"Leveraged {stack} to modernize {context or 'priority workloads'}, driving higher throughput, security, and release velocity."
    )


def ensure_stack_mentions(
    experiences: List[Dict[str, Any]],
    stacks: List[str],
    job_desc: str = "",
) -> List[Dict[str, Any]]:
    if not stacks or not experiences:
        return experiences
    coverage = set()
    for entry in experiences:
        text = " ".join(entry.get('bullets', []))
        lower = text.lower()
        for stack in stacks:
            if stack.lower() in lower:
                coverage.add(stack.lower())
    missing = [stack for stack in stacks if stack.lower() not in coverage]
    if not missing:
        return experiences
    context = summarize_context(job_desc)
    ai_bullets = generate_stack_specific_bullets(missing, job_desc, experiences)
    for idx, stack in enumerate(missing):
        target = experiences[idx % len(experiences)]
        bullet = ai_bullets.get(stack.lower()) or stack_bullet_for(stack, context)
        target.setdefault('bullets', []).append(bullet)
    return experiences


def generate_stack_specific_bullets(
    stacks: List[str],
    job_desc: str,
    experiences: List[Dict[str, Any]],
) -> Dict[str, str]:
    if not stacks or not openai_client:
        return {}
    prompt = (
        "You are a Staff-level resume writer. For each technology stack listed, craft one bullet sentence that could "
        "slot into the most relevant role. Bullets must mention concrete engineering actions, cite impact (throughput, "
        "latency, security, cost, etc.), and reflect the job description context. Keep tone professional and technical. "
        "Return ONLY JSON object mapping each stack string to its bullet sentence.\n\n"
        f"Job description context:\n{job_desc[:3000]}\n\n"
        f"Stacks: {', '.join(stacks)}\n\n"
        f"Current roles:\n{json.dumps([{'company': e.get('company'), 'title': e.get('title')} for e in experiences], ensure_ascii=False)}"
    )
    result = call_openai_json(prompt)
    if not isinstance(result, dict):
        return {}
    bullets: Dict[str, str] = {}
    for key, value in result.items():
        if isinstance(value, str) and value.strip():
            bullets[key.lower()] = clean_sentence(value)
    return bullets


def stacks_to_skill_lines(stacks: List[str]) -> List[str]:
    lines: List[str] = []
    for stack in stacks:
        label = stack.strip()
        if not label:
            continue
        words = []
        for word in re.split(r"[\s/]+", label):
            if not word:
                continue
            if len(word) <= 3 and word.isupper():
                words.append(word)
            elif len(word) <= 3:
                words.append(word.upper())
            else:
                words.append(word.capitalize())
        lines.append(' '.join(words))
    return lines


def select_skill_template(candidate: Optional[List[str]]) -> List[str]:
    lines = [line.strip() for line in (candidate or []) if line and line.strip()]
    if not lines:
        return list(TEMPLATE_SKILL_LINES)
    colon_lines = sum(1 for line in lines if ':' in line)
    if colon_lines >= max(3, len(lines) // 2):
        return lines[:MAX_SKILL_LINES]
    return list(TEMPLATE_SKILL_LINES)


def normalize_category_label(name: str) -> str:
    return "".join(re.findall(r"[a-z0-9]+", (name or "").lower()))


def heuristic_category_for_keyword(keyword: str) -> Optional[str]:
    token = keyword.lower()
    for category, hints in CATEGORY_KEYWORDS.items():
        for hint in hints:
            if hint and hint in token:
                return category
    # broad fallbacks
    if any(word in token for word in ("api", "service", "rest", "graphql")):
        return "Web & APIs"
    if any(word in token for word in ("cloud", "lambda", "terraform", "kubernetes", "mlops")):
        return "MLOps & Cloud"
    if any(word in token for word in ("etl", "analytics", "big data", "spark", "warehouse")):
        return "Data & ML"
    if any(word in token for word in ("docker", "ci", "cd", "pipeline", "devops")):
        return "DevOps"
    return None


def organize_keywords_by_category(keywords: List[str]) -> Dict[str, List[str]]:
    keywords = [kw.strip() for kw in keywords if kw.strip()]
    if not keywords:
        return {}
    payload = None
    if openai_client:
        prompt = CATEGORY_PROMPT_TEMPLATE.format(
            categories="\n".join(f"- {name}" for name in CATEGORY_NAMES),
            keywords=", ".join(keywords),
        )
        try:
            payload = call_openai_json(prompt)
        except Exception:
            payload = None
    organized: Dict[str, List[str]] = {}
    if isinstance(payload, dict):
        for category, values in payload.items():
            canonical = CATEGORY_SLUG_MAP.get(normalize_category_label(category))
            if not canonical:
                continue
            items: List[str] = []
            if isinstance(values, list):
                for value in values:
                    if isinstance(value, str):
                        token = value.strip()
                        if token:
                            items.append(token)
            if items:
                organized[canonical] = dedupe_preserve_order(items)
    # Heuristic fallback for unassigned keywords
    assigned = {kw.lower() for vals in organized.values() for kw in vals}
    for keyword in keywords:
        if keyword.lower() in assigned:
            continue
        category = heuristic_category_for_keyword(keyword)
        if category:
            organized.setdefault(category, []).append(keyword)
            assigned.add(keyword.lower())
    return organized


def extract_stacks(job_desc: str, person: str = DEFAULT_PERSON) -> Tuple[str, List[str]]:
    payload = call_openai_json(STACK_PROMPT.format(job_desc=job_desc)) or {}
    sentence = ""
    stacks: List[str] = []
    if isinstance(payload, dict):
        sentence = payload.get("sentence", "") or ""
        raw_keywords = payload.get("keywords", [])
        if isinstance(raw_keywords, list):
            stacks = [
                kw.strip() for kw in raw_keywords
                if isinstance(kw, str) and kw.strip() and kw.strip().lower() not in CATEGORY_STOPWORDS
            ]

    if not sentence and job_desc:
        tokens = re.findall(r"[A-Za-z0-9\+#\.\/]+", job_desc)
        dedup = []
        for token in tokens:
            cleaned = token.strip().strip('-')
            if cleaned and cleaned.lower() not in CATEGORY_STOPWORDS and cleaned not in dedup:
                dedup.append(cleaned)
        sentence = "Tech stack: " + ", ".join(dedup[:10])
        stacks = dedup[:MAX_STACKS]

    if not stacks:
        stacks = keywords_from_sentence(sentence)

    normalized: List[str] = []
    seen: Set[str] = set()
    for stack in stacks:
        label = stack.strip()
        if not label:
            continue
        key = label.lower()
        if key in seen:
            continue
        seen.add(key)
        normalized.append(label)
        if len(normalized) >= MAX_STACKS:
            break

    if sentence and not sentence.lower().startswith("tech stack"):
        sentence = "Tech stack: " + sentence

    return sentence.strip(), normalized[:MAX_STACKS]


def locate_docx(folder: Path, preferred_name: Optional[str] = None) -> Optional[Path]:
    if not folder or not folder.exists():
        return None
    if preferred_name:
        candidate = folder / preferred_name
        if candidate.exists():
            return candidate
    for file in folder.glob("*.docx"):
        return file
    return None


def normalize_skills(
    skills: Optional[List[str]],
    fallback_stacks: Optional[List[str]] = None,
    base_template: Optional[List[str]] = None,
) -> List[str]:
    template_source = base_template if base_template else TEMPLATE_SKILL_LINES
    template_lines = [line.strip() for line in template_source if line and line.strip()]
    if not template_lines:
        template_lines = list(TEMPLATE_SKILL_LINES)
    keyword_sources = parse_skill_keywords(skills or [])
    if fallback_stacks:
        keyword_sources.extend(fallback_stacks)
    keyword_sources = dedupe_preserve_order(keyword_sources)
    return inject_keywords_into_template(template_lines, keyword_sources)


def normalize_education(entries: List[Dict[str, str]]) -> List[Dict[str, str]]:
    cleaned: List[Dict[str, str]] = []
    for item in entries:
        degree = item.get('degree') or item.get('Degree') or ''
        school = item.get('school') or item.get('School') or ''
        dates = item.get('dates') or item.get('Dates') or ''
        if degree and school and dates:
            cleaned.append({
                'degree': degree.strip(),
                'school': school.strip(),
                'dates': dates.strip(),
            })
    return cleaned or list(EDUCATION_DEGREES)


def convert_experience_payload(payload: Any) -> List[Dict[str, Any]]:
    entries: List[Dict[str, Any]] = []
    if isinstance(payload, list):
        for item in payload:
            if not isinstance(item, dict):
                continue
            company = item.get('company') or item.get('name')
            if not company:
                continue
            bullets_raw = item.get('bullets') or item.get('lines') or item.get('items') or []
            if isinstance(bullets_raw, str):
                bullets = [bullets_raw]
            else:
                bullets = list(bullets_raw)
            entries.append({
                'company': company.strip(),
                'title': (item.get('title') or item.get('role') or '').strip(),
                'dates': (item.get('dates') or item.get('period') or '').strip(),
                'bullets': [clean_sentence(b) for b in bullets if b],
            })
    elif isinstance(payload, dict):
        for company, value in payload.items():
            if not company:
                continue
            if isinstance(value, dict):
                bullets_raw = value.get('bullets') or value.get('lines') or value.get('items') or []
                if isinstance(bullets_raw, str):
                    bullets = [bullets_raw]
                else:
                    bullets = list(bullets_raw)
                entries.append({
                    'company': company.strip(),
                    'title': (value.get('title') or value.get('role') or '').strip(),
                    'dates': (value.get('dates') or value.get('period') or '').strip(),
                    'bullets': [clean_sentence(b) for b in bullets if b],
                })
            elif isinstance(value, list):
                entries.append({
                    'company': company.strip(),
                    'title': '',
                    'dates': '',
                    'bullets': [clean_sentence(b) for b in value if b],
                })
            elif isinstance(value, str):
                entries.append({
                    'company': company.strip(),
                    'title': '',
                    'dates': '',
                    'bullets': [clean_sentence(value)],
                })
    return entries


def ensure_experience_defaults(entries: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    ordered: List[Dict[str, Any]] = []
    remaining = {entry['company']: entry for entry in entries if entry.get('company')}
    for meta in COMPANY_META:
        existing = remaining.pop(meta['company'], None)
        bullets = (existing or {}).get('bullets') or DEFAULT_BULLETS.get(meta['company'], [])
        ordered.append({
            'company': meta['company'],
            'dates': (existing or {}).get('dates') or meta['dates'],
            'title': (existing or {}).get('title') or meta['title'],
            'bullets': [clean_sentence(b) for b in bullets if b],
        })
    for company, entry in remaining.items():
        ordered.append({
            'company': company,
            'dates': entry.get('dates', ''),
            'title': entry.get('title', ''),
            'bullets': [clean_sentence(b) for b in entry.get('bullets', []) if b],
        })
    return ordered


def summarize_job(job_desc: str, stacks: List[str]) -> Dict[str, Any]:
    prompt = (
        "You are generating resume content from a job description. Return JSON with keys summary (string), "
        "skills (array of exactly 7 short lines), and experience (object keyed by company). "
        "Experience keys must include SGS Technologie, MojoTech, and BlueLabel. Each array inside "
        "experience should contain 4-6 bullet sentences aligned with the job requirements. Mention relevant stacks "
        f"such as: {', '.join(stacks)}.\nJob Description:\n{job_desc}"
    )
    raw = call_openai(prompt, json_expected=True)
    if raw:
        try:
            data = json.loads(raw)
            exp_entries = ensure_experience_defaults(convert_experience_payload(data.get('experience', {})))
            return {
                'summary': ensure_summary_mentions_stacks(
                    data.get('summary', '').strip() or fallback_summary(job_desc, stacks),
                    stacks,
                ),
                'skills': normalize_skills(data.get('skills', []), stacks, TEMPLATE_SKILL_LINES),
                'education': list(EDUCATION_DEGREES),
                'licenses': list(LICENSE_LINES),
                'experience': exp_entries,
                'stacks': stacks,
            }
        except Exception:
            pass
    return {
        'summary': ensure_summary_mentions_stacks(fallback_summary(job_desc, stacks), stacks),
        'skills': normalize_skills(stacks_to_skill_lines(stacks), stacks, TEMPLATE_SKILL_LINES),
        'education': list(EDUCATION_DEGREES),
        'licenses': list(LICENSE_LINES),
        'experience': ensure_experience_defaults([]),
        'stacks': stacks,
    }


def enhance_experience_bullets(
    experiences: List[Dict[str, Any]],
    job_desc: str,
    stacks: List[str],
) -> List[Dict[str, Any]]:
    if not experiences:
        return experiences
    if not openai_client:
        return ensure_stack_mentions(experiences, stacks, job_desc)
    payload = []
    for entry in experiences:
        payload.append({
            'company': entry.get('company', ''),
            'title': entry.get('title', ''),
            'dates': entry.get('dates', ''),
            'bullets': entry.get('bullets') or [],
        })
    prompt = (
        "You are an elite technical resume writer. For each role, rewrite or expand the bullet points so they align with "
        "the target job description and explicitly weave in the provided tech stacks. Keep the company, title, and dates "
        "exactly as provided—do not rename, remove, or add roles. Each role must return 4-5 concise bullet sentences "
        "with action verbs, measurable impact, and realistic stack usage. Ensure that, across all roles, every stack "
        "listed is mentioned at least once; if a stack is missing, add an extra bullet to the most relevant role to cover "
        "it. Return ONLY a JSON array matching the input order, where each element has keys company, title, dates, "
        "bullets (array of strings).\n\n"
        f"Job description:\n{job_desc[:4000]}\n\n"
        f"Core stacks: {', '.join(stacks) if stacks else 'Not specified'}\n\n"
        f"Experiences JSON:\n{json.dumps(payload, ensure_ascii=False)}"
    )
    revised = call_openai_json(prompt)
    if not isinstance(revised, list):
        return ensure_stack_mentions(experiences, stacks, job_desc)
    updated: List[Dict[str, Any]] = []
    for idx, entry in enumerate(experiences):
        updated_entry = dict(entry)
        if idx < len(revised) and isinstance(revised[idx], dict):
            bullets = revised[idx].get('bullets')
            if isinstance(bullets, list):
                cleaned = [clean_sentence(b) for b in bullets if isinstance(b, str)]
                if cleaned:
                    updated_entry['bullets'] = cleaned[:6]
        updated.append(updated_entry)
    return ensure_stack_mentions(updated, stacks, job_desc)


def add_paragraph(doc: Document, text: str, size: int = BODY_FONT, bold: bool = False, center: bool = False, bullet: bool = False):
    if bullet:
        paragraph = doc.add_paragraph(text, style='List Bullet')
    else:
        paragraph = doc.add_paragraph(text)
    if center:
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    for run in paragraph.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(size)
        run.bold = bold
    return paragraph


def build_resume(doc_path: Path, content: Dict[str, Any], header: Optional[Dict[str, str]] = None):
    doc = Document()
    header = header or {}
    name_text = header.get('name') or NAME
    contact_text = header.get('contact') or CONTACT

    add_paragraph(doc, name_text, size=NAME_FONT, bold=True, center=True)
    add_paragraph(doc, contact_text, size=CONTACT_FONT, center=True)
    doc.add_paragraph('')

    add_paragraph(doc, 'Summary:', size=HEADING_FONT, bold=True)
    summary_text = (content.get('summary') or fallback_summary('', content.get('stacks', []) )).strip()
    for block in [line.strip() for line in summary_text.split('\n') if line.strip()]:
        add_paragraph(doc, block, size=BODY_FONT)
    doc.add_paragraph('')

    add_paragraph(doc, 'Technical Skills:', size=HEADING_FONT, bold=True)
    skills_block = content.get('skills') or normalize_skills([], content.get('stacks'), TEMPLATE_SKILL_LINES)
    for line in skills_block:
        add_paragraph(doc, line, size=BODY_FONT)
    doc.add_paragraph('')

    add_paragraph(doc, 'Education:', size=HEADING_FONT, bold=True)
    education_entries = normalize_education(content.get('education', []))
    for idx, entry in enumerate(education_entries):
        add_paragraph(doc, format_education_line(entry), size=BODY_FONT)
        if idx < len(education_entries) - 1:
            doc.add_paragraph('')
    doc.add_paragraph('')

    add_paragraph(doc, 'Licenses & Certifications:', size=HEADING_FONT, bold=True)
    licenses = [line.strip() for line in content.get('licenses', LICENSE_LINES) if line.strip()]
    for line in licenses or LICENSE_LINES:
        add_paragraph(doc, line, size=BODY_FONT)
    doc.add_paragraph('')

    add_paragraph(doc, 'Professional Experience:', size=HEADING_FONT, bold=True)
    experiences = content.get('experience') or ensure_experience_defaults([])
    for entry in experiences:
        header = doc.add_paragraph()
        company_run = header.add_run(entry.get('company', ''))
        company_run.font.name = 'Calibri'
        company_run.font.size = Pt(BODY_FONT)
        company_run.bold = True
        header.add_run(f" | {entry.get('dates', '')}")
        title_para = doc.add_paragraph(entry.get('title', ''))
        for run in title_para.runs:
            run.font.name = 'Calibri'
            run.font.size = Pt(BODY_FONT)
            run.bold = False
        bullets = entry.get('bullets') or DEFAULT_BULLETS.get(entry.get('company', ''), [])
        for bullet in bullets:
            add_paragraph(doc, clean_sentence(bullet), size=BODY_FONT, bullet=True)
        doc.add_paragraph('')

    doc.save(doc_path)


def format_education_line(entry: Dict[str, str]) -> str:
    degree = entry.get('degree', '').strip()
    school = entry.get('school', '').strip()
    dates = entry.get('dates', '').strip()
    line = degree
    if school:
        line = f"{line} | {school}" if line else school
    if dates:
        spacer = "    "
        line = f"{line}{spacer}{dates}" if line else dates
    return line.strip()


def split_school_dates(line: str) -> (str, str):
    if SPLIT_TOKEN in line:
        left, _, right = line.partition(SPLIT_TOKEN)
        return left.strip(), right.strip()
    if '|' in line:
        _, _, tail = line.partition('|')
        remainder = tail.strip()
        parts = [part.strip() for part in re.split(r"\s{2,}", remainder) if part.strip()]
        if len(parts) >= 2:
            return parts[0], parts[-1]
        return remainder, ''
    parts = [part.strip() for part in re.split(r"\s{2,}", line) if part.strip()]
    if len(parts) >= 2:
        return parts[0], parts[-1]
    return line.strip(), ''


def parse_single_line_education(text: str) -> Optional[Dict[str, str]]:
    if '|' not in text:
        return None
    degree, _, remainder = text.partition('|')
    remainder = remainder.strip()
    if not remainder:
        return {
            'degree': degree.strip(),
            'school': '',
            'dates': '',
        }
    school = remainder
    dates = ''
    if SPLIT_TOKEN in remainder:
        school, _, dates = remainder.partition(SPLIT_TOKEN)
    else:
        parts = [part.strip() for part in re.split(r"\s{2,}", remainder) if part.strip()]
        if len(parts) >= 2:
            school = parts[0]
            dates = parts[-1]
    return {
        'degree': degree.strip(),
        'school': school.strip(),
        'dates': dates.strip(),
    }


def parse_resume(doc_path: Path) -> Dict[str, Any]:
    doc = Document(doc_path)
    section = None
    summary_lines: List[str] = []
    skill_lines: List[str] = []
    license_lines: List[str] = []
    education_entries: List[Dict[str, str]] = []
    education_buffer: Dict[str, str] = {}
    experiences: List[Dict[str, Any]] = []
    current_exp: Optional[Dict[str, Any]] = None
    expect_title = False

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        key = text.lower().rstrip(':')
        if key in SECTION_MAP:
            section = SECTION_MAP[key]
            if section != 'experience':
                current_exp = None
                expect_title = False
            continue

        if section == 'summary':
            summary_lines.append(text)
        elif section == 'skills':
            skill_lines.append(text)
        elif section == 'education':
            parsed_line = parse_single_line_education(text)
            if parsed_line:
                education_entries.append(parsed_line)
                education_buffer = {}
            elif not education_buffer:
                education_buffer = {'degree': text}
            else:
                school, dates = split_school_dates(text)
                education_buffer['school'] = school
                education_buffer['dates'] = dates
                education_entries.append(education_buffer)
                education_buffer = {}
        elif section == 'licenses':
            license_lines.append(text)
        elif section == 'experience':
            style_name = para.style.name if para.style else ''
            is_bullet = 'List' in style_name
            if expect_title and not is_bullet:
                if current_exp:
                    current_exp['title'] = text
                expect_title = False
                continue
            if not is_bullet and ' | ' in text:
                if current_exp:
                    experiences.append(current_exp)
                company, _, dates = text.partition('|')
                current_exp = {
                    'company': company.strip(),
                    'dates': dates.strip(),
                    'title': '',
                    'bullets': [],
                }
                expect_title = True
            elif is_bullet and current_exp:
                current_exp.setdefault('bullets', []).append(clean_sentence(text))

    if education_buffer and {'degree', 'school', 'dates'} <= education_buffer.keys():
        education_entries.append(education_buffer)
    if current_exp:
        experiences.append(current_exp)

    summary_value = ' '.join(summary_lines).strip() or fallback_summary('', [])
    skills_value = skill_lines or list(TEMPLATE_SKILL_LINES)

    return {
        'summary': summary_value,
        'skills': skills_value,
        'education': education_entries or list(EDUCATION_DEGREES),
        'licenses': license_lines or list(LICENSE_LINES),
        'experience': experiences or ensure_experience_defaults([]),
    }


def format_form_state(content: Dict[str, Any]) -> Dict[str, Any]:
    education_lines = [
        f"{entry['degree']} {SPLIT_TOKEN} {entry['school']} {SPLIT_TOKEN} {entry['dates']}"
        for entry in content.get('education', [])
    ]
    experiences = []
    for entry in content.get('experience', []):
        experiences.append({
            'company': entry.get('company', ''),
            'dates': entry.get('dates', ''),
            'title': entry.get('title', ''),
            'bullets_text': '\n'.join(entry.get('bullets', [])),
        })
    return {
        'summary': content.get('summary') or fallback_summary('', content.get('stacks', [])),
        'skills_text': '\n'.join(content.get('skills', [])),
        'education_text': '\n'.join(education_lines),
        'licenses_text': '\n'.join(content.get('licenses', [])),
        'experiences': experiences,
    }


def parse_education_field(raw_text: str) -> List[Dict[str, str]]:
    entries: List[Dict[str, str]] = []
    for line in raw_text.splitlines():
        if not line.strip():
            continue
        if SPLIT_TOKEN in line:
            degree, _, remainder = line.partition(SPLIT_TOKEN)
            school, _, dates = remainder.partition(SPLIT_TOKEN)
            degree = degree.strip()
            school = school.strip()
            dates = dates.strip()
        else:
            parts = [part.strip() for part in re.split(r"\s{2,}", line) if part.strip()]
            if len(parts) >= 3:
                degree, school, dates = parts[0], parts[1], parts[-1]
            else:
                continue
        if degree and school and dates:
            entries.append({'degree': degree, 'school': school, 'dates': dates})
    return entries


def parse_experience_fields(form: Dict[str, Any]) -> List[Dict[str, Any]]:
    experiences: List[Dict[str, Any]] = []
    count = int(form.get('experience_count', 0))
    for idx in range(count):
        company = form.get(f'experience-{idx}-company', '').strip()
        if not company:
            continue
        dates = form.get(f'experience-{idx}-dates', '').strip()
        title = form.get(f'experience-{idx}-title', '').strip()
        bullets_raw = form.get(f'experience-{idx}-bullets', '')
        bullets = [clean_sentence(line) for line in bullets_raw.splitlines() if line.strip()]
        experiences.append({
            'company': company,
            'dates': dates,
            'title': title,
            'bullets': bullets,
        })
    return experiences


def build_content_from_form(form: Dict[str, Any], stacks: Optional[List[str]] = None) -> Dict[str, Any]:
    summary = form.get('summary', '').strip() or fallback_summary('', [])
    skills = [line.strip() for line in form.get('skills', '').splitlines() if line.strip()]
    education = parse_education_field(form.get('education', ''))
    licenses = [line.strip() for line in form.get('licenses', '').splitlines() if line.strip()]
    experiences = parse_experience_fields(form)
    if not licenses:
        licenses = list(LICENSE_LINES)
    if not experiences:
        experiences = ensure_experience_defaults([])
    return {
        'summary': summary,
        'skills': normalize_skills(skills, stacks, skills or TEMPLATE_SKILL_LINES),
        'education': normalize_education(education),
        'licenses': licenses,
        'experience': experiences,
    }


def relative_doc_path(doc_path: Path) -> str:
    return str(doc_path.relative_to(BASE_DIR))


def build_generation_context(person: str, job_desc: str):
    stack_sentence, stacks = extract_stacks(job_desc, person)
    stack_title = strip_stack_prefix(stack_sentence)
    person_dir = RESUME_ROOT / person
    person_dir.mkdir(parents=True, exist_ok=True)

    profile = ensure_profile(person)
    header_meta = resolve_person_header(person, profile)

    matched_title = match_resume_title(person, stacks)
    folder = None
    reused_existing = False
    if matched_title:
        candidate = person_dir / safe_folder_name(matched_title)
        if candidate.exists():
            folder = candidate
            reused_existing = True

    raw_title = stack_title or 'custom'
    if folder is None:
        folder = person_dir / safe_folder_name(raw_title)
        if not folder.exists():
            folder.mkdir(parents=True, exist_ok=True)
            append_resume_title(person, raw_title)
        else:
            reused_existing = True
    else:
        folder.mkdir(parents=True, exist_ok=True)

    best_folder = folder if reused_existing else find_best_folder(person, stacks)
    preferred_name = person_doc_filename(person)
    template_doc = person_template_doc(person)
    base_doc = template_doc if template_doc and Path(template_doc).exists() else None
    if not base_doc:
        base_doc = locate_docx(best_folder, preferred_name) if best_folder else None
    if not base_doc and folder.exists():
        base_doc = locate_docx(folder, preferred_name)
    if (not base_doc or not base_doc.exists()) and template_doc and Path(template_doc).exists():
        base_doc = template_doc
    if (not base_doc or not base_doc.exists()) and BASE_TEMPLATE.exists():
        base_doc = BASE_TEMPLATE

    generated_content = summarize_job(job_desc, stacks)
    if base_doc and Path(base_doc).exists():
        base_content = parse_resume(base_doc)
    elif profile:
        base_content = profile_to_content(profile)
    else:
        base_content = generated_content
    merged_content = merge_resume_content(base_content, generated_content, stacks, stack_sentence, job_desc, profile)

    doc_path = folder / person_doc_filename(person)
    build_resume(doc_path, merged_content, header_meta)
    generated = True

    if not doc_path.exists():
        return None

    content = parse_resume(doc_path)
    content['stacks'] = stacks
    form_state = format_form_state(content)

    return {
        'person': person,
        'stacks': stacks,
        'stack_sentence': stack_sentence,
        'folder': folder.name if folder else None,
        'doc_path': relative_doc_path(doc_path),
        'content': content,
        'form_state': form_state,
        'generated': generated,
        'job_description': job_desc,
        'experience_count': len(form_state['experiences']),
    }


@app.route('/login', methods=['GET', 'POST'])
def login():
    """Login page - simple username-based login"""
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        if not username:
            flash('Username is required.', 'error')
            return render_template('login.html')
        
        # Debug: Print mapping for troubleshooting
        print(f"DEBUG: Login attempt for username: '{username}'")
        print(f"DEBUG: USER_PROFILE_MAPPING keys: {list(USER_PROFILE_MAPPING.keys())}")
        
        # Check if username exists in mapping
        allowed_profiles = get_user_profiles(username)
        print(f"DEBUG: Allowed profiles for '{username}': {allowed_profiles}")
        
        if not allowed_profiles:
            flash(f'Invalid username: {username}. Available usernames: {", ".join(USER_PROFILE_MAPPING.keys())}', 'error')
            return render_template('login.html')
        
        # Set session
        session['username'] = username
        flash(f'Welcome, {username}!', 'success')
        return redirect(url_for('index'))
    
    # If already logged in, redirect to index
    if 'username' in session:
        return redirect(url_for('index'))
    
    return render_template('login.html')


@app.route('/debug/mapping')
def debug_mapping():
    """Debug route to check user mapping (remove in production)"""
    username = session.get('username')
    profiles_data = load_profiles()
    return {
        'USER_PROFILE_MAPPING': USER_PROFILE_MAPPING,
        'Available usernames': list(USER_PROFILE_MAPPING.keys()),
        'Current username': username,
        'Current user profiles': get_user_profiles(username) if username else [],
        'Available profiles (all)': list_people(),
        'Available profiles (for current user)': list_people(username) if username else [],
        'Profiles in profiles.json': list(profiles_data.keys()),
        'Profile folders exist': [p for p in list_people() if (RESUME_ROOT / p).exists()],
    }


@app.route('/logout')
def logout():
    """Logout and clear session"""
    username = session.get('username', 'User')
    session.clear()
    flash(f'Goodbye, {username}! You have been logged out.', 'success')
    return redirect(url_for('login'))


@app.route('/', methods=['GET', 'POST'])
@login_required
def index():
    username = session.get('username')
    user_profiles = list_people(username)
    
    # Get default person (first in user's allowed list, or fallback)
    default_person = user_profiles[0] if user_profiles else DEFAULT_PERSON
    
    if request.method == 'POST':
        person = request.form.get('person') or default_person
        job_desc = request.form.get('job_description', '').strip()
        
        # Validate person is in user's allowed list
        if person not in user_profiles:
            flash('Invalid profile selection.', 'error')
            return render_template('index.html', people=user_profiles, default_name=default_person, username=username)
        
        if not job_desc:
            flash('Job description is required.', 'error')
            return render_template('index.html', people=user_profiles, default_name=default_person, username=username)
        
        context = build_generation_context(person, job_desc)
        if not context:
            flash('Unable to generate resume.', 'error')
            return render_template('index.html', people=user_profiles, default_name=default_person, username=username)
        return render_result_template(**context)
    
    return render_template('index.html', people=user_profiles, default_name=default_person, username=username)


def render_result_template(**context):
    return render_template('result.html', **context)


@app.route('/generate', methods=['POST'])
@login_required
def generate():
    username = session.get('username')
    user_profiles = list_people(username)
    default_person = user_profiles[0] if user_profiles else DEFAULT_PERSON
    
    person = request.form.get('person') or default_person
    
    # Validate person is in user's allowed list
    if person not in user_profiles:
        flash('Invalid profile selection.', 'error')
        return redirect(url_for('index'))
    
    job_desc = request.form.get('job_description', '').strip()
    if not job_desc:
        flash('Job description is required.', 'error')
        return redirect(url_for('index'))
    context = build_generation_context(person, job_desc)
    if not context:
        flash('Unable to generate resume.', 'error')
        return redirect(url_for('index'))
    return render_result_template(**context)


@app.route('/save', methods=['POST'])
@login_required
def save():
    username = session.get('username')
    user_profiles = list_people(username)
    
    doc_rel_path = request.form.get('doc_path')
    person = request.form.get('person') or (user_profiles[0] if user_profiles else DEFAULT_PERSON)
    
    # Validate person is in user's allowed list
    if person not in user_profiles:
        flash('Invalid profile selection.', 'error')
        return redirect(url_for('index'))
    
    if not doc_rel_path:
        flash('Missing document path.', 'error')
        return redirect(url_for('index'))
    doc_path = (BASE_DIR / doc_rel_path).resolve()
    if not doc_path.exists() or RESUME_ROOT not in doc_path.parents:
        flash('Invalid document path.', 'error')
        return redirect(url_for('index'))

    stacks_value = [s.strip() for s in (request.form.get('stacks') or '').split(',') if s.strip()]
    stack_sentence = request.form.get('stack_sentence', '')
    profile = ensure_profile(person)
    content = build_content_from_form(request.form, stacks_value)
    content['stacks'] = stacks_value
    header_meta = resolve_person_header(person, profile)
    build_resume(doc_path, content, header_meta)

    flash('Resume saved successfully.', 'success')

    updated_content = parse_resume(doc_path)
    if stacks_value:
        updated_content['stacks'] = stacks_value
    form_state = format_form_state(updated_content)

    return render_result_template(
        person=person,
        stacks=stacks_value,
        stack_sentence=stack_sentence,
        folder=request.form.get('folder'),
        doc_path=relative_doc_path(doc_path),
        content=updated_content,
        form_state=form_state,
        generated=request.form.get('generated') == 'true',
        job_description=request.form.get('job_description', ''),
        experience_count=len(form_state['experiences']),
    )


@app.route('/download')
@login_required
def download():
    doc_rel_path = request.args.get('path')
    if not doc_rel_path:
        flash('Missing download path.', 'error')
        return redirect(url_for('index'))
    doc_path = (BASE_DIR / doc_rel_path).resolve()
    if not doc_path.exists() or RESUME_ROOT not in doc_path.parents:
        flash('File not found.', 'error')
        return redirect(url_for('index'))
    return send_file(str(doc_path), as_attachment=True)


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.getenv('PORT', 8007)))
