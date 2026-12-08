#!/usr/bin/env python3
"""
LinkedIn post -> recruiter email bot (runs locally, no AI tokens needed).

What it does each run:
  1. Opens its own Chrome window. You log in to LinkedIn and Gmail there once; the sessions are saved.
  2. Searches LinkedIn POSTS for each role that has a resume in resumes/.
  3. Keeps real hiring posts that show a recruiter email and fit your experience and location.
  4. Picks the matching resume and writes a cover letter from the post. The letter only names
     skills found in BOTH the post and that resume, so it never claims something you don't have.
  5. Sends the email through Gmail in that window, with the resume attached.
  6. Records everything in the Excel tracker.

Usage:
  python linkedin_email_apply.py --dry-run   finds posts and writes drafts to the tracker, sends nothing
  python linkedin_email_apply.py             finds posts and sends emails

It never solves CAPTCHAs or security checks. It waits for you, or stops.
"""
import argparse, datetime, hashlib, json, os, random, re, subprocess, sys, threading, time, urllib.parse, urllib.request
from pathlib import Path

from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]  # repo root: shared .env and venv
load_dotenv(ROOT / ".env")


def E(name, default=""):
    return os.getenv("LI_" + name, default).strip() or default


TRACKER = Path(E("TRACKER_PATH", str(HERE / "LinkedIn_Job_Applications.xlsx")))
LEDGER = Path(E("LEDGER_PATH", str(HERE / "linkedin_sent_log.jsonl")))
RESUME_DIR = Path(E("RESUME_DIR", str(HERE / "resumes")))
TEMPLATE = Path(E("COVER_LETTER_FILE", str(HERE / "linkedin_cover_letter.txt")))
PROFILE_DIR = Path(E("USER_DATA_DIR", str(HERE / "linkedin_profile")))
CHROME = E("CHROME_PATH", r"C:\Program Files\Google\Chrome\Application\chrome.exe")
CDP_PORT = int(E("CDP_PORT", "9241"))

NAME = E("FULL_NAME")
PHONE = E("PHONE")
PROFILE_URL = E("PROFILE_URL")
NOTICE = E("NOTICE_PERIOD")
EXPERIENCE = int(os.getenv("EXPERIENCE_YEARS", "5"))
# Used to fill subject templates such as "Role – Candidate Name – Preferred Location"
PREFERRED_LOCATION = E("PREFERRED_LOCATION", "Pune")
CURRENT_LOCATION = E("CURRENT_LOCATION", PREFERRED_LOCATION)
CURRENT_CTC = E("CURRENT_CTC")
EXPECTED_CTC = E("EXPECTED_CTC")

SENDER_EMAIL = ""   # read from your logged-in Gmail

MAX_PER_RUN = int(E("MAX_EMAILS_PER_RUN", "10"))
MAX_PER_DAY = int(E("MAX_EMAILS_PER_DAY", "25"))
RECONTACT_DAYS = int(E("RECONTACT_DAYS", "30"))
MIN_SKILLS = int(E("MIN_SKILL_MATCH", "2"))
SEND_GAP_MIN = int(E("SEND_GAP_MIN_SECONDS", "45"))
SEND_GAP_MAX = int(E("SEND_GAP_MAX_SECONDS", "120"))
DATE_POSTED = E("DATE_POSTED", "past-24h")   # past-24h, past-week or past-month
SCROLLS = int(E("SCROLLS_PER_SEARCH", "4"))
LOGIN_WAIT = int(E("LOGIN_WAIT_SECONDS", "600"))
CAPTCHA_WAIT = int(os.getenv("CAPTCHA_WAIT_SECONDS", "180"))
MAX_RUN_MINUTES = int(E("MAX_RUN_MINUTES", "45"))
LOCATIONS = [x.strip().lower() for x in E(
    "LOCATIONS", "pune,remote,work from home,wfh,pan india,anywhere in india").split(",") if x.strip()]

# Checked in this order, so the most specific role wins a tie.
# "files" lists extra resume names (glob patterns) tried after <role>.pdf.
ROLES = {
    "forex_developer": {
        "label": "Forex MT5 Developer", "fallback": [], "files": ["*forex*.pdf", "*mt5*.pdf"],
        "pattern": r"\bforex\b|\bfx (?:broker|crm|industry|tech)|\bmt[45]\b|meta ?trader|manager api|"
                   r"broker(?:age)? (?:crm|tech|platform)|trading platform|\bib (?:commission|module|portal)|"
                   r"introducing broker|copy ?trad|trade ?copier|\bpamm\b|\bmam\b|liquidity bridge|"
                   r"payment gateway integration|\bpsp\b",
        # LinkedIn needs every word to appear in the post, so niche searches stay short (2-3 words).
        # The bot itself checks for an email and a hiring post, so those words are not needed here.
        "date": E("FOREX_DATE_POSTED", "past-week"),   # forex posts are rare: look back a week
        "queries": ["MT5 developer", "MT5 hiring", "MT5 manager API", "MetaTrader developer",
                    "forex developer hiring", "forex CRM developer", "forex python developer",
                    "forex backend developer", "forex broker hiring developer", "forex CRM hiring",
                    "copy trading developer", "trading platform developer hiring"],
    },
    "llm_engineer": {
        "label": "LLM / GenAI Engineer", "fallback": [],
        "pattern": r"\bllms?\b|gen ?ai|generative ai|\brag\b|langchain|agentic|ai agent|prompt engineer|\bai engineer",
        "queries": ["hiring LLM engineer send resume email", "hiring generative AI engineer share CV email"],
    },
    "ml_engineer": {
        "label": "Machine Learning Engineer", "fallback": ["llm_engineer"],
        "pattern": r"machine learning|\bml engineer|mlops|data scientist|computer vision",
        "queries": ["hiring machine learning engineer send resume email"],
    },
    "backend_developer": {
        "label": "Backend Developer", "fallback": ["python_developer"],
        "pattern": r"back[- ]?end (?:developer|engineer)|fastapi|django",
        "queries": ["hiring python backend developer send resume email"],
    },
    "python_developer": {
        "label": "Python Developer", "fallback": [],
        "pattern": r"python (?:developer|engineer|programmer)|\bpython\b",
        "queries": ["hiring python developer send resume email", "python developer opening share CV email"],
    },
}

SKILLS = {
    "Python": r"\bpython\b", "SQL": r"\bsql\b", "PySpark": r"\bpyspark\b", "Apache Spark": r"\bspark\b",
    "Hadoop": r"\bhadoop\b", "Hive": r"\bhive\b", "Kafka": r"\bkafka\b", "Airflow": r"\bairflow\b", "dbt": r"\bdbt\b",
    "Databricks": r"\bdatabricks\b", "Snowflake": r"\bsnowflake\b", "BigQuery": r"\bbig ?query\b",
    "Redshift": r"\bredshift\b", "ETL": r"\betl\b|\belt\b", "Data Warehousing": r"data ?warehous",
    "Data Modeling": r"data model", "PostgreSQL": r"\bpostgres(?:ql)?\b", "MySQL": r"\bmysql\b",
    "MongoDB": r"\bmongo(?:db)?\b", "Redis": r"\bredis\b", "AWS": r"\baws\b", "Azure": r"\bazure\b",
    "GCP": r"\bgcp\b|google cloud", "Docker": r"\bdocker\b", "Kubernetes": r"\bkubernetes\b|\bk8s\b",
    "Terraform": r"\bterraform\b", "CI/CD": r"\bci ?/ ?cd\b", "Git": r"\bgit\b", "Linux": r"\blinux\b",
    "FastAPI": r"\bfastapi\b", "Django": r"\bdjango\b", "Flask": r"\bflask\b", "REST APIs": r"\brest(?:ful)?\b",
    "Microservices": r"micro-?services", "Celery": r"\bcelery\b", "Pandas": r"\bpandas\b", "NumPy": r"\bnumpy\b",
    "scikit-learn": r"scikit|\bsklearn\b", "TensorFlow": r"\btensorflow\b", "PyTorch": r"\bpytorch\b",
    "Machine Learning": r"machine learning", "Deep Learning": r"deep learning", "NLP": r"\bnlp\b",
    "Computer Vision": r"computer vision", "MLOps": r"\bmlops\b", "MLflow": r"\bmlflow\b", "LLMs": r"\bllms?\b",
    "Generative AI": r"gen ?ai|generative ai", "RAG": r"\brag\b", "LangChain": r"\blangchain\b",
    "LangGraph": r"\blanggraph\b", "LlamaIndex": r"\bllama ?index\b", "Hugging Face": r"hugging ?face",
    "Vector Databases": r"vector (?:db|database|store)|pinecone|chroma|weaviate|qdrant|faiss|milvus",
    "Prompt Engineering": r"prompt engineering", "AI Agents": r"ai agents?|agentic",
    # forex / brokerage tech (from the forex resume)
    "MT5 Manager API": r"manager api", "MetaTrader 5": r"\bmt5\b|meta ?trader ?5", "Forex": r"\bforex\b",
    "Forex CRM": r"(?:forex|fx|broker(?:age)?) crm", "IB Commission": r"\bib\b|introducing broker|rebate",
    "Copy Trading": r"copy ?trad|trade ?copier|\bpamm\b|\bmam\b", "Payment Gateways": r"payment gateway|\bpsp\b",
    "Crypto Payments": r"\busdt\b|binance pay|crypto (?:payment|deposit)", "KYC": r"\bkyc\b", "AML": r"\baml\b",
    "Webhooks": r"webhooks?", "SQLAlchemy": r"\bsqlalchemy\b", "JWT": r"\bjwt\b", "2FA": r"\b2fa\b|\btotp\b",
    "Trade Sync": r"deal (?:sync|history)|trade (?:sync|history)",
}
SKILL_RE = {k: re.compile(v, re.I) for k, v in SKILLS.items()}

HIRING = re.compile(r"\bhiring\b|job opening|\bopenings?\b|\bvacanc|immediate joiner|"
                    r"(?:share|send|email|drop|mail)\b.{0,30}\b(?:cv|resume|profile)", re.I | re.S)
SEEKER = re.compile(r"open to work|i am looking for|i'm looking for|seeking (?:new )?opportunit|"
                    r"looking for (?:a )?(?:new )?(?:job|opportunit)|i was laid off|my resume|please refer me", re.I)
SCAM = re.compile(r"registration fee|training fee|security deposit|processing fee|pay (?:a )?fee|"
                  r"job guarantee|guaranteed placement|placement assistance|enroll now|paid internship program|"
                  r"earn (?:rs|₹|\$)?\s*\d+.{0,12}(?:daily|per day)|telegram", re.I)
DATA_ENG = re.compile(r"data[\s_-]*eng|\betl\b|big[\s-]*data|data[\s-]*pipeline|engineer\s*[,/(:-]+\s*data\b", re.I)  # never apply to these roles
BAD_TITLE = re.compile(DATA_ENG.pattern + r"|\bjava\b|\.net|\bmern\b|\bios\b|\bqa\b|\btest(?:er|ing)?\b|power ?bi|\bsap\b|\breact\b|"
                       r"angular|golang|\bnode\b|front ?end|salesforce|android|\bphp\b|\bintern\b", re.I)
OTHER_CITIES = re.compile(r"bangalore|bengaluru|hyderabad|chennai|mumbai|gurgaon|gurugram|noida|delhi|kolkata|"
                          r"ahmedabad|kochi|indore|jaipur|coimbatore|trivandrum|chandigarh", re.I)
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")
FREE_MAIL = {"gmail", "yahoo", "outlook", "hotmail", "rediffmail", "live", "icloud", "proton", "protonmail", "zoho"}
BAD_MAIL = re.compile(r"^(?:no-?reply|do-?not-?reply|example|test|abuse|privacy|support|info@example)|"
                      r"@(?:example|test|domain|email|company)\.|\.(?:png|jpe?g|gif|svg|webp)$", re.I)

DEFAULT_TEMPLATE = """{greeting}

I saw your LinkedIn post about the {title} opening{at_company} and would like to apply. I have {years} years of experience and have attached my resume for your review.

{skills_paragraph}

{notice_line}I would welcome the chance to discuss how I can contribute to your team. Thank you for your time.

Regards,
{name}
{contact}
"""


def now_ist():
    return datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=5, minutes=30)


def stamp():
    return now_ist().strftime("%Y-%m-%d %H:%M IST")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def pause(a=1.0, b=2.5):
    time.sleep(random.uniform(a, b))


def clean_line(s, limit=120):
    """Post text is written by strangers: keep it on one line so it cannot add email headers."""
    return re.sub(r"\s+", " ", re.sub(r"[\x00-\x1f\x7f\u2028\u2029]", " ", s or "")).strip()[:limit]


def safe_cell(v):
    """Stop text from a post being run as an Excel formula."""
    if isinstance(v, str):
        v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v)[:32000]
        if v[:1] in ("=", "+", "-", "@", "\t", "\r"):
            return "'" + v
    return v


# ----------------------------------------------------------------------------- reading a post
def find_emails(text):
    t = re.sub(r"\s*(?:\[at\]|\(at\)|\{at\})\s*", "@", text or "", flags=re.I)
    t = re.sub(r"\s*(?:\[dot\]|\(dot\)|\{dot\})\s*", ".", t, flags=re.I)
    out = []
    for m in EMAIL_RE.finditer(t):
        e = m.group(0).strip(".-_").lower()
        if not BAD_MAIL.search(e) and e not in out:
            out.append((e, m.start()))
            out = list({x[0]: x for x in out}.values())
    if not out:
        return []
    cues = [c.start() for c in re.finditer(r"resume|\bcv\b|apply|share|send|mail", t, re.I)]
    out.sort(key=lambda x: min((abs(x[1] - c) for c in cues), default=0))
    return [x[0] for x in out]


def extract_title(text):
    any_role = re.compile("|".join(r["pattern"] for r in ROLES.values()), re.I)
    patterns = (r"(?:job title|position|role|designation|opening)\s*[:\-–]\s*([^\n|•]{3,80})",
                r"hiring\s*(?:for\s*)?(?:an?\s+)?(?:the\s+)?[:\-–]?\s*([^\n|•!.,]{3,80})")
    for pat in patterns:
        for m in re.finditer(pat, text or "", re.I):
            t = re.sub(r"#|[^\w\s/&+().\-]", " ", m.group(1))
            t = re.split(r"\s+(?:with|in|at|for|who|location|exp|experience|to join)\b|\s[-–|]\s|\(|(?<!Sr)(?<!Jr)\.\s",
                         t, flags=re.I)[0]
            t = clean_line(t, 60).strip(" -:.")
            if 3 <= len(t) <= 60 and (any_role.search(t) or BAD_TITLE.search(t)):
                return t
    return ""


FOREX_SIGNAL = re.compile(r"\bforex\b|\bmt[45]\b|meta ?trader|manager api", re.I)


def classify(title, text):
    # A post that mentions forex or MT5 gets the forex resume, even if its title says "Python Developer".
    if FOREX_SIGNAL.search(f"{title}\n{text or ''}"):
        return "forex_developer"
    if title:
        for key, r in ROLES.items():
            if re.search(r["pattern"], title, re.I):
                return key
    best, score = None, 0
    for key, r in ROLES.items():
        n = len(re.findall(r["pattern"], text or "", re.I))
        if n > score:
            best, score = key, n
    return best if score >= 2 else None


def experience_fit(text):
    t = text or ""
    ranges = [(int(a), int(b)) for a, b in re.findall(r"(\d{1,2})\s*(?:-|–|to)\s*(\d{1,2})\s*\+?\s*(?:years?|yrs?)", t, re.I)]
    ranges += [(int(a), 99) for a in re.findall(r"(\d{1,2})\s*\+\s*(?:years?|yrs?)", t, re.I)]
    ranges += [(int(a), 99) for a in re.findall(r"(?:minimum|min\.?|at least)\s*(?:of\s*)?(\d{1,2})\s*(?:years?|yrs?)", t, re.I)]
    if ranges:
        return any(a <= EXPERIENCE <= b for a, b in ranges), ", ".join(f"{a}-{b}" if b != 99 else f"{a}+" for a, b in ranges[:3])
    if re.search(r"\bfreshers?\b", t, re.I) and EXPERIENCE > 1:
        return False, "fresher"
    return True, "not stated"


def location_fit(text):
    low = (text or "").lower()
    hits = [x for x in LOCATIONS if x in low]
    if hits:
        return True, ", ".join(hits[:3])
    other = OTHER_CITIES.search(low)
    if other:
        return False, other.group(0).title()
    return True, "not stated"


def company_from(email, text, headline):
    domain = email.split("@")[-1].split(".")[0]
    if domain not in FREE_MAIL:
        return domain.replace("-", " ").title() if len(domain) > 3 else domain.upper()
    m = re.search(r"\b([A-Z][\w&.]+(?: [A-Z][\w&.]+){0,2}) is hiring", text or "")
    if m and m.group(1).lower() not in ("we", "our team", "team"):
        return clean_line(m.group(1), 40)
    m = re.search(r"\b(?:at|@)\s+([A-Z][\w&.]+(?: [A-Z][\w&.]+){0,2})", headline or "")
    return clean_line(m.group(1), 40) if m else ""


def post_subject(text):
    m = re.search(r"subject(?: line)?\s*[:\-–]\s*[\"“']?([^\n\"”']{5,100})", text or "", re.I)
    return clean_line(m.group(1), 100) if m else ""


def subject_values(title, skills):
    """What each placeholder in a recruiter's subject template stands for. Empty = unknown."""
    loc = PREFERRED_LOCATION
    exp = f"{EXPERIENCE} Years"
    return {
        "name": NAME, "candidate name": NAME, "your name": NAME, "full name": NAME, "candidate": NAME,
        "candidate full name": NAME, "applicant name": NAME, "my name": NAME,
        "location": loc, "preferred location": loc, "current location": CURRENT_LOCATION or loc,
        "job location": loc, "preferred job location": loc, "your location": loc, "city": loc,
        "experience": exp, "total experience": exp, "years of experience": exp, "yoe": exp, "exp": exp,
        "relevant experience": exp, "total exp": exp, "no of years": exp, "years": exp,
        "notice period": NOTICE, "notice": NOTICE, "np": NOTICE,
        "current ctc": CURRENT_CTC, "ctc": CURRENT_CTC, "expected ctc": EXPECTED_CTC, "ectc": EXPECTED_CTC,
        "role": title, "position": title, "job title": title, "role name": title, "position name": title,
        "designation": title, "role applied for": title, "position applied for": title,
        "skill": join_words(skills[:3]) if skills else "", "skills": join_words(skills[:3]) if skills else "",
        "primary skill": skills[0] if skills else "", "key skills": join_words(skills[:3]) if skills else "",
        "contact number": PHONE, "phone": PHONE, "mobile": PHONE, "mobile number": PHONE, "phone number": PHONE,
    }


def fill_subject(subject, title, skills):
    """Replace template words like 'Candidate Name' or '[Preferred Location]' in a subject copied from a post.
    Returns "" when a placeholder needs a value we don't have, so the caller uses the default subject."""
    values = subject_values(title, skills)
    key = lambda s: re.sub(r"[^a-z ]", "", s.lower().replace("&", " ")).strip()
    missing = False

    def fill(m):
        nonlocal missing
        k = key(m.group(1))
        if k in values:
            if not values[k]:
                missing = True
            return values[k]
        if not m.group(0).startswith("("):  # "(Remote)" is real text; "[Current Company]" is a placeholder
            missing = True
        return m.group(0)

    # 1. Bracketed placeholders anywhere: [Name], <Location>, {Experience}, (Notice Period)
    out = re.sub(r"[\[<{(]\s*([^\]>})]{1,40}?)\s*[\]>})]", fill, subject)
    # 2. Bare placeholders that make up a whole segment: "AI Engineer – BNY – Candidate Name – Preferred Location"
    parts = re.split(r"(\s+[-–—|/:]\s+|\s*[|–—,_]\s*)", out)
    for i in range(0, len(parts), 2):
        k = key(parts[i])
        if k in values and parts[i].strip():
            if not values[k]:
                missing = True
            lead = parts[i][:len(parts[i]) - len(parts[i].lstrip())]
            trail = parts[i][len(parts[i].rstrip()):]
            parts[i] = lead + values[k] + trail
    out = "".join(parts)
    # 3. Placeholder phrases inside a longer segment: "Application - Your Name 5 yrs"
    for phrase in ("candidate name", "your name", "full name", "preferred location", "current location",
                   "notice period", "total experience", "years of experience"):
        if re.search(rf"\b{phrase}\b", out, re.I):
            if not values[phrase]:
                missing = True
            out = re.sub(rf"\b{phrase}\b", lambda _m: values[phrase], out, flags=re.I)
    return "" if missing else clean_line(out, 120)


def matched_skills(jd, resume_text):
    found = []
    for name, rx in SKILL_RE.items():
        m = rx.search(jd or "")
        if m and rx.search(resume_text or ""):
            found.append((m.start(), name))
    return [n for _, n in sorted(found)][:6]


def join_words(items):
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]


def greeting_for(author, email):
    first = re.sub(r"[^a-z]", "", (author or "").split(" ")[0].lower())
    if len(first) >= 3 and first in email.split("@")[0].lower():
        return f"Hi {first.title()},"
    return "Dear Hiring Team,"


def render_letter(template, values):
    letter = re.sub(r"\{(\w+)\}", lambda m: str(values.get(m.group(1), m.group(0))), template)
    return re.sub(r"\n{3,}", "\n\n", letter).strip() + "\n"


def build_letter(template, post, email, title, company, skills):
    contact = " | ".join(x for x in (PHONE, SENDER_EMAIL, PROFILE_URL) if x)
    return render_letter(template, {
        "greeting": greeting_for(post.get("author"), email), "title": title,
        "company": company or "your organization", "at_company": f" at {company}" if company else "",
        "years": EXPERIENCE, "skills": join_words(skills),
        "skills_paragraph": f"Your post mentions {join_words(skills)}, and my attached resume shows my work with these.",
        "notice_line": f"My notice period is {NOTICE}.\n\n" if NOTICE else "",
        "name": NAME, "contact": contact,
    })


def post_key(post):
    if post.get("urn"):
        return post["urn"]
    return "txt:" + hashlib.sha1(re.sub(r"\W+", "", (post.get("text") or "").lower())[:600].encode()).hexdigest()[:20]


def evaluate(post, resumes, template):
    """Decide what to do with one post. Sends nothing. Status is ready, review or skip."""
    text = post.get("text") or ""
    d = {"key": post_key(post), "post": post, "status": "skip", "reason": "", "email": "", "role": "", "title": "",
         "company": "", "exp": "", "loc": "", "resume": None, "skills": [], "subject": "", "letter": ""}
    emails = find_emails(text)
    if not emails:
        d["reason"] = "no email"; return d
    d["email"] = emails[0]
    if SEEKER.search(text):
        d["reason"] = "job seeker post"; return d
    if SCAM.search(text):
        d["reason"] = "looks like a paid course or scam"; return d
    if not HIRING.search(text):
        d["reason"] = "not a hiring post"; return d
    title = extract_title(text)
    if title and BAD_TITLE.search(title):
        d["title"] = title; d["reason"] = "different tech stack"; return d
    if not title and re.search(r"data[\s_-]*engineer", text, re.I):
        d["reason"] = "data engineer role"; return d
    role = classify(title, text)
    if not role:
        d["reason"] = "role not relevant"; return d
    d["role"] = role
    d["title"] = title or ROLES[role]["label"]
    ok, d["exp"] = experience_fit(text)
    if not ok:
        d["reason"] = f"experience {d['exp']} excludes {EXPERIENCE} yrs"; return d
    ok, d["loc"] = location_fit(text)
    if not ok:
        d["reason"] = f"location {d['loc']}"; return d
    d["company"] = company_from(d["email"], text, post.get("headline"))
    resume = next((resumes[k] for k in [role] + ROLES[role]["fallback"] if k in resumes), None)
    if not resume:
        d["status"] = "review"; d["reason"] = f"add resumes/{role}.pdf"; return d
    d["resume"] = resume
    d["skills"] = matched_skills(text, resume["text"])
    if len(d["skills"]) < MIN_SKILLS:
        d["status"] = "review"; d["reason"] = f"only {len(d['skills'])} skill(s) match this resume"; return d
    who = f" - {NAME}" if NAME else ""
    d["subject"] = (fill_subject(post_subject(text), d["title"], d["skills"])
                    or clean_line(f"Application for {d['title']}{who} - {PREFERRED_LOCATION} ({EXPERIENCE} yrs experience)"))
    d["letter"] = build_letter(template, post, d["email"], d["title"], d["company"], d["skills"])
    d["status"] = "ready"
    return d


# ----------------------------------------------------------------------------- resumes and email
def load_resumes():
    found = {}
    RESUME_DIR.mkdir(parents=True, exist_ok=True)
    for key in ROLES:
        path = RESUME_DIR / f"{key}.pdf"
        if not path.exists():
            extra = [p for pat in ROLES[key].get("files", []) for p in sorted(RESUME_DIR.glob(pat))]
            if not extra:
                continue
            path = extra[0]
        try:
            text = "\n".join(p.extract_text() or "" for p in PdfReader(str(path)).pages)
        except Exception as e:
            log(f"!! Could not read {path.name}: {e}"); continue
        if len(text.strip()) < 100:
            log(f"!! {path.name} has no readable text (scanned image?). Export it as a text PDF."); continue
        found[key] = {"key": key, "path": path, "text": text}
    return found


def attachment_name(d):
    label = re.sub(r"\W+", "_", ROLES[d["resume"]["key"]]["label"]).strip("_")
    return f"{re.sub(r'[^A-Za-z0-9]+', '_', NAME).strip('_')}_{label}_Resume.pdf"


class NotSent(Exception):
    """Send was never clicked, so it is safe to try again on a later run."""


class UnclearSend(Exception):
    """Send was clicked but Gmail did not confirm it. Never retried, to avoid a duplicate."""


class MailStop(Exception):
    """Gmail is logged out or the window was closed."""


GMAIL_HOME = "https://mail.google.com/mail/u/0/#inbox"
SEND_BTN = ('div[role="button"][data-tooltip^="Send"]:visible, div[role="button"][aria-label^="Send"]:visible, '
            'div[role="button"].T-I.aoO:visible')
BODY_BOX = 'div[role="textbox"][contenteditable="true"]:visible'


def squash(s):
    return re.sub(r"\s+", " ", s or "").strip().lower()


class GmailMailer:
    """Sends through the Gmail website in the logged-in Chrome window."""

    def __init__(self, page):
        self.page = page
        page.on("dialog", lambda dlg: dlg.accept())

    def logged_in(self):
        return "mail.google.com/mail" in self.page.url

    def login(self):
        global SENDER_EMAIL
        self.page.goto(GMAIL_HOME, wait_until="domcontentloaded", timeout=60000)
        pause(3, 5)
        if not self.logged_in() and not wait_for_user(self.page, "Please log in to Gmail.", self.logged_in, LOGIN_WAIT):
            return False
        for _ in range(20):
            found = EMAIL_RE.search(self.page.title())
            if not found:
                label = self.page.locator('a[aria-label*="@"]').first
                found = EMAIL_RE.search(label.get_attribute("aria-label") or "") if label.count() else None
            if found:
                SENDER_EMAIL = found.group(0).lower()
                break
            time.sleep(1)
        log(f"Gmail ready ({SENDER_EMAIL or 'account name not detected'}).")
        return True

    def _prepare(self, d):
        p = self.page
        query = urllib.parse.urlencode({"view": "cm", "fs": "1", "tf": "1", "to": d["email"], "su": d["subject"],
                                        "body": d["letter"]}, quote_via=urllib.parse.quote)
        p.goto("https://mail.google.com/mail/u/0/?" + query, wait_until="domcontentloaded", timeout=60000)
        if not self.logged_in():
            raise MailStop("Gmail is logged out")
        p.locator(SEND_BTN).first.wait_for(state="visible", timeout=45000)
        pause(1, 2)
        name = attachment_name(d)
        p.locator('input[type="file"][name="Filedata"], input[type="file"]').first.set_input_files(
            {"name": name, "mimeType": "application/pdf", "buffer": d["resume"]["path"].read_bytes()})
        end = time.time() + 90
        while time.time() < end:
            shown = name.lower() in p.locator("body").inner_text().lower()
            if shown and p.locator('[role="progressbar"]:visible').count() == 0:
                break
            time.sleep(0.7)
        else:
            raise NotSent("resume did not finish uploading")
        pause(1, 1.5)
        if d["email"] not in p.content().lower():
            raise NotSent("recipient missing in Gmail compose")
        if squash(p.locator('input[name="subjectbox"]').first.input_value()) != squash(d["subject"]):
            raise NotSent("subject differs in Gmail compose")
        if squash(d["letter"])[:200] not in squash(p.locator(BODY_BOX).first.inner_text()):
            raise NotSent("cover letter differs in Gmail compose")

    def send(self, d):
        p = self.page
        try:
            self._prepare(d)
            p.locator(SEND_BTN).first.click(timeout=10000)
        except (NotSent, MailStop):
            raise
        except Exception as e:
            if p.is_closed():
                raise MailStop("browser window closed")
            raise NotSent(str(e).splitlines()[0][:150])
        end = time.time() + 30
        while time.time() < end:
            try:
                if p.get_by_text(re.compile(r"Message sent", re.I)).count() or p.locator(SEND_BTN).count() == 0:
                    return
            except Exception:
                if p.is_closed():
                    raise UnclearSend("window closed right after Send")
            time.sleep(0.5)
        raise UnclearSend("Gmail did not confirm the send")


class Ledger:
    """Append-only send log. It works even if Excel has the tracker locked, so nobody is emailed twice."""

    def __init__(self, path):
        self.path = path
        self.state = {}
        if path.exists():
            for line in path.read_text(encoding="utf-8").splitlines():
                try:
                    r = json.loads(line)
                    self.state[(r["email"], r["post"])] = r
                except (ValueError, KeyError):
                    continue

    def mark(self, email, post, state):
        r = {"at": now_ist().isoformat(), "email": email, "post": post, "state": state}
        self.state[(email, post)] = r
        with self.path.open("a", encoding="utf-8") as f:
            f.write(json.dumps(r) + "\n")
            f.flush()
            os.fsync(f.fileno())

    def _live(self):
        return [r for r in self.state.values() if r["state"] in ("sending", "sent")]

    def blocked(self, email, post):
        cutoff = now_ist() - datetime.timedelta(days=RECONTACT_DAYS)
        return any(r["post"] == post or (r["email"] == email and datetime.datetime.fromisoformat(r["at"]) >= cutoff)
                   for r in self._live())

    def today(self):
        day = now_ist().date().isoformat()
        return sum(r["at"].startswith(day) for r in self._live())


# ----------------------------------------------------------------------------- tracker
COLS = ["Found at", "Sent at", "Status", "Role", "Company", "Job title", "Recruiter email", "Posted by", "Location",
        "Experience", "Resume used", "Matched skills", "Email subject", "Post link", "Got reply? (fill in)",
        "Notes", "Cover letter", "Post ID", "Find post (LinkedIn search)"]
WIDTHS = [19, 19, 26, 24, 22, 30, 32, 24, 18, 12, 24, 38, 44, 40, 16, 34, 60, 30, 40]
SHEET, SKIPPED = "Applications", "Skipped Posts"
SKIP_COLS = ["Checked at", "Reason", "Job title", "Recruiter email", "Posted by", "Post link", "Post ID"]
HEAD_FILL = PatternFill("solid", fgColor="FF0B6BC2")
HEAD_FONT = Font(bold=True, color="FFFFFFFF")
STATUS_FILL = {"Sent": "FFC6EFCE", "Draft": "FFDDEBF7", "Needs": "FFFFEB9C", "Failed": "FFFFC7CE"}


def find_post_url(email):
    """LinkedIn search for the recruiter email, for posts whose direct link could not be read."""
    return "https://www.linkedin.com/search/results/content/?" + urllib.parse.urlencode({"keywords": email})


class Tracker:
    def __init__(self, path):
        self.path = path
        if path.exists():
            self.wb = openpyxl.load_workbook(path)
        else:
            self.wb = openpyxl.Workbook()
            self.wb.active.title = "Summary"
        for name, cols, widths in ((SHEET, COLS, WIDTHS), (SKIPPED, SKIP_COLS, [19, 36, 30, 32, 24, 40, 30])):
            if name not in self.wb.sheetnames:
                ws = self.wb.create_sheet(name)
                ws.append(cols)
                for i, w in enumerate(widths, 1):
                    c = ws.cell(1, i)
                    c.fill, c.font = HEAD_FILL, HEAD_FONT
                    ws.column_dimensions[c.column_letter].width = w
                ws.freeze_panes = "A2"
                ws.auto_filter.ref = ws.dimensions
        ws = self.wb[SHEET]
        if ws.cell(1, 19).value != COLS[18]:
            c = ws.cell(1, 19, COLS[18])
            c.fill, c.font = HEAD_FILL, HEAD_FONT
            ws.column_dimensions[c.column_letter].width = WIDTHS[18]
            ws.auto_filter.ref = ws.dimensions
        self.rows = {self.wb[SHEET].cell(r, 18).value: r for r in range(2, self.wb[SHEET].max_row + 1)}
        self.skipped = {self.wb[SKIPPED].cell(r, 7).value for r in range(2, self.wb[SKIPPED].max_row + 1)}

    def done(self, key):
        if key in self.skipped:
            return True
        r = self.rows.get(key)
        return bool(r and str(self.wb[SHEET].cell(r, 3).value or "").startswith("Sent"))

    def record(self, d, status, note=""):
        ws = self.wb[SHEET]
        p = d["post"]
        r = self.rows.get(d["key"])
        if r is None:
            r = ws.max_row + 1
            self.rows[d["key"]] = r
            ws.cell(r, 1, stamp())
        values = {2: stamp() if status == "Sent" else None, 3: status, 4: ROLES[d["role"]]["label"] if d["role"] else "",
                  5: d["company"], 6: d["title"], 7: d["email"], 8: clean_line(p.get("author") or p.get("poster"), 60), 9: d["loc"],
                  10: d["exp"], 11: d["resume"]["path"].name if d["resume"] else "", 12: ", ".join(d["skills"]),
                  13: d["subject"], 14: p.get("url") or "", 16: note, 17: d["letter"], 18: d["key"],
                  19: find_post_url(d["email"]) if d["email"] else ""}
        for col, v in values.items():
            ws.cell(r, col).value = safe_cell(v)
        fill = next((v for k, v in STATUS_FILL.items() if status.startswith(k)), None)
        if fill:
            ws.cell(r, 3).fill = PatternFill("solid", fgColor=fill)
        ws.cell(r, 17).alignment = Alignment(wrap_text=False, vertical="top")
        if str(p.get("url") or "").startswith("https://www.linkedin.com/"):
            ws.cell(r, 14).hyperlink = p["url"]
        if d["email"]:
            ws.cell(r, 19).hyperlink = find_post_url(d["email"])

    def record_skip(self, d):
        if d["key"] in self.skipped:
            return
        p = d["post"]
        self.wb[SKIPPED].append([safe_cell(v) for v in (stamp(), d["reason"], d["title"], d["email"],
                                                        clean_line(p.get("author") or p.get("poster"), 60), p.get("url") or "", d["key"])])
        self.skipped.add(d["key"])

    def save(self, note=""):
        s = self.wb["Summary"]
        for row in s["A1:H200"]:
            for c in row:
                c.value = None; c.fill = PatternFill(); c.font = Font()
        rows = list(self.wb[SHEET].iter_rows(min_row=2, values_only=True))
        count = lambda p: sum(str(r[2] or "").startswith(p) for r in rows)
        s["A1"] = "LinkedIn recruiter email tracker"
        s["A1"].font = Font(bold=True, size=14)
        items = [("Last run", f"{stamp()} {note}".strip()), ("Emails sent", count("Sent")),
                 ("Replies received", sum(str(r[14] or "").strip().lower() in ("yes", "y") for r in rows)),
                 ("Drafts (not sent)", count("Draft")), ("Needs review", count("Needs")), ("Failed", count("Failed")),
                 ("Posts skipped", self.wb[SKIPPED].max_row - 1)]
        for i, (k, v) in enumerate(items, 3):
            s.cell(i, 1, k).font = Font(bold=True)
            s.cell(i, 2, v).alignment = Alignment(horizontal="left")
        days, roles = {}, {}
        for r in rows:
            if str(r[2] or "").startswith("Sent"):
                day = str(r[1] or r[0] or "")[:10]
                days[day] = days.get(day, 0) + 1
                roles[r[3]] = roles.get(r[3], 0) + 1
        for col, title, data in ((4, "Date", sorted(days.items(), reverse=True)), (7, "Role", sorted(roles.items()))):
            for j, h in enumerate((title, "Sent")):
                c = s.cell(3, col + j, h)
                c.fill, c.font = HEAD_FILL, HEAD_FONT
            for i, (k, v) in enumerate(data[:190], 4):
                s.cell(i, col, k); s.cell(i, col + 1, v)
        for col, w in zip("ABCDEFGH", (22, 44, 3, 13, 8, 3, 28, 8)):
            s.column_dimensions[col].width = w
        try:
            self.wb.save(self.path)
        except PermissionError:
            alt = self.path.with_name(self.path.stem + "_new.xlsx")
            self.wb.save(alt)
            log(f"!! Tracker is open in Excel, saved to {alt.name} instead.")


# ----------------------------------------------------------------------------- browser
JS_POSTS = r"""() => {
  const sel = 'div[data-urn*="urn:li:activity"], div[data-id*="urn:li:activity"], div.feed-shared-update-v2, [data-view-name="feed-full-update"]';
  let cards = [...document.querySelectorAll(sel)];
  if (!cards.length) cards = [...document.querySelectorAll('[role="listitem"]')].filter(c => c.innerText.length > 80);
  cards = cards.filter(c => !cards.some(o => o !== c && o.contains(c)));
  const pick = (c, s) => { const e = c.querySelector(s); return e ? e.innerText.trim() : ''; };
  return cards.map(c => {
    c.querySelectorAll('button').forEach(b => {
      if (/^(…|\.\.\.)?\s*(see )?more$/i.test((b.innerText || '').trim())) b.click();
    });
    const urn = (c.outerHTML.match(/urn:li:(?:activity|ugcPost|share):\d+/) || [''])[0];
    const body = pick(c, '.update-components-text, .feed-shared-update-v2__description, [data-testid="expandable-text-box"]') || c.innerText;
    const mails = [...c.querySelectorAll('a[href^="mailto:"]')].map(a => a.href.slice(7).split('?')[0]);
    const linkUrn = urn || (c.outerHTML.replace(/%3A/gi, ':').match(/urn:li:(?:activity|ugcPost|share):\d+/) || [''])[0];
    const direct = [...c.querySelectorAll('a[href]')].map(a => a.href).find(h => /linkedin\.com\/(?:feed\/update\/urn|posts\/)/.test(h)) || '';
    const poster = [...c.querySelectorAll('a[href*="/in/"], a[href*="/company/"]')].find(a => a.innerText.trim());
    return {urn, url: linkUrn ? `https://www.linkedin.com/feed/update/${linkUrn}/` : direct.split('?')[0],
            poster: poster ? poster.innerText.trim().split('\n')[0] : '',
            text: body + (mails.length ? '\n' + mails.join(' ') : ''),
            author: pick(c, '.update-components-actor__title span[aria-hidden="true"], .update-components-actor__title').split('\n')[0],
            headline: pick(c, '.update-components-actor__description span[aria-hidden="true"], .update-components-actor__description').split('\n')[0]};
  });
}"""


def start_chrome(pw):
    """Open real Chrome with its own profile and attach, so normal and Google sign-in both work."""
    if not Path(CHROME).exists():
        sys.exit(f"Chrome not found at {CHROME} (set LI_CHROME_PATH in .env)")
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    def port_up():
        try:
            urllib.request.urlopen(f"http://127.0.0.1:{CDP_PORT}/json/version", timeout=1)
            return True
        except Exception:
            return False

    if port_up():
        sys.exit("!! The LinkedIn bot's Chrome window is already open. Close it and try again.")
    proc = subprocess.Popen([CHROME, f"--remote-debugging-port={CDP_PORT}", f"--user-data-dir={PROFILE_DIR}",
                             "--no-first-run", "--no-default-browser-check", "--window-size=1300,900", "about:blank"])
    for _ in range(40):
        if port_up():
            break
        time.sleep(0.5)
    else:
        proc.terminate()
        sys.exit("!! Chrome started but could not be attached. Close other windows using linkedin_profile.")
    browser = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}", timeout=20000)
    ctx = browser.contexts[0] if browser.contexts else browser.new_context()
    return proc, browser, ctx, ctx.pages[0] if ctx.pages else ctx.new_page()


def has_session(page):
    try:
        return any(c["name"] == "li_at" for c in page.context.cookies("https://www.linkedin.com"))
    except Exception:
        return False


def blocked_by_check(page):
    return bool(re.search(r"/checkpoint/|/challenge|captcha", page.url, re.I))


def wait_for_user(page, why, done, seconds):
    log(f">> {why} Do it in the Chrome window. Waiting up to {seconds}s ...")
    end = time.time() + seconds
    while time.time() < end:
        time.sleep(3)
        if page.is_closed():
            return False
        if done():
            pause(2, 3)
            return True
    return False


def login(page):
    page.goto("https://www.linkedin.com/feed/", wait_until="domcontentloaded", timeout=60000)
    pause(3, 4)
    if has_session(page) and "/feed" in page.url:
        log("Already logged in (saved session).")
        return True
    if "/login" not in page.url and not blocked_by_check(page):
        page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded", timeout=60000)
    return wait_for_user(page, "Please log in to LinkedIn.",
                         lambda: has_session(page) and not blocked_by_check(page) and "/login" not in page.url, LOGIN_WAIT)


def search_url(query, date_posted=None):
    params = {"keywords": query, "origin": "FACETED_SEARCH", "sortBy": '["date_posted"]',
              "datePosted": f'"{date_posted or DATE_POSTED}"'}
    return "https://www.linkedin.com/search/results/content/?" + urllib.parse.urlencode(params)


def scrape(page, query, date_posted=None):
    page.goto(search_url(query, date_posted), wait_until="domcontentloaded", timeout=60000)
    pause(4, 6)
    if blocked_by_check(page) and not wait_for_user(page, "LinkedIn is showing a security check.",
                                                    lambda: not blocked_by_check(page), CAPTCHA_WAIT):
        raise RuntimeError("security check not cleared")
    if "/login" in page.url or "/authwall" in page.url:
        raise RuntimeError("logged out")
    if page.get_by_text(re.compile(r"^\s*No results found\s*$", re.I)).count():
        log("   LinkedIn has no results for this search")
        return []
    posts = {}
    for _ in range(SCROLLS + 1):
        page.evaluate(JS_POSTS)   # first pass opens "see more"
        pause(0.8, 1.4)
        for p in page.evaluate(JS_POSTS):
            posts[post_key(p)] = p
        page.mouse.move(650, 500)
        page.mouse.wheel(0, random.randint(1400, 2200))
        pause(2.5, 5)
        more = page.locator("button:visible").filter(has_text=re.compile(r"^\s*Show more results\s*$", re.I))
        if more.count():
            more.first.click(); pause(2, 3)
    return list(posts.values())


def collect_posts(page, resumes, only=None):
    keys = [k for k in ROLES if (not only or k in only) and (k in resumes or any(f in resumes for f in ROLES[k]["fallback"]))]
    queries = [(k, q) for k in keys for q in ROLES[k]["queries"]]
    random.shuffle(queries)
    found, note = {}, ""
    for i, (key, q) in enumerate(queries, 1):
        log(f"Search {i}/{len(queries)}: {q} ({ROLES[key].get('date') or DATE_POSTED})")
        try:
            posts = scrape(page, q, ROLES[key].get("date"))
        except RuntimeError as e:
            note = f"Stopped searching: {e}."
            log("!!", note); break
        except Exception as e:
            if page.is_closed():
                note = "Stopped: browser closed."; break
            log("   search error:", str(e).splitlines()[0]); continue
        for p in posts:
            found.setdefault(post_key(p), p)
        log(f"   {len(posts)} posts read, {sum(bool(find_emails(p['text'])) for p in posts)} with an email")
        pause(6, 14)
    if not found and not note and not page.is_closed():
        debug = HERE / "logs" / "linkedin_debug.html"
        debug.parent.mkdir(exist_ok=True)
        debug.write_text(page.content(), encoding="utf-8")
        note = "No posts could be read. LinkedIn's layout may have changed (see logs/linkedin_debug.html)."
        log("!!", note)
    return found, note


# ----------------------------------------------------------------------------- main
def preflight():
    problems = []
    if not NAME:
        problems.append("Set LI_FULL_NAME in .env")
    if TRACKER.exists():
        try:
            with TRACKER.open("r+b"):
                pass
        except PermissionError:
            problems.append(f"Close {TRACKER.name} in Excel first")
    resumes = load_resumes()
    if not resumes:
        problems.append(f"Add at least one PDF to {RESUME_DIR}: " + ", ".join(f"{k}.pdf" for k in ROLES))
    if problems:
        sys.exit("Cannot start:\n  - " + "\n  - ".join(problems))
    if not TEMPLATE.exists():
        TEMPLATE.write_text(DEFAULT_TEMPLATE, encoding="utf-8")
    log("Resumes loaded: " + ", ".join(resumes))
    return resumes, TEMPLATE.read_text(encoding="utf-8")


def process(posts, resumes, template, tracker, ledger, mailer, dry_run, max_send):
    stats = {"sent": 0, "drafts": 0, "review": 0, "failed": 0, "skipped": 0, "no_email": 0}
    seen_emails = set()
    for key, post in posts.items():
        if tracker.done(key):
            continue
        d = evaluate(post, resumes, template)
        if d["reason"] == "no email":
            stats["no_email"] += 1
            continue
        if d["status"] == "skip":
            tracker.record_skip(d); stats["skipped"] += 1
            log(f"Skip ({d['reason']}): {d['title'] or d['email']}")
            continue
        if d["status"] == "review":
            tracker.record(d, "Needs review", d["reason"]); stats["review"] += 1
            log(f"Needs review ({d['reason']}): {d['title']}")
            continue
        if d["email"] in seen_emails or ledger.blocked(d["email"], key):
            d["reason"] = f"already emailed in last {RECONTACT_DAYS} days"
            tracker.record_skip(d); stats["skipped"] += 1
            continue
        seen_emails.add(d["email"])
        if dry_run:
            if stats["drafts"] < max_send:
                tracker.record(d, "Draft (not sent)"); stats["drafts"] += 1
                log(f"DRAFT: {d['title']} -> {d['email']} ({d['resume']['path'].name})")
            continue
        if stats["sent"] >= max_send or ledger.today() >= MAX_PER_DAY:
            log("Reached the email limit. Remaining posts stay for the next run.")
            break
        ledger.mark(d["email"], key, "sending")
        try:
            mailer.send(d)
        except NotSent as e:
            ledger.mark(d["email"], key, "failed")
            tracker.record(d, "Failed", str(e)); stats["failed"] += 1
            log("   not sent:", e)
        except MailStop as e:
            ledger.mark(d["email"], key, "failed")
            tracker.record(d, "Failed", str(e)); stats["failed"] += 1
            tracker.save()
            log(f"!! {e}. Stopping.")
            break
        except UnclearSend as e:
            # Gmail may have sent it, so the ledger keeps it blocked.
            tracker.record(d, "Failed - check Sent folder", str(e)); stats["failed"] += 1
            log("   unclear result, will not retry:", e)
        else:
            ledger.mark(d["email"], key, "sent")
            tracker.record(d, "Sent"); stats["sent"] += 1
            log(f"SENT: {d['title']} -> {d['email']} ({d['resume']['path'].name})")
            tracker.save()
            if stats["sent"] < max_send:
                time.sleep(random.uniform(SEND_GAP_MIN, SEND_GAP_MAX))
            continue
        tracker.save()
    return stats


def start_watchdog(minutes):
    start = time.time()

    def watch():
        while True:
            time.sleep(30)
            if time.time() - start > minutes * 60:
                log(f"!! Run exceeded {minutes} min, exiting.")
                os._exit(3)
    threading.Thread(target=watch, daemon=True).start()


def main():
    from playwright.sync_api import sync_playwright
    ap = argparse.ArgumentParser(description="Email recruiters found in LinkedIn posts")
    ap.add_argument("--dry-run", action="store_true", help="write drafts to the tracker and send nothing")
    ap.add_argument("--max", type=int, default=MAX_PER_RUN, help="most emails or drafts this run")
    ap.add_argument("--only", nargs="+", choices=list(ROLES), metavar="ROLE",
                    help="search only these roles: " + ", ".join(ROLES))
    args = ap.parse_args()
    resumes, template = preflight()
    if args.only:
        log("Searching only: " + ", ".join(args.only))
    tracker, ledger = Tracker(TRACKER), Ledger(LEDGER)
    tracker.save("Starting")
    with sync_playwright() as pw:
        proc, browser, ctx, page = start_chrome(pw)
        try:
            mailer = None
            if not args.dry_run:
                mailer = GmailMailer(ctx.new_page())
                if not mailer.login():
                    tracker.save("Stopped: Gmail login not completed."); log("!! Gmail login not completed."); return
            page.bring_to_front()
            if not login(page):
                tracker.save("Stopped: LinkedIn login not completed."); log("!! LinkedIn login not completed."); return
            posts, note = collect_posts(page, resumes, args.only)
            log(f"{len(posts)} unique posts collected")
            if mailer:
                mailer.page.bring_to_front()
            stats = process(posts, resumes, template, tracker, ledger, mailer, args.dry_run, args.max)
            tracker.save(f"{stats} {note}".strip())
            log("Done:", stats, note)
        finally:
            try:
                browser.close()
            except Exception:
                pass
            proc.terminate()


if __name__ == "__main__":
    start_watchdog(MAX_RUN_MINUTES)
    main()
