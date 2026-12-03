#!/usr/bin/env python3
"""
Shine.com auto-apply bot -- same idea as the Naukri / Wellfound bots.

Each run:
  1. Starts YOUR installed Chrome (separate profile: shine_profile/) and attaches to it.
     If you're not logged in it logs in with SHINE_EMAIL / SHINE_PASSWORD from .env, or opens the
     login page and WAITS for you (OTP / Google login are fine - you do them in the window).
  2. Searches Shine for each role (Pune + all-India, your experience band, newest first).
  3. Skips jobs already in the Shine tracker, irrelevant titles, posts older than
     SHINE_POSTED_WITHIN_HOURS (default 24: "1 day ago" or no date = skipped), wrong location, or an experience range that excludes your years.
  4. Applies. If the employer asks questions they are answered ONLY from saved answers
     (this tracker + Naukri/Indeed/Wellfound trackers, read-only). Required question without a
     saved answer -> 'Pending - needs your answer' + question added to 'Questions To Answer'.
     Fill it in Excel; the next run retries.
  5. Jobs that send you to a company website go to 'Manual Apply (Company Site)'.
  6. Rebuilds the Summary sheet (totals + daily record).

Never solves CAPTCHAs / OTPs: it waits for you to do it in the window.
"""
import os, re, sys, time, difflib, datetime, random, subprocess, urllib.request, threading, queue
from pathlib import Path
from urllib.parse import quote

from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from copy import copy
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]  # repo root: shared .env and venv
load_dotenv(ROOT / ".env")

E = lambda k, d: os.getenv("SHINE_" + k, d)
EMAIL = E("EMAIL", "").strip()
PASSWORD = E("PASSWORD", "").strip()
TRACKER = Path(E("TRACKER_PATH", str(HERE / "Shine_Job_Applications.xlsx")))
INDEED_TRACKER = os.getenv("INDEED_TRACKER_PATH", str(ROOT.parent / "Indeed_Job_Applications.xlsx"))
OTHER_TRACKERS = [p for p in E("ANSWER_TRACKERS", ";".join([str(ROOT / "bots" / n.lower() / f"{n}_Job_Applications.xlsx")
                  for n in ('Naukri', 'Wellfound')] + [INDEED_TRACKER])).split(";") if p.strip()]
MAX_APPS = int(E("MAX_APPLICATIONS", "25"))
HEADLESS = E("HEADLESS", "false").lower() == "true"
PROFILE_DIR = Path(E("USER_DATA_DIR", str(HERE / "shine_profile")))
CHROME = E("CHROME_PATH", os.getenv("WF_CHROME_PATH", r"C:\Program Files\Google\Chrome\Application\chrome.exe"))
CDP_PORT = int(E("CDP_PORT", "9232"))
EXPERIENCE = int(os.getenv("EXPERIENCE_YEARS", "5"))
MAX_HOURS = int(E("POSTED_WITHIN_HOURS", "24"))
MAX_REQ_EXP = int(E("MAX_REQUIRED_EXP", "8"))      # apply if the job asks for at most this many years (minimum)
PAGES = int(E("PAGES_PER_SEARCH", "3"))            # result pages (20 jobs each) per search, newest first
WORKERS = max(1, int(E("PARALLEL_TABS", "2")))     # jobs applied at the same time (one tab each)
CAPTCHA_WAIT = int(os.getenv("CAPTCHA_WAIT_SECONDS", "180"))
LOGIN_WAIT = int(E("LOGIN_WAIT_SECONDS", "600"))
BASE = "https://www.shine.com"

SEARCHES = [s.strip() for s in E("SEARCHES", "python developer,backend developer,python backend developer,"
                                  "ai engineer,machine learning engineer,generative ai,llm engineer,"
                                  "data scientist,django developer,fastapi developer,mlops engineer,"
                                  "computer vision engineer").split(",") if s.strip()]
LOCATIONS = [s.strip() for s in E("LOCATIONS", "pune,").split(",")]   # "" = all India

KW = re.compile(r"python|backend|back end|back-end|\bai\b|gen ?ai|generative|llm|agent|\bml\b|machine learning|"
                r"mlops|vision|data scien|fastapi|django|flask|\brag\b", re.I)
DATA_ENG = re.compile(r"data[\s_-]*eng|\betl\b|big[\s-]*data|data[\s-]*pipeline|engineer\s*[,/(:-]+\s*data\b", re.I)  # never apply to these roles
BAD = re.compile(DATA_ENG.pattern + r"|\bjava\b|\.net|mern|\bios\b|test|\bqa\b|power ?bi|\bsap\b|snowflake|react|angular|golang|"
                 r"node|frontend|front end|ui engineer|salesforce|android|php|devops engineer|intern\b|"
                 r"fresher|trainee|sales|marketing|designer|teacher|faculty|trainer", re.I)
LOC_OK = re.compile(r"pune|mumbai|hyderabad|secunderabad|bangalore|bengaluru|banglore|"
                    r"remote|work from home|\bwfh\b|anywhere|all india|pan india", re.I)

ROLE_SHEETS = ["AI Engineer", "ML Engineer", "Python Developer", "Backend Developer", "Data Engineer"]
ROLE_COLS = ["Checked at", "Company", "Job title", "Location", "Experience", "Posted", "Status",
             "Question asked by employer", "Your answer (fill in)", "Job link", "Salary"]
MANUAL = "Manual Apply (Company Site)"
QSHEET = "Questions To Answer"
HIST = "Answered History"
QSEP = " || "
JOB_RE = re.compile(r"shine\.com/jobs/[^/\s]+/[^/\s]+/(\d{5,})")
DIALOG = "[role=dialog], .ReactModal__Content, [class*='modal' i], [class*='Modal']"


def now_ist():
    return (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=5, minutes=30)).strftime("%Y-%m-%d %H:%M IST")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def jid(url):
    m = JOB_RE.search(url or "")
    return m.group(1) if m else None


def norm(s):
    s = re.sub(r"\(optional\)|\*", "", (s or "").lower())
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", s)).strip()


def role_group(title):
    t = title.lower()
    if re.search(r"data scien|machine learning|\bml\b|mlops|computer vision|vision", t): return "ML Engineer"
    if re.search(r"\bai\b|gen ?ai|generative|llm|agent|\brag\b", t): return "AI Engineer"
    if re.search(r"data eng|etl|big data|pipeline", t): return "Data Engineer"
    if re.search(r"backend|back end|back-end|fastapi|django|flask", t): return "Backend Developer"
    return "Python Developer"


# ----------------------------------------------------------------------------- tracker
HEAD_FONT = Font(bold=True, color="FFFFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="FFF5A623")  # Shine orange
THIN = Side(style="thin", color="FFBFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _header(ws, cols, widths):
    ws.append(cols)
    for c in ws[1]:
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, w in enumerate(widths):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def create_tracker(path):
    wb = openpyxl.Workbook()
    s = wb.active; s.title = "Summary"
    s["A1"] = "Shine.com job application tracker"; s["A1"].font = Font(bold=True, size=14)
    s.column_dimensions["A"].width = 30; s.column_dimensions["B"].width = 60
    for n in ROLE_SHEETS:
        _header(wb.create_sheet(n), ROLE_COLS, (18, 30, 40, 24, 12, 14, 34, 50, 22, 45, 16))
    _header(wb.create_sheet(MANUAL), ["Checked at", "Company", "Job title", "Role group", "Location",
                                      "Experience", "Posted", "Shine job link", "Company site link", "Done? (Yes/No)"],
            (18, 30, 40, 18, 24, 12, 14, 45, 45, 14))
    _header(wb.create_sheet(QSHEET), ["Company", "Job title", "Question asked", "Your answer (fill in)", "Job link"],
            (30, 40, 60, 30, 45))
    _header(wb.create_sheet(HIST), ["Company", "Job title", "Question", "Answer submitted"], (30, 40, 60, 30))
    wb.save(path)
    log(f"Created new tracker: {path}")


class Tracker:
    def __init__(self, path):
        self.path = path
        if not path.exists():
            create_tracker(path)
        self.wb = openpyxl.load_workbook(path)
        self.known = set()
        for ws in self.wb:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str):
                        self.known.update(JOB_RE.findall(v))
        self.bank = self._answer_bank()
        self.lock = threading.Lock()
        log(f"Tracker: {len(self.known)} Shine jobs already recorded, {len(self.bank)} saved answers")

    def _answer_bank(self):
        bank = {}
        for r in self.wb[QSHEET].iter_rows(min_row=2, values_only=True):
            if r[2] and r[3] not in (None, ""):
                bank[norm(r[2])] = str(r[3]).strip()
        for r in self.wb[HIST].iter_rows(min_row=2, values_only=True):
            if len(r) >= 4 and r[2] and r[3] not in (None, ""):
                bank.setdefault(norm(r[2]), str(r[3]).strip())
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                if r[7] and r[8] not in (None, "") and QSEP not in str(r[7]):
                    bank.setdefault(norm(r[7]), str(r[8]).strip())
        for other in OTHER_TRACKERS:  # read-only: answers saved for Naukri / Indeed / Wellfound
            try:
                if not Path(other).exists(): continue
                nb = openpyxl.load_workbook(other, read_only=True)
                for name in (QSHEET, HIST):
                    if name in nb.sheetnames:
                        for r in nb[name].iter_rows(min_row=2, values_only=True):
                            if len(r) > 3 and r[2] and r[3] not in (None, ""):
                                bank.setdefault(norm(r[2]), str(r[3]).strip())
                nb.close()
            except Exception as e:
                log(f"  (could not read {Path(other).name} for answers: {e})")
        return bank

    def answer_for(self, question):
        q = norm(question)
        if not q: return None
        if q in self.bank: return self.bank[q]
        best, score = None, 0
        for k, v in self.bank.items():
            s = difflib.SequenceMatcher(None, q, k).ratio()
            if s > score: best, score = v, s
        return best if score >= 0.92 else None

    def _append(self, ws, row):
        ws.append(row)
        r = ws.max_row
        if r > 2:
            for c in range(1, len(row) + 1):
                ws.cell(r, c)._style = copy(ws.cell(r - 1, c)._style)
        else:
            for c in range(1, len(row) + 1):
                ws.cell(r, c).border = BOX
                ws.cell(r, c).alignment = Alignment(vertical="top", wrap_text=True)

    def log_job(self, job, status, questions=None, group=None):
        qtext = QSEP.join(questions) if questions else None
        ws = self.wb[group or role_group(job["title"])]
        row_idx = None
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, 10).value
            if v and jid(str(v)) == job["id"]: row_idx = r; break
        if row_idx:
            if str(ws.cell(row_idx, 7).value or "") != status:
                ws.cell(row_idx, 1).value = now_ist()
            ws.cell(row_idx, 7).value = status
            ws.cell(row_idx, 8).value = qtext
        else:
            self._append(ws, [now_ist(), job["company"], job["title"], job.get("loc", ""), job.get("exp", ""),
                              job.get("posted", ""), status, qtext, None, job["url"], job.get("salary", "")])
        self.known.add(job["id"])
        if questions and status.startswith("Pending"):
            q = self.wb[QSHEET]
            have = {norm(r[2] or "") for r in q.iter_rows(min_row=2, values_only=True)}
            for qq in questions:
                if qq.startswith("("): continue          # bot notes, not real questions
                if norm(qq) not in have and self.answer_for(qq) is None:
                    self._append(q, [job["company"], job["title"], qq, None, job["url"]])
                    have.add(norm(qq))

    def log_answers(self, job, used):
        for q, a in used:
            self._append(self.wb[HIST], [job["company"], job["title"], q, a])

    def log_manual(self, job, site=""):
        self._append(self.wb[MANUAL], [now_ist(), job["company"], job["title"], role_group(job["title"]),
                                       job.get("loc", ""), job.get("exp", ""), job.get("posted", ""), job["url"],
                                       site or None, None])
        self.known.add(job["id"])

    def pending_jobs(self):
        out = []
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                if str(r[6] or "").startswith("Pending") and r[9] and n != "Data Engineer" and not DATA_ENG.search(str(r[2] or "")) and jid(str(r[9])):
                    qs = [x for x in str(r[7] or "").split(QSEP) if x.strip() and not x.startswith("(")]
                    single = r[8] not in (None, "") and len(qs) <= 1
                    unconfirmed = not qs and "not confirmed" in str(r[7] or "")
                    if single or unconfirmed or (qs and all(self.answer_for(x) is not None for x in qs)):
                        out.append({"id": jid(str(r[9])), "url": str(r[9]), "company": r[1], "title": r[2],
                                    "loc": r[3], "exp": r[4], "posted": r[5], "group": n, "age_h": 0,
                                    "verify": unconfirmed})
        return out

    def _daily_table(self, s):
        days = {}
        def bump(day, key):
            d = days.setdefault(day, {"a": 0, "p": 0, "s": 0, "m": 0}); d[key] += 1
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                day, st = str(r[0] or "")[:10], str(r[6] or "")
                if not re.match(r"\d{4}-\d{2}-\d{2}$", day): continue
                if st.startswith("Applied"): bump(day, "a")
                elif st.startswith("Pending"): bump(day, "p")
                elif st.startswith("Skipped"): bump(day, "s")
        for r in self.wb[MANUAL].iter_rows(min_row=2, values_only=True):
            day = str(r[0] or "")[:10]
            if re.match(r"\d{4}-\d{2}-\d{2}$", day): bump(day, "m")
        first_col = 4
        for row in s.iter_rows(min_col=first_col, max_col=first_col + 5):
            for c in row:
                c.value = None; c.font = Font(); c.fill = PatternFill(); c.border = Border()
        s.cell(1, first_col, "Daily record").font = Font(bold=True, size=12)
        for i, h in enumerate(["Date", "Applied", "Pending", "Skipped", "Manual apply", "Total"]):
            c = s.cell(3, first_col + i, h)
            c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
            c.alignment = Alignment(horizontal="center")
        r, tot = 4, [0, 0, 0, 0]
        for day in sorted(days, reverse=True):
            d = days[day]; vals = [d["a"], d["p"], d["s"], d["m"]]
            tot = [x + y for x, y in zip(tot, vals)]
            for i, v in enumerate([day] + vals + [sum(vals)]):
                c = s.cell(r, first_col + i, v); c.border = BOX; c.alignment = Alignment(horizontal="center")
            r += 1
        for i, v in enumerate(["All days"] + tot + [sum(tot)]):
            c = s.cell(r, first_col + i, v)
            c.font, c.border = Font(bold=True), BOX
            c.alignment = Alignment(horizontal="center")
        s.column_dimensions["C"].width = 3
        for col, w in zip("DEFGHI", (13, 10, 10, 10, 14, 9)):
            s.column_dimensions[col].width = w

    def save(self, stats):
        s = self.wb["Summary"]
        cnt = {"a": 0, "p": 0, "s": 0}
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                st = str(r[6] or "")
                if st.startswith("Applied"): cnt["a"] += 1
                elif st.startswith("Pending"): cnt["p"] += 1
                elif st.startswith("Skipped"): cnt["s"] += 1
        man = self.wb[MANUAL].max_row - 1
        msg = (f"{now_ist()} - applied {stats['applied']}, pending {stats['pending']}, "
               f"manual {stats['manual']}, retried-ok {stats['retried']}, skipped {stats['skipped']}, "
               f"already-applied added {stats.get('synced', 0)}. "
               f"{stats.get('note', '')}")
        keys = {"Last run": msg, "Applied": cnt["a"], "Pending - needs your answer": cnt["p"],
                "Skipped": cnt["s"], "Manual apply (company site)": man,
                "Total jobs processed": cnt["a"] + cnt["p"] + cnt["s"] + man}
        for row in s.iter_rows(min_col=1, max_col=2):
            if row[0].value in keys: row[1].value = keys.pop(row[0].value)
        r = max(3, max((c.row for c in s["A"] if c.value), default=2) + 1)
        for k, v in keys.items():
            s.cell(r, 1, k).font = Font(bold=True); s.cell(r, 2, v); r += 1
        self._daily_table(s)
        try:
            self.wb.save(self.path)
        except PermissionError:
            alt = self.path.with_name(self.path.stem + "_new.xlsx")
            self.wb.save(alt)
            log(f"!! Tracker is open in Excel - saved to {alt.name} instead. Close Excel and rename it.")


# ----------------------------------------------------------------------------- browser
def pause(a=0.8, b=1.8):
    time.sleep(random.uniform(a, b))


def port_up():
    try:
        urllib.request.urlopen(f"http://127.0.0.1:{CDP_PORT}/json/version", timeout=1); return True
    except Exception:
        return False


def start_chrome(pw):
    """Launch real Chrome with remote debugging and attach (no automation flags)."""
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    busy = ("Another Shine bot (or its Chrome window) is already running. Close that Chrome window / "
            "stop the other run, then try again.")
    if port_up():
        sys.exit("!! " + busy)
    args = [CHROME, f"--remote-debugging-port={CDP_PORT}", f"--user-data-dir={PROFILE_DIR}",
            "--no-first-run", "--no-default-browser-check", "--window-size=1300,900"]
    if HEADLESS: args.append("--headless=new")
    proc = subprocess.Popen(args + ["about:blank"])
    for _ in range(40):
        if port_up(): break
        time.sleep(0.5)
    else:
        proc.terminate()
        sys.exit("!! Chrome started but its debug port never opened - shine_profile is probably "
                 "still open in another Chrome window. " + busy)
    try:
        browser = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}", timeout=20000)
    except Exception:
        proc.terminate()
        sys.exit("!! Could not attach to Chrome. " + busy)
    ctx = browser.contexts[0] if browser.contexts else browser.new_context()
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    return proc, browser, ctx, page


CAPTCHA_FRAMES = ("iframe[src*='challenges.cloudflare.com'], iframe[src*='hcaptcha'], "
                  "iframe[src*='recaptcha'][src*='bframe'], iframe[title*='challenge' i]")


def has_captcha(page):
    try:
        text = page.inner_text("body", timeout=5000).lower()
        title = page.title().lower()
    except Exception:
        return False
    if any(x in text for x in ("verify you are human", "i'm not a robot", "checking your browser",
                               "access denied", "unusual traffic")) or "just a moment" in title:
        return True
    try:
        return any(el.is_visible() for el in page.locator(CAPTCHA_FRAMES).all())
    except Exception:
        return False


def wait_human(page, why):
    if HEADLESS:
        log(f"!! {why}. Run with SHINE_HEADLESS=false to solve it manually. Stopping.")
        return False
    log(f"!! {why}. Solve it in the browser window - waiting up to {CAPTCHA_WAIT}s ...")
    end = time.time() + CAPTCHA_WAIT
    while time.time() < end:
        time.sleep(3)
        if page.is_closed(): return False
        if not has_captcha(page): pause(2, 3); return True
    return False


def goto(page, url, timeout=45000):
    page.goto(url, wait_until="domcontentloaded", timeout=timeout)
    pause(2.5, 4)
    if has_captcha(page) and not wait_human(page, "CAPTCHA / bot check"):
        raise RuntimeError("captcha")


JS_LOGGED_OUT = """() => /\\/myshine\\/login|job-apply-flow/.test(location.pathname) ||
  [...document.querySelectorAll('a[href*="myshine/login"], a[href*="myshine/signup"]')]
     .some(e => e.offsetWidth || e.offsetHeight) ||
  /sign in to apply/i.test(document.body.innerText.slice(0, 5000))"""


def logged_out_ui(page):
    try:
        return page.evaluate(JS_LOGGED_OUT)
    except Exception:
        return True


def is_logged_in(page):
    """Shine sends logged-out visitors of /myshine/home/ to the login page."""
    goto(page, BASE + "/myshine/home/")
    return "shine.com" in page.url and not re.search(r"/login|/signup", page.url)


def try_password_login(page):
    if not (EMAIL and PASSWORD): return False
    try:
        goto(page, BASE + "/myshine/login/")
        page.fill("#id_email_login", EMAIL); pause(0.4, 0.8)
        page.fill("#id_password", PASSWORD); pause(0.4, 0.8)
        page.locator("button:visible, input[type=submit]:visible").filter(
            has_text=re.compile(r"^\s*login\s*$", re.I)).last.click(timeout=8000)
        pause(5, 7)
        return is_logged_in(page)
    except Exception as e:
        log("   password login failed:", str(e).splitlines()[0])
        return False


def wait_for_manual_login(page):
    goto(page, BASE + "/myshine/login/")
    log(f">> NOT LOGGED IN. Please log in to Shine in the Chrome window. Waiting up to {LOGIN_WAIT}s ...")
    end = time.time() + LOGIN_WAIT
    while time.time() < end:
        time.sleep(4)
        if page.is_closed(): return False
        try:
            if "shine.com" in page.url and not re.search(r"/login|/signup|otp", page.url, re.I):
                pause(3, 4)
                if is_logged_in(page):
                    log("Login detected - starting.")
                    return True
                log("   still not logged in - waiting ...")
        except Exception:
            pass
    log("!! Timed out waiting for login.")
    return False


def login(page):
    if is_logged_in(page):
        log("Already logged in (saved session).")
        return True
    if try_password_login(page):
        log("Logged in with SHINE_EMAIL / SHINE_PASSWORD.")
        return True
    if HEADLESS:
        log("!! Not logged in and headless. Run once with SHINE_HEADLESS=false and log in.")
        return False
    return wait_for_manual_login(page)


# ----------------------------------------------------------------------------- search
def fexp_codes(years):
    """Shine's experience filter buckets (fexp=N)."""
    buckets = [(0, 0), (1, 2), (3, 5), (6, 8), (9, 10), (11, 15), (16, 99)]
    return [i + 1 for i, (lo, hi) in enumerate(buckets) if lo <= MAX_REQ_EXP]   # 0 yrs .. MAX_REQ_EXP


def search_url(q, loc, page_no=1):
    slug = re.sub(r"[^a-z0-9]+", "-", q.lower()).strip("-")
    path = f"{slug}-jobs" + (f"-in-{loc}" if loc else "") + (f"-{page_no}" if page_no > 1 else "")
    params = f"q={quote(slug)}" + (f"&loc={quote(loc)}" if loc else "")
    params += "".join(f"&fexp={c}" for c in fexp_codes(EXPERIENCE)) + "&sort=1"
    return f"{BASE}/job-search/{path}?{params}"


JS_CARDS = r"""() => [...document.querySelectorAll('article[class*="result-card_card"]')].map(c => {
  const a = c.querySelector('h2 a[href*="/jobs/"], a[class*="result-card_hit"]');
  const url = (c.querySelector('meta[itemprop=url]')?.content || a?.href || '').split('?')[0];
  const m = url.match(/\/jobs\/[^\/]+\/[^\/]+\/(\d{5,})/);
  const meta = [...c.querySelectorAll('[class*="result-card_meta-text"]')].map(x => x.innerText.trim());
  const exp = meta.find(t => /\byrs?\b|year/i.test(t)) || '';
  const sal = meta.find(t => /lakh|lpa|disclosed|₹|salary/i.test(t)) || '';
  const loc = meta.filter(t => t !== exp && t !== sal).join(', ');
  const btn = (c.querySelector('[class*="result-card_apply"]')?.innerText || '').trim();
  return {id: m ? m[1] : null, url, title: (a?.innerText || '').trim(),
          company: (c.querySelector('[class*="result-card_company"]')?.innerText || '').trim(),
          posted: (c.querySelector('[class*="result-card_posted"]')?.innerText || '').trim(),
          exp, salary: sal, loc, applied: /^applied/i.test(btn)};
}).filter(j => j.id)"""


def posted_hours(text):
    """Age of the post in hours, or None if no date is shown."""
    t = (text or "").lower()
    if re.search(r"just now|\btoday\b|few (minutes|hours)", t): return 0
    m = re.search(r"\b(an?|\d+)\s*(minute|min|hour|hr|day|week|month|year)s?\s*ago", t)
    if m:
        n = 1 if m.group(1) in ("a", "an") else int(m.group(1))
        return n * {"minute": 0, "min": 0, "hour": 1, "hr": 1, "day": 24, "week": 168,
                    "month": 720, "year": 8760}[m.group(2)]
    if "yesterday" in t: return 24
    return None


def too_old(h):
    """Only jobs posted within the last MAX_HOURS count ('1 day ago' = 24h+ -> too old)."""
    return h is not None and h >= MAX_HOURS


def exp_ok(text):
    """'4 to 9 Yrs' / '0 to 3 Yrs' / '5 Yrs' -> apply if the job's minimum is <= MAX_REQ_EXP (8)."""
    t = (text or "").lower()
    m = re.search(r"(\d{1,2})\s*(?:-|–|to)\s*(\d{1,2})\s*\+?\s*(?:yrs?|years?)", t)
    if m:
        lo, hi = int(m.group(1)), int(m.group(2))
        return lo <= MAX_REQ_EXP
    m = re.search(r"(\d{1,2})\s*\+?\s*(?:yrs?|years?)", t)
    if m:
        n = int(m.group(1))
        return n <= MAX_REQ_EXP
    return True


def collect(page, q, loc):
    """Walk result pages (newest first) until posts get older than MAX_HOURS."""
    out = []
    for n in range(1, PAGES + 1):
        url = search_url(q, loc, n)
        try:
            goto(page, url)
            page.wait_for_selector('article[class*="result-card_card"]', timeout=12000)
        except RuntimeError:
            raise
        except Exception:
            break                                  # no (more) results
        for _ in range(3):
            page.mouse.wheel(0, 3000); pause(0.6, 1.0)
        cards = page.evaluate(JS_CARDS)
        if not cards: break
        out += cards
        ages = [posted_hours(c["posted"]) for c in cards]
        if all(too_old(a) for a in ages):
            break                                  # sorted by date: the rest is older
    return out


# ----------------------------------------------------------------------------- apply
JS_FIELDS = r"""(rootSel) => {
  const roots = [...document.querySelectorAll(rootSel)].filter(e => (e.offsetWidth || e.offsetHeight) && e.querySelector('input, textarea, select'));
  const R = roots.length ? roots[roots.length - 1] : null;
  if (!R) return [];
  const vis = el => !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length);
  const txt = el => (el?.innerText || el?.textContent || '').replace(/\s+/g, ' ').trim();
  const labelOf = el => {
    if (el.id) { const l = document.querySelector('label[for="' + CSS.escape(el.id) + '"]'); if (l && txt(l)) return txt(l); }
    const lb = el.getAttribute('aria-labelledby');
    if (lb) { const t = lb.split(/\s+/).map(i => txt(document.getElementById(i))).join(' ').trim(); if (t) return t; }
    if (el.getAttribute('aria-label')) return el.getAttribute('aria-label').trim();
    const p = el.closest('label'); if (p && txt(p)) return txt(p);
    let n = el.parentElement;
    for (let i = 0; i < 4 && n; i++, n = n.parentElement) {
      const c = [...n.querySelectorAll('label, legend, p, span, div, h3, h4')].find(x => x !== el && !x.contains(el) && txt(x) && txt(x).length < 300 &&
                (x.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING));
      if (c) return txt(c);
    }
    return '';
  };
  const out = [], seen = new Set();
  R.querySelectorAll('input, textarea, select').forEach((el, idx) => {
    const t = (el.type || '').toLowerCase(), tag = el.tagName.toLowerCase();
    if (['hidden', 'submit', 'button', 'file', 'search', 'image', 'reset'].includes(t)) return;
    if (t === 'radio' || t === 'checkbox') {
      const grp = el.closest('fieldset, [role=radiogroup], [role=group]');
      if (grp && !vis(grp)) return;
      const key = 'g:' + (el.name || idx); if (seen.has(key)) return; seen.add(key);
      const inputs = el.name ? [...R.querySelectorAll('input[name="' + CSS.escape(el.name) + '"]')] : [el];
      let q = grp ? (txt(grp.querySelector('legend')) || grp.getAttribute('aria-label') || '') : '';
      if (!q) { const p = (grp || el.closest('div'))?.parentElement; q = p ? txt([...p.children].find(c => !c.contains(el))) : ''; }
      if (!q && inputs.length === 1) q = labelOf(el);
      out.push({kind: t, name: el.name, label: q, options: inputs.map(labelOf), filled: inputs.some(i => i.checked),
                required: inputs.some(i => i.required || i.getAttribute('aria-required') === 'true') || !/optional/i.test(q)});
    } else {
      if (!vis(el) || el.disabled || el.readOnly) return;
      const q = labelOf(el) || el.placeholder || '';
      const filled = tag === 'select' ? el.selectedIndex > 0 : !!(el.value && el.value.trim());
      out.push({kind: tag === 'select' ? 'select' : (tag === 'textarea' ? 'textarea' : 'text'), id: el.id, name: el.name,
                idx, label: q, placeholder: el.placeholder || '', filled,
                required: el.required || el.getAttribute('aria-required') === 'true' || !/optional/i.test(q),
                options: tag === 'select' ? [...el.options].map(o => o.text.trim()) : []});
    }
  });
  return out;
}"""

# Never click "Apply to all similar jobs" style buttons - only the single-job submit.
SEND_RE = re.compile(r"^\s*(submit|submit application|submit answers|apply|apply now|send|continue|next|save|done)\s*$", re.I)
APPLIED_RE = re.compile(r"successfully applied|applied successfully|application (has been )?(sent|submitted)|"
                        r"you have (already )?applied|already applied|thank you for applying|applied on", re.I)


def field_loc(scope, f):
    if f.get("id"): return scope.locator(f'[id="{f["id"]}"]').first
    if f.get("name"): return scope.locator(f'[name="{f["name"]}"]').first
    tag = "textarea" if f["kind"] == "textarea" else ("select" if f["kind"] == "select" else "input")
    if f.get("placeholder"): return scope.locator(f'{tag}[placeholder="{f["placeholder"]}"]').first
    return scope.locator(f"{tag}:visible").first


def fill_field(scope, f, ans):
    try:
        if f["kind"] in ("text", "textarea"):
            loc = field_loc(scope, f)
            loc.click(); loc.fill(str(ans)); pause(0.4, 0.8)
            return True
        if f["kind"] == "select":
            loc = field_loc(scope, f)
            for o in f["options"]:
                if norm(o) == norm(ans):
                    loc.select_option(label=o); pause(0.3, 0.6); return True
            return False
        wanted = [norm(x) for x in re.split(r"\s*[,;/]\s*", str(ans))] if f["kind"] == "checkbox" else [norm(ans)]
        inputs = scope.locator(f'input[name="{f["name"]}"]').all() if f.get("name") else []
        hit = 0
        for inp, lab in zip(inputs, f["options"]):
            if norm(lab) in wanted:
                iid = inp.get_attribute("id")
                lab_el = scope.locator(f'label[for="{iid}"]') if iid else None
                (lab_el.first if lab_el is not None and lab_el.count() else inp).click(force=True)
                pause(0.3, 0.6); hit += 1
        return hit > 0
    except Exception as e:
        log("      fill error:", str(e).splitlines()[0])
        return False


def main_apply_btn(page):
    # the job's own button only - never the "Similar jobs" cards (<article>) further down the page
    return page.locator("button[class*='applyBtn']:visible, button[class*='applyBarApply']:visible, "
                        "button:not(article button):visible, a:not(article a):visible").filter(
        has_text=re.compile(r"^\s*apply( now)?\s*$", re.I))


# Shine marks an applied job with a chip: <span class="..._appliedChip__..." aria-label="You already applied to this job">
APPLIED_MARK = "[class*='appliedChip']:not(article *), [aria-label*='already applied' i]:not(article *)"


def has_applied_mark(page):
    try:
        return page.locator(APPLIED_MARK).count() > 0
    except Exception:
        return False


def applied_state(page):
    if has_applied_mark(page): return True
    try:
        body = page.inner_text("body", timeout=4000)[:6000]
    except Exception:
        return False
    if APPLIED_RE.search(body): return True
    try:
        return page.locator("button[class*='applyBtn'], button[class*='applyBarApply']").filter(
            has_text=re.compile(r"^\s*applied\s*$", re.I)).count() > 0
    except Exception:
        return False


def apply_to(page, job, tr, relogged=False):
    """Returns (result, info, used); result in applied|pending|manual|skip|error."""
    goto(page, job["url"])
    if re.search(r"no longer|expired|job not found|not accepting", page.title() + page.inner_text("body")[:1500], re.I):
        return "skip", "job closed / expired", []
    body = page.inner_text("body")
    head = body[:2500]
    m = re.search(r"EXPERIENCE\s*\n\s*([^\n]+)", head)
    if m: job["exp"] = job.get("exp") or m.group(1).strip()
    m = re.search(r"LOCATION\s*\n\s*([^\n]+)", head)
    if m: job["loc"] = job.get("loc") or m.group(1).strip()
    if job.get("age_h") is None and not job.get("group"):   # (retries of pending jobs are not re-aged)
        h = posted_hours(head)
        if h is None:
            return "skip", f"posting date not shown (only jobs < {MAX_HOURS}h old are applied)", []
        if too_old(h):
            return "skip", f"too old: posted {h}h+ ago (limit {MAX_HOURS}h)", []
    if not exp_ok(job.get("exp", "")):
        return "skip", f"asks {job['exp']}, you have {EXPERIENCE}", []

    btns = page.locator("button:not(article button):visible, a:not(article a):visible")
    if has_applied_mark(page) or btns.filter(has_text=re.compile(r"^\s*applied\s*$", re.I)).count() \
            or re.search(r"already applied|applied on", head, re.I):
        if job.get("verify"):                       # an earlier run clicked Apply but could not confirm it
            return "applied", None, []
        return "already", None, []
    ext = btns.filter(has_text=re.compile(r"apply (on|at|via) (the )?(company|website|their|employer)|company site", re.I))
    btn = main_apply_btn(page)
    if not btn.count():
        if ext.count():
            return "manual", ext.first.get_attribute("href") or "", []
        return "skip", "no Apply button (closed / already applied?)", []

    ctx = page.context
    before = len(ctx.pages)
    btn.first.scroll_into_view_if_needed(timeout=5000)
    btn.first.click(timeout=10000)

    used, missing = [], []
    for step in range(6):
        pause(2.5, 4)
        if len(ctx.pages) > before:                    # opened company careers site in a new tab
            newp = ctx.pages[-1]
            site = newp.url
            try: newp.close()
            except Exception: pass
            if "shine.com" not in site:
                return "manual", site, used
        if has_captcha(page) and not wait_human(page, "CAPTCHA after Apply"):
            return "error", ["captcha"], used
        if "shine.com" not in page.url:                # same-tab redirect to company site
            site = page.url
            return "manual", site, used
        if applied_state(page):
            return "applied", None, used
        if logged_out_ui(page):
            if relogged or HEADLESS: return "error", ["captcha"], used
            log("   session expired - logging in again")
            if not (try_password_login(page) or wait_for_manual_login(page)):
                return "error", ["captcha"], used
            return apply_to(page, job, tr, relogged=True)

        fields = [f for f in page.evaluate(JS_FIELDS, DIALOG + ", main form, form") if not f["filled"]]
        if not fields:
            if step == 0: continue                      # give a slow modal one more beat
            # nothing to fill and no confirmation: maybe a "Submit" waiting, else unknown state
            scope = page.locator(DIALOG).last if page.locator(f"{DIALOG}").filter(has=page.locator("button:visible")).count() else None
            send = scope.locator("button:visible").filter(has_text=SEND_RE) if scope else None
            if send is not None and send.count():
                send.last.click(timeout=8000); continue
            return "pending", ["(application not confirmed - open the job and check)"], used

        scope = page.locator(DIALOG).last if page.locator(DIALOG).count() else page
        for f in fields:
            q = f["label"] or f.get("placeholder") or "(unlabelled field)"
            ans = tr.answer_for(q)
            if ans is None:
                if f["required"]: missing.append(q)
                continue
            log(f"    answering: {q[:70]!r} -> {ans!r}")
            if fill_field(scope, f, ans):
                used.append((q, ans))
            elif f["required"]:
                missing.append(q + f"  [saved answer '{ans}' didn't match options: {', '.join(f['options'][:8])}]")
        if missing:
            close = page.locator(f"{DIALOG} button[aria-label*='close' i]:visible")
            if close.count():
                try: close.first.click(timeout=3000)
                except Exception: pass
            return "pending", missing, used
        send = scope.locator("button:visible, input[type=submit]:visible").filter(has_text=SEND_RE)
        if not send.count():
            return "pending", ["(questions filled but no Submit button found - check this job)"], used
        send.last.click(timeout=10000)
    return ("applied", None, used) if applied_state(page) else \
           ("pending", ["(application not confirmed after several steps - check this job)"], used)


# ----------------------------------------------------------------------------- main
def handle(tr, stats, job, res, info, used, retry=False):
    tag = f"   [{job['title'][:45]} @ {(job.get('company') or '')[:25]}]"
    if res == "applied":
        tr.log_job(job, "Applied (answered with your answers)" if used else "Applied", group=job.get("group"))
        if used: tr.log_answers(job, used)
        stats["retried" if retry else "applied"] += 1; log(tag, "APPLIED")
    elif res == "already":                        # applied earlier (by hand / another run) - keep it in the tracker
        tr.log_job(job, "Applied (already applied on Shine)", group=job.get("group"))
        stats["synced"] += 1; log(tag, "already applied - added to tracker")
    elif res == "pending":
        tr.log_job(job, "Pending - " + ("new question, " if retry else "") + "needs your answer", info,
                   group=job.get("group"))
        if not retry: stats["pending"] += 1
        log(tag, "PENDING:", QSEP.join(info)[:200])
    elif res == "manual":
        tr.log_manual(job, info or ""); stats["manual"] += 1; log(tag, "manual (company site)", info or "")
    elif res == "skip":
        tr.log_job(job, f"Skipped - {info}", group=job.get("group"))
        stats["skipped"] += 1; log(tag, "skipped:", info)
    else:
        log(tag, "error:", info)


def tab_worker(n, jobs_q, results_q, tr):
    """Own Playwright instance + own tab in the same logged-in Chrome (Playwright is per-thread)."""
    try:
        with sync_playwright() as pw:
            b = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}", timeout=20000)
            ctx = b.contexts[0]
            p = ctx.new_page()
            pause(n * 2, n * 2 + 2)              # stagger tabs so they don't hit the site at once
            while True:
                job = jobs_q.get()
                if job is None: break
                try:
                    res, info, used = apply_to(p, job, tr)
                except Exception as e:
                    msg = (str(e).splitlines() or [repr(e)])[0]
                    res, info, used = ("error", ["captcha"], []) if "captcha" in msg.lower() else ("error", msg, [])
                    if p.is_closed(): p = ctx.new_page()
                results_q.put((job, res, info, used))
                if res != "skip": pause(4, 8)
            try: p.close()
            except Exception: pass
    except Exception as e:
        log(f"!! tab {n} failed: {(str(e).splitlines() or [repr(e)])[0]}")
        while True:                               # keep answering so the main loop never hangs
            job = jobs_q.get()
            if job is None: break
            results_q.put((job, "error", f"tab {n} down", []))


class TabPool:
    def __init__(self, tr):
        self.jobs_q, self.results_q = queue.Queue(), queue.Queue()
        self.threads = [threading.Thread(target=tab_worker, args=(i, self.jobs_q, self.results_q, tr), daemon=True)
                        for i in range(WORKERS)]
        for t in self.threads: t.start()

    def run(self, jobs, tr, stats, retry=False):
        """Apply to `jobs` WORKERS at a time. Returns True if a CAPTCHA / login problem forced a stop."""
        it, inflight, done, captcha = iter(jobs), 0, False, False
        while True:
            while not done and not captcha and inflight < WORKERS and \
                    stats["applied"] + stats["retried"] + inflight < MAX_APPS:
                job = next(it, None)
                if job is None: done = True; break
                log(f"{'Retry pending' if retry else 'Job'}: {job['title']} @ {job['company']} ({job.get('loc', '')})")
                self.jobs_q.put(job); inflight += 1
            if not inflight: break
            job, res, info, used = self.results_q.get(); inflight -= 1
            if res == "error" and info == ["captcha"]:
                captcha = True; stats["note"] = "Stopped on CAPTCHA / login."; continue
            handle(tr, stats, job, res, info, used, retry=retry)
            tr.save(stats)
        return captcha

    def close(self):
        for _ in self.threads: self.jobs_q.put(None)
        for t in self.threads: t.join(timeout=30)


def filter_cards(cards, tr, seen):
    batch, why = [], {"known": 0, "synced": 0, "title": 0, "old": 0, "exp": 0, "loc": 0}
    for j in cards:
        if j["id"] in tr.known or j["id"] in seen: why["known"] += 1; continue
        if j.get("applied"):                     # Shine shows "Applied" on the card: record it, don't re-apply
            tr.log_job(j, "Applied (already applied on Shine)")
            seen.add(j["id"]); why["known"] += 1; why["synced"] += 1; continue
        h = posted_hours(j["posted"])
        if too_old(h): why["old"] += 1; continue
        if not KW.search(j["title"]) or BAD.search(j["title"]): why["title"] += 1; continue
        if not exp_ok(j["exp"]): why["exp"] += 1; continue
        if j["loc"] and not LOC_OK.search(j["loc"]): why["loc"] += 1; continue
        j["age_h"] = h
        seen.add(j["id"]); batch.append(j)
    return batch, why


def main():
    tr = Tracker(TRACKER)
    stats = {"applied": 0, "pending": 0, "manual": 0, "retried": 0, "skipped": 0, "synced": 0}
    if not Path(CHROME).exists():
        sys.exit(f"Chrome not found at {CHROME} (set SHINE_CHROME_PATH in .env)")

    with sync_playwright() as pw:
        proc, browser, ctx, page = start_chrome(pw)
        pool = None
        try:
            if not login(page):
                stats["note"] = "Stopped: not logged in / CAPTCHA."
                log(stats["note"]); return

            log(f"Applying in {WORKERS} parallel tab(s); max {MAX_APPS} applications; posts < {MAX_HOURS}h; "
                f"{EXPERIENCE} yrs exp.")
            pool = TabPool(tr)

            # ---- 1. retry pending jobs that now have answers
            stop = pool.run(tr.pending_jobs(), tr, stats, retry=True)

            # ---- 2. search each role x location, apply right after each search
            seen = set()
            for q in SEARCHES:
                for loc in LOCATIONS:
                    if stop: break
                    if stats["applied"] + stats["retried"] >= MAX_APPS:
                        log("Reached MAX_APPLICATIONS."); stop = True; break
                    try:
                        cards = collect(page, q, loc)
                    except RuntimeError:
                        stats["note"] = "Stopped on CAPTCHA."; stop = True; break
                    except Exception as e:
                        if page.is_closed(): raise
                        log("   search error:", str(e).splitlines()[0]); continue
                    batch, why = filter_cards(cards, tr, seen)
                    log(f"  '{q}' in {loc or 'all India'}: {len(cards)} listed | already seen {why['known']}, "
                        f"older than {MAX_HOURS}h {why['old']}, title not your role {why['title']}, exp {why['exp']}, location {why['loc']} "
                        f"-> {len(batch)} to apply")
                    if why["synced"]:
                        stats["synced"] += why["synced"]
                        log(f"   {why['synced']} already-applied job(s) added to the tracker")
                        tr.save(stats)
                    if batch:
                        stop = pool.run(batch, tr, stats)
                    pause(1.5, 3)
        except KeyboardInterrupt:
            stats["note"] = "Stopped by user (Ctrl+C)."
            log("!!", stats["note"])
        except Exception as e:
            stats["note"] = f"Stopped: {str(e).splitlines()[0][:120]}"
            log("!!", stats["note"])
        finally:
            if pool: pool.close()
            tr.save(stats)
            try: browser.close()
            except Exception: pass
            try: proc.terminate()
            except Exception: pass
    log("Done:", stats)
    log(f"Tracker: {TRACKER}")


if __name__ == "__main__":
    main()
