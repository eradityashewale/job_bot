#!/usr/bin/env python3
"""
Naukri auto-apply bot (runs locally, no AI tokens needed).

What it does each run:
  1. Logs in (saved browser profile; uses .env credentials only if the session expired).
  2. Searches Naukri for each role slug (Pune + remote), jobs posted in last 1 day, 5 yrs exp.
  3. Skips anything already in your Excel tracker, irrelevant titles, wrong experience/location.
  4. Applies. If a recruiter chatbot asks a question it looks the answer up in your tracker
     ('Questions To Answer' / 'Answered History' / 'Your answer' columns). No saved answer ->
     the job is logged as 'Pending - needs your answer' and the question is added to
     'Questions To Answer' (fill the answer in Excel, next run retries it).
  5. Company-site-only jobs go to 'Manual Apply (Company Site)'.
  6. Updates the Summary sheet.

It never solves CAPTCHAs / OTPs. If one appears, run with HEADLESS=false and solve it
yourself in the window (the script waits), or it stops and tells you.

Setup:  see README.md
"""
import os, re, sys, time, json, datetime, random
from pathlib import Path

from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from copy import copy
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]  # repo root: shared .env and venv
load_dotenv(ROOT / ".env")

EMAIL = os.getenv("NAUKRI_EMAIL", "").strip()
PASSWORD = os.getenv("NAUKRI_PASSWORD", "").strip()
TRACKER = Path(os.getenv("TRACKER_PATH", str(HERE / "Naukri_Job_Applications.xlsx")))
MAX_APPS = int(os.getenv("MAX_APPLICATIONS", "25"))
HEADLESS = os.getenv("HEADLESS", "false").lower() == "true"
PROFILE_DIR = Path(os.getenv("USER_DATA_DIR", str(HERE / "browser_profile")))
EXPERIENCE = int(os.getenv("EXPERIENCE_YEARS", "5"))
CAPTCHA_WAIT = int(os.getenv("CAPTCHA_WAIT_SECONDS", "180"))
LOGIN_WAIT = int(os.getenv("LOGIN_WAIT_SECONDS", "300"))  # time you get to log in manually
MAX_RETRIES = int(os.getenv("MAX_PENDING_RETRIES", "5"))  # answered pending jobs retried per run (0 = none)
SEARCH_PARALLEL = int(os.getenv("SEARCH_PARALLEL", "5"))  # search pages loaded at once (1 = old sequential)

SLUGS = ["python-developer", "backend-developer", "ai-engineer", "machine-learning-engineer",
         "generative-ai-engineer", "llm-engineer", "ai-agent-developer",
         "fastapi-developer", "django-developer", "computer-vision-engineer", "mlops-engineer",
         "data-scientist", "python-backend-developer-fintech"]

KW = re.compile(r"python|backend|back end|back-end|\bai\b|gen ?ai|generative|llm|agent|\bml\b|machine learning|"
                r"mlops|vision|data scien|fastapi|django|\brag\b", re.I)
DATA_ENG = re.compile(r"data[\s_-]*eng|\betl\b|big[\s-]*data|data[\s-]*pipeline|engineer\s*[,/(:-]+\s*data\b", re.I)  # never apply to these roles
BAD = re.compile(DATA_ENG.pattern + r"|\bjava\b|\.net|mern|\bios\b|test|\bqa\b|power ?bi|\bsap\b|snowflake|react|angular|golang|"
                 r"node|frontend|front end|ui engineer|salesforce|android|php|devops engineer", re.I)

ROLE_SHEETS = ["AI Engineer", "ML Engineer", "Python Developer", "Backend Developer", "Data Engineer"]
ROLE_COLS = ["Checked at", "Company", "Job title", "Location", "Experience", "Posted", "Status",
             "Question asked by employer", "Your answer (fill in)", "Job link"]
MANUAL = "Manual Apply (Company Site)"
QSHEET = "Questions To Answer"
HIST = "Answered History"


def now_ist():
    return (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=5, minutes=30)).strftime("%Y-%m-%d %H:%M IST")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def jid(url):
    m = re.search(r"-(\d{9,14})(?:\?|$|#)", url or "")
    return m.group(1) if m else None


def clean_q(s):
    """Strip bot notes so a stored question matches the live one, e.g.
    'Python years answered "4.5" (submitted); NEW question: How many years ...?' -> 'How many years ...?'
    'What is your Notice Period? (same as earlier answered ...)' -> 'What is your Notice Period?'"""
    s = str(s or "")
    if "NEW question:" in s:
        s = s.split("NEW question:")[-1]
    s = re.sub(r"\s*\((?:same as|full question|submitting|answered)[^)]*\)\s*$", "", s, flags=re.I)
    return s.strip()


def norm(s):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", clean_q(s).lower())).strip()


_FILLER = set("a an the of in on for with to do does did you your have has had are is be been "
               "please kindly mention enter provide what how many much total".split())


def _content_words(s):
    """Meaningful words of a normalized question, plurals folded ('years' == 'year')."""
    return frozenset(w[:-1] if len(w) > 3 and w.endswith("s") else w
                     for w in s.split() if w not in _FILLER)


def role_group(title):
    t = title.lower()
    if re.search(r"data scien|machine learning|\bml\b|mlops|computer vision|vision", t): return "ML Engineer"
    if re.search(r"\bai\b|gen ?ai|generative|llm|agent|\brag\b", t): return "AI Engineer"
    if re.search(r"data eng|etl|big data|pipeline", t): return "Data Engineer"
    if re.search(r"backend|back end|back-end|fastapi|django", t): return "Backend Developer"
    return "Python Developer"


# ----------------------------------------------------------------------------- tracker
class Tracker:
    def __init__(self, path):
        self.path = path
        self.wb = openpyxl.load_workbook(path)
        for n in ROLE_SHEETS:
            if n not in self.wb.sheetnames:
                ws = self.wb.create_sheet(n); ws.append(ROLE_COLS)
        if QSHEET not in self.wb.sheetnames:
            ws = self.wb.create_sheet(QSHEET); ws.append(["Company", "Job title", "Question asked", "Your answer (fill in)", "Job link"])
        if MANUAL not in self.wb.sheetnames:
            ws = self.wb.create_sheet(MANUAL)
            ws.append(["Checked at", "Company", "Job title", "Role group", "Location", "Experience", "Posted", "Company website / link", "Done? (Yes/No)"])
        self.known = set()
        for ws in self.wb:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str):
                        self.known.update(re.findall(r"-(\d{9,14})(?:\b|\?)", v))
        self.bank = self._answer_bank()

    def _answer_bank(self):
        bank = {}
        ws = self.wb[QSHEET]
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[2] and r[3] not in (None, ""):
                bank[norm(r[2])] = str(r[3]).strip()
        if HIST in self.wb.sheetnames:
            for r in self.wb[HIST].iter_rows(min_row=2, values_only=True):
                if len(r) >= 4 and r[2] and r[3] not in (None, ""):
                    bank.setdefault(norm(r[2]), str(r[3]).strip())
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                if r[7] and r[8] not in (None, ""):
                    bank.setdefault(norm(r[7]), str(r[8]).strip())
        return bank

    def answer_for(self, question):
        """Same question seen before -> reuse its saved answer. Never guesses: besides an exact
        match, only allows differences in filler words / plurals / punctuation, so
        'AI engineering' can never pick up the answer saved for 'Data engineering'."""
        q = norm(question)
        if not q: return None
        if q in self.bank: return self.bank[q]
        qk = _content_words(q)
        if not qk: return None
        for k, v in self.bank.items():
            if _content_words(k) == qk:
                return v
        return None

    def _append(self, ws, row):
        ws.append(row)
        r = ws.max_row
        if r > 2:
            for c in range(1, len(row) + 1):
                ws.cell(r, c)._style = copy(ws.cell(r - 1, c)._style)

    def log_job(self, job, status, question=None, group=None):
        ws = self.wb[group or role_group(job["title"])]
        row_idx = None
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, 10).value
            if v and jid(str(v)) == job["id"]: row_idx = r; break
        if row_idx:
            ws.cell(row_idx, 7).value = status
            ws.cell(row_idx, 8).value = question
        else:
            self._append(ws, [now_ist(), job["company"], job["title"], job["loc"], job["exp"], job["posted"],
                              status, question, None, job["url"]])
        self.known.add(job["id"])
        if question and status.startswith("Pending"):
            q = self.wb[QSHEET]
            if not any(norm(r[2] or "") == norm(question) and jid(str(r[4] or "")) == job["id"]
                       for r in q.iter_rows(min_row=2, values_only=True)):
                self._append(q, [job["company"], job["title"], question, None, job["url"]])

    def log_manual(self, job):
        self._append(self.wb[MANUAL], [now_ist(), job["company"], job["title"], role_group(job["title"]),
                                       job["loc"], job["exp"], job["posted"], job["url"], None])
        self.known.add(job["id"])

    def pending_jobs(self):
        out = []
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                if str(r[6] or "").startswith("Pending") and r[9] and n != "Data Engineer" and not DATA_ENG.search(str(r[2] or "")):
                    q = r[7] or ""
                    # retry only if we now hold an answer for the stored (last) question
                    last = q.split("NEW question:")[-1].strip() if "NEW question:" in q else q
                    if self.answer_for(last) is not None or (r[8] not in (None, "")):
                        out.append({"id": jid(str(r[9])), "url": str(r[9]), "company": r[1], "title": r[2],
                                    "loc": r[3], "exp": r[4], "posted": r[5], "group": n})
        return out

    def _daily_table(self, s):
        """Day-by-day record in Summary columns D:I, newest day first. Rebuilt every run.
        A job counts on the day it was first found ('Checked at'), with its current status."""
        days = {}
        def bump(day, key):
            d = days.setdefault(day, {"a": 0, "p": 0, "s": 0, "m": 0})
            d[key] += 1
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

        first_col, ncols = 4, 6  # D..I
        for row in s.iter_rows(min_col=first_col, max_col=first_col + ncols - 1):
            for c in row:
                c.value = None; c.font = Font(); c.fill = PatternFill(); c.border = Border()
        head_font = Font(bold=True, color="FFFFFFFF")
        head_fill = PatternFill("solid", fgColor="FF0B6BC2")
        thin = Side(style="thin", color="FFBFBFBF")
        box = Border(left=thin, right=thin, top=thin, bottom=thin)

        s.cell(1, first_col, "Daily record").font = Font(bold=True, size=12)
        heads = ["Date", "Applied", "Pending", "Skipped", "Manual apply", "Total"]
        for i, h in enumerate(heads):
            c = s.cell(3, first_col + i, h)
            c.font, c.fill, c.border = head_font, head_fill, box
            c.alignment = Alignment(horizontal="center")
        r = 4
        tot = [0, 0, 0, 0]
        for day in sorted(days, reverse=True):
            d = days[day]
            vals = [d["a"], d["p"], d["s"], d["m"]]
            tot = [x + y for x, y in zip(tot, vals)]
            for i, v in enumerate([day] + vals + [sum(vals)]):
                c = s.cell(r, first_col + i, v)
                c.border = box
                c.alignment = Alignment(horizontal="center")
            r += 1
        for i, v in enumerate(["All days"] + tot + [sum(tot)]):
            c = s.cell(r, first_col + i, v)
            c.font, c.border = Font(bold=True), box
            c.alignment = Alignment(horizontal="center")
        s.column_dimensions["C"].width = 3
        for col, w in zip("DEFGHI", (13, 10, 10, 10, 14, 9)):
            s.column_dimensions[col].width = w

    def save(self, stats):
        s = self.wb["Summary"] if "Summary" in self.wb.sheetnames else self.wb.create_sheet("Summary", 0)
        cnt = {"a": 0, "p": 0, "s": 0}
        for n in ROLE_SHEETS:
            for r in self.wb[n].iter_rows(min_row=2, values_only=True):
                st = str(r[6] or "")
                if st.startswith("Applied"): cnt["a"] += 1
                elif st.startswith("Pending"): cnt["p"] += 1
                elif st.startswith("Skipped"): cnt["s"] += 1
        man = self.wb[MANUAL].max_row - 1
        msg = (f"{now_ist()} (python bot) - applied {stats['applied']}, pending {stats['pending']}, "
               f"manual {stats['manual']}, retried-ok {stats['retried']}. {stats.get('note', '')}")
        keys = {"Last run": msg, "Applied": cnt["a"], "Pending - needs your answer": cnt["p"],
                "Skipped": cnt["s"], "Manual apply (company site)": man,
                "Total jobs processed": cnt["a"] + cnt["p"] + cnt["s"] + man}
        for row in s.iter_rows():
            if row[0].value in keys: row[1].value = keys.pop(row[0].value)
        for k, v in keys.items(): s.append([k, v])
        self._daily_table(s)
        try:
            self.wb.save(self.path)
        except PermissionError:
            alt = self.path.with_name(self.path.stem + "_new.xlsx")
            self.wb.save(alt)
            log(f"!! Tracker is open in Excel - saved to {alt.name} instead. Close Excel and merge/rename.")


# ----------------------------------------------------------------------------- browser helpers
def pause(a=0.8, b=1.8):
    time.sleep(random.uniform(a, b))


CAPTCHA_FRAMES = ("iframe[src*='recaptcha/api2/bframe'], iframe[src*='recaptcha'][src*='size=normal'], "
                  "iframe[src*='hcaptcha'], iframe[title*='challenge' i], .captcha-container")


def has_captcha(page):
    """True only if a CAPTCHA/OTP is actually VISIBLE. Naukri embeds an invisible reCAPTCHA
    script on normal pages, so searching raw HTML for 'recaptcha' gives false positives."""
    try:
        text = page.inner_text("body", timeout=5000).lower()
    except Exception:
        text = ""
    if any(x in text for x in ("verify you are human", "i'm not a robot", "enter the otp", "otp sent")):
        return True
    try:
        return any(el.is_visible() for el in page.locator(CAPTCHA_FRAMES).all())
    except Exception:
        return False


def wait_human(page, why):
    if HEADLESS:
        log(f"!! {why}. Run with HEADLESS=false to solve it manually. Stopping.")
        return False
    log(f"!! {why}. Solve it in the browser window - waiting up to {CAPTCHA_WAIT}s ...")
    end = time.time() + CAPTCHA_WAIT
    while time.time() < end:
        time.sleep(3)
        if not has_captcha(page): return True
    return False


def has_session(page):
    """Naukri sets the 'nauk_at' auth cookie when you are logged in (expired cookies are not returned)."""
    try:
        return any(c["name"] == "nauk_at" for c in page.context.cookies("https://www.naukri.com"))
    except Exception:
        return False


def looks_logged_out(page):
    """No auth cookie, or the job page offers 'Continue with Google' instead of Apply."""
    if not has_session(page):
        return True
    try:
        return page.locator("button:visible, a:visible").filter(
            has_text=re.compile(r"^\s*Continue with Google\s*$", re.I)).count() > 0
    except Exception:
        return False


def is_logged_in(page):
    page.goto("https://www.naukri.com/mnjuser/homepage", wait_until="domcontentloaded")
    pause(3, 4)
    return has_session(page)


def wait_for_manual_login(page):
    """Open the login page and wait (without touching the page) until you have logged in."""
    page.goto("https://www.naukri.com/nlogin/login", wait_until="domcontentloaded")
    pause(2, 3)
    if EMAIL:
        try:
            page.fill("#usernameField", EMAIL)
            if PASSWORD: page.fill("#passwordField", PASSWORD)
        except Exception:
            pass
    log(f">> NOT LOGGED IN. Please log in to Naukri in the browser window. Waiting up to {LOGIN_WAIT}s ...")
    end = time.time() + LOGIN_WAIT
    while time.time() < end:
        time.sleep(3)
        if page.is_closed(): return False
        if has_session(page):
            pause(3, 4)  # let post-login redirects finish
            log("Login detected - starting to apply.")
            return True
    log("!! Timed out waiting for login.")
    return False


def login(page):
    if is_logged_in(page):
        log("Already logged in (saved session).")
        return True
    if not HEADLESS:
        return wait_for_manual_login(page)
    page.goto("https://www.naukri.com/nlogin/login", wait_until="domcontentloaded")
    pause(2, 3)

    if HEADLESS:  # no window to log in by hand - try saved credentials
        if not EMAIL or not PASSWORD:
            log("!! Not logged in, headless, and NAUKRI_EMAIL / NAUKRI_PASSWORD missing in .env")
            return False
        log("Logging in with .env credentials ...")
        page.fill("#usernameField", EMAIL); pause(0.5, 1)
        page.fill("#passwordField", PASSWORD); pause(0.5, 1)
        page.click("button[type=submit]"); pause(4, 6)
        return is_logged_in(page)


JS_SEARCH = """() => [...document.querySelectorAll('.srp-jobtuple-wrapper')].map(w => {
  const a = w.querySelector('a.title');
  return {title: a?.innerText || '', url: a?.href || '', company: w.querySelector('a.comp-name')?.innerText || '',
          loc: w.querySelector('.locWdth')?.innerText || '', posted: w.querySelector('.job-post-day')?.innerText || ''};
})"""


def search_jobs(page, url):
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=45000)
        page.wait_for_selector(".srp-jobtuple-wrapper", timeout=15000)
    except PWTimeout:
        return []
    pause(1, 2)
    return page.evaluate(JS_SEARCH)


def search_jobs_parallel(ctx, urls, workers):
    """Run search URLs concurrently in `workers` tabs of the same (logged-in) browser context.
    Playwright's sync API is single-threaded, so we fire off navigation in every tab first
    (goto with wait_until='commit' returns as soon as the server responds) and then collect
    results - all tabs load at the same time. Returns a list of job lists, in `urls` order."""
    workers = max(1, min(workers, len(urls)))
    tabs = [ctx.new_page() for _ in range(workers)]
    results = []
    try:
        for i in range(0, len(urls), workers):
            batch = list(zip(tabs, urls[i:i + workers]))
            started = []
            for tab, u in batch:
                try:
                    tab.goto(u, wait_until="commit", timeout=45000)
                    started.append(True)
                except Exception as e:
                    log("   search nav error:", str(e).splitlines()[0]); started.append(False)
            # shared deadline so empty-result pages don't each cost a full timeout in turn
            deadline = time.time() + 25
            for (tab, u), ok in zip(batch, started):
                jobs = []
                if ok:
                    try:
                        tab.wait_for_selector(".srp-jobtuple-wrapper",
                                              timeout=max(1000, int((deadline - time.time()) * 1000)))
                        tab.wait_for_timeout(1000)  # let the rest of the list render
                        jobs = tab.evaluate(JS_SEARCH)
                    except PWTimeout:
                        pass
                    except Exception as e:
                        log("   search error:", str(e).splitlines()[0])
                results.append(jobs)
            log(f"   searched {min(i + workers, len(urls))}/{len(urls)} pages")
            pause(1, 2)
    finally:
        for tab in tabs:
            try: tab.close()
            except Exception: pass
    return results


def exp_ok(title_text):
    m = re.search(r"(\d+)\s*(?:to|-)\s*(\d+)\s*years", title_text)
    return bool(m) and int(m.group(1)) <= EXPERIENCE <= int(m.group(2))


def loc_ok(blob):
    b = blob.lower()
    return "pune" in b or "remote" in b or "work from home" in b


# chatbot messages that are not questions (greeting / errors / thanks)
NOT_A_QUESTION = re.compile(r"thank you for showing interest|kindly answer all the recruiter|"
                            r"something went wrong|please try again later|thank you for your response", re.I)


def _last_bot_msg(page):
    msgs = page.eval_on_selector_all("[class*=botMsg]", "els => els.map(e => e.innerText.trim()).filter(Boolean)")
    msgs = [m for m in msgs if not NOT_A_QUESTION.search(m)]
    return msgs[-1] if msgs else ""


def bot_question(page, timeout=8):
    """Return the latest real chatbot question. Waits until it has rendered (skips the
    'Hi <name>, thank you for showing interest...' greeting) and its text has stopped changing,
    so the full question is captured instead of the greeting or a half-typed line."""
    end = time.time() + timeout
    last, stable = "", 0
    while time.time() < end:
        try:
            cur = _last_bot_msg(page)
        except Exception:
            cur = ""
        if cur and cur == last:
            stable += 1
            if stable >= 2:  # unchanged for ~0.8s -> fully rendered
                return cur
        else:
            stable = 0
        last = cur
        page.wait_for_timeout(400)
    return last


def chat_open(page):
    return page.locator("[class*=chatbot] div.textArea").count() > 0 or \
           page.locator("[class*=chatbot] [class*=chipsContainer], [class*=chatbot] .ssrc__radio-btn-container").count() > 0


def applied_ok(page):
    return "Apply Confirmation" in page.title() or "saveApply" in page.url


def wait_until(page, cond, timeout):
    """Poll `cond()` until it is true or `timeout` seconds pass - instead of fixed long sleeps."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            if cond(): return True
        except Exception:
            if page.is_closed(): raise
        page.wait_for_timeout(400)
    return False


JOB_READY = ("#apply-button:visible, button.apply-button:visible, #company-site-button:visible, "
             "#already-applied, .already-applied")


def open_job(page, url):
    page.goto(url, wait_until="domcontentloaded", timeout=45000)
    wait_until(page, lambda: page.locator(JOB_READY).count() > 0, 12)
    pause(0.5, 1)


def bot_msg_count(page):
    return page.locator("[class*=botMsg]").count()


def wait_bot_reply(page, before):
    """After answering: wait for the next chatbot question or the apply confirmation."""
    wait_until(page, lambda: applied_ok(page) or bot_msg_count(page) > before or not chat_open(page), 8)
    pause(0.4, 0.8)


def send_text(page, text):
    before = bot_msg_count(page)
    box = page.locator("[class*=chatbot] div.textArea").first
    box.click()
    page.keyboard.type(text, delay=15)
    pause(0.3, 0.6)
    page.locator("[class*=chatbot] .sendMsg").first.click()
    wait_bot_reply(page, before)


def pick_option(page, answer):
    """For Yes/No or choice questions: click the option whose text equals the saved answer."""
    for sel in ("[class*=chatbot] label", "[class*=chatbot] .chip", "[class*=chatbot] [class*=radio] label",
                "[class*=chatbot] [class*=checkbox] label", "[class*=chatbot] li"):
        for el in page.locator(sel).all():
            try:
                if norm(el.inner_text()) == norm(answer):
                    before = bot_msg_count(page)
                    el.click(); pause(0.3, 0.6)
                    btn = page.locator("[class*=chatbot] .sendMsg").first
                    if btn.count(): btn.click()
                    wait_bot_reply(page, before)
                    return True
            except Exception:
                pass
    return False


def apply_to(page, job, tr, retry=False):
    """Returns ('applied'|'pending'|'manual'|'skip'|'error', question).
    retry=True: job already passed the experience/location filters on an earlier run."""
    open_job(page, job["url"])
    if has_captcha(page) and not wait_human(page, "CAPTCHA on job page"):
        return "error", "captcha"
    if looks_logged_out(page):  # session expired mid-run
        if HEADLESS or not wait_for_manual_login(page):
            return "error", "captcha"  # stops the run
        open_job(page, job["url"])
    head = page.title() + " " + (page.locator("h1").first.inner_text() if page.locator("h1").count() else "")
    body = page.inner_text("body")[:1500]
    if re.search(r"already applied", body, re.I):
        return "skip", "already applied"
    if not retry and not exp_ok(page.title() + " " + body[:600]):
        return "skip", "experience range excludes %d yrs" % EXPERIENCE
    if not retry and not loc_ok(page.title() + " " + body[:600]):
        return "skip", "not Pune/Remote"
    # Naukri can render hidden duplicate buttons - only use visible ones
    apply_btn = page.locator("#apply-button:visible, button.apply-button:visible")
    has_apply = apply_btn.count() > 0
    has_site = page.locator("#company-site-button:visible").count() > 0
    if has_site and not has_apply:
        return "manual", None
    if not has_apply:
        if page.locator("#already-applied, .already-applied").count():
            return "skip", "already applied"
        return "skip", "no visible apply button (already applied / expired?)"
    apply_btn.first.scroll_into_view_if_needed(timeout=5000)
    apply_btn.first.click(timeout=10000)
    wait_until(page, lambda: applied_ok(page) or chat_open(page), 10)
    pause(0.8, 1.2)  # let the first chatbot question render
    for _ in range(8):  # up to 8 chatbot questions
        if applied_ok(page): return "applied", None
        if not chat_open(page):
            wait_until(page, lambda: applied_ok(page), 4)
            return ("applied", None) if applied_ok(page) else ("error", "no confirmation")
        q = bot_question(page)
        ans = tr.answer_for(q) if q else None
        if ans is None:
            return "pending", q or "(question not captured)"
        log(f"    answering: {q[:70]!r} -> {ans!r}")
        if page.locator("[class*=chatbot] div.textArea").count():
            send_text(page, ans)
        elif not pick_option(page, ans):
            return "pending", q
    return ("applied", None) if applied_ok(page) else ("pending", bot_question(page))


# ----------------------------------------------------------------------------- main
def main():
    if not TRACKER.exists():
        sys.exit(f"Tracker not found: {TRACKER}  (set TRACKER_PATH in .env)")
    tr = Tracker(TRACKER)
    stats = {"applied": 0, "pending": 0, "manual": 0, "retried": 0, "skipped": 0}
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(str(PROFILE_DIR), headless=HEADLESS,
                                                   viewport={"width": 1280, "height": 850},
                                                   args=["--disable-blink-features=AutomationControlled",
                                                         # keep background tabs loading at full speed
                                                         "--disable-background-timer-throttling",
                                                         "--disable-renderer-backgrounding",
                                                         "--disable-backgrounding-occluded-windows"])
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            if not login(page):
                stats["note"] = "Stopped: login failed / CAPTCHA."
                tr.save(stats); log(stats["note"]); return

            # ---- 1. discover new jobs (fresh jobs first - they matter most)
            found = {}
            urls = []
            for s in SLUGS:
                urls.append(f"https://www.naukri.com/{s}-jobs-in-pune?experience={EXPERIENCE}&jobAge=1")
                urls.append(f"https://www.naukri.com/{s}-jobs?experience={EXPERIENCE}&jobAge=1&wfhType=2")
            log(f"Searching {len(urls)} pages, {SEARCH_PARALLEL} at a time ...")
            t0 = time.time()
            for jobs in search_jobs_parallel(ctx, urls, SEARCH_PARALLEL):
                for j in jobs:
                    i = jid(j["url"])
                    if not i or i in tr.known or i in found: continue
                    if not KW.search(j["title"]) or BAD.search(j["title"]): continue
                    j["id"] = i; found[i] = j
            log(f"{len(found)} new candidate jobs (search took {time.time() - t0:.0f}s)")

            # ---- 2. apply to new jobs
            stopped = False
            for job in found.values():
                if stats["applied"] + stats["retried"] >= MAX_APPS:
                    log("Reached MAX_APPLICATIONS."); break
                log(f"Job: {job['title']} @ {job['company']}")
                try:
                    res, info = apply_to(page, job, tr)
                except Exception as e:
                    if page.is_closed(): raise
                    log("   error:", str(e).splitlines()[0]); continue
                job["exp"] = re.search(r"(\d+ to \d+) years", page.title()).group(1).replace(" to ", "-") + " yrs" \
                    if re.search(r"(\d+ to \d+) years", page.title()) else ""
                if res == "applied":
                    tr.log_job(job, "Applied"); stats["applied"] += 1; log("   APPLIED")
                elif res == "pending":
                    tr.log_job(job, "Pending - needs your answer", info); stats["pending"] += 1; log("   PENDING:", info)
                elif res == "manual":
                    tr.log_manual(job); stats["manual"] += 1; log("   manual (company site)")
                elif res == "skip":
                    stats["skipped"] += 1; tr.known.add(job["id"]); log("   skipped:", info)
                elif info == "captcha":
                    stats["note"] = "Stopped on CAPTCHA."; stopped = True; break
                tr.save(stats)
                pause(1, 2)

            # ---- 3. retry pending jobs you have answered since (capped - set MAX_PENDING_RETRIES=0 to skip)
            pending = [] if stopped else tr.pending_jobs()[:MAX_RETRIES]
            if pending:
                log(f"Retrying {len(pending)} answered pending job(s) (MAX_PENDING_RETRIES={MAX_RETRIES})")
            for job in pending:
                if stats["applied"] + stats["retried"] >= MAX_APPS: break
                log(f"Retry pending: {job['title']} @ {job['company']}")
                try:
                    res, info = apply_to(page, job, tr, retry=True)
                except Exception as e:
                    if page.is_closed(): raise
                    log("   error:", str(e).splitlines()[0]); continue
                if res == "applied":
                    tr.log_job(job, "Applied (answered with your answers)", group=job["group"]); stats["retried"] += 1
                    log("   APPLIED")
                elif res == "pending":
                    tr.log_job(job, "Pending - new question, needs your answer", info, group=job["group"])
                    log("   still PENDING:", info)
                elif res == "skip":
                    tr.log_job(job, "Skipped - " + info, group=job["group"]); log("   skipped:", info)
                elif res == "error" and info == "captcha":
                    break
                tr.save(stats)
        except Exception as e:
            if not page.is_closed(): raise
            stats["note"] = "Stopped: browser window was closed."
            log("!! Browser window was closed - saving progress and stopping.")
        finally:
            tr.save(stats)
            try:
                ctx.close()
            except Exception:
                pass  # browser already gone
    log("Done:", stats)


def start_watchdog(minutes):
    """Hard-stop the run after `minutes` of wall-clock time. If the PC goes to standby mid-run,
    the process can hang for hours and Task Scheduler then skips every later run."""
    import threading
    start = time.time()

    def watch():
        while True:
            time.sleep(30)
            if time.time() - start > minutes * 60:
                log(f"!! Watchdog: run exceeded {minutes} min - exiting so the next scheduled run can start.")
                os._exit(3)
    threading.Thread(target=watch, daemon=True).start()


if __name__ == "__main__":
    start_watchdog(int(os.getenv("MAX_RUN_MINUTES", "25")))
    main()
