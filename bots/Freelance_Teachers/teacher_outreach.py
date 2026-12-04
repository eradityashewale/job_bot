#!/usr/bin/env python3
"""
LinkedIn teacher outreach bot (freelance services for educators). Follows RUNBOOK.md.

Each run:
  1. Accepted invites: for rows with Invite Status "Invite Sent", opens the profile. If it is now 1st degree,
     marks it Accepted and sends ONE short, personalised message offering the services.
  2. Replies: for rows already messaged, opens the conversation and records any reply from them.
     It never answers. Replies are listed in the summary for you.
  3. New invites: at most TEACH_MAX_INVITES_PER_RUN (3) per run and TEACH_MAX_INVITES_PER_DAY (20) per day.
     It rotates search keywords across subjects and platforms, and sends invites without a note.
  4. Stops at once on a weekly invitation limit, CAPTCHA or verification, restriction warning or sign-in page.
     It never types passwords.

Tracker: Teacher_Outreach_Tracker.xlsx, sheet "Teachers". The file is edited in place, never rebuilt.
Nobody is invited or messaged twice: the Profile URL is checked first.

Usage:
  python teacher_outreach.py --dry-run     checks and logs everything, clicks no Connect or Send
  python teacher_outreach.py               live run
  python teacher_outreach.py --skip-invites    only accepted-invite messages and replies
"""
import argparse, datetime, json, os, random, re, subprocess, sys, threading, time, urllib.parse, urllib.request
from pathlib import Path

from dotenv import load_dotenv
import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]  # repo root: shared .env and venv
load_dotenv(ROOT / ".env")


def E(name, default=""):
    return os.getenv("TEACH_" + name, default).strip() or default


TRACKER = Path(E("TRACKER_PATH", str(HERE / "Teacher_Outreach_Tracker.xlsx")))
STATE = Path(E("STATE_PATH", str(HERE / "teacher_state.json")))
PROFILE_DIR = Path(E("USER_DATA_DIR", str(HERE / "teacher_profile")))
CHROME = E("CHROME_PATH", r"C:\Program Files\Google\Chrome\Application\chrome.exe")
CDP_PORT = int(E("CDP_PORT", "9251"))
SENDER = E("SENDER_NAME", "Aditya")

MAX_INVITES_RUN = int(E("MAX_INVITES_PER_RUN", "3"))
MAX_INVITES_DAY = int(E("MAX_INVITES_PER_DAY", "20"))
MAX_PROFILE_CHECKS = int(E("MAX_PROFILE_CHECKS", "25"))   # "Invite Sent" profiles opened per run
MAX_REPLY_CHECKS = int(E("MAX_REPLY_CHECKS", "25"))       # conversations opened per run
MAX_CONNECT_FAILURES = int(E("MAX_CONNECT_FAILURES", "3"))  # stop after this many invite popups fail in a row
LOGIN_WAIT = int(E("LOGIN_WAIT_SECONDS", "600"))
MAX_RUN_MINUTES = int(E("MAX_RUN_MINUTES", "40"))

SHEET = "Teachers"
COLS = ["Date Found", "Name", "LinkedIn Profile URL", "Platform", "Subject(s)", "Headline / Role", "Location",
        "Other Channels (YouTube/Insta)", "Invite Status", "Invite Sent Date", "Accepted Date", "Message Sent?",
        "Message Date", "Message Text", "Services Pitched", "Their Reply", "Lead Status", "Next Follow-up", "Notes"]

SERVICES_PITCHED = "YouTube thumbnails; Instagram management; website; {content} content"

# Rotated one after another across runs (position kept in teacher_state.json).
KEYWORDS = [s.strip() for s in E("KEYWORDS", ",".join([
    "physics educator unacademy", "chemistry teacher physics wallah", "mathematics educator vedantu",
    "biology NEET educator", "JEE maths faculty", "english teacher youtube", "accountancy commerce educator",
    "UPSC educator unacademy", "economics teacher online", "computer science teacher youtube",
    "chemistry faculty allen", "physics faculty aakash", "maths tutor byjus", "science teacher youtube channel",
    "NEET physics faculty", "CA foundation educator", "hindi teacher online classes", "SSC maths educator",
    "class 10 science teacher", "olympiad maths coach",
])).split(",") if s.strip()]

PLATFORMS = [("physics wallah", "Physics Wallah"), ("physicswallah", "Physics Wallah"), ("pw vidyapeeth", "Physics Wallah"),
             ("unacademy", "Unacademy"), ("vedantu", "Vedantu"), ("byju", "BYJU'S"), ("aakash", "Aakash"),
             ("allen", "Allen"), ("motion", "Motion"), ("adda247", "Adda247"), ("testbook", "Testbook"),
             ("youtube", "YouTube"), ("toppr", "Toppr"), ("khan academy", "Khan Academy")]
SUBJECTS = [("physics", "Physics"), ("chemistry", "Chemistry"), ("biology", "Biology"), ("botany", "Biology"),
            ("zoology", "Biology"), ("math", "Mathematics"), ("english", "English"), ("hindi", "Hindi"),
            ("economics", "Economics"), ("accountancy", "Accountancy"), ("commerce", "Commerce"),
            ("computer science", "Computer Science"), ("coding", "Computer Science"), ("history", "History"),
            ("geography", "Geography"), ("polity", "Polity"), ("upsc", "UPSC"), ("reasoning", "Reasoning"),
            ("science", "Science")]
TEACHER_WORDS = re.compile(r"\b(teach|teacher|educator|faculty|tutor|professor|lecturer|mentor|coach|trainer|"
                           r"instructor|academic|edtech|youtuber|sir|classes)", re.I)

BLOCK_TEXT = re.compile(r"weekly invitation limit|reached the weekly limit|you.ve reached the weekly|"
                        r"account (?:has been |is )?(?:temporarily )?restricted|unusual activity|"
                        r"quick security check|verify (?:that )?you.re (?:a )?human|let.s do a quick", re.I)


class Stop(Exception):
    """LinkedIn showed a limit, check or sign-in page: the run ends right away."""


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def pause(a=1.5, b=3.5):
    time.sleep(random.uniform(a, b))


def today():
    return datetime.date.today().isoformat()


def norm_url(u):
    """https://www.linkedin.com/in/some-one-123/?x=y -> https://www.linkedin.com/in/some-one-123/"""
    m = re.search(r"linkedin\.com/in/([^/?#]+)", u or "", re.I)
    return f"https://www.linkedin.com/in/{urllib.parse.unquote(m.group(1)).lower()}/" if m else ""


def squash(s):
    return re.sub(r"\s+", " ", s or "").strip()


def safe_cell(v):
    """Profile text is written by strangers: never let it run as an Excel formula."""
    if isinstance(v, str):
        v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v)[:32000]
        if v[:1] in ("=", "+", "-", "@"):
            return "'" + v
    return v


def find_all(text, table):
    t, out = (text or "").lower(), []
    for key, label in table:
        if key in t and label not in out:
            out.append(label)
    return out


def first_name(name):
    parts = [p for p in re.split(r"\s+", re.sub(r"[^\w\s.'-]", " ", name or "")) if p]
    parts = [p for p in parts if p.rstrip(".").lower() not in ("dr", "prof", "mr", "mrs", "ms", "er", "ca")]
    return parts[0] if parts else "there"


# ----------------------------------------------------------------------------- tracker
class Tracker:
    def __init__(self, path):
        if not path.exists():
            sys.exit(f"Tracker not found: {path}")
        self.path = path
        try:
            self.wb = openpyxl.load_workbook(path)
        except PermissionError:
            sys.exit("Close Teacher_Outreach_Tracker.xlsx in Excel and run again.")
        self.ws = self.wb[SHEET]
        head = [c.value for c in self.ws[1]]
        missing = [c for c in COLS if c not in head]
        if missing:
            sys.exit(f"Tracker sheet '{SHEET}' is missing columns: {missing}")
        self.col = {name: head.index(name) + 1 for name in COLS}

    def get(self, r, name):
        v = self.ws.cell(r, self.col[name]).value
        return "" if v is None else str(v).strip()

    def set(self, r, name, value):
        self.ws.cell(r, self.col[name]).value = safe_cell(value)

    def rows(self):
        return [r for r in range(2, self.ws.max_row + 1) if self.get(r, "LinkedIn Profile URL") or self.get(r, "Name")]

    def known_urls(self):
        return {norm_url(self.get(r, "LinkedIn Profile URL")) for r in self.rows()} - {""}

    def invites_today(self):
        return sum(1 for r in self.rows() if self.get(r, "Invite Sent Date")[:10] == today())

    def add(self, values):
        r = max(self.rows(), default=1) + 1
        for k, v in values.items():
            self.set(r, k, v)
        return r

    def save(self):
        for attempt in range(3):
            try:
                self.wb.save(self.path)
                return
            except PermissionError:
                log("!! Tracker is open in Excel. Close it; retrying in 15s ...")
                time.sleep(15)
        sys.exit("!! Could not save the tracker (still open in Excel).")


def load_state():
    try:
        return json.loads(STATE.read_text(encoding="utf-8"))
    except Exception:
        return {"keyword_index": 0}


def save_state(state):
    STATE.write_text(json.dumps(state, indent=2), encoding="utf-8")


# ----------------------------------------------------------------------------- message
def build_message(name, subject, platform):
    found = find_all(subject, SUBJECTS)
    subj = found[0] if found else ""
    content = {"Mathematics": "maths", "Physics": "physics/maths", "Chemistry": "chemistry", "Biology": "biology",
               "UPSC": "UPSC practice", "": "maths and science"}.get(subj, subj.lower())
    who = f"{subj if subj.isupper() else subj.lower()} educators" if subj else "educators"
    where = f" on {platform.split('(')[0].split(',')[0].strip()}" if platform else ""
    msg = (f"Hi {first_name(name)}, thanks for connecting! I'm {SENDER}, a freelancer who works with {who}{where}. "
           f"I design YouTube thumbnails, manage and grow Instagram pages, build personal websites, and create "
           f"{content} question banks and worksheets. Would any of these help your teaching right now?")
    return msg, SERVICES_PITCHED.format(content=content)


# ----------------------------------------------------------------------------- browser
def start_chrome(pw):
    """Open real Chrome with its own profile and attach, so normal and Google sign-in both work."""
    if not Path(CHROME).exists():
        sys.exit(f"Chrome not found at {CHROME} (set TEACH_CHROME_PATH in .env)")
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    def port_up():
        try:
            urllib.request.urlopen(f"http://127.0.0.1:{CDP_PORT}/json/version", timeout=1)
            return True
        except Exception:
            return False

    if port_up():
        sys.exit("!! The teacher bot's Chrome window is already open. Close it and try again.")
    proc = subprocess.Popen([CHROME, f"--remote-debugging-port={CDP_PORT}", f"--user-data-dir={PROFILE_DIR}",
                             "--no-first-run", "--no-default-browser-check", "--window-size=1300,900", "about:blank"])
    for _ in range(40):
        if port_up():
            break
        time.sleep(0.5)
    else:
        proc.terminate()
        sys.exit(f"!! Chrome started but could not be attached. Close other windows using {PROFILE_DIR.name}.")
    browser = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}", timeout=20000)
    ctx = browser.contexts[0] if browser.contexts else browser.new_context()
    return proc, browser, ctx, ctx.pages[0] if ctx.pages else ctx.new_page()


def has_session(page):
    try:
        return any(c["name"] == "li_at" for c in page.context.cookies("https://www.linkedin.com"))
    except Exception:
        return False


def check_blockers(page):
    """Raise Stop on a sign-in page, security check, restriction or invitation limit."""
    url = page.url
    if re.search(r"/checkpoint/|/challenge|captcha", url, re.I):
        raise Stop(f"LinkedIn security check / verification ({url})")
    if re.search(r"/login|/authwall|/uas/", url, re.I):
        raise Stop("LinkedIn sign-in page shown (session expired)")
    try:
        text = page.locator("body").inner_text(timeout=5000)
    except Exception:
        return
    m = BLOCK_TEXT.search(text)
    if m:
        raise Stop(f"LinkedIn warning on page: \"{m.group(0)}\"")


def go(page, url):
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    pause(3, 5)
    check_blockers(page)


def login(page):
    page.goto("https://www.linkedin.com/feed/", wait_until="domcontentloaded", timeout=60000)
    pause(3, 4)
    if has_session(page) and "/feed" in page.url:
        log("Already logged in (saved session).")
        return True
    if re.search(r"/checkpoint/|/challenge", page.url):
        raise Stop("LinkedIn security check on start")
    log(f">> Please log in to LinkedIn in the Chrome window (first run only). Waiting up to {LOGIN_WAIT}s ...")
    if "/login" not in page.url:
        page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded", timeout=60000)
    end = time.time() + LOGIN_WAIT
    while time.time() < end:
        time.sleep(3)
        if has_session(page) and not re.search(r"/login|/checkpoint|/challenge", page.url):
            pause(2, 3)
            return True
    return False


def top_card(page):
    card = page.locator("main section").first
    try:
        card.wait_for(timeout=15000)
    except Exception:
        pass
    return card


def read_profile(page):
    card = top_card(page)
    try:
        text = card.inner_text(timeout=8000)
    except Exception:
        text = ""
    name = ""
    h1 = page.locator("main h1").first
    if h1.count():
        name = squash(h1.inner_text())
    lines = [squash(x) for x in text.split("\n") if squash(x)]
    headline, location = "", ""
    for i, ln in enumerate(lines):
        if ln == name and i + 1 < len(lines):
            rest = [x for x in lines[i + 1:] if not re.fullmatch(r"[·•]?\s*(1st|2nd|3rd\+?)|He/Him|She/Her|They/Them", x)]
            headline = rest[0] if rest else ""
            break
    loc = page.locator("main section .text-body-small.inline.t-black--light.break-words").first
    if loc.count():
        location = squash(loc.inner_text())
    m = re.search(r"(?:^|[\s·•])(1st|2nd|3rd\+?)\b", text)
    degree = m.group(1) if m else ""
    channels = sorted(set(re.findall(r"(?:youtube\.com|youtu\.be|instagram\.com)/[\w@./-]+", page.content(), re.I)))[:3]
    return {"name": name, "headline": headline, "location": location, "degree": degree,
            "pending": bool(re.search(r"\bPending\b", text)), "channels": "; ".join(channels), "text": text}


def first_visible(loc):
    for i in range(min(loc.count(), 6)):
        el = loc.nth(i)
        try:
            if el.is_visible():
                return el
        except Exception:
            pass
    return None


def click_connect(page, dry_run):
    """Profile -> Connect (or More -> Connect) -> Send without a note. Returns (ok, note)."""
    card = top_card(page)
    # Old layout: aria-label "Invite X to connect". New layout: plain text "Connect".
    connect = re.compile(r"to connect|^\s*Connect\s*$", re.I)
    btn = (first_visible(card.get_by_role("button", name=connect))
           or first_visible(card.get_by_role("link", name=connect)))
    if not btn:
        more = first_visible(card.get_by_role("button", name=re.compile(r"^\s*More\b|More actions", re.I)))
        if not more:
            return False, f"no Connect or More button (page saved: {dump_debug(page, 'connect')})"
        more.click()
        pause(1, 2)
        btn = (first_visible(page.get_by_role("menuitem", name=connect))
               or first_visible(page.locator('[role="menu"], .artdeco-dropdown__content').get_by_text(connect))
               or first_visible(page.locator('[aria-label*="to connect" i]')))
        if not btn:
            page.keyboard.press("Escape")
            return False, "Connect not offered (Follow-only profile?)"
    if dry_run:
        return True, "dry run: Connect found, not clicked"
    start_url = page.url
    btn.click()
    # The invite popup can be a dialog, a shadow-DOM modal or a separate /preload/custom-invite page,
    # and it can take a few seconds. Role locators find the button in all of these.
    send_names = re.compile(r"^\s*(Send without a note|Send now|Send invitation|Send)\s*$", re.I)
    for _ in range(20):                       # up to ~10 s
        time.sleep(0.5)
        check_blockers(page)
        if page.get_by_role("textbox", name=re.compile("email", re.I)).count():
            page.keyboard.press("Escape")
            return False, "LinkedIn asks for their email to connect; skipped"
        send = first_visible(page.get_by_role("button", name=send_names))
        if send:
            send.click()
            pause(2, 4)
            check_blockers(page)
            return True, "invite sent without note"
        if invite_pending(page):              # some profiles send straight away, with no popup
            return True, "invite sent (no popup)"
    debug = dump_debug(page, "connect")
    page.keyboard.press("Escape")
    if page.url != start_url:
        page.go_back()
    return False, f"invite popup had no Send button (page saved: {debug})"


def invite_pending(page):
    """True when the profile now shows the invite as pending."""
    try:
        return bool(first_visible(top_card(page).locator('button[aria-label*="Pending" i], a[aria-label*="Pending" i], '
                                                          'button:has-text("Pending")')))
    except Exception:
        return False


def dump_debug(page, tag):
    """Save the page HTML and a screenshot to logs/, so a changed LinkedIn layout can be fixed."""
    folder = HERE / "logs"
    folder.mkdir(exist_ok=True)
    base = folder / f"teacher_{tag}_debug"
    try:
        base.with_suffix(".html").write_text(page.content(), encoding="utf-8")
        page.screenshot(path=str(base.with_suffix(".png")))
    except Exception:
        pass
    return base.name + ".png"


def open_chat(page):
    """Click the profile's Message button and return (message box, problem)."""
    name = re.compile(r"^\s*Message\b", re.I)   # matches the visible text "Message" or aria-label "Message Akash"
    btn = (first_visible(top_card(page).get_by_role("button", name=name))
           or first_visible(top_card(page).get_by_role("link", name=name))
           or first_visible(page.locator("main").get_by_role("button", name=name))
           or first_visible(page.locator("main").get_by_role("link", name=name)))
    if not btn:
        return None, f"no Message button (page saved: {dump_debug(page, 'message')})"
    btn.click()
    # The chat opens as a pop-up at the bottom right, or as the full /messaging/ page. Wait up to ~10 s.
    for _ in range(20):
        time.sleep(0.5)
        check_blockers(page)
        box = first_visible(page.locator('.msg-form__contenteditable, div[contenteditable="true"][role="textbox"], '
                                         'div[contenteditable="true"][aria-label*="message" i]'))
        if box:
            pause(1.5, 2.5)   # let earlier messages in the conversation load
            return box, ""
    return None, f"Message clicked but no message box (page saved: {dump_debug(page, 'message')})"


def close_chats(page):
    for b in page.locator('button[aria-label*="Close your conversation" i], '
                          'button.msg-overlay-bubble-header__control--close-btn').all()[:5]:
        try:
            if b.is_visible():
                b.click()
                pause(0.5, 1)
        except Exception:
            pass


def their_messages(page):
    """Texts of messages the other person sent in the open conversation."""
    out = []
    for item in page.locator(".msg-s-event-listitem--other .msg-s-event-listitem__body").all()[-10:]:
        try:
            t = squash(item.inner_text())
            if t:
                out.append(t)
        except Exception:
            pass
    return out


def send_message(page, text, dry_run):
    box, problem = open_chat(page)
    if not box:
        return False, problem
    if their_messages(page) or page.locator(".msg-s-event-listitem").count():
        close_chats(page)
        return False, "conversation already exists; not messaging twice"
    if dry_run:
        close_chats(page)
        return True, "dry run: message not sent"
    box.click()
    page.keyboard.insert_text(text)   # one paste, so no duplicated keystrokes
    pause(1, 2)
    typed = squash(box.inner_text())
    if typed != squash(text):
        page.keyboard.press("Control+A")
        page.keyboard.press("Delete")
        close_chats(page)
        return False, "message box text did not match; nothing sent"
    send = (first_visible(page.locator("button.msg-form__send-button, button.msg-form__send-btn"))
            or first_visible(page.get_by_role("button", name=re.compile(r"^\s*Send\s*$", re.I))))
    if not send:
        close_chats(page)
        return False, "no Send button"
    send.click()
    pause(2, 3)
    check_blockers(page)
    close_chats(page)
    return True, "sent"


# ----------------------------------------------------------------------------- steps
def step_accepted(page, tr, dry_run, stats):
    # "Accepted" without a message happens after a dry run or a failed send: it gets its message now.
    rows = [r for r in tr.rows() if tr.get(r, "Invite Status") in ("Invite Sent", "Accepted")
            and tr.get(r, "Message Sent?") != "Yes"]
    log(f"Step 1: {len(rows)} pending invites to check (max {MAX_PROFILE_CHECKS}).")
    for r in rows[:MAX_PROFILE_CHECKS]:
        url = norm_url(tr.get(r, "LinkedIn Profile URL"))
        if not url:
            continue
        go(page, url)
        p = read_profile(page)
        name = tr.get(r, "Name") or p["name"]
        if p["degree"] != "1st":
            log(f"  {name}: still {p['degree'] or 'not connected'}")
            continue
        log(f"  {name}: accepted")
        tr.set(r, "Invite Status", "Accepted")
        tr.set(r, "Accepted Date", today())
        if p["channels"] and not tr.get(r, "Other Channels (YouTube/Insta)"):
            tr.set(r, "Other Channels (YouTube/Insta)", p["channels"])
        tr.save()
        stats["accepted"] += 1
        subject = tr.get(r, "Subject(s)") or ", ".join(find_all(p["headline"] + " " + p["text"], SUBJECTS))
        msg, pitched = build_message(name, subject, tr.get(r, "Platform"))
        ok, note = send_message(page, msg, dry_run)
        log(f"    message: {note}")
        if ok and not dry_run:
            tr.set(r, "Message Sent?", "Yes")
            tr.set(r, "Message Date", today())
            tr.set(r, "Message Text", msg)
            tr.set(r, "Services Pitched", pitched)
            tr.set(r, "Lead Status", "Messaged")
            stats["messages"] += 1
        elif not ok:
            tr.set(r, "Notes", (tr.get(r, "Notes") + f"; {today()} message not sent: {note}").strip("; "))
        tr.save()
        pause(4, 8)


def step_replies(page, tr, stats):
    rows = [r for r in tr.rows() if tr.get(r, "Message Sent?") == "Yes"
            and tr.get(r, "Lead Status") in ("Messaged", "Follow-up", "")]
    log(f"Step 2: checking {min(len(rows), MAX_REPLY_CHECKS)} conversations for replies.")
    for r in rows[:MAX_REPLY_CHECKS]:
        url = norm_url(tr.get(r, "LinkedIn Profile URL"))
        if not url:
            continue
        go(page, url)
        box, problem = open_chat(page)
        if not box:
            log(f"  {tr.get(r, 'Name')}: {problem}")
            continue
        replies = their_messages(page)
        close_chats(page)
        name = tr.get(r, "Name")
        if replies:
            reply = " | ".join(replies)[:2000]
            if reply != tr.get(r, "Their Reply"):
                tr.set(r, "Their Reply", reply)
                tr.set(r, "Lead Status", "Replied")
                tr.save()
            stats["replies"].append(f"{name}: {reply[:160]}")
            log(f"  {name} replied: {reply[:120]}")
        pause(3, 6)
    # Replies recorded on earlier runs and still waiting for you.
    for r in tr.rows():
        if tr.get(r, "Lead Status") == "Replied":
            line = f"{tr.get(r, 'Name')}: {tr.get(r, 'Their Reply')[:160]}"
            if line not in stats["replies"]:
                stats["replies"].append(line)


def search_people(page, keyword):
    url = "https://www.linkedin.com/search/results/people/?" + urllib.parse.urlencode(
        {"keywords": keyword, "origin": "GLOBAL_SEARCH_HEADER"})
    go(page, url)
    for _ in range(3):
        page.mouse.wheel(0, 1500)
        pause(1, 2)
    return page.evaluate("""() => {
      const seen = new Set(), out = [];
      for (const a of document.querySelectorAll('main a[href*="/in/"]')) {
        const href = a.href.split('?')[0];
        if (seen.has(href)) continue;
        const card = a.closest('li') || a.closest('[data-chameleon-result-urn]') || a.parentElement;
        const text = (card && card.innerText || '').trim();
        if (!text) continue;
        seen.add(href);
        out.push({url: href, text: text.slice(0, 600)});
      }
      return out;
    }""")


def step_invites(page, tr, state, dry_run, stats):
    room = min(MAX_INVITES_RUN, MAX_INVITES_DAY - tr.invites_today())
    log(f"Step 3: {tr.invites_today()} invites today; up to {max(room, 0)} more this run.")
    if room <= 0:
        return
    known = tr.known_urls()
    failures = 0
    for _ in range(len(KEYWORDS)):
        if stats["invites"] >= room:
            break
        i = state.get("keyword_index", 0) % len(KEYWORDS)
        keyword = KEYWORDS[i]
        state["keyword_index"] = i + 1
        save_state(state)
        log(f"  searching: {keyword}")
        candidates = [c for c in search_people(page, keyword)
                      if norm_url(c["url"]) and norm_url(c["url"]) not in known and TEACHER_WORDS.search(c["text"])
                      and not re.search(r"\b(1st|Pending)\b", c["text"])]
        log(f"    {len(candidates)} new teacher profiles")
        for c in candidates:
            if stats["invites"] >= room:
                break
            url = norm_url(c["url"])
            known.add(url)
            go(page, url)
            p = read_profile(page)
            if p["degree"] == "1st" or p["pending"]:
                continue
            blob = f"{p['headline']} {p['text']}"
            if not TEACHER_WORDS.search(p["headline"] or c["text"]):
                continue
            ok, note = click_connect(page, dry_run)
            log(f"    {p['name'] or url}: {note}")
            if "no Send button" in note:
                failures += 1
                if failures >= MAX_CONNECT_FAILURES:
                    raise Stop(f"{failures} invites in a row could not be sent: LinkedIn's invite popup has changed. "
                               f"See logs/teacher_connect_debug.png")
            elif ok:
                failures = 0
            if not ok or dry_run:
                pause(3, 6)
                continue
            tr.add({"Date Found": today(), "Name": p["name"], "LinkedIn Profile URL": url,
                    "Platform": ", ".join(find_all(blob, PLATFORMS)), "Subject(s)": ", ".join(find_all(blob, SUBJECTS)),
                    "Headline / Role": p["headline"], "Location": p["location"],
                    "Other Channels (YouTube/Insta)": p["channels"], "Invite Status": "Invite Sent",
                    "Invite Sent Date": today(), "Message Sent?": "No", "Lead Status": "New",
                    "Notes": f"found via search '{keyword}'; {note}"})
            tr.save()
            stats["invites"] += 1
            pause(8, 15)


# ----------------------------------------------------------------------------- main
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
    ap = argparse.ArgumentParser(description="LinkedIn outreach to teachers for freelance work")
    ap.add_argument("--dry-run", action="store_true", help="check everything but click no Connect or Send")
    ap.add_argument("--skip-invites", action="store_true", help="do not send new invites this run")
    args = ap.parse_args()

    tr, state = Tracker(TRACKER), load_state()
    stats = {"invites": 0, "messages": 0, "accepted": 0, "replies": []}
    stopped = ""
    with sync_playwright() as pw:
        proc, browser, ctx, page = start_chrome(pw)
        try:
            if not login(page):
                stopped = "LinkedIn login not completed"
            else:
                step_accepted(page, tr, args.dry_run, stats)
                step_replies(page, tr, stats)
                if not args.skip_invites:
                    step_invites(page, tr, state, args.dry_run, stats)
        except Stop as e:
            stopped = str(e)
        except KeyboardInterrupt:
            stopped = "stopped by you (Ctrl+C)"
        finally:
            try:
                tr.save()
            except SystemExit:
                pass
            try:
                browser.close()
            except Exception:
                pass
            proc.terminate()

    print()
    if stopped:
        log(f"!! STOPPED: {stopped}")
    tag = " (dry run)" if args.dry_run else ""
    log(f"Invites sent{tag}: {stats['invites']}")
    log(f"Messages sent{tag}: {stats['messages']} (newly accepted: {stats['accepted']})")
    log(f"Replies waiting for you: {len(stats['replies'])}")
    for line in stats["replies"]:
        log("   - " + line)


if __name__ == "__main__":
    start_watchdog(MAX_RUN_MINUTES)
    main()
