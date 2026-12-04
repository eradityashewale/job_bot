# Project structure

```text
job_bot/
  bots/
    naukri/      script, launcher, Chrome profile, logs
    wellfound/   script, launcher, note template, Chrome profile, logs
    shine/       script, launcher, Chrome profile, logs
    instahyre/   script, launcher, Chrome profile, logs
    linkedin/    script, launcher, cover letter, resumes, Chrome profile, logs
  .env           your private settings (not committed)
  .env.example   settings template
  requirements.txt
  venv/          shared Python environment (not committed)
```

# Naukri auto-apply bot

## One-time setup (Windows, PowerShell, inside this folder)
```
pip install -r requirements.txt
playwright install chromium
copy .env.example .env      # then edit .env with your Naukri email/password
```
Close the Excel tracker before running (Excel locks the file).

## Run
```
python bots\naukri\naukri_auto_apply.py
```
Schedule it with Windows Task Scheduler (e.g. hourly) if you like. The browser profile is saved in
`bots/naukri/browser_profile/`, so after the first login it reuses the session and only uses .env if it expires.

## How questions work
Recruiter chatbot questions are answered ONLY from your tracker (Questions To Answer / Answered History /
"Your answer" column), by near-exact wording match. No saved answer = job logged as Pending and the
question is added to "Questions To Answer". Fill the answer in Excel; the next run retries it.

## Notes
- Never bypasses CAPTCHA/OTP: with HEADLESS=false it waits for you to solve it; otherwise it stops.
- Keep .env private (don't share or commit it). Automating Naukri may be against its terms; use sensibly (default cap 25/run).
- Selectors (#apply-button, #company-site-button, chatbot classes) may change if Naukri updates its site.

---
# Wellfound bot (`wellfound_auto_apply.py`)
Run: `python bots\wellfound\wellfound_auto_apply.py` (or `bots\wellfound\run_wellfound.bat`). It has its own tracker,
`bots/wellfound/Wellfound_Job_Applications.xlsx` (same tabs, created on first run), and its own Chrome profile in `bots/wellfound/wellfound_profile/`.
- It starts your normal Chrome and attaches to it, so Google sign-in works. On the first run, log in in that window. Later runs reuse the session.
- Sources: your Wellfound job feed and role pages (Python / Backend / ML / AI / Data ...) for Pune and Remote, posted within `WF_POSTED_WITHIN_HOURS` (default 24).
- The "note to hiring manager" is filled from `bots/wellfound/wellfound_note.txt` (`{company}`, `{title}`, `{years}` are replaced). Edit it to your liking.
- Other questions are answered from saved answers in this tracker, with the Naukri and Indeed trackers as read-only fallbacks. A missing answer means the job is logged as Pending and its questions go to Questions To Answer.
- Settings are the `WF_*` lines in `.env`.

---
# Shine.com bot (`shine_auto_apply.py`)
Run: `python bots\shine\shine_auto_apply.py` (or `bots\shine\run_shine.bat`; output goes to `bots\shine\logs\shine.log`).
Tracker: `bots/shine/Shine_Job_Applications.xlsx` (created on first run). It has the same tabs as the
other trackers, plus a Salary column and a "Company site link" column on the Manual Apply sheet. Chrome profile: `bots/shine/shine_profile/`.
- Login: uses `SHINE_EMAIL` / `SHINE_PASSWORD` from `.env` if set. Otherwise it opens the login page and waits for you
  (OTP and Google login are fine). Later runs reuse the saved session.
- Search: each `SHINE_SEARCHES` role, in Pune and all of India, filtered to your experience band (`EXPERIENCE_YEARS`) and sorted newest first.
  It reads up to `SHINE_PAGES_PER_SEARCH` pages and stops early once the posts are older than `SHINE_POSTED_WITHIN_HOURS`.
- Filters: relevant title (Python/AI/ML/Data/Backend), your years inside the job's range, location Pune/Remote/WFH/All India.
- Questions: answered only from saved answers in this tracker. The Naukri, Indeed and Wellfound trackers are read-only fallbacks.
  If there's no answer, the job is logged as Pending and the question goes to Questions To Answer. Fill it in, and the next run retries it.
- It never clicks "apply to all similar jobs" buttons, only the job's own Apply.

---
# Instahyre bot (`instahyre_auto_apply.py`)
Run: `python bots\instahyre\instahyre_auto_apply.py` (or `bots\instahyre\run_instahyre.bat`; output goes to `bots\instahyre\logs\instahyre.log`).
Tracker: `bots/instahyre/Instahyre_Job_Applications.xlsx` (created on first run). It has the same tabs as the
other trackers, plus Skills and Job ID columns. Chrome profile: `bots/instahyre/instahyre_profile/`.
- Login: uses `INSTAHYRE_EMAIL` / `INSTAHYRE_PASSWORD` if set. Otherwise it waits for you to log in (Google or LinkedIn is fine).
  If a Cloudflare "Just a moment / verify you are human" check appears, it waits up to 20 seconds for it to clear and then asks you to click it.
- Search: Instahyre's own job-search API (inside your logged-in browser) for each `INSTAHYRE_SKILLS` skill in
  `INSTAHYRE_LOCATIONS`, filtered to `EXPERIENCE_YEARS`. All results are merged and applied to newest first (highest job ID).
- Instahyre shows no posted date. Each job is processed only once (the tracker remembers it); use `INSTAHYRE_MIN_JOB_ID` to ignore older jobs.
- Jobs that Instahyre only links out for (company site or LinkedIn) go straight to the Manual Apply sheet with the apply link.
- The experience range is read from the job page (e.g. "3-5 Years") and must include your years.
- It never submits the "Apply to N similar jobs" popup. It closes it.

---
# LinkedIn email bot (`linkedin_email_apply.py`)
Preview: `bots\linkedin\run_linkedin.bat --dry-run` (sends nothing). Live: `bots\linkedin\run_linkedin.bat`. Output goes to `bots\linkedin\logs\linkedin.log`.
Tracker: `bots/linkedin/LinkedIn_Job_Applications.xlsx`. Chrome profile: `bots/linkedin/linkedin_profile/`.
- Resumes: put text PDFs in `bots/linkedin/resumes/` named `python_developer.pdf`, `llm_engineer.pdf`,
  `ml_engineer.pdf`, `backend_developer.pdf`. Only roles with a resume are searched. Backend falls back to the Python resume, ML to the LLM resume.
- Email: set `LI_FULL_NAME` in `.env`. Log in to Gmail in the bot's Chrome window on the first live run. Mail is sent through the Gmail website and appears in your Sent folder. No password or SMTP setup is needed.
- Cover letter: edit `bots/linkedin/linkedin_cover_letter.txt`. It only names skills found in both the post and the chosen resume. Posts with fewer than `LI_MIN_SKILL_MATCH` shared skills go to Needs review and are not emailed.
- Limits: 10 emails per run, 25 per day, 45-120 seconds apart, and the same recruiter is not emailed again for 30 days.
- Skips job-seeker posts, paid-course or fee posts, other tech stacks, and posts outside your experience or location.
- Automating LinkedIn is against its terms and can get an account restricted. Keep runs few and do not schedule them often.

---
# Teacher outreach bot (`teacher_outreach.py`)
Preview: `bots\05_Freelance_Teachers\run_teacher_outreach.bat --dry-run` (no Connect or Send clicks). Live: `bots\05_Freelance_Teachers\run_teacher_outreach.bat`.
Output goes to `bots\05_Freelance_Teachers\logs\teacher_outreach.log`. It follows `RUNBOOK.md` in the same folder.
Tracker: `bots/05_Freelance_Teachers/Teacher_Outreach_Tracker.xlsx` (sheet "Teachers", edited in place). Chrome profile: `bots/05_Freelance_Teachers/teacher_profile/`. Log in to LinkedIn there on the first run.
- Accepted invites get one short message, personalised to subject and platform, offering thumbnails, Instagram management, websites and question banks. Nobody is messaged twice.
- Replies are recorded in "Their Reply" (Lead Status = Replied) and listed in the summary. The bot never answers them.
- New invites: 3 per run and 20 per day at most, sent without a note. Search keywords rotate (position saved in `teacher_state.json`).
- Stops at once on a weekly invitation limit, a security check, a restriction warning or a sign-in page.
