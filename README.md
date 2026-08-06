# job_tracker.py — personal job-alert aggregator

Reads job-alert emails from Gmail (read-only), pulls the jobs out of them, and appends
only the **new** ones to `jobs.xlsx` in a sheet named after today's date.

Runs are idempotent. You can run it every 15 minutes forever and it will never
duplicate a job or overwrite an edit you made by hand.

---

## 1. Install

```bash
pip install -r requirements.txt
```

Python 3.9+ (tested on 3.14).

---

## 2. Get `credentials.json` from Google Cloud Console

1. Go to <https://console.cloud.google.com/> and sign in with the Gmail account
   that receives the alerts.
2. **Create a project** — top-left project dropdown → *New Project* → name it
   (e.g. `job-tracker`) → *Create*.
3. **Enable the Gmail API** — search "Gmail API" in the top search bar → *Enable*.
4. **Configure the OAuth consent screen** — *APIs & Services → OAuth consent screen*:
   - User type: **External** → *Create*
   - App name: `job-tracker`; user support email + developer email: your address
   - *Save and Continue* through Scopes (nothing to add here) and Test users
   - On **Test users**, click *Add users* and add **your own Gmail address**.
     This matters: while the app is in "Testing", only listed test users can sign in.
   - *Back to Dashboard*. Leave it in Testing — you do not need Google verification
     for personal use.
5. **Create the OAuth client** — *APIs & Services → Credentials → Create Credentials
   → OAuth client ID*:
   - Application type: **Desktop app**
   - Name: `job-tracker-desktop` → *Create*
6. Click **Download JSON** and save the file as **`credentials.json`** next to
   `job_tracker.py`.

> Scope used: `https://www.googleapis.com/auth/gmail.readonly` — read-only. The
> script cannot send, delete, or modify any mail.

### A note on the test-mode refresh token

While the OAuth app is in *Testing*, Google expires refresh tokens after **7 days**.
When that happens the script prints a re-authorise message; just run it once by hand
in a terminal to sign in again. To stop that, set the consent screen to *In production*
(*OAuth consent screen → Publish app*) — for a personal-use app with only
`gmail.readonly` this needs no review.

---

## 3. First run (interactive, once)

```bash
python job_tracker.py
```

A browser window opens → pick your Google account → you will see
*"Google hasn't verified this app"* → **Advanced → Go to job-tracker (unsafe)** →
**Allow**. This warning is expected for a personal, unverified app.

That writes **`token.json`** next to the script. Every later run is silent and
non-interactive, which is what lets the scheduler work.

**Do the first run by hand before scheduling** — the scheduled run has no browser
and will exit with a clear message if `token.json` is missing.

Keep `credentials.json` and `token.json` private; they authorise reading your mail.

---

## 4. Running it

**Simplest: double-click `run_tracker.bat`.** It fetches new jobs, prints the summary,
and waits for a keypress so you can read it. Close `jobs.xlsx` in Excel first.

Equivalent from a terminal:

```powershell
cd C:\Users\koppu\Desktop\Application_Tracker
python job_tracker.py
```

Run it whenever you feel like checking for new jobs — hourly, daily, once a week. It
resumes from wherever it last stopped, so nothing is missed in between (see
[Does my PC have to be on?](#does-my-pc-have-to-be-on) — the same watermark logic
applies to manual runs).

The rest of this section is optional, for if you later want it automated.

## 4b. Scheduling every 15 minutes (optional)

### Windows Task Scheduler

GUI route:

1. Open **Task Scheduler** → *Create Task…* (not "Basic Task").
2. **General** tab: name `Job Tracker`; tick **Run whether user is logged on or not**;
   tick **Run with highest privileges** only if needed.
3. **Triggers** tab → *New…*:
   - Begin the task: **On a schedule**, **Daily**, recur every **1** day
   - Tick **Repeat task every: 15 minutes**, for a duration of **Indefinitely**
   - Tick **Enabled** → OK
4. **Actions** tab → *New…*:
   - Action: **Start a program**
   - Program/script: `C:\Path\To\python.exe`  (find it with `where python`)
   - Add arguments: `job_tracker.py`
   - **Start in:** `C:\Users\koppu\Desktop\Application_Tracker`  ← don't skip this
5. **Conditions** tab: untick *Start the task only if the computer is on AC power*
   if you're on a laptop.
6. **Settings** tab: tick *Run task as soon as possible after a scheduled start is
   missed*, and set *If the task is already running: **Do not start a new instance***.
7. OK. Test it with right-click → **Run**, then check `jobs.xlsx`.

Same thing from an admin PowerShell, in one command:

```powershell
$py  = (Get-Command python).Source
$dir = "C:\Users\koppu\Desktop\Application_Tracker"
$action  = New-ScheduledTaskAction -Execute $py -Argument "job_tracker.py" -WorkingDirectory $dir
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date) `
             -RepetitionInterval (New-TimeSpan -Minutes 15) `
             -RepetitionDuration ([TimeSpan]::MaxValue)
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable
Register-ScheduledTask -TaskName "Job Tracker" -Action $action -Trigger $trigger -Settings $settings
```

Use `pythonw.exe` instead of `python.exe` to suppress the console window.

### cron (macOS / Linux)

```bash
crontab -e
```

```cron
*/15 * * * * cd /home/you/Application_Tracker && /usr/bin/python3 job_tracker.py >> tracker.log 2>&1
```

cron runs with a minimal environment, so use absolute paths and `cd` into the
script's folder.

### Built-in loop (no scheduler)

```bash
python job_tracker.py --loop      # runs every INTERVAL_MINUTES while the window is open
```

### Does my PC have to be on?

Yes — Task Scheduler can't run anything while Windows is off or asleep. But **you
lose nothing when it is off.**

The script keeps a watermark in `.job_tracker_state.json` recording the last
*successful* run, and the next run resumes from exactly that point. Laptop shut for
five days → the next run pulls all five days of alerts at once, then carries on
normally. Only the very first run (no state file yet) uses the `newer_than:1d`
fallback.

Details that matter:

- The watermark advances **only after a run that fetched and saved successfully.**
  If `jobs.xlsx` was open in Excel, or the network dropped, the watermark stays put
  and the next run re-scans that same window. Nothing is silently skipped.
- Each run re-scans an extra `CATCH_UP_OVERLAP_MINUTES` (default 60) before the
  watermark, in case an email landed while the previous run was mid-fetch. Duplicates
  are skipped anyway, so the overlap is free.
- Catch-up is capped at `MAX_LOOKBACK_DAYS` (default 30) so a months-old state file
  can't suddenly drag in half your mailbox.
- `--dry-run` never moves the watermark.

Force a wider scan any time:

```bash
python job_tracker.py --since 7      # last 7 days, ignore the watermark
python job_tracker.py --full-scan    # last MAX_LOOKBACK_DAYS
del .job_tracker_state.json          # forget the watermark entirely
```

Two Task Scheduler settings worth ticking: **Settings → "Run task as soon as possible
after a scheduled start is missed"** (catches up right after boot instead of waiting
for the next 15-minute slot), and **Conditions → "Wake the computer to run this task"**
if you want it running while the laptop sleeps.

### Why not run it in the cloud?

Cloudflare Workers, and most serverless platforms, are a bad fit here — not because
of API limits but because **Workers have no filesystem**, so `jobs.xlsx` would have to
live in object storage and be downloaded/re-uploaded around every one of your manual
edits. Workers also run JavaScript; the Python runtime is Pyodide-based and doesn't
reliably carry `openpyxl` or `google-api-python-client`.

GitHub Actions is the least-bad always-on option (real Python, free cron), but it
would have to commit `jobs.xlsx` to a repo, and your hand-edits would collide with
that on every run. Given the resume-from-watermark behaviour above, running locally
whenever the PC happens to be on is simpler and loses nothing.

---

## 5. What comes out

`jobs.xlsx`, one worksheet per day named `YYYY-MM-DD`, newest tab first. Columns:

| Column | Filled with |
|---|---|
| `Date_Added` | timestamp the row was appended |
| `Source` | derived from the sender domain (`linkedin.com` → `LinkedIn`) |
| `Job_Title`, `Company`, `Location` | from the email |
| `Experience_Level` | e.g. `2-5 yrs`, `Fresher` — **blank if not stated** |
| `Job_Type` | `Full-time` / `Internship` / … — **blank if not stated** |
| `Salary_Stipend` | exactly as written — **blank if not stated** |
| `Skills` | comma-separated — **blank if not listed** |
| `Job_URL` | job link, tracking parameters stripped |
| `Apply_Link` | the direct apply/view link (equals `Job_URL` when there's only one) |
| `Job_ID` | dedup key (see below) |
| `Status` | `New` on insert — **yours to edit** |
| `Resume_Used`, `Applied_Date`, `Notes` | blank on insert — **yours to edit** |

Nothing is guessed. If an email doesn't state the salary, the cell stays empty.

### Your edits are safe

The script only ever *appends* rows. It never rewrites an existing row and never
touches an earlier day's sheet. Change `Status` to `Applied`, add notes, colour rows —
all of it survives every future run. Verified by the test suite in
[section 8](#8-testing-the-parsers).

Two practical cautions:

- **Close `jobs.xlsx` in Excel before a run**, or Windows blocks the write. The script
  detects this, tells you, and writes nothing rather than losing data.
- openpyxl rewrites the workbook on save, which **drops embedded charts, images and
  pivot tables**. Cell values, formulas, fonts, fills and column widths are preserved.
  Keep charts in a separate file that references this one.
- A rolling backup `jobs.xlsx.bak` is written before each save (`KEEP_BACKUP = False`
  to disable).

### `Job_ID` and deduplication

Dedup is **global**: before appending, the script reads `Job_ID` from **every sheet in
the workbook**, so a job you already logged last week is never added again today.

| Platform | ID taken from |
|---|---|
| LinkedIn | numeric id in `/jobs/view/{id}` or `currentJobId=` |
| Indeed | the `jk=` parameter |
| Naukri / Foundit / Wellfound / Cutshort | the platform's own id in the URL |
| anything else | `hash-<sha1>` of `title\|company\|location`, lowercased |

IDs are written namespaced by source — `LinkedIn:3941234567` — so two platforms can't
collide on the same raw number, and the same role cross-posted to LinkedIn and Naukri
stays as two rows. Set `NAMESPACE_JOB_IDS = False` at the top of the script for bare
ids instead. **Changing this after you've collected data will re-add everything once**,
because old and new keys no longer match.

---

## 6. Configuration

All at the top of `job_tracker.py`:

```python
EXCEL_PATH = "jobs.xlsx"          # relative paths resolve next to the script
PLATFORM_DOMAINS = [...]          # add any hiring platform by its sending domain
SCOPES = [...gmail.readonly]
STATE_PATH = ".job_tracker_state.json"   # the resume watermark
GMAIL_QUERY_WINDOW = "newer_than:1d"     # first run only, before state exists
CATCH_UP_OVERLAP_MINUTES = 60     # re-scan slightly before the watermark
MAX_LOOKBACK_DAYS = 30            # ceiling on a catch-up after a long gap
INTERVAL_MINUTES = 15             # --loop mode only
NAMESPACE_JOB_IDS = True
KEEP_BACKUP = True
```

### Adding a new platform

1. Add the sending domain to `PLATFORM_DOMAINS` (subdomains match automatically —
   `naukri.com` catches `jobsalert.naukri.com`).
2. Optionally add a pretty name to `SOURCE_NAMES`; otherwise `someboard.com` →
   `Someboard`.

That alone works — unknown platforms fall through to `parse_generic`, which finds
job links and does a best-effort read of title/company/location. For better results,
write a `parse_<platform>` function and register it in the `PARSERS` dict at the
bottom of the parser section.

---

## 7. Command-line flags

| Flag | Does |
|---|---|
| *(none)* | one run: resume from watermark → fetch → parse → append |
| `--loop` | run forever, every `INTERVAL_MINUTES` |
| `--dry-run` | fetch and parse, print the summary, write nothing (watermark untouched) |
| `--since DAYS` | scan the last N days, ignoring the watermark |
| `--full-scan` | scan the last `MAX_LOOKBACK_DAYS`, ignoring the watermark |
| `--samples [DIR]` | parse saved `.html` files offline, no Gmail (default `samples/`) |
| `--source NAME` | filter `--samples`, or name the platform for `--parse-file` |
| `--parse-file X.html --source LinkedIn` | parse one saved file |

---

## 8. Testing the parsers

The per-platform HTML is the fragile part — these platforms change their email
templates without notice. When a parser drifts, you don't need Gmail to fix it:

```bash
# save the alert email as .html (in Gmail: ⋮ → Show original → Copy to clipboard,
# or "Save page as" from the browser), drop it in samples/
python job_tracker.py --samples --source LinkedIn
```

That prints every extracted field per job, so you can tweak the selectors in
`parse_linkedin` and re-run in a second. Filenames must contain the platform name
(`linkedin_sample.html`, `naukri_alert_2026-08.html`, …) so the right parser is picked.

`samples/` holds a mix:

- `*_sample.html` — **synthetic stand-ins** mirroring each platform's structure
  (nested tables, tracking-laden URLs, logo + title + apply links per card).
- `indeed_real.html`, `indeed_real2.html`, `naukri_real.html` — **real saved emails**,
  used to fix the parsers against genuine markup. These contain personal tracking
  links; don't commit or share them.

### Indeed sends two different email formats

Both are handled by `parse_indeed`:

1. **Classic alert digest** — many jobs per email, links carry the key directly
   (`in.indeed.com/rc/clk?jk=...`).
2. **"Job match" email** (`donotreply@match.indeed.com`) — one job per email, and
   *every* link is wrapped in `cts.indeed.com/v3/<blob>`. There is no `jk=` anywhere
   in the HTML, so a naive parser finds **zero jobs** in these.

`indeed_unwrap()` handles format 2: the `<blob>` is base64url-encoded gzipped JSON
holding the true destination under `"u"`. Decoding it recovers the `jk=` key, which
means the same job arriving via a match email and via a classic digest produces the
**same** `Job_ID` and is correctly deduped rather than logged twice. It also yields a
clean `Job_URL` instead of a 500-character tracking blob.

Match emails also lay their fields out as label-above-value:

```
Salary
₹5,000 - ₹10,000 a month
Job types
Fresher
Internship
```

`labeled_fields()` reads those pairs, which is why Experience/Job_Type/Salary come
through on this format. Labelled values always beat text sniffing.

### Naukri sends promotional emails too

`naukri_real.html` is a category promo ("Work from home / High salary jobs" with
*View jobs* buttons) — it contains no individual listings, so **0 jobs is the correct
result** for it. Naukri's click wrapper (`cm.naukri.com?data={...}`) carries only
analytics fields and no destination URL, so there is nothing to unwrap.

Each parser owns its own selectors and each card is wrapped in `try/except`, so a
broken card is skipped with a warning instead of killing the run, and editing
`parse_indeed` can't affect `parse_naukri`.

---

## 9. Sample run output

```
========================================================================
Job tracker run - 2026-08-06 15:30:02
========================================================================
Searching: since last run 2026-08-06 15:15 (0.3h ago)
Gmail query: after:1786008900 (from:linkedin.com OR from:indeed.com OR ...)

[LinkedIn] 3 new jobs for "Python Developer"
  -> 3 job(s) parsed
[Naukri] 18 new jobs matching your profile
  -> 12 job(s) parsed

------------------------------------------------------------------------
SUMMARY
------------------------------------------------------------------------
  Search window       : since last run 2026-08-06 15:15 (0.3h ago)
  Emails scanned      : 2
  Jobs found          : 15
  New jobs added      : 4
  Duplicates skipped  : 11
  Today's sheet       : 2026-08-06
  Workbook            : C:\Users\koppu\Desktop\Application_Tracker\jobs.xlsx
  Known IDs (all days): 213
  Per platform        :
      Naukri       found  12   new   3
      LinkedIn     found   3   new   1
  Elapsed             : 3.4s
------------------------------------------------------------------------
```

---

## 10. Troubleshooting

| Symptom | Fix |
|---|---|
| `credentials.json not found` | Section 2 — save the downloaded JSON next to the script |
| `No valid token.json and this run is not interactive` | Run `python job_tracker.py` by hand once |
| `access_denied` in the browser | Add your address under *Test users* on the consent screen |
| Token stops working after ~7 days | Test-mode limit — publish the app, or re-run by hand |
| `jobs.xlsx is open in Excel` | Close it; nothing was written |
| 0 emails scanned | No alerts in the last 24h, or the sender domain isn't in `PLATFORM_DOMAINS`. Search `from:linkedin.com newer_than:1d` in Gmail to check, and widen `GMAIL_QUERY_WINDOW` to `newer_than:7d` while testing |
| Jobs found but company/location wrong | The template changed — save the email into `samples/` and iterate with `--samples` |
| Scheduled task does nothing | The **Start in** directory is almost always the cause; set it to the script's folder |
