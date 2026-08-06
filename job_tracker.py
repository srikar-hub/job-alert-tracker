#!/usr/bin/env python3
"""
job_tracker.py - personal job-alert aggregator.

Reads job-alert emails from Gmail (read-only), extracts the job cards out of the
HTML bodies, and appends only NEW jobs to a single Excel workbook (jobs.xlsx),
into a sheet named after today's date.

Runs are idempotent: existing rows are never touched, so manual edits to
Status / Resume_Used / Notes always survive.

Usage:
    python job_tracker.py                     # one run
    python job_tracker.py --loop              # run forever, every INTERVAL_MINUTES
    python job_tracker.py --dry-run           # scan + parse, but do not write Excel
    python job_tracker.py --samples           # parse samples/*.html offline (no Gmail)
    python job_tracker.py --parse-file x.html --source LinkedIn
"""

from __future__ import annotations

import argparse
import base64
import gzip
import hashlib
import json
import os
import re
import shutil
import sys
import time
import traceback
from collections import Counter
from datetime import datetime
from urllib.parse import parse_qs, unquote, urlparse

# ---------------------------------------------------------------------------
# CONFIG - edit these
# ---------------------------------------------------------------------------

# Where the workbook lives. Relative paths resolve next to this script, so the
# scheduler can launch it from any working directory.
EXCEL_PATH = "jobs.xlsx"

# Add or remove hiring platforms here. Matching is on the SENDER's domain and
# includes subdomains, so "linkedin.com" also matches "e.linkedin.com".
PLATFORM_DOMAINS = [
    "linkedin.com",
    "indeed.com",
    "naukri.com",
    "foundit.in",
    "wellfound.com",
    "cutshort.io",
]

SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]

CREDENTIALS_PATH = "credentials.json"
TOKEN_PATH = "token.json"

# Remembers the last SUCCESSFUL run, so the next run resumes from there instead
# of only looking at a fixed recent window. Laptop off for a week? The next run
# still picks up everything since the last good run.
STATE_PATH = ".job_tracker_state.json"

# Fallback window for the very first run, before any state exists.
GMAIL_QUERY_WINDOW = "newer_than:1d"

# Re-scan a little before the last watermark, so an email that landed while the
# previous run was mid-fetch is not missed. Duplicates get skipped anyway.
CATCH_UP_OVERLAP_MINUTES = 60

# Ceiling on how far back a resume can reach, so a months-old state file cannot
# suddenly drag in a huge chunk of the mailbox.
MAX_LOOKBACK_DAYS = 30

MAX_EMAILS_PER_RUN = 300

# Used by --loop only. External schedulers (Task Scheduler / cron) ignore this.
INTERVAL_MINUTES = 15

# Pretty name per domain. A domain that is not listed here gets its first label
# title-cased, e.g. "someboard.com" -> "Someboard".
SOURCE_NAMES = {
    "linkedin.com": "LinkedIn",
    "indeed.com": "Indeed",
    "naukri.com": "Naukri",
    "foundit.in": "Foundit",
    "wellfound.com": "Wellfound",
    "cutshort.io": "Cutshort",
}

# Job_ID is written as "<Source>:<platform id>", e.g. "LinkedIn:3941234567".
# Namespacing keeps two platforms from colliding on the same raw id, and keeps
# the same job cross-posted to two boards as two separate rows.
# Set to False if you want the bare platform id instead.
NAMESPACE_JOB_IDS = True

# Keep one rolling backup (jobs.xlsx.bak) before each save.
KEEP_BACKUP = True

COLUMNS = [
    "Date_Added",
    "Source",
    "Job_Title",
    "Company",
    "Location",
    "Experience_Level",
    "Job_Type",
    "Salary_Stipend",
    "Skills",
    "Job_URL",
    "Apply_Link",
    "Job_ID",
    "Status",
    "Resume_Used",
    "Applied_Date",
    "Notes",
]

COLUMN_WIDTHS = {
    "Date_Added": 19, "Source": 11, "Job_Title": 42, "Company": 26,
    "Location": 26, "Experience_Level": 16, "Job_Type": 13,
    "Salary_Stipend": 22, "Skills": 38, "Job_URL": 46, "Apply_Link": 46,
    "Job_ID": 24, "Status": 12, "Resume_Used": 18, "Applied_Date": 14,
    "Notes": 34,
}

SHEET_NAME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _resolve(path: str) -> str:
    """Relative config paths resolve next to this script, not the cwd."""
    return path if os.path.isabs(path) else os.path.join(BASE_DIR, path)


def _configure_console() -> None:
    """Windows consoles default to cp1252 and blow up on the rupee sign.

    Job alerts are full of currency symbols, so force UTF-8 on stdout/stderr.
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass


# ---------------------------------------------------------------------------
# Text / URL helpers shared by every parser
# ---------------------------------------------------------------------------

_WS_RE = re.compile(r"[\s ​‌‍﻿]+")

# Query params that are pure tracking noise; stripped to build a clean Job_URL.
TRACKING_PARAMS = {
    "trackingid", "trk", "trkemail", "refid", "midtoken", "midsig", "eid",
    "otpToken", "otptoken", "lipi", "licu", "lici", "utm_source", "utm_medium",
    "utm_campaign", "utm_content", "utm_term", "src", "from", "alid", "tk",
    "rgtk", "xkcb", "xpse", "xfps", "hidesmr", "sjdu", "camk", "vjs",
    "_ga", "gclid", "fbclid", "mc_cid", "mc_eid", "utm_id",
    "sid", "xp", "px", "qp", "cid", "ref", "source", "medium", "campaign",
    "alertid", "alert_id", "subid", "ppcpid",
    "bb", "rjptk", "qd", "acatk", "econ", "mvj", "spa", "sitk",
}

APPLY_TEXT_RE = re.compile(
    r"^(apply|apply now|apply here|easy apply|view job|view & apply|"
    r"view and apply|see job|view details|apply on|i'?m interested)\b",
    re.I,
)

# Link labels that sit next to a job but are definitely not the job title.
# Indeed's match emails put "View job" and "This is a bad match" ABOVE the
# title, so without this the feedback link wins and becomes the Job_Title.
NON_TITLE_RE = re.compile(
    r"^(this is a bad match|bad match|not interested|report (this )?job|"
    r"unsubscribe|learn more|yes|no|edit profile|pause these emails|"
    r"manage email settings|help ?cent(re|er)|see all jobs|view all|"
    r"update your profile|download the (free )?app|privacy|terms|contact us|"
    r"feedback|save this job|share)\b",
    re.I,
)


def clean(text: str | None) -> str:
    """Collapse whitespace and strip the invisible junk email HTML is full of."""
    if not text:
        return ""
    return _WS_RE.sub(" ", str(text)).strip(" \t\r\n·|-•").strip()


def text_of(node) -> str:
    return clean(node.get_text(" ", strip=True)) if node is not None else ""


def canonical_url(href: str) -> str:
    """Drop tracking params so the same job always yields the same Job_URL.

    Deliberately does NOT percent-decode: unquoting would turn %20 into a real
    space and hand back a URL that no longer works when clicked.
    """
    if not href:
        return ""
    href = href.strip()
    try:
        parts = urlparse(href)
    except ValueError:
        return href
    if not parts.scheme.startswith("http"):
        return href
    kept = []
    for chunk in parts.query.split("&"):
        if not chunk:
            continue
        key = chunk.split("=", 1)[0]
        if key.lower() in TRACKING_PARAMS:
            continue
        kept.append(chunk)
    query = "&".join(kept)
    url = f"{parts.scheme}://{parts.netloc}{parts.path}"
    if query:
        url += "?" + query
    return url


def query_param(href: str, name: str) -> str:
    try:
        values = parse_qs(urlparse(unquote(href or "")).query).get(name)
    except ValueError:
        return ""
    return values[0].strip() if values else ""


def hash_id(title: str, company: str, location: str) -> str:
    """Fallback Job_ID: hash of title|company|location, lowercased."""
    raw = "|".join(x.lower().strip() for x in (title, company, location))
    return "hash-" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:16]


def make_job_id(source: str, raw_id: str) -> str:
    raw_id = clean(raw_id)
    if not raw_id:
        return ""
    return f"{source}:{raw_id}" if NAMESPACE_JOB_IDS else raw_id


# ---- field sniffers -------------------------------------------------------
# These only fire on text the email actually contains. If nothing matches the
# field stays blank - we never invent a value.

_EXPERIENCE_PATTERNS = [
    re.compile(r"\b\d{1,2}\s*[-–to]{1,3}\s*\d{1,2}\s*\+?\s*(?:yrs?|years?)\b", re.I),
    re.compile(r"\b\d{1,2}\s*\+\s*(?:yrs?|years?)\b", re.I),
    re.compile(r"\b\d{1,2}\s*(?:yrs?|years?)\s*(?:\+|and above|or more)?\s*(?:of\s+)?"
               r"(?:exp(?:erience)?)?\b", re.I),
    re.compile(r"\bfresher(?:s)?\b", re.I),
    re.compile(r"\b(?:entry[- ]level|no experience required|0\s*[-–]\s*1\s*yr)\b", re.I),
]

_JOB_TYPE_PATTERNS = [
    (re.compile(r"\bfull[\s-]?time\b", re.I), "Full-time"),
    (re.compile(r"\bpart[\s-]?time\b", re.I), "Part-time"),
    (re.compile(r"\bintern(?:ship)?\b", re.I), "Internship"),
    (re.compile(r"\bcontract(?:ual)?\b", re.I), "Contract"),
    (re.compile(r"\btemporary\b", re.I), "Temporary"),
    (re.compile(r"\bfreelance\b", re.I), "Freelance"),
    (re.compile(r"\bpermanent\b", re.I), "Permanent"),
    (re.compile(r"\bvolunteer\b", re.I), "Volunteer"),
]

_SALARY_PATTERNS = [
    # ranges and single figures with a currency symbol or an Indian salary unit
    re.compile(r"(?:[₹$£€]|\bRs\.?|\bINR\b|\bUSD\b)\s*[\d.,]+\s*"
               r"(?:[KkLl](?:PA|pa)?|Cr|lakh|lakhs|k)?\s*"
               r"(?:[-–to]{1,3}\s*(?:[₹$£€]|\bRs\.?|\bINR\b)?\s*[\d.,]+\s*"
               r"(?:[KkLl](?:PA|pa)?|Cr|lakh|lakhs|k)?)?"
               r"(?:\s*(?:(?:per|/|a)\s*(?:year|yr|annum|month|mo|hour|hr|week)"
               r"|P\.?\s?A\.?|LPA))?", re.I),
    re.compile(r"\b[\d.,]+\s*[-–to]{1,3}\s*[\d.,]+\s*(?:LPA|lakhs?\s*(?:per\s*annum)?)\b", re.I),
    re.compile(r"\bstipend[:\s]+[^|•\n]{2,40}", re.I),
    re.compile(r"\b(?:salary|ctc|compensation)[:\s]+[^|•\n]{2,40}", re.I),
    re.compile(r"\bnot disclosed\b", re.I),
    re.compile(r"\bunpaid\b", re.I),
]

_SKILLS_LABEL_RE = re.compile(
    r"(?:key\s+skills|skills(?:\s+required)?|must\s+have|tech\s+stack|"
    r"looking\s+for)\s*[:\-–]\s*(.+)",
    re.I,
)

_NOISE_SKILL_RE = re.compile(r"^(and|more|others?|etc\.?)$", re.I)


def sniff_experience(text: str) -> str:
    for pattern in _EXPERIENCE_PATTERNS:
        match = pattern.search(text)
        if match:
            found = clean(match.group(0))
            if re.fullmatch(r"fresher(?:s)?", found, re.I):
                return "Fresher"
            return found
    return ""


def sniff_job_type(text: str) -> str:
    hits = [label for pattern, label in _JOB_TYPE_PATTERNS if pattern.search(text)]
    # Internship wins over Full-time when a card mentions both.
    for preferred in ("Internship", "Contract", "Part-time", "Full-time"):
        if preferred in hits:
            return preferred
    return hits[0] if hits else ""


def sniff_salary(text: str) -> str:
    for pattern in _SALARY_PATTERNS:
        match = pattern.search(text)
        if match:
            found = clean(match.group(0))
            # Bare currency symbol with no number is noise.
            if len(found) > 2 and re.search(r"[\d]|not disclosed|unpaid", found, re.I):
                return found
    return ""


def sniff_skills(card, text: str) -> str:
    """Skills only come from an explicit label or a skill-chip list."""
    match = _SKILLS_LABEL_RE.search(text)
    if match:
        tail = match.group(1)
        tail = re.split(r"[•|]|\s{2,}|(?:\bLocation\b|\bExperience\b|\bSalary\b)", tail)[0]
        parts = [clean(p) for p in re.split(r"[,/;]| and ", tail)]
    else:
        chips = card.select("[class*='skill'], [class*='tag'], [class*='chip']") if card else []
        parts = [text_of(chip) for chip in chips]
    seen, out = set(), []
    for part in parts:
        part = part.strip(" .")
        if not part or len(part) > 40 or _NOISE_SKILL_RE.match(part):
            continue
        if part.lower() in seen:
            continue
        seen.add(part.lower())
        out.append(part)
    return ", ".join(out[:15])


# ---- card discovery -------------------------------------------------------

def card_root(anchor, max_chars: int = 900):
    """Climb from a job link to the smallest ancestor that holds the whole card.

    Alert emails are nested tables, so the useful block is usually 2-6 levels
    up from the title link.
    """
    anchor_len = len(text_of(anchor))
    fallback = anchor.parent
    for parent in anchor.parents:
        if parent.name in ("body", "html", "[document]"):
            break
        length = len(text_of(parent))
        if length > max_chars:
            break
        fallback = parent
        if length >= anchor_len + 12:
            return parent
    return fallback


def card_lines(card) -> list[str]:
    """Card text split into visual lines, blank lines dropped."""
    if card is None:
        return []
    raw = card.get_text("\n", strip=True)
    lines = []
    for line in raw.split("\n"):
        line = clean(line)
        if line:
            lines.append(line)
    return lines


def is_title_like(text: str) -> bool:
    return (bool(text) and 2 <= len(text) <= 140
            and not APPLY_TEXT_RE.match(text)
            and not NON_TITLE_RE.match(text))


# Labels that appear on their own line with the value on the NEXT line. Indeed's
# match emails are laid out this way ("Salary" / "₹5,000 - ₹10,000 a month").
FIELD_LABEL_RE = re.compile(
    r"^(salary|pay|job type|job types|employment type|work setting|"
    r"experience|experience level|shift and schedule|benefits|skills)$", re.I)

# Anything after one of these is prose, not a field value.
SECTION_STOP_RE = re.compile(
    r"^(job description preview|about (the|this) (job|role|company)|"
    r"full job description|do you want|why you|keep your|responsibilities|"
    r"requirements|qualifications)\b", re.I)


def labeled_fields(lines: list[str]) -> dict[str, str]:
    """Collect 'Label' -> 'value' pairs from a label-on-its-own-line layout."""
    fields: dict[str, list[str]] = {}
    current = None
    for line in lines:
        if FIELD_LABEL_RE.match(line):
            current = line.lower()
            fields.setdefault(current, [])
            continue
        if current is None:
            continue
        if SECTION_STOP_RE.match(line) or len(line) > 60 or len(fields[current]) >= 3:
            current = None
            continue
        fields[current].append(line)
    return {key: ", ".join(values) for key, values in fields.items() if values}


def indeed_unwrap(href: str) -> str:
    """Recover the real job URL from an Indeed click-tracking wrapper.

    Indeed's "job match" emails route every link through
    cts.indeed.com/v3/<blob>, where <blob> is base64url-encoded gzipped JSON
    holding the true destination under "u". Unwrapping it recovers the jk= key,
    so a job seen in a match email and in a classic alert digest produces the
    same Job_ID instead of being logged twice.
    """
    if "cts.indeed.com" not in href:
        return href
    match = re.search(r"/v3/([A-Za-z0-9_\-]+)", href)
    if not match:
        return href
    blob = match.group(1)
    try:
        raw = base64.urlsafe_b64decode(blob + "=" * (-len(blob) % 4))
        data = json.loads(gzip.decompress(raw).decode("utf-8", "replace"))
        return data.get("u") or href
    except Exception:
        return href                      # not our format - leave the URL alone


def collect_anchor_groups(soup, href_test, id_from_href):
    """Group every anchor in the email by the job id its href points at.

    One job card usually has several links (logo, title, "Apply now"). Grouping
    lets us take the title from the link that looks like a title and the apply
    link from the one that looks like a button.
    """
    groups: dict[str, dict] = {}
    for anchor in soup.find_all("a", href=True):
        href = anchor["href"].strip()
        if not href_test(href):
            continue
        try:
            raw_id = id_from_href(href)
        except Exception:
            raw_id = ""
        label = text_of(anchor)
        key = raw_id or "url:" + canonical_url(href)
        group = groups.setdefault(key, {"raw_id": raw_id, "anchors": []})
        group["anchors"].append((anchor, href, label))
    return groups


def pick_title_anchor(anchors):
    for anchor, href, label in anchors:
        if is_title_like(label):
            return anchor, href, label
    return anchors[0][0], anchors[0][1], anchors[0][2]


def pick_apply_link(anchors, default: str) -> str:
    for _anchor, href, label in anchors:
        if label and APPLY_TEXT_RE.match(label):
            return href
    return default


def normalize_separators(text: str) -> str:
    """'Pune, Maharashtra • Hybrid' -> 'Pune, Maharashtra - Hybrid'."""
    return clean(re.sub(r"\s*[·•|]\s*", " - ", text or ""))


def build_job(source, title, company, location, job_url, apply_link,
              raw_id, experience="", job_type="", salary="", skills=""):
    title = clean(title)
    company = clean(company)
    location = normalize_separators(location)
    job_url = canonical_url(job_url)
    job_id = make_job_id(source, raw_id) or make_job_id(
        source, hash_id(title, company, location)
    )
    return {
        "Date_Added": "",           # stamped at append time
        "Source": source,
        "Job_Title": title,
        "Company": company,
        "Location": location,
        "Experience_Level": clean(experience),
        "Job_Type": clean(job_type),
        "Salary_Stipend": clean(salary),
        "Skills": clean(skills),
        "Job_URL": job_url,
        "Apply_Link": canonical_url(apply_link) or job_url,
        "Job_ID": job_id,
        "Status": "New",
        "Resume_Used": "",
        "Applied_Date": "",
        "Notes": "",
    }


def split_meta_line(line: str) -> list[str]:
    """Split 'Acme Corp · Bengaluru, India (Hybrid)' into its parts."""
    return [clean(p) for p in re.split(r"\s*[·•|–]\s*|\s{3,}", line) if clean(p)]


PLACE_RE = re.compile(
    r"\b(india|bengaluru|bangalore|hyderabad|chennai|mumbai|pune|delhi|noida|"
    r"gurugram|gurgaon|kolkata|ahmedabad|jaipur|kochi|coimbatore|indore|"
    r"chandigarh|thiruvananthapuram|bhubaneswar|nagpur|visakhapatnam|vizag|"
    r"united states|usa|uk|london|new york|san francisco|singapore|dubai)\b",
    re.I,
)

# Work-mode words only signal a location on a SHORT string. "Remote" is a place;
# "Hybrid Laboratories India Private Limited" is a company.
WORKMODE_RE = re.compile(
    r"\b(remote|hybrid|on[- ]?site|work from home|wfh|anywhere)\b", re.I)

COMPANY_SUFFIX_RE = re.compile(
    r"\b(pvt|private|ltd|limited|inc|llc|llp|plc|corp|corporation|gmbh|"
    r"technologies|technology|solutions|services|systems|labs|laboratories|"
    r"consultancy|consulting|software|infotech|enterprises|industries|group|"
    r"holdings|ventures|partners|associates|institute|university)\b\.?", re.I)


_META_NOISE_RE = re.compile(
    r"^(?:posted\b.*|.*\bago\b|actively recruiting|be an early applicant|"
    r"promoted(?:\s+by\s+hirer)?|new|easy apply|apply now|view job|save|"
    r"urgent(?:ly)?\s+hiring|hiring|\d+\s*applicants?|\d+\s*openings?|"
    r"remote|hybrid|on[- ]?site|work from home|wfh|no experience required)$",
    re.I,
)


def is_meta_fragment(part: str) -> bool:
    """True when a card fragment is a metadata chip - pay, experience, job type,
    'Posted 2 days ago' - rather than a company or location name.

    Without this the company column happily swallows '0-2 years experience'.
    """
    part = clean(part)
    if not part:
        return True
    if _META_NOISE_RE.match(part):
        return True
    for found in (sniff_experience(part), sniff_salary(part)):
        # A fragment that is *mostly* a matched chip is that chip, not a name.
        if found and len(found) >= 0.6 * len(part):
            return True
    return bool(sniff_job_type(part)) and len(part) <= 28


def looks_like_location(text: str) -> bool:
    if not text or len(text) > 80:
        return False
    # A company name containing "Hybrid" or "India" is a company, not a place.
    if COMPANY_SUFFIX_RE.search(text):
        return False
    if PLACE_RE.search(text):
        return True
    if WORKMODE_RE.search(text) and len(text) <= 40:
        return True
    # "City, Region, Country" shape
    return bool(re.fullmatch(r"[A-Za-z .'\-]+(?:,\s*[A-Za-z .'\-]+){1,3}", text))


# ---------------------------------------------------------------------------
# PARSERS - one per platform. Each owns its own selectors; edit one freely
# without affecting the others. Every card is wrapped in try/except so a single
# malformed card cannot kill the run.
# ---------------------------------------------------------------------------

def _run_cards(source, groups, extract):
    """Shared driver: iterate grouped anchors, call the platform extractor."""
    jobs, seen = [], set()
    for key, group in groups.items():
        try:
            job = extract(group)
        except Exception as exc:
            print(f"  [warn] {source}: card failed ({exc.__class__.__name__}: {exc})")
            continue
        if job is None:
            continue
        if not job["Job_Title"]:
            print(f"  [warn] {source}: card yielded no title - skipped "
                  f"({job['Job_URL'][:90] or key[:90]})")
            continue
        if job["Job_ID"] in seen:
            continue
        seen.add(job["Job_ID"])
        jobs.append(job)
    return jobs


# --- LinkedIn --------------------------------------------------------------
# Job links look like:
#   https://www.linkedin.com/comm/jobs/view/3941234567/?trackingId=...
#   https://www.linkedin.com/jobs/view/3941234567
#   https://www.linkedin.com/jobs/search/?currentJobId=3941234567
# Cards are nested <table>s; company + location sit on a "Company - City" line
# under the title link.
LINKEDIN_LINK_RE = re.compile(r"linkedin\.com/.*(?:/jobs/view/\d+|currentJobId=\d+)", re.I)
LINKEDIN_ID_RE = re.compile(r"/jobs/view/(\d+)|[?&]currentJobId=(\d+)", re.I)


def parse_linkedin(soup, source="LinkedIn"):
    def href_test(href):
        return bool(LINKEDIN_LINK_RE.search(href))

    def id_from_href(href):
        match = LINKEDIN_ID_RE.search(unquote(href))
        return (match.group(1) or match.group(2)) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            if line == title:
                continue
            parts = split_meta_line(line)
            if not parts:
                continue
            if not company and not looks_like_location(parts[0]) \
                    and not is_meta_fragment(parts[0]) and len(parts[0]) <= 80:
                company = parts[0]
                parts = parts[1:]
            for part in parts:
                if not location and looks_like_location(part):
                    location = part
            if company and location:
                break

        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


# --- Indeed ----------------------------------------------------------------
# Two email formats, both handled here:
#
# 1. Classic alert digest - many cards, links carry the job key directly:
#      https://in.indeed.com/rc/clk?jk=1a2b3c4d5e6f7a8b&from=jobalerts
#    Company and location sit on separate lines below the title, then the pay
#    line ("₹30,000 - ₹45,000 a month") and the type ("Full-time").
#
# 2. "Job match" email (donotreply@match.indeed.com) - ONE job, every link
#    wrapped in https://cts.indeed.com/v3/<blob>, and the fields printed as
#    label-above-value pairs:
#      MERN Stack Developer Intern / The SmartBridge / Hyderabad, Telangana
#      Salary <newline> ₹5,000 - ₹10,000 a month
#      Job types <newline> Fresher <newline> Internship
#    indeed_unwrap() recovers the jk= key from the wrapper so both formats
#    dedupe against each other.
INDEED_ID_RE = re.compile(r"[?&](?:jk|jobkey)=([A-Za-z0-9]+)", re.I)


def parse_indeed(soup, source="Indeed"):
    def href_test(href):
        real = indeed_unwrap(href)
        return "indeed." in real.lower() and bool(INDEED_ID_RE.search(unquote(real)))

    def id_from_href(href):
        match = INDEED_ID_RE.search(unquote(indeed_unwrap(href)))
        return match.group(1) if match else ""

    groups = collect_anchor_groups(soup, href_test, id_from_href)
    # In a one-job match email the Salary / Job types block sits outside the
    # title's immediate card, so widen the search to the whole email. Safe only
    # because there is exactly one job to attribute those values to.
    doc_fields = labeled_fields(card_lines(soup)) if len(groups) == 1 else {}

    def extract(group):
        anchor, raw_href, title = pick_title_anchor(group["anchors"])
        href = indeed_unwrap(raw_href)
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)
        fields = labeled_fields(lines) or doc_fields

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            if line == title or FIELD_LABEL_RE.match(line):
                continue
            if looks_like_location(line):
                if not location:
                    location = line
            elif not company and len(line) <= 80 and not is_meta_fragment(line):
                company = line
            if company and location:
                break

        # Labelled values beat sniffing the whole card when both are available.
        types_raw = (fields.get("job types") or fields.get("job type")
                     or fields.get("employment type") or "")
        salary = (fields.get("salary") or fields.get("pay") or sniff_salary(text))
        job_type = sniff_job_type(types_raw) or sniff_job_type(text)
        experience = (fields.get("experience") or fields.get("experience level")
                      or sniff_experience(types_raw) or sniff_experience(text))
        skills = fields.get("skills") or sniff_skills(card, text)

        return build_job(
            source, title, company, location, href,
            indeed_unwrap(pick_apply_link(group["anchors"], raw_href)),
            group["raw_id"],
            experience=experience, job_type=job_type,
            salary=salary, skills=skills,
        )

    return _run_cards(source, groups, extract)


# --- Naukri ----------------------------------------------------------------
# Job links end in a numeric id:
#   https://www.naukri.com/job-listings-python-developer-acme-bengaluru-...-060826501234
# Cards are label-driven: "2-5 Yrs", "Not disclosed", "Key Skills: ..." each on
# their own line or separated by bullets.
NAUKRI_ID_RE = re.compile(r"(?:job-listings-[\w\-%.]*?|/jobs?/)(\d{6,})", re.I)
NAUKRI_ALT_ID_RE = re.compile(r"[?&](?:jobId|jid)=(\w+)", re.I)


def parse_naukri(soup, source="Naukri"):
    def href_test(href):
        low = unquote(href).lower()
        return "naukri.com" in low and ("job-listings-" in low or "jobid=" in low
                                        or "/job/" in low)

    def id_from_href(href):
        href = unquote(href)
        match = NAUKRI_ID_RE.search(href) or NAUKRI_ALT_ID_RE.search(href)
        return match.group(1) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            for part in split_meta_line(line):
                if part == title or _SKILLS_LABEL_RE.search(part):
                    continue
                if looks_like_location(part):
                    location = location or part
                elif not company and len(part) <= 80 and not is_meta_fragment(part):
                    company = part
            if company and location:
                break

        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


# --- Foundit (ex-Monster India) --------------------------------------------
# Job links: https://www.foundit.in/job/<slug>-<numeric id>
#            https://www.foundit.in/seeker/job/12345678
FOUNDIT_ID_RE = re.compile(r"/job/(?:[\w\-%.]*?-)?(\d{5,})", re.I)


def parse_foundit(soup, source="Foundit"):
    def href_test(href):
        low = unquote(href).lower()
        return ("foundit.in" in low or "monsterindia.com" in low) and "/job" in low

    def id_from_href(href):
        match = FOUNDIT_ID_RE.search(unquote(href))
        return match.group(1) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            for part in split_meta_line(line):
                if part == title or _SKILLS_LABEL_RE.search(part):
                    continue
                if looks_like_location(part):
                    location = location or part
                elif not company and len(part) <= 80 and not is_meta_fragment(part):
                    company = part
            if company and location:
                break

        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


# --- Wellfound (ex-AngelList Talent) ---------------------------------------
# Job links: https://wellfound.com/jobs/1234567-backend-engineer
#            https://angel.co/company/acme/jobs/1234567-...
# Cards read "Company - Remote - $60k - $90k - 0-2 years experience".
WELLFOUND_ID_RE = re.compile(r"/jobs/(\d{4,})", re.I)


def parse_wellfound(soup, source="Wellfound"):
    def href_test(href):
        low = unquote(href).lower()
        return ("wellfound.com" in low or "angel.co" in low) and "/jobs/" in low

    def id_from_href(href):
        match = WELLFOUND_ID_RE.search(unquote(href))
        return match.group(1) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0

        # Wellfound prints the company ABOVE the job title, then a single meta
        # line beneath it ("Remote - $60k - $90k - 0-2 years experience").
        for line in reversed(lines[:max(start - 1, 0)]):
            if line != title and len(line) <= 80 and not looks_like_location(line) \
                    and not is_meta_fragment(line):
                company = line
                break

        for line in lines[start:]:
            for part in split_meta_line(line):
                if part == title:
                    continue
                if looks_like_location(part):
                    location = location or part
                elif not company and len(part) <= 80 and not is_meta_fragment(part):
                    company = part
            if company and location:
                break

        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


# --- Cutshort --------------------------------------------------------------
# Job links: https://cutshort.io/job/<slug>-<alnum id>
#            https://cutshort.io/jobs/<id>
# Cards almost always carry an explicit "Skills:" line.
CUTSHORT_ID_RE = re.compile(r"/jobs?/(?:[\w\-%.]*?-)?([A-Za-z0-9]{5,})/?$", re.I)


def parse_cutshort(soup, source="Cutshort"):
    def href_test(href):
        low = unquote(href).lower()
        return "cutshort.io" in low and ("/job/" in low or "/jobs/" in low)

    def id_from_href(href):
        path = urlparse(unquote(href)).path.rstrip("/")
        match = CUTSHORT_ID_RE.search(path)
        return match.group(1) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)

        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            if _SKILLS_LABEL_RE.search(line):
                continue
            for part in split_meta_line(line):
                if part == title:
                    continue
                if looks_like_location(part):
                    location = location or part
                elif not company and len(part) <= 80 and not is_meta_fragment(part):
                    company = part
            if company and location:
                break
        if not company:
            for line in lines[:max(start - 1, 0)]:
                if line != title and len(line) <= 80 and not looks_like_location(line):
                    company = line
                    break

        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


# --- generic fallback for a domain you add to PLATFORM_DOMAINS -------------

def parse_generic(soup, source):
    """Used when a domain in PLATFORM_DOMAINS has no dedicated parser yet."""
    domain_hint = source.lower()

    def href_test(href):
        low = unquote(href).lower()
        return low.startswith("http") and ("job" in low or domain_hint in low)

    def id_from_href(href):
        for key in ("jobId", "jobid", "id", "jk", "job_id"):
            value = query_param(href, key)
            if value:
                return value
        match = re.search(r"/(?:job|jobs|position|opening)s?/([A-Za-z0-9\-]{4,})", unquote(href))
        return match.group(1) if match else ""

    def extract(group):
        anchor, href, title = pick_title_anchor(group["anchors"])
        if not is_title_like(title):
            return None
        card = card_root(anchor)
        lines = card_lines(card)
        text = " | ".join(lines)
        company = location = ""
        try:
            start = lines.index(title) + 1
        except ValueError:
            start = 0
        for line in lines[start:]:
            for part in split_meta_line(line):
                if part == title:
                    continue
                if looks_like_location(part):
                    location = location or part
                elif not company and len(part) <= 80 and not is_meta_fragment(part):
                    company = part
        return build_job(
            source, title, company, location, href,
            pick_apply_link(group["anchors"], href), group["raw_id"],
            experience=sniff_experience(text),
            job_type=sniff_job_type(text),
            salary=sniff_salary(text),
            skills=sniff_skills(card, text),
        )

    return _run_cards(source, collect_anchor_groups(soup, href_test, id_from_href), extract)


PARSERS = {
    "LinkedIn": parse_linkedin,
    "Indeed": parse_indeed,
    "Naukri": parse_naukri,
    "Foundit": parse_foundit,
    "Wellfound": parse_wellfound,
    "Cutshort": parse_cutshort,
}


def make_soup(html: str):
    from bs4 import BeautifulSoup
    try:
        return BeautifulSoup(html, "lxml")
    except Exception:
        return BeautifulSoup(html, "html.parser")


def parse_html(html: str, source: str):
    parser = PARSERS.get(source)
    soup = make_soup(html)
    if parser is None:
        return parse_generic(soup, source)
    return parser(soup)


# ---------------------------------------------------------------------------
# GMAIL
# ---------------------------------------------------------------------------

def gmail_service():
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build

    token_path = _resolve(TOKEN_PATH)
    creds_path = _resolve(CREDENTIALS_PATH)
    creds = None

    if os.path.exists(token_path):
        try:
            creds = Credentials.from_authorized_user_file(token_path, SCOPES)
        except Exception as exc:
            print(f"[warn] could not read {token_path} ({exc}); re-authorising.")
            creds = None

    if creds and creds.valid:
        pass
    elif creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
        except Exception as exc:
            print(f"[warn] token refresh failed ({exc}); re-authorising.")
            creds = None
    else:
        creds = None

    if not creds:
        if not os.path.exists(creds_path):
            raise SystemExit(
                f"[error] {creds_path} not found.\n"
                "Download the OAuth client ('Desktop app') from Google Cloud "
                "Console and save it as credentials.json next to this script. "
                "See README.md."
            )
        if not sys.stdin.isatty() and not os.environ.get("JOB_TRACKER_FORCE_OAUTH"):
            raise SystemExit(
                "[error] No valid token.json and this run is not interactive.\n"
                "Run `python job_tracker.py` once by hand to complete the browser "
                "sign-in, then let the scheduler take over."
            )
        flow = InstalledAppFlow.from_client_secrets_file(creds_path, SCOPES)
        creds = flow.run_local_server(port=0)

    with open(token_path, "w", encoding="utf-8") as handle:
        handle.write(creds.to_json())

    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def load_state() -> dict:
    """Read the resume watermark. A missing or corrupt file just means 'no state'."""
    path = _resolve(STATE_PATH)
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as handle:
            state = json.load(handle)
        return state if isinstance(state, dict) else {}
    except (OSError, ValueError) as exc:
        print(f"[warn] ignoring unreadable {STATE_PATH} ({exc}); treating as first run.")
        return {}


def save_state(watermark: float) -> None:
    """Only ever called after a run that fetched AND saved successfully."""
    path = _resolve(STATE_PATH)
    payload = {
        "last_run_epoch": int(watermark),
        "last_run_local": datetime.fromtimestamp(watermark).strftime("%Y-%m-%d %H:%M:%S"),
        "note": "Watermark for the next run. Delete this file to force a full rescan.",
    }
    try:
        with open(path, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, indent=2)
    except OSError as exc:
        print(f"[warn] could not write {STATE_PATH} ({exc}); "
              "the next run will re-scan the default window.")


def resume_point(state: dict, full_scan: bool = False, since_days: float | None = None):
    """Decide how far back to search. Returns (since_epoch|None, label)."""
    now = time.time()
    floor = now - MAX_LOOKBACK_DAYS * 86400

    if since_days is not None:
        since = max(now - since_days * 86400, floor)
        return since, f"last {since_days:g} day(s) (--since)"

    if full_scan:
        return floor, f"last {MAX_LOOKBACK_DAYS} days (--full-scan)"

    last = state.get("last_run_epoch")
    if not last:
        return None, f"{GMAIL_QUERY_WINDOW} (first run - no state file yet)"

    since = float(last) - CATCH_UP_OVERLAP_MINUTES * 60
    if since < floor:
        gap_days = (now - float(last)) / 86400
        print(f"[warn] last successful run was {gap_days:.1f} days ago; "
              f"capping the catch-up at {MAX_LOOKBACK_DAYS} days.")
        since = floor
    stamp = datetime.fromtimestamp(float(last)).strftime("%Y-%m-%d %H:%M")
    gap_hours = (now - float(last)) / 3600
    return since, f"since last run {stamp} ({gap_hours:.1f}h ago)"


def gmail_query(since_epoch: float | None = None) -> str:
    domains = " OR ".join(f"from:{d}" for d in PLATFORM_DOMAINS)
    window = f"after:{int(since_epoch)}" if since_epoch else GMAIL_QUERY_WINDOW
    return f"{window} ({domains})"


def header_value(payload, name: str) -> str:
    for header in payload.get("headers", []):
        if header.get("name", "").lower() == name.lower():
            return header.get("value", "")
    return ""


def sender_domain(from_header: str) -> str:
    match = re.search(r"@([A-Za-z0-9.\-]+)", from_header or "")
    return match.group(1).lower().rstrip(".") if match else ""


def match_domain(domain: str) -> str | None:
    for configured in PLATFORM_DOMAINS:
        configured = configured.lower().lstrip("@.")
        if domain == configured or domain.endswith("." + configured):
            return configured
    return None


def source_for_domain(domain: str) -> str:
    if domain in SOURCE_NAMES:
        return SOURCE_NAMES[domain]
    return domain.split(".")[0].replace("-", " ").title()


def html_from_payload(payload) -> str:
    """Depth-first walk of the MIME tree, concatenating every text/html part."""
    chunks: list[str] = []

    def walk(part):
        mime = part.get("mimeType", "")
        body = part.get("body", {})
        data = body.get("data")
        if mime == "text/html" and data:
            try:
                chunks.append(base64.urlsafe_b64decode(data).decode("utf-8", "replace"))
            except Exception:
                pass
        for child in part.get("parts", []) or []:
            walk(child)

    walk(payload)
    return "\n".join(chunks)


def fetch_alert_emails(service, query: str):
    """Yield (message_id, subject, source, html) for each matching alert email."""
    messages, page_token = [], None
    while len(messages) < MAX_EMAILS_PER_RUN:
        response = service.users().messages().list(
            userId="me", q=query, pageToken=page_token,
            maxResults=min(100, MAX_EMAILS_PER_RUN - len(messages)),
        ).execute()
        messages.extend(response.get("messages", []))
        page_token = response.get("nextPageToken")
        if not page_token:
            break

    for meta in messages:
        try:
            message = service.users().messages().get(
                userId="me", id=meta["id"], format="full"
            ).execute()
        except Exception as exc:
            print(f"  [warn] could not fetch message {meta['id']}: {exc}")
            continue
        payload = message.get("payload", {})
        from_header = header_value(payload, "From")
        domain = sender_domain(from_header)
        matched = match_domain(domain)
        if not matched:
            continue
        html = html_from_payload(payload)
        if not html.strip():
            print(f"  [warn] no HTML body in message from {domain} - skipped")
            continue
        yield meta["id"], header_value(payload, "Subject"), source_for_domain(matched), html


# ---------------------------------------------------------------------------
# EXCEL - append-only, one sheet per day
# ---------------------------------------------------------------------------

def open_workbook(path: str):
    from openpyxl import Workbook, load_workbook
    if os.path.exists(path):
        return load_workbook(path)
    workbook = Workbook()
    workbook.remove(workbook.active)      # drop the default "Sheet"
    return workbook


def header_map(sheet) -> dict[str, int]:
    """Header name -> 1-based column index, read from row 1."""
    mapping = {}
    for index, cell in enumerate(sheet[1] if sheet.max_row >= 1 else [], start=1):
        name = clean(cell.value)
        if name:
            mapping[name] = index
    return mapping


def existing_job_ids(workbook) -> set[str]:
    """Every Job_ID in EVERY sheet - dedup is global across days."""
    ids: set[str] = set()
    for sheet in workbook.worksheets:
        columns = header_map(sheet)
        column = columns.get("Job_ID")
        if not column:
            continue
        for (value,) in sheet.iter_rows(min_row=2, min_col=column, max_col=column,
                                        values_only=True):
            value = clean(value)
            if value:
                ids.add(value)
    return ids


def get_or_create_sheet(workbook, name: str):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    if name in workbook.sheetnames:
        return workbook[name], False

    sheet = workbook.create_sheet(title=name)
    sheet.append(COLUMNS)
    header_font = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="2F5597")
    for index, column in enumerate(COLUMNS, start=1):
        cell = sheet.cell(row=1, column=index)
        cell.font = header_font
        cell.fill = fill
        cell.alignment = Alignment(vertical="center")
        sheet.column_dimensions[get_column_letter(index)].width = COLUMN_WIDTHS.get(column, 18)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}1"
    return sheet, True


def sort_sheets_newest_first(workbook):
    """Date-named tabs descending, anything else left at the end."""
    try:
        workbook._sheets.sort(
            key=lambda ws: (0, _neg_date_key(ws.title)) if SHEET_NAME_RE.match(ws.title)
            else (1, ws.title)
        )
    except Exception:
        pass                                   # cosmetic only - never fail a run over it


def _neg_date_key(name: str):
    # Invert each digit so plain ascending sort yields newest-first.
    return "".join(str(9 - int(ch)) if ch.isdigit() else ch for ch in name)


def save_workbook(workbook, path: str):
    """Save via a temp file + atomic replace so a crash can't shred the workbook."""
    tmp = path + ".tmp"
    try:
        workbook.save(tmp)
    except PermissionError:
        raise SystemExit(f"[error] cannot write {tmp} - check folder permissions.")
    if KEEP_BACKUP and os.path.exists(path):
        try:
            shutil.copy2(path, path + ".bak")
        except OSError:
            pass
    try:
        os.replace(tmp, path)
    except PermissionError:
        os.remove(tmp)
        raise SystemExit(
            f"[error] {os.path.basename(path)} is open in Excel - close it and re-run. "
            "Nothing was written."
        )


def append_jobs(jobs, excel_path: str, dry_run: bool = False):
    """Append only jobs whose Job_ID appears nowhere in the workbook.

    Existing rows and previous days' sheets are never read-modify-written; we
    only ever call sheet.append(), so manual edits are safe.
    """
    path = _resolve(excel_path)
    sheet_name = datetime.now().strftime("%Y-%m-%d")
    workbook = open_workbook(path)
    known = existing_job_ids(workbook)

    fresh, duplicates = [], 0
    batch_ids = set()
    for job in jobs:
        job_id = job["Job_ID"]
        if job_id in known or job_id in batch_ids:
            duplicates += 1
            continue
        batch_ids.add(job_id)
        fresh.append(job)

    created = False
    if not dry_run:
        sheet, created = get_or_create_sheet(workbook, sheet_name)
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for job in fresh:
            job["Date_Added"] = stamp
            sheet.append([job.get(column, "") for column in COLUMNS])
        sort_sheets_newest_first(workbook)
        save_workbook(workbook, path)

    return {
        "sheet": sheet_name,
        "sheet_created": created,
        "added": len(fresh),
        "duplicates": duplicates,
        "workbook_ids_before": len(known),
        "path": path,
        "rows": fresh,
    }


# ---------------------------------------------------------------------------
# RUN
# ---------------------------------------------------------------------------

def run_once(dry_run: bool = False, full_scan: bool = False,
             since_days: float | None = None) -> int:
    started = datetime.now()
    print("=" * 72)
    print(f"Job tracker run - {started:%Y-%m-%d %H:%M:%S}")
    print("=" * 72)

    # Watermark is taken BEFORE fetching, so mail that arrives mid-run is picked
    # up next time rather than being skipped over.
    watermark = time.time()
    since_epoch, window_label = resume_point(load_state(), full_scan, since_days)
    query = gmail_query(since_epoch)
    print(f"Searching: {window_label}")
    print(f"Gmail query: {query}")

    try:
        service = gmail_service()
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[error] Gmail auth failed: {exc}")
        return 1

    # Say out loud which mailbox token.json actually points at - easy to lose
    # track of when you have more than one Gmail account.
    account = ""
    try:
        account = service.users().getProfile(userId="me").execute().get("emailAddress", "")
        print(f"Mailbox: {account}")
    except Exception:
        pass                              # never fail a run over a cosmetic lookup

    emails_scanned = 0
    all_jobs: list[dict] = []
    per_platform = Counter()

    try:
        for _msg_id, subject, source, html in fetch_alert_emails(service, query):
            emails_scanned += 1
            print(f"\n[{source}] {clean(subject)[:88]}")
            try:
                jobs = parse_html(html, source)
            except Exception as exc:
                print(f"  [warn] parser crashed for {source}: {exc}")
                traceback.print_exc(limit=2)
                continue
            print(f"  -> {len(jobs)} job(s) parsed")
            per_platform[source] += len(jobs)
            all_jobs.extend(jobs)
    except Exception as exc:
        print(f"[error] Gmail fetch failed: {exc}")
        return 1

    try:
        result = append_jobs(all_jobs, EXCEL_PATH, dry_run=dry_run)
    except SystemExit as exc:
        print(exc)
        print("[info] watermark NOT advanced - the next run will re-scan this "
              "window, so nothing is lost.")
        return 1

    # Everything above succeeded, so it is safe to move the resume point forward.
    # On any earlier failure we return early and the old watermark stands.
    if not dry_run:
        save_state(watermark)

    print("\n" + "-" * 72)
    print("SUMMARY")
    print("-" * 72)
    print(f"  Mailbox             : {account or '(unknown)'}")
    print(f"  Search window       : {window_label}")
    print(f"  Emails scanned      : {emails_scanned}")
    print(f"  Jobs found          : {len(all_jobs)}")
    print(f"  New jobs added      : {result['added']}{' (dry run - not written)' if dry_run else ''}")
    print(f"  Duplicates skipped  : {result['duplicates']}")
    print(f"  Today's sheet       : {result['sheet']}"
          f"{' (created)' if result['sheet_created'] else ''}")
    print(f"  Workbook            : {result['path']}")
    print(f"  Known IDs (all days): {result['workbook_ids_before']}")
    if per_platform:
        print("  Per platform        :")
        for source, count in sorted(per_platform.items(), key=lambda kv: -kv[1]):
            added = sum(1 for row in result["rows"] if row["Source"] == source)
            print(f"      {source:<12} found {count:>3}   new {added:>3}")
    else:
        print("  Per platform        : (no alert emails matched)")
    print(f"  Elapsed             : {(datetime.now() - started).total_seconds():.1f}s")
    print("-" * 72)
    return 0


def print_jobs_table(jobs, label: str):
    print(f"\n{'=' * 72}\n{label} - {len(jobs)} job(s)\n{'=' * 72}")
    for index, job in enumerate(jobs, start=1):
        print(f"\n[{index}] {job['Job_Title'] or '(no title)'}")
        for column in COLUMNS:
            if column in ("Job_Title", "Date_Added", "Status", "Resume_Used",
                          "Applied_Date", "Notes"):
                continue
            value = job.get(column, "")
            marker = " " if value else "-"
            print(f"    {marker} {column:<17}: {value}")


def run_samples(directory: str, only: str | None = None) -> int:
    directory = _resolve(directory)
    if not os.path.isdir(directory):
        print(f"[error] no samples directory at {directory}")
        return 1
    files = sorted(f for f in os.listdir(directory) if f.lower().endswith((".html", ".htm")))
    if not files:
        print(f"[error] no .html files in {directory}")
        return 1

    total = 0
    for filename in files:
        source = None
        stem = filename.lower()
        for domain, name in SOURCE_NAMES.items():
            if name.lower() in stem or domain.split(".")[0] in stem:
                source = name
                break
        if source is None:
            print(f"[skip] {filename}: filename does not name a platform "
                  f"(expected one of {', '.join(SOURCE_NAMES.values())})")
            continue
        if only and only.lower() != source.lower():
            continue
        with open(os.path.join(directory, filename), "r", encoding="utf-8",
                  errors="replace") as handle:
            html = handle.read()
        jobs = parse_html(html, source)
        print_jobs_table(jobs, f"{filename}  ->  {source}")
        total += len(jobs)
    print(f"\n{'=' * 72}\nTotal parsed across samples: {total}\n{'=' * 72}")
    return 0


def main() -> int:
    _configure_console()
    parser = argparse.ArgumentParser(description="Personal job-alert aggregator.")
    parser.add_argument("--loop", action="store_true",
                        help=f"run continuously every {INTERVAL_MINUTES} minutes")
    parser.add_argument("--dry-run", action="store_true",
                        help="scan and parse, but do not write jobs.xlsx "
                             "(also leaves the resume point untouched)")
    parser.add_argument("--full-scan", action="store_true",
                        help=f"ignore the saved resume point and scan the last "
                             f"{MAX_LOOKBACK_DAYS} days")
    parser.add_argument("--since", type=float, metavar="DAYS",
                        help="scan the last N days, ignoring the saved resume point")
    parser.add_argument("--samples", nargs="?", const="samples", metavar="DIR",
                        help="parse saved .html samples offline (default dir: samples)")
    parser.add_argument("--parse-file", metavar="PATH",
                        help="parse a single saved .html file")
    parser.add_argument("--source", metavar="NAME",
                        help="platform name for --parse-file / filter for --samples")
    args = parser.parse_args()

    if args.parse_file:
        if not args.source:
            print("[error] --parse-file needs --source "
                  f"(one of: {', '.join(PARSERS)})")
            return 2
        with open(args.parse_file, "r", encoding="utf-8", errors="replace") as handle:
            jobs = parse_html(handle.read(), args.source)
        print_jobs_table(jobs, f"{os.path.basename(args.parse_file)} -> {args.source}")
        return 0

    if args.samples:
        return run_samples(args.samples, args.source)

    if args.loop:
        print(f"Loop mode: running every {INTERVAL_MINUTES} minutes. Ctrl+C to stop.")
        first = True
        while True:
            try:
                # Only the first pass honours --full-scan/--since; after that the
                # saved watermark takes over.
                run_once(dry_run=args.dry_run,
                         full_scan=args.full_scan and first,
                         since_days=args.since if first else None)
                first = False
            except KeyboardInterrupt:
                print("\nStopped.")
                return 0
            except Exception:
                traceback.print_exc()
            time.sleep(INTERVAL_MINUTES * 60)

    return run_once(dry_run=args.dry_run, full_scan=args.full_scan,
                    since_days=args.since)


if __name__ == "__main__":
    sys.exit(main())
