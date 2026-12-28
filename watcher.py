"""Job watcher: checks company career pages and sends a Telegram alert when a
matching job appears.

    python watcher.py                  normal run (what GitHub Actions does)
    python watcher.py --check          test companies.xlsx: what was found per company, no alerts
    python watcher.py --dry-run        full run, prints alerts instead of sending, saves nothing
    python watcher.py --telegram-setup find your Telegram chat id (needs TELEGRAM_BOT_TOKEN)
    python watcher.py --skip-workday   all sites except Workday's (GitHub: Workday refuses its servers)
    python watcher.py --pc             only Workday's sites (your PC, every 15 minutes: see pc-task.ps1)
"""

from __future__ import annotations

import argparse
import hashlib
import hmac
import json
import os
import re
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from html import escape, unescape
from pathlib import Path
from urllib.parse import quote, unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
EXCEL = ROOT / "companies.xlsx"
STATE_FILE = ROOT / "state" / "seen.json"
PC_STATE = ROOT / "state" / "workday.json"  # what the PC has seen; stays on the PC
PC_LOG = ROOT / "state" / "workday.log"
PROFILES = ROOT / "profiles.json"  # starting profiles, read only while the saved state has none

TIMEOUT = 25
WORKERS = 12
FAIL_WARN_AFTER = 6  # consecutive failed runs before a Telegram warning (~1 hour at 10 min)
FORGET_AFTER_DAYS = 90  # drop remembered jobs not listed for this long
MAX_JOBS_PER_ALERT = 15
MAX_LOOKUPS = 150  # job detail pages opened per run, to learn real locations and experience asked
PUBLIC = "PUBLIC"  # this profile's jobs go only into the WhatsApp digest, in the public Telegram group
DIGEST_HOURS = (9, 18)  # when the WhatsApp digest is sent, India time
APPLY_PROFILE = "A"  # this profile's alerts get "Prepare" buttons, read by apply.py on the PC
APPLY_DAYS = 21  # how long alerted jobs and button taps are remembered
OUTBOX_LIMIT = 200  # undelivered Telegram messages kept for the next run

SESSION = requests.Session()
SESSION.headers.update(
    {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/131.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    }
)


# --------------------------------------------------------------------------- data


@dataclass
class Company:
    name: str
    url: str
    keywords: list[str]
    locations: list[str]
    exclude: list[str]
    linkedin: str = ""  # optional: the company's LinkedIn page, for exact "works there now" links
    known: frozenset[str] = frozenset()  # set per run: job ids already seen
    search: tuple[str, ...] = ()  # set per run: titles asked for with /search or /add


@dataclass
class Job:
    id: str
    title: str
    location: str
    url: str
    fresh: bool = True  # False when the site says it was posted long ago
    detail: str = ""  # JSON address of the full posting, where the site has one
    text: str = ""  # the description, where the list already includes it
    years: int | None = None  # minimum years of experience asked, once known


def _split(value: object) -> list[str]:
    if value is None:
        return []
    return [p.strip().lower() for p in re.split(r"[,;\n]", str(value)) if p.strip()]


def read_companies(path: Path = EXCEL) -> list[Company]:
    if not path.exists():
        sys.exit(f"Missing {path.name}. Put your company list there (see README).")
    ws = load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        sys.exit(f"{path.name} is empty.")

    header = [str(h or "").strip().lower() for h in rows[0]]

    def col(*names: str) -> int | None:
        for i, h in enumerate(header):
            if any(n in h for n in names):
                return i
        return None

    c_name = col("company", "name")
    c_url = col("url", "career", "website", "link")
    c_kw = col("keyword", "title", "role")
    c_loc = col("location", "city", "country")
    c_ex = col("exclude", "skip", "ignore")
    c_li = col("linkedin")
    if c_name is None or c_url is None:
        sys.exit(f"{path.name}: the first row needs a 'Company' column and a 'Career URL' column.")

    def cell(row: tuple, i: int | None) -> object:
        return row[i] if i is not None and i < len(row) else None

    out: list[Company] = []
    for row in rows[1:]:
        name = str(cell(row, c_name) or "").strip()
        url = str(cell(row, c_url) or "").strip()
        if not url:
            continue
        if not url.lower().startswith(("http://", "https://")):
            url = "https://" + url
        out.append(
            Company(
                name=name or urlparse(url).netloc,
                url=url,
                keywords=_split(cell(row, c_kw)),
                locations=_split(cell(row, c_loc)),
                exclude=_split(cell(row, c_ex)),
                linkedin=str(cell(row, c_li) or "").strip(),
            )
        )
    return out


def _first_hit(words: list[str], text: str) -> str | None:
    """Words match at the start of a word: 'engineer' matches 'Engineering', 'ai' doesn't match 'maintain'.
    Words of up to 4 letters must match whole: 'java' isn't 'JavaScript', 'ai' isn't 'Airport'.
    'ai + engineer' needs both, in any order: 'Software Engineer, AI Platform'."""
    text = text.lower()

    def has(part: str) -> bool:
        end = r"(?:s)?(?![a-z0-9])" if len(part) <= 4 or part == "intern" else ""  # intern isn't internal
        return bool(re.search(r"(?<![a-z0-9])" + re.escape(part) + end, text))

    return next((w for w in words if all(has(p.strip()) for p in re.split(r"\s\+\s", w))), None)


_INDIA = re.compile(
    r"\bindia\b|\b(?:bengaluru|bangalore|hyderabad|pune|mumbai|delhi|gurgaon|gurugram|noida|chennai|kolkata|ahmedabad|"
    r"kochi|cochin|trivandrum|thiruvananthapuram|coimbatore|jaipur|indore|chandigarh|mohali|nagpur|vadodara|mysore|mysuru|"
    r"mangalore|bhubaneswar|visakhapatnam|vizag|lucknow|karn[aā]taka|maharashtra|telangana|tamil nadu|haryana|"
    r"uttar pradesh|gujarat|kerala)\b|(?<![a-z])ind(?=[-\d ,])", re.I)


def _location_hit(locations: list[str], text: str) -> bool:
    """'india' also knows Indian cities; 'remote' (or 'remote-all') is remote anywhere; 'remote-india' needs both."""
    for loc in locations:
        name = re.sub(r"[\s–-]+", " ", loc).strip()
        if name == "india":
            hit = bool(_INDIA.search(text))
        elif name == "remote india":
            hit = any("remote" in part.lower() and _INDIA.search(part) for part in text.split(";"))
        elif name in ("remote", "remote all", "remote anywhere"):
            hit = "remote" in text.lower()
        else:
            hit = bool(_first_hit([loc], text))
        if hit:
            return True
    return False


_NUMBERS = {w: str(i) for i, w in enumerate("zero one two three four five six seven eight nine ten".split())}
_YEARS = re.compile(
    r"(?<![\d.])(\d{1,2})(?:\.\d)?\)?\s*(\+|plus\b)?\s*((?:years?|yrs?)?\s*(?:-|–|—|to)\s*\d{1,2}(?:\.\d)?\s*\+?\s*)?"
    r"(?:years?|yrs?)\b(?!\s*(?:old|of age))", re.I)
_OPTIONAL = r"prefer|nice to have|bonus|a plus\b|ideal|desired"


def asked_years(text: str) -> int | None:
    """The minimum years of experience a description asks for, or None if it doesn't say."""
    asked = []
    for s in re.split(r"[\n•;]|(?<=[.!?])\s+", text):
        s = re.sub(r"\b(" + "|".join(_NUMBERS) + r")\b(?=[\s(+-])", lambda m: _NUMBERS[m.group(1).lower()], s, flags=re.I)
        found = []
        for m in _YEARS.finditer(s):
            before, after = s[:m.start()], s[m.end():]
            if int(m.group(1)) > 15 or re.search(_OPTIONAL + r"|founded|history|(?:last|past) $", before, re.I):
                continue
            # "5 years of Java preferred" is optional; "5 years of Java, ideally at a bank" is not.
            if re.match(rf"[^,;()]*(?:{_OPTIONAL})", after, re.I):
                continue
            if m.group(2) or m.group(3) or re.search(r"experien|minimum|at least", s, re.I):
                found.append(int(m.group(1)))
        if found:  # "Bachelor's and 4 years, or Master's and 2 years": the easier one counts
            asked.append(min(found) if re.search(r"\bor\b", s) and re.search(r"degree|bachelor|master|ph\.?d", s, re.I) else max(found))
    return max(asked, default=None)


def needed_years(job: Job) -> int | None:
    """Years asked in the description, else a guess from a senior title, else None."""
    if job.years is not None:
        return job.years
    if re.search(r"\b(staff|principal|architect|director|head of|vp|vice president|distinguished)\b", job.title, re.I):
        return 8
    return 4 if re.search(r"\b(senior|sr|lead)\b", job.title, re.I) else None


def title_keyword(c: Company, job: Job, prefs: dict) -> str | None:
    """The keyword this job's title matches (ignoring location and experience), or None."""
    if _first_hit(c.exclude + prefs.get("exclude", []), job.title):
        return None
    return _first_hit(c.keywords or prefs.get("keywords", []), job.title)


def _location_unknown(job: Job) -> bool:
    return not job.location or bool(re.fullmatch(r"\d+ locations?", job.location.strip(), re.I))


def location_ok(c: Company, job: Job, prefs: dict) -> bool:
    locations = c.locations or prefs.get("locations", [])
    return not locations or _location_unknown(job) or _location_hit(locations, job.location)  # unknown never blocks


def matched_keyword(c: Company, job: Job, prefs: dict) -> str | None:
    """The keyword this job matches for one profile, or None. A company's own Keywords/Locations
    cells in the Excel override the profile's for that row."""
    hit = title_keyword(c, job, prefs)
    if not hit or not location_ok(c, job, prefs):
        return None
    has, needs = prefs.get("experience"), needed_years(job)
    if has is not None and needs is not None and needs > has + 1:  # 1 year short is still worth a look
        return None
    return hit


# --------------------------------------------------------------------------- ATS detection

# Most company career pages are powered by an applicant-tracking system (ATS) that
# has a public JSON feed. Using the feed is faster and far more reliable than
# scraping the page, and it works even when the page is built with JavaScript.
_ATS = [
    ("greenhouse", re.compile(r"(?:boards|job-boards)(?:\.eu)?\.greenhouse\.io/(?:embed/job_board(?:/js)?\?for=)?([a-z0-9_-]+)", re.I)),
    ("lever", re.compile(r"jobs\.(eu\.)?lever\.co/([a-z0-9_.-]+)", re.I)),
    ("ashby", re.compile(r"jobs\.ashbyhq\.com/([a-z0-9_.%-]+)", re.I)),
    ("workday", re.compile(r"([a-z0-9-]+)\.(wd\d+)\.myworkdayjobs\.com/(?:[a-z]{2}-[a-z]{2}/)?([a-z0-9_-]+)", re.I)),
    ("smartrecruiters", re.compile(r"(?:careers|jobs)\.smartrecruiters\.com/([a-z0-9_-]+)", re.I)),
    ("workable", re.compile(r"apply\.workable\.com/([a-z0-9_-]+)", re.I)),
    ("recruitee", re.compile(r"([a-z0-9-]+)\.recruitee\.com", re.I)),
]
_NOT_A_SLUG = {"embed", "api", "v1", "www", "app", "wday", "js", "static", "assets", "careers", "jobs"}


def detect_ats(text: str) -> tuple[str, tuple[str, ...]] | None:
    for kind, rx in _ATS:
        for m in rx.finditer(text):
            groups = tuple(g or "" for g in m.groups())
            slug = groups[-1].lower()
            # Workday sites really are named "jobs" or "careers" (paypal.wd1.myworkdayjobs.com/jobs).
            if slug in _NOT_A_SLUG and not (kind == "workday" and slug in ("jobs", "careers")):
                continue
            return kind, groups
    return None


def _get_json(url: str, **kw):
    r = SESSION.get(url, timeout=TIMEOUT, **kw)
    r.raise_for_status()
    return r.json()


def _post_json(url: str, payload: dict):
    for wait in (5, 15, 0):
        r = SESSION.post(url, json=payload, timeout=TIMEOUT, headers={"Accept": "application/json"})
        if r.status_code != 429 or not wait:
            break
        time.sleep(wait)  # rate-limited: back off and retry
    r.raise_for_status()
    return r.json()


def _place(*parts: object) -> str:
    return ", ".join(str(p) for p in parts if p)


def _places(places: list, remote: object = False) -> str:
    out = "; ".join(dict.fromkeys(p for p in places if p))
    return f"Remote, {out}".rstrip(", ") if remote and "remote" not in out.lower() else out


def _plain(html: str) -> str:
    """HTML to text, one line per paragraph or bullet."""
    html = unescape(html) if "&lt;" in html else html
    html = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", html)
    html = re.sub(r"(?i)<br\s*/?>|</(?:li|p|div|h\d|ul|ol|tr)>", "\n", html)
    return unescape(re.sub(r"<[^>]+>", " ", html)).replace("\xa0", " ")


def fetch_greenhouse(board: str) -> list[Job]:
    data = _get_json(f"https://boards-api.greenhouse.io/v1/boards/{board}/jobs")
    return [
        Job(str(j["id"]), j["title"], (j.get("location") or {}).get("name", ""), j["absolute_url"],
            detail=f"https://boards-api.greenhouse.io/v1/boards/{board}/jobs/{j['id']}")
        for j in data.get("jobs", [])
    ]


def fetch_lever(eu: str, slug: str) -> list[Job]:
    host = "api.eu.lever.co" if eu else "api.lever.co"
    data = _get_json(f"https://{host}/v0/postings/{slug}", params={"mode": "json"})
    jobs = []
    for j in data:
        cat = j.get("categories") or {}
        places = cat.get("allLocations") or [cat.get("location")]
        text = "\n".join([j.get("description") or "", *(x.get("content") or "" for x in j.get("lists") or []), j.get("additional") or ""])
        jobs.append(Job(j["id"], j["text"], _places(places, j.get("workplaceType") == "remote"), j["hostedUrl"], text=_plain(text)))
    return jobs


def fetch_ashby(slug: str) -> list[Job]:
    data = _get_json(f"https://api.ashbyhq.com/posting-api/job-board/{unquote(slug)}")
    return [
        Job(j["id"], j["title"], _places([j.get("location"), *(x.get("location") for x in j.get("secondaryLocations") or [])], 
                                         j["workplaceType"] == "Remote" if j.get("workplaceType") else j.get("isRemote")),
            j.get("jobUrl", ""), text=_plain(j.get("descriptionHtml") or ""))
        for j in data.get("jobs", [])
        if j.get("isListed", True)
    ]


def _workday_fresh(posted: str) -> bool:
    p = posted.lower()
    if not p or "today" in p or "yesterday" in p:
        return True
    m = re.search(r"(\d+)\+?\s*days? ago", p)
    return bool(m) and int(m.group(1)) <= 3 and "+" not in p


class _Workday:
    """All Workday sites share one rate limit per visitor address, and GitHub's addresses are shared
    with many others, so HTTP 429 is common there. Requests go out one at a time, spaced; after a 429
    everything pauses for as long as asked. When the time for this run is used up, the remaining sites
    fail quickly and go first on the next run."""
    BUDGET = 300  # seconds per run
    lock = threading.Lock()
    gap = 0.4  # seconds between requests, doubled after each 429
    ready = 0.0  # no request before this moment
    deadline = 0.0
    requests = limited = 0
    asked = ""  # the last Retry-After, kept in the state to see how long Workday wants us away

    @classmethod
    def start(cls) -> None:
        cls.gap, cls.ready, cls.deadline = 0.4, 0.0, time.monotonic() + cls.BUDGET
        cls.requests, cls.limited, cls.asked = 0, 0, ""

    @classmethod
    def call(cls, method: str, url: str, **kw) -> dict:
        r = None
        for _ in range(4):
            with cls.lock:
                now = time.monotonic()
                at = max(now, cls.ready)
                if cls.deadline and at >= cls.deadline:
                    raise RuntimeError("Workday asked us to slow down (429), no time left this run")
                cls.ready = at + cls.gap
            time.sleep(at - now)
            with cls.lock:
                if cls.ready - cls.gap > at + 5:  # another site was told to slow down while we waited
                    continue
                cls.requests += 1
            r = SESSION.request(method, url, timeout=TIMEOUT, headers={"Accept": "application/json"}, **kw)
            if r.status_code != 429:
                break
            asked = r.headers.get("Retry-After", "")
            with cls.lock:
                cls.limited += 1
                cls.asked = asked
                cls.gap = min(cls.gap * 2, 3)
                cls.ready = max(cls.ready, time.monotonic() + (int(asked) if asked.isdigit() else 30))
        if r is None:
            raise RuntimeError("Workday asked us to slow down (429)")
        r.raise_for_status()
        return r.json()


def fetch_workday(tenant: str, wd: str, site: str, known: frozenset[str] = frozenset(), search: tuple[str, ...] = ()) -> list[Job]:
    host = f"{tenant}.{wd}.myworkdayjobs.com"
    api = f"https://{host}/wday/cxs/{tenant}/{site}"
    jobs: dict[str, Job] = {}

    def read(text: str, page: int) -> list[Job]:
        data = _Workday.call("POST", f"{api}/jobs", json={"appliedFacets": {}, "limit": 20, "offset": page * 20, "searchText": text})
        found = []
        for p in data.get("jobPostings", []):
            path = p.get("externalPath")
            if path:
                found.append(Job(path, p.get("title") or "", p.get("locationsText") or "", f"https://{host}/{site}{path}",
                                 fresh=_workday_fresh(p.get("postedOn") or ""), detail=api + path))
        for j in found:
            jobs.setdefault(j.id, j)
        return found

    # Newest first, sometimes after a page of pinned old ones. Read only until a page has recent jobs
    # and all of them are known: usually 1 page, more when many jobs were posted since the last check.
    for page in range(15 if known else 4):
        try:
            found = read("", page)
        except Exception:
            if page < 4:
                raise  # nothing is remembered, so the next run tries this site again
            break  # a very busy site: keep the newest 80+ we have
        recent = [j for j in found if j.fresh]
        if len(found) < 20 or (known and all(j.id in known for j in recent) and (recent or page)):
            break
    # Workday's own search sorts by relevance, not date: no use for alerts, good for /search and /add.
    for text in search[:3]:
        try:
            read(text, 0)
        except Exception:
            break
    return list(jobs.values())


def read_details(jobs: list[Job], limit: int = MAX_LOOKUPS) -> None:
    """Open each job's full posting to learn the years of experience asked and, on Workday, the real
    location: its lists often say just "2 Locations", or a city without its country. If that fails the
    job stays as it was, and what is unknown never blocks an alert."""
    def strings(x: object):
        if isinstance(x, str):
            yield x
        elif isinstance(x, (dict, list)):
            for v in x.values() if isinstance(x, dict) else x:
                yield from strings(v)

    def one(j: Job) -> None:
        try:
            if "/wday/cxs/" in j.detail:
                info = _Workday.call("GET", j.detail)["jobPostingInfo"]
                places = [info.get("location"), *(info.get("additionalLocations") or [])]
                country = (info.get("country") or {}).get("descriptor")
                if country and not any(country.lower() in (p or "").lower() for p in places):
                    places.append(country)
                j.location = _places(places) or j.location
                j.text = _plain(info.get("jobDescription") or "")
            elif not j.text and j.detail:
                j.text = _plain("\n".join(strings(_get_json(j.detail))))
            elif not j.text:
                r = SESSION.get(j.url, timeout=TIMEOUT)
                r.raise_for_status()
                j.text = _plain(r.text)
            j.years = asked_years(j.text)
        except Exception as e:
            print(f"[warn] no details for {j.title[:60]}: {type(e).__name__}")

    if len(jobs) > limit:
        print(f"[warn] {len(jobs)} jobs need details, reading the first {limit}")
    with ThreadPoolExecutor(6) as pool:
        list(pool.map(one, jobs[:limit]))


def fetch_smartrecruiters(slug: str) -> list[Job]:
    jobs: list[Job] = []
    for page in range(10):
        data = _get_json(
            f"https://api.smartrecruiters.com/v1/companies/{slug}/postings",
            params={"limit": 100, "offset": page * 100},
        )
        for j in data.get("content", []):
            loc = j.get("location") or {}
            country = "India" if loc.get("country") == "in" else loc.get("country")
            jobs.append(Job(str(j["id"]), j["name"], _places([_place(loc.get("city"), country)], loc.get("remote")),
                            f"https://jobs.smartrecruiters.com/{slug}/{j['id']}",
                            detail=f"https://api.smartrecruiters.com/v1/companies/{slug}/postings/{j['id']}"))
        if (page + 1) * 100 >= data.get("totalFound", 0):
            break
    return jobs


def fetch_workable(slug: str) -> list[Job]:
    jobs: list[Job] = []
    payload: dict = {"query": "", "location": [], "department": [], "worktype": [], "remote": []}
    for _ in range(10):
        data = _post_json(f"https://apply.workable.com/api/v3/accounts/{slug}/jobs", payload)
        for j in data.get("results", []):
            loc = j.get("location") or {}
            where = _places([_place(loc.get("city"), loc.get("country"))], j.get("remote"))
            jobs.append(Job(j["shortcode"], j["title"], where, f"https://apply.workable.com/{slug}/j/{j['shortcode']}/"))
        if not data.get("nextPage"):
            break
        payload["token"] = data["nextPage"]
    return jobs


def fetch_recruitee(sub: str) -> list[Job]:
    data = _get_json(f"https://{sub}.recruitee.com/api/offers/")
    return [
        Job(str(j["id"]), j["title"], j.get("location", "") or "", j.get("careers_url", ""))
        for j in data.get("offers", [])
    ]


# --------------------------------------------------------------------------- big-company portals
# Each of these was checked against the live site on 2026-12-03, and each lists newest jobs
# first, so reading the first few pages is enough to catch new postings.


def fetch_eightfold(host: str, domain: str) -> list[Job]:
    """Eightfold (Microsoft, Qualcomm, Netflix, ...). Two API generations exist."""
    jobs: list[Job] = []
    r = SESSION.get(f"https://{host}/api/pcsx/search", params={"domain": domain, "query": "", "location": "", "start": 0, "sort_by": "timestamp"}, timeout=TIMEOUT)
    if r.ok:
        for start in range(0, 60, 10):
            if start:
                r = SESSION.get(f"https://{host}/api/pcsx/search", params={"domain": domain, "query": "", "location": "", "start": start, "sort_by": "timestamp"}, timeout=TIMEOUT)
                r.raise_for_status()
            for p in r.json()["data"]["positions"]:
                jobs.append(Job(str(p["id"]), p["name"], "; ".join(p.get("locations") or []), f"https://{host}{p.get('positionUrl') or '/careers/job/' + str(p['id'])}"))
        return jobs
    alt = domain.split(".")[-2] + ".com"  # e.g. explore.jobs.netflix.net serves domain netflix.com
    if alt != domain and not SESSION.get(f"https://{host}/api/apply/v2/jobs", params={"domain": domain, "num": 1}, timeout=TIMEOUT).ok:
        domain = alt
    for start in range(0, 60, 10):
        data = _get_json(f"https://{host}/api/apply/v2/jobs", params={"domain": domain, "start": start, "num": 10, "sort_by": "timestamp"})
        for p in data.get("positions", []):
            jobs.append(Job(str(p["id"]), p["name"], p.get("location", ""), p.get("canonicalPositionUrl") or f"https://{host}/careers/job/{p['id']}"))
    return jobs


def fetch_oracle(host: str, site: str) -> list[Job]:
    """Oracle Recruiting Cloud (Oracle, JPMorgan, Texas Instruments, Honeywell, Uber, ...)."""
    jobs: list[Job] = []
    for offset in range(0, 100, 25):
        data = _get_json(
            f"https://{host}/hcmRestApi/resources/latest/recruitingCEJobRequisitions",
            params={"onlyData": "true", "expand": "requisitionList.secondaryLocations",
                    "finder": f"findReqs;siteNumber={site},facetsList=NONE,limit=25,offset={offset},sortBy=POSTING_DATES_DESC"},
        )
        for q in (data.get("items") or [{}])[0].get("requisitionList", []):
            places = [q.get("PrimaryLocation"), *(x.get("Name") for x in q.get("secondaryLocations") or [])]
            jobs.append(Job(str(q["Id"]), q["Title"], _places(places), f"https://{host}/hcmUI/CandidateExperience/en/sites/{site}/job/{q['Id']}",
                            detail=f"https://{host}/hcmRestApi/resources/latest/recruitingCEJobRequisitionDetails?expand=all&onlyData=true"
                                   f"&finder=ById;Id=%22{q['Id']}%22,siteNumber={site}"))
    return jobs


def fetch_jibe(origin: str, jobs_page: str) -> list[Job]:
    """iCIMS Jibe career sites (AMD, ZS, Schneider Electric, ...)."""
    jobs: list[Job] = []
    for page in range(1, 6):
        data = _get_json(f"{origin}/api/jobs", params={"page": page, "sortBy": "posted_date", "descending": "true", "internal": "false"})
        for j in data.get("jobs", []):
            d = j["data"]
            jobs.append(Job(str(d.get("req_id") or d["slug"]), d["title"], d.get("full_location", ""), f"{jobs_page.rstrip('/')}/{d['slug']}"))
    return jobs


def fetch_amazon() -> list[Job]:
    jobs: list[Job] = []
    for offset in (0, 100):
        data = _get_json("https://www.amazon.jobs/en/search.json", params={"offset": offset, "result_limit": 100, "sort": "recent"})
        for j in data.get("jobs", []):
            jobs.append(Job(str(j["id_icims"]), j["title"], j.get("normalized_location") or j.get("location", ""), "https://www.amazon.jobs" + j["job_path"]))
    return jobs


def fetch_successfactors(search_url: str) -> list[Job]:
    """SAP SuccessFactors career sites (EY, ExxonMobil, ...): a server-rendered results table."""
    base = search_url.split("?")[0]
    jobs: list[Job] = []
    for start in (0, 25):
        r = SESSION.get(base, params={"q": "", "sortColumn": "referencedate", "sortDirection": "desc", "startrow": start}, timeout=TIMEOUT)
        r.raise_for_status()
        for row in BeautifulSoup(r.text, "html.parser").select("tr.data-row"):
            a, loc = row.select_one("a.jobTitle-link"), row.select_one("span.jobLocation")
            if a:
                href = urljoin(base, a["href"])
                jobs.append(Job(href, a.get_text(strip=True), loc.get_text(" ", strip=True) if loc else "", href))
    return jobs


def fetch_phenom(origin: str, ref: str, locale: str, country: str, page_id: str) -> list[Job]:
    """Phenom career sites (BCG, ...). Its sort parameter is ignored, so read everything."""
    jobs: list[Job] = []
    lang = locale.split("_")[0]
    for start in range(0, 3000, 100):
        body = {"lang": locale, "deviceType": "desktop", "country": country, "pageName": "search-results", "ddoKey": "refineSearch",
                "sortBy": "Most recent", "subsearch": "", "from": start, "jobs": True, "counts": False, "all_fields": [], "size": 100,
                "clearAll": False, "jdsource": "facets", "isSliderEnable": False, "pageId": page_id, "siteType": "external",
                "keywords": "", "global": True, "selected_fields": {}, "refNum": ref}
        data = _post_json(f"{origin}/widgets", body)["refineSearch"]
        batch = data["data"]["jobs"]
        for x in batch:
            jobs.append(Job(str(x.get("jobSeqNo") or x["jobId"]), x["title"], x.get("location", ""), f"{origin}/{country}/{lang}/job/{x['jobId']}"))
        if not batch or start + 100 >= data.get("totalHits", 0):
            break
    return jobs


def fetch_google() -> list[Job]:
    jobs: list[Job] = []
    for page in (1, 2, 3):
        r = SESSION.get("https://www.google.com/about/careers/applications/jobs/results", params={"sort_by": "date", "page": page}, timeout=TIMEOUT)
        r.raise_for_status()
        m = re.search(r"AF_initDataCallback\(\{key: 'ds:1'.*?data:(\[.*?\]), sideChannel", r.text, re.S)
        if not m:
            raise RuntimeError("Google careers page layout changed")
        for x in json.loads(m.group(1))[0] or []:
            where = "; ".join(loc[0] for loc in (x[9] or []) if loc)
            jobs.append(Job(x[0], x[1], where, f"https://www.google.com/about/careers/applications/jobs/results/{x[0]}"))
    return jobs


def fetch_apple() -> list[Job]:
    jobs: list[Job] = []
    for page in (1, 2, 3):
        r = SESSION.get("https://jobs.apple.com/en-us/search", params={"sort": "newest", "page": page}, timeout=TIMEOUT)
        r.raise_for_status()
        m = re.search(r'window\.__staticRouterHydrationData\s*=\s*JSON\.parse\("(.*?)"\);', r.text, re.S)
        if not m:
            raise RuntimeError("Apple jobs page layout changed")
        for x in json.loads(json.loads(f'"{m.group(1)}"'))["loaderData"]["search"]["searchResults"]:
            where = "; ".join(loc.get("name", "") for loc in x.get("locations") or [])
            jobs.append(Job(x["positionId"], x["postingTitle"], where,
                            f"https://jobs.apple.com/en-us/details/{x['positionId']}/{x.get('transformedPostingTitle', '')}"))
    return jobs


def fetch_ibm() -> list[Job]:
    body = {"appId": "careers", "scopes": ["careers2"], "query": {"bool": {"must": []}}, "size": 100, "sort": [{"dcdate": "desc"}],
            "lang": "zz", "localeSelector": {}, "sm": {"query": "", "lang": "zz"}, "_source": ["_id", "title", "url", "field_keyword_19"]}
    hits = _post_json("https://www-api.ibm.com/search/api/v2", body)["hits"]["hits"]
    return [Job(h["_source"]["url"], h["_source"]["title"], h["_source"].get("field_keyword_19", ""), h["_source"]["url"]) for h in hits]


def fetch_goldman() -> list[Job]:
    query = ("query GetRoles($searchQueryInput: RoleSearchQueryInput!) { roleSearch(searchQueryInput: $searchQueryInput) "
             "{ totalCount items { roleId jobTitle locations { primary country city } } } }")
    body = {"operationName": "GetRoles", "query": query, "variables": {"searchQueryInput": {
        "page": {"pageSize": 100, "pageNumber": 0}, "sort": {"sortStrategy": "POSTED_DATE", "sortOrder": "DESC"},
        "filters": [], "experiences": ["EARLY_CAREER", "PROFESSIONAL"], "searchTerm": ""}}}
    r = SESSION.post("https://api-higher.gs.com/gateway/api/v1/graphql", json=body, timeout=TIMEOUT,
                     headers={"Origin": "https://higher.gs.com", "Referer": "https://higher.gs.com/"})
    r.raise_for_status()
    out = []
    for x in r.json()["data"]["roleSearch"]["items"]:
        where = "; ".join(_place(loc.get("city"), loc.get("country")) for loc in x.get("locations") or [])
        out.append(Job(x["roleId"], x["jobTitle"], where, f"https://higher.gs.com/roles/{x['roleId'].split('_')[0]}"))
    return out


def fetch_sap() -> list[Job]:
    jobs: list[Job] = []
    for page in (1, 2, 3, 4):
        r = SESSION.get("https://jobs.sap.com/en/jobs/", params={"page": page}, timeout=TIMEOUT)
        r.raise_for_status()
        text = r.text.replace('\\"', '"')
        for m in re.finditer(r'\{"id":"(\d+)","title":"(.*?)","url":"(.*?)".*?"locations":"(.*?)"', text):
            title = json.loads(f'"{m.group(2)}"')
            jobs.append(Job(m.group(1), title, m.group(4), "https://jobs.sap.com" + m.group(3)))
    if not jobs:
        raise RuntimeError("SAP jobs page layout changed")
    return jobs


_ORACLE_URL = re.compile(r"([a-z0-9]+\.fa\.[a-z0-9.]*oraclecloud\.com)/hcmUI/CandidateExperience/[a-z]{2}(?:-[a-z]{2})?/sites/([a-z0-9_]+)", re.I)
_FIXED_PORTALS = {"www.amazon.jobs": "amazon", "amazon.jobs": "amazon", "jobs.apple.com": "apple", "careers.ibm.com": "ibm",
                  "higher.gs.com": "goldman", "jobs.sap.com": "sap"}


def detect_portal(url: str, html: str | None = None) -> tuple[str, tuple[str, ...]] | None:
    """Recognise a big-company portal from its URL, or from its page's HTML."""
    p = urlparse(url)
    host, origin = p.netloc.lower(), f"{p.scheme}://{p.netloc}"
    if host in _FIXED_PORTALS:
        return _FIXED_PORTALS[host], ()
    if host.endswith("google.com") and "/careers" in p.path:
        return "google", ()
    if host.endswith("ibm.com") and "/careers" in p.path:
        return "ibm", ()
    m = _ORACLE_URL.search(url)
    if m:
        return "oracle", (m.group(1), m.group(2))
    if not html:
        return None
    hosts = re.findall(r"([a-z0-9]+\.fa\.[a-z0-9.]*oraclecloud\.com)", html)
    sites = re.findall(r'siteNumber["\s:=]+["\']?([A-Za-z0-9_]+)', html)
    if hosts and sites:
        return "oracle", (hosts[0], sites[0])
    if hosts:
        return "oracle", (hosts[0], "CX_1")
    if "eightfold" in html.lower():
        m = re.search(r'"domain"\s*:\s*"([a-z0-9-]+(?:\.[a-z0-9-]+)+)"', html)
        domain = m.group(1) if m else ".".join(host.split(".")[-2:])
        return "eightfold", (host, domain)
    ph = re.search(r"var phApp = phApp \|\| (\{.*?\});", html, re.S)
    if ph:
        cfg = json.loads(ph.group(1))
        return "phenom", (origin, cfg["refNum"], cfg.get("locale", "en_us"), cfg.get("country", "us"), cfg.get("pageId", "page1"))
    if re.search(r"rmkcdn|j2w\.", html):
        return "successfactors", (url if "/search" in p.path else origin + "/search/",)
    if re.search(r"jibe", html, re.I):
        try:
            if "jobs" in SESSION.get(f"{origin}/api/jobs", params={"page": 1}, timeout=TIMEOUT).json():
                return "jibe", (origin, url.split("?")[0])
        except Exception:
            pass
    return None


def fetch_ats(kind: str, groups: tuple[str, ...], c: Company) -> list[Job]:
    portal = {"eightfold": fetch_eightfold, "oracle": fetch_oracle, "jibe": fetch_jibe, "amazon": fetch_amazon,
              "successfactors": fetch_successfactors, "phenom": fetch_phenom, "google": fetch_google, "apple": fetch_apple,
              "ibm": fetch_ibm, "goldman": fetch_goldman, "sap": fetch_sap}
    if kind in portal:
        return portal[kind](*groups)
    if kind == "greenhouse":
        return fetch_greenhouse(groups[0])
    if kind == "lever":
        return fetch_lever(*groups)
    if kind == "ashby":
        return fetch_ashby(groups[0])
    if kind == "workday":
        return fetch_workday(*groups, known=c.known, search=c.search)
    if kind == "smartrecruiters":
        return fetch_smartrecruiters(groups[0])
    if kind == "workable":
        return fetch_workable(groups[0])
    if kind == "recruitee":
        return fetch_recruitee(groups[0])
    raise ValueError(kind)


# --------------------------------------------------------------------------- plain web pages

_JOB_HREF = re.compile(
    r"/(jobs?|careers?|positions?|openings?|vacanc(y|ies)|requisitions?|opportunit(y|ies)|roles?)/[^/?#]+"
    r"|[?&](job|gh_jid|jobid|job_id|req|reqid|requisitionid|id)=",
    re.I,
)
_NAV_TEXT = {
    "jobs", "careers", "all jobs", "view all jobs", "see all jobs", "open positions", "open roles",
    "apply", "apply now", "learn more", "search jobs", "job search", "read more", "view job",
    "view details", "see openings", "explore jobs", "join us", "life at", "benefits", "students",
}


def fetch_page_links(url: str) -> list[Job]:
    r = SESSION.get(url, timeout=TIMEOUT)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    base = url.split("#")[0].rstrip("/")
    jobs: dict[str, Job] = {}
    for a in soup.find_all("a", href=True):
        href = urljoin(url, a["href"]).split("#")[0]
        if not href.startswith("http") or href.rstrip("/") == base or not _JOB_HREF.search(href):
            continue
        text = " ".join(a.get_text(" ").split())[:150]
        if len(text) < 4 or text.lower() in _NAV_TEXT:
            continue
        jobs.setdefault(href, Job(href, text, "", href))
    return list(jobs.values())


def get_jobs(c: Company, remembered: str | None) -> tuple[list[Job], str, str | None]:
    """Return (jobs, how they were found, feed to remember for next time)."""
    found = detect_ats(c.url) or detect_portal(c.url)
    if found:
        return fetch_ats(*found, c), f"{found[0]} feed", None

    if remembered:  # a feed discovered on this company's page in an earlier run
        kind, _, rest = remembered.partition(":")
        return fetch_ats(kind, tuple(json.loads(rest)), c), f"{kind} feed (via page)", remembered

    r = SESSION.get(c.url, timeout=TIMEOUT)
    r.raise_for_status()
    found = detect_ats(r.url) or detect_portal(r.url, r.text) or detect_ats(r.text)
    if found:
        return fetch_ats(*found, c), f"{found[0]} feed (via page)", f"{found[0]}:{json.dumps(found[1])}"
    page_jobs = fetch_page_links(c.url)
    guessed = guess_feed(c, page_jobs)
    if guessed:
        kind, groups, jobs = guessed
        return jobs, f"{kind} feed (matched page)", f"{kind}:{json.dumps(groups)}"
    return page_jobs, "page links", None


def _norm(t: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", t.lower()).strip()


def guess_feed(c: Company, page_jobs: list[Job]) -> tuple[str, tuple[str, ...], list[Job]] | None:
    """Many custom career pages are a skin over Greenhouse/Lever/Ashby, showing one
    page of results at a time. Try the obvious board names, and accept one only if
    its job titles match titles visible on the page (so we never pick a namesake)."""
    if len(page_jobs) < 2:
        return None
    host = urlparse(c.url).netloc.lower().removeprefix("www.")
    parts = [p for p in host.split(".") if p not in {"careers", "jobs", "career", "com", "co", "in", "io", "org", "net"}]
    name = re.sub(r"\(.*?\)", "", c.name).lower()
    slugs = dict.fromkeys(s for s in (parts[0] if parts else "", re.sub(r"[^a-z0-9]", "", name), re.sub(r"[^a-z0-9]+", "-", name).strip("-")) if s)
    page_titles = {_norm(j.title) for j in page_jobs}
    for slug in slugs:
        for kind, groups in (("greenhouse", (slug,)), ("lever", ("", slug)), ("ashby", (slug,))):
            try:
                jobs = fetch_ats(kind, groups, c)
            except Exception:
                continue
            overlap = sum(any(_norm(j.title) in t or t in _norm(j.title) for t in page_titles) for j in jobs[:2000])
            if jobs and overlap >= min(2, len(page_titles)):
                return kind, groups, jobs
    return None


# --------------------------------------------------------------------------- telegram


def _tg_post(text: str, chat: str, buttons: list | None = None) -> None:
    token = os.environ["TELEGRAM_BOT_TOKEN"]
    data = {"chat_id": chat, "text": text, "parse_mode": "HTML", "disable_web_page_preview": "true"}
    if buttons:
        data["reply_markup"] = json.dumps({"inline_keyboard": buttons})
    for _ in range(4):
        r = requests.post(f"https://api.telegram.org/bot{token}/sendMessage", data=data, timeout=TIMEOUT)
        if r.ok:
            return
        if r.status_code == 429:
            time.sleep(min(int(r.json().get("parameters", {}).get("retry_after", 5)), 60) + 1)
        elif r.status_code == 400 and "migrate_to_chat_id" in r.text:  # a group gets a new id when it is made public
            data["chat_id"] = r.json()["parameters"]["migrate_to_chat_id"]
        elif r.status_code == 400 and "parse entities" in r.text and "parse_mode" in data:
            del data["parse_mode"]  # Telegram dislikes the formatting: send it plain rather than not at all
            data["text"] = re.sub(r"<[^>]+>", "", text)
        else:
            break
    raise RuntimeError(f"Telegram refused the message: {r.status_code} {r.text[:200]}")


class Sender:
    """Sends Telegram messages without ever stopping the run. What can't be delivered is kept in the
    saved state (the outbox) and sent on the next run, so alerts are neither lost nor repeated."""

    def __init__(self, state: dict, dry_run: bool, chat: str = "", outbox: str = "outbox"):
        self.chat = chat
        self.outbox: list = state.setdefault(outbox, [])
        self.dry_run = dry_run
        self.down = False  # Telegram unreachable or refusing us: queue the rest without trying
        self.failed = False

    def __call__(self, text: str, buttons: list | None = None) -> None:
        if self.dry_run:
            labels = "".join(f"\n[{b['text']}]" for row in buttons or [] for b in row)
            print("\n----- telegram -----\n" + re.sub(r"<[^>]+>", "", text) + labels + "\n--------------------")
            return
        chunk = ""
        for line in text.split("\n"):
            if chunk and len(chunk) + len(line) > 3800:
                self._deliver(chunk)
                chunk = ""
            chunk += line + "\n"
        self._deliver(chunk, buttons)

    def flush(self) -> None:
        """Send what an earlier run could not."""
        waiting = self.outbox[:]
        self.outbox.clear()
        for item in waiting:  # a plain text, or [text, buttons]
            self._deliver(*(item if isinstance(item, list) else [item]))

    def _deliver(self, chunk: str, buttons: list | None = None) -> None:
        if not self.down:
            try:
                return _tg_post(chunk, self.chat, buttons)
            except Exception as e:
                self.failed = True
                # A 400 can be about this one message; anything else will hit the others too.
                self.down = not (isinstance(e, RuntimeError) and " 400 " in str(e))
                # A network error's text contains the bot token in its URL: print only its type.
                print(f"[warn] Telegram message kept for the next run: {e if isinstance(e, RuntimeError) else type(e).__name__}")
        self.outbox.append([chunk, buttons] if buttons else chunk)
        del self.outbox[:-OUTBOX_LIMIT]


def telegram_setup() -> None:
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    if not token:
        sys.exit("Set TELEGRAM_BOT_TOKEN first (the token @BotFather gave you).")
    data = requests.get(f"https://api.telegram.org/bot{token}/getUpdates", timeout=TIMEOUT).json()
    if not data.get("ok"):
        sys.exit(f"Telegram says: {data.get('description')}")
    chats = {}
    for u in data.get("result", []):
        msg = u.get("message") or u.get("channel_post") or {}
        chat = msg.get("chat")
        if chat:
            kind = "group" if chat.get("type") in ("group", "supergroup") else "private chat"
            chats[chat["id"]] = f"{kind}: {chat.get('title') or chat.get('first_name') or chat.get('username')}"
    if not chats:
        sys.exit("No messages yet. Send /start to the bot (in the group: /start in the group chat), "
                 "then run this again within a few minutes.")
    for cid, name in chats.items():
        print(f"chat id {cid}  ({name})")


# --------------------------------------------------------------------------- main


def job_line(j: Job, keyword: str | None = None) -> str:
    where = f" — {escape(j.location[:80])}" if j.location else ""
    extra = []
    ref = j.id.strip("/") if len(j.id) <= 30 and not j.id.startswith("http") else ""
    if not ref:  # long internal ids (Workday paths, page URLs): use the requisition number in the link
        m = re.search(r"[_/=-]((?:JR|REQ|R)?[-_]?\d{4,}[A-Z0-9-]*)/?(?:[?#].*)?$", j.url, re.I)
        ref = m.group(1).lstrip("_-") if m else ""
    if ref:
        extra.append(f"ID {escape(ref)}")
    if keyword:
        extra.append(f"#{escape(re.sub(r'[^a-z0-9]+', '_', keyword).strip('_'))}")
    if j.years is not None:
        extra.append(f"asks {j.years}+ yrs" if j.years else "no experience needed")
    tail = f"\n   <i>{' · '.join(extra)}</i>" if extra else ""
    return f'• <a href="{escape(j.url, quote=True)}">{escape(" ".join(j.title.split()))}</a>{where}{tail}'


def people_line(c: Company, keywords: list[str]) -> str:
    """Links to LinkedIn's own people search: recruiters there, and people in the matched roles.
    Links only, on purpose: LinkedIn forbids scraping, and this repo may be public, so no names are collected."""
    m = re.search(r"linkedin\.com/company/([^/?#\s]+)", c.linkedin, re.I)
    # "ENTRATA INDIA PVT. LTD" -> "ENTRATA", "LSEG (Graduate)" -> "LSEG"
    name = re.sub(r"\(.*?\)|\b(?:pvt|ltd|limited|india)\b\.?", " ", c.name, flags=re.I)
    name = " ".join(name.split()) or c.name

    def link(role: str) -> str:
        if m:  # the company's own People tab: current employees only
            url = f"https://www.linkedin.com/company/{m.group(1)}/people/?keywords={quote(role)}"
        else:
            url = "https://www.linkedin.com/search/results/people/?keywords=" + quote(f'"{name}" {role}')
        return f'<a href="{escape(url, quote=True)}">{escape(role)}</a>'

    return "👥 People there: " + " · ".join(link(r.replace(" + ", " ")) for r in list(dict.fromkeys(["recruiter", *keywords]))[:5])


# --------------------------------------------------------------------------- applications


def apply_id(url: str) -> str:
    return hashlib.sha256(url.encode()).hexdigest()[:16]


def tap_key(job_id: str) -> str:
    """How a tapped job is written in the saved state. That file may be public, so it must not show
    which jobs you picked: only someone with the bot token can tell."""
    return hmac.new(os.environ["TELEGRAM_BOT_TOKEN"].encode(), job_id.encode(), hashlib.sha256).hexdigest()[:24]


def prepare_buttons(state: dict, c: Company, jobs: list[Job]) -> list:
    """One "Prepare" button per job, and a note of each job so apply.py can find it from the button."""
    since = time.time() - APPLY_DAYS * 86400
    known = state["apply_jobs"] = {k: v for k, v in state.get("apply_jobs", {}).items() if v["at"] > since}
    rows = []
    for j in jobs:
        jid = apply_id(j.url)
        known[jid] = {"at": time.time(), "company": c.name, "title": " ".join(j.title.split()), "location": j.location[:200],
                      "url": j.url, "detail": j.detail}
        title = known[jid]["title"]
        rows.append([{"text": "📝 Prepare: " + (title if len(title) <= 40 else title[:39] + "…"), "callback_data": "prep:" + jid}])
    return rows


def remember_taps(state: dict, texts: list[str], send) -> None:
    """Save the jobs whose Prepare button was tapped, and forget old taps."""
    since = time.time() - APPLY_DAYS * 86400
    taps = state["apply_taps"] = {k: at for k, at in state.get("apply_taps", {}).items() if at > since}
    names = []
    for jid in dict.fromkeys(t.split()[1] for t in texts):
        taps[tap_key(jid)] = time.time()
        j = state.get("apply_jobs", {}).get(jid)
        names.append(f"• {escape(j['title'])}, {escape(j['company'])}" if j else "• a job from a Workday company")
    if names:
        send("📝 <b>Saved for your next apply session</b>\n" + "\n".join(names) + "\n\nOpen <b>Apply</b> on your PC when you're ready.")


# --------------------------------------------------------------------------- telegram commands

HELP = """<b>Job watcher commands</b>
Each profile has its own job titles, places and experience. Start with the profile's name and a colon:

/add A: it support, customer success — start alerts for these job titles
/remove A: customer success — stop alerts for a title
/location A: india, remote — only these places (any = reset)
/experience A: 4 — your years; hides jobs asking for over 1 year more (any = reset)
/exclude A: director, intern — never alert for these words (none = reset)
/search A: data analyst — open jobs right now, without saving the title
/search A — everything open now for that profile
/clear A — remove all its titles (its alerts pause)
/list — show all profiles
/digest — the WhatsApp post with PUBLIC's jobs since the last one, now instead of at 9:00 or 18:00
/newprofile C · /deleteprofile C

Commas separate several. 'engineer' also matches 'Engineering'; 'ai + engineer' needs both words, in any order.
Places: 'india' includes its cities, 'remote' is remote anywhere, 'remote-india' is remote in India.
Commands are read on the next check (every ~10 min), so replies can take a few minutes."""


def new_profile(**values) -> dict:
    return {"keywords": [], "locations": [], "exclude": [], "experience": None, **values}


def load_profiles(state: dict) -> dict[str, dict]:
    """The saved profiles. The first time: those in profiles.json, else one made of the old single settings."""
    if not state.get("profiles"):
        old = state.get("prefs", {})
        start = json.loads(PROFILES.read_text(encoding="utf-8")) if PROFILES.exists() else {"A": old}
        state["profiles"] = {name: new_profile(**p) for name, p in start.items()}
    state.pop("prefs", None)
    return state["profiles"]


def describe_profile(name: str, p: dict) -> str:
    def show(xs: list[str], empty: str) -> str:
        return ", ".join(escape(x) for x in xs) if xs else f"<i>{empty}</i>"
    years = p.get("experience")
    note = " (WhatsApp digest, no alerts here)" if name == PUBLIC else ""
    return (f"👤 <b>Profile {escape(name)}</b>{note}\n"
            f"🔎 Titles: {show(p['keywords'], 'none: alerts paused, use /add')}\n"
            f"📍 Locations: {show(p['locations'], 'anywhere')}\n"
            f"🎓 Experience: {'<i>any</i>' if years is None else f'{years} years (shows jobs asking up to {years + 1})'}\n"
            f"🚫 Exclude: {show(p['exclude'], 'nothing')}")


def read_commands(state: dict) -> list[str]:
    """New messages you sent the bot, oldest first. Messages from anyone else are ignored.
    A tap on a Prepare button is returned as "/prepare <job id>"."""
    token, chat = os.environ["TELEGRAM_BOT_TOKEN"], str(os.environ["TELEGRAM_CHAT_ID"])
    r = requests.get(f"https://api.telegram.org/bot{token}/getUpdates",
                     params={"offset": state.get("tg_offset", 0), "timeout": 0, "allowed_updates": '["message","callback_query"]'}, timeout=TIMEOUT)
    r.raise_for_status()
    texts = []
    for u in r.json().get("result", []):
        state["tg_offset"] = u["update_id"] + 1
        tap = u.get("callback_query") or {}
        if tap:
            m = re.fullmatch(r"prep:([0-9a-f]{16})", tap.get("data") or "")
            if m and str(((tap.get("message") or {}).get("chat") or {}).get("id")) == chat:
                texts.append(f"/prepare {m.group(1)}")
                try:  # stops the button's spinner; Telegram refuses when the tap is more than a moment old
                    requests.post(f"https://api.telegram.org/bot{token}/answerCallbackQuery", data={"callback_query_id": tap["id"], "text": "Saved"}, timeout=5)
                except requests.RequestException:
                    pass
            continue
        msg = u.get("message") or {}
        text = (msg.get("text") or "").strip()
        # Only commands: in a group the bot also sees normal chat, which it must not answer.
        if str(msg.get("chat", {}).get("id")) == chat and text.startswith("/"):
            texts.append(text)
    return texts


def apply_commands(texts: list[str], profiles: dict[str, dict], send) -> list[tuple[str, list[str]]]:
    """Update the profiles from your commands, reply to each, and return (profile, titles) to search right away."""
    searches: list[tuple[str, list[str]]] = []

    def find(name: str) -> str | None:
        name = re.sub(r"^profile\s+", "", name.strip(), flags=re.I).lower()
        return next((p for p in profiles if p.lower() == name), None)

    for text in texts:
        cmd, _, arg = text.replace("\n", " ", 1).partition(" ") if "\n" in text.split(" ")[0] else text.partition(" ")
        cmd, arg = cmd.split("@")[0].lower(), arg.strip()
        if cmd in ("/list", "/settings", "/keywords", "/status", "/profiles", "/profile"):
            send("\n\n".join(describe_profile(n, p) for n, p in profiles.items()))
            continue
        if cmd in ("/newprofile", "/deleteprofile"):
            name = find(arg)
            if cmd == "/deleteprofile" and name and len(profiles) > 1:
                del profiles[name]
                send(f"🗑 Profile {escape(name)} deleted.")
            elif cmd == "/newprofile" and not name and re.fullmatch(r"[\w-]{1,20}", arg):
                profiles[arg] = new_profile()
                send(f"✅ Profile {escape(arg)} created. Next: /add {escape(arg)}: software engineer")
            else:
                send("Usage: /newprofile C (one short new name), or /deleteprofile C. The last profile can't be deleted.")
            continue
        if cmd not in ("/add", "/watch", "/remove", "/stop", "/delete", "/clear", "/search", "/location", "/locations", "/exclude", "/experience"):
            send(HELP)  # /start, /help, or anything else
            continue

        before, colon, after = arg.partition(":")
        name, value = (find(before), after) if colon else (find(arg), "")
        if not name and not colon and len(profiles) == 1:
            name, value = next(iter(profiles)), arg
        if not name:
            send(f"Which profile? Put its name and a colon first, like:\n{escape(cmd)} {escape(next(iter(profiles)))}: {escape((after if colon else arg).strip()) or '…'}"
                 f"\nProfiles: {escape(', '.join(profiles))}")
            continue
        p, items = profiles[name], _split(value)

        if cmd in ("/add", "/watch"):
            new = [k for k in dict.fromkeys(items) if k not in p["keywords"]]
            p["keywords"] += new
            if new:
                searches.append((name, new))
            send(f"✅ Added: {escape(', '.join(items)) or '(nothing)'}\nI'll send what's open right now, then alert on new ones.\n\n" + describe_profile(name, p))
        elif cmd in ("/remove", "/stop", "/delete"):
            p["keywords"] = [k for k in p["keywords"] if k not in items]
            send("🗑 Removed.\n\n" + describe_profile(name, p))
        elif cmd == "/clear":
            p["keywords"] = []
            send("⏸ All titles removed, alerts paused.\n\n" + describe_profile(name, p))
        elif cmd == "/search":
            terms = items or p["keywords"]
            if terms:
                searches.append((name, terms))
            send(f"🔎 Searching open jobs for profile {escape(name)}…\n<i>For big companies this covers their newest 20–200 jobs, "
                 "plus the best matches on Workday sites.</i>" if terms else f"Usage: /search {escape(name)}: data analyst")
        elif cmd == "/experience":
            m = re.search(r"\d+", value)
            if m or value.strip().lower() in ("", "any", "none"):
                p["experience"] = min(int(m.group()), 50) if m else None
                send("🎓 Updated.\n\n" + describe_profile(name, p))
            else:
                send(f"Usage: /experience {escape(name)}: 4")
        elif cmd in ("/location", "/locations"):
            p["locations"] = [] if items in ([], ["any"], ["anywhere"], ["clear"]) else items
            send("📍 Updated.\n\n" + describe_profile(name, p))
        else:
            p["exclude"] = [] if items in ([], ["none"], ["clear"]) else items
            send("🚫 Updated.\n\n" + describe_profile(name, p))
    return searches


def search_hits(terms: list[str], results: list, profile: dict) -> list[tuple[Company, Job, str]]:
    wanted = {**profile, "keywords": terms}
    return [(c, j, k) for c, jobs, _, _ in results for j in jobs or []
            if (k := matched_keyword(Company(c.name, c.url, [], c.locations, c.exclude), j, wanted))]


def search_message(name: str, terms: list[str], found: list[tuple[Company, Job, str]], where: str = "", limit: int = 40) -> str:
    what = f"👤 {escape(name)} · 🔎 <b>{escape(', '.join(terms[:4]))}{'…' if len(terms) > 4 else ''}</b>{where}"
    if not found:
        return f"{what}: no open jobs right now among your companies. I'll alert you when one appears."
    lines = [f"{what}: {len(found)} open now"]
    last = None
    for c, j, k in found[:limit]:
        if c.name != last:
            lines.append(f"\n<b>{escape(c.name)}</b>")
            last = c.name
        lines.append(job_line(j, k))
    if len(found) > limit:
        lines.append(f"\n…and {len(found) - limit} more. Use /location, /experience or /exclude to narrow it down.")
    return "\n".join(lines)


# --------------------------------------------------------------------------- whatsapp digest


def digest_slot(now: float) -> float:
    """The latest digest time that has passed."""
    t = datetime.fromtimestamp(now, timezone(timedelta(hours=5, minutes=30)))
    slots = [(t - timedelta(days=d)).replace(hour=h, minute=0, second=0, microsecond=0) for d in (0, 1) for h in DIGEST_HOURS]
    return max(s for s in slots if s <= t).timestamp()


def digest_add(state: dict, c: Company, jobs: list[Job]) -> None:
    """Keep jobs for the next digest, each once."""
    queue = state.setdefault("digest", [])
    have = {d["url"] for d in queue}
    for j in jobs:
        if j.url not in have:
            have.add(j.url)
            places = [p.strip() for p in j.location.split(";")]
            place = "; ".join([p for p in places if _INDIA.search(p)] or places)  # a job in 9 countries: show the Indian cities
            queue.append({"company": c.name, "title": j.title, "url": j.url, "location": place, "years": j.years})


def digest_messages(queue: list[dict], limit: int = 3400) -> list[str]:
    """The jobs as WhatsApp posts, each in its own box that Telegram copies with one tap. No profile
    names or LinkedIn people links: these are for a public channel."""
    def clean(text: str, size: int) -> str:  # * _ ~ ` are WhatsApp's formatting signs
        return " ".join(re.sub(r"[*_~`]", " ", text).split())[:size].strip()

    posts, post, last = [], "", None
    for d in sorted(queue, key=lambda d: d["company"].lower()):
        years = d["years"]
        extra = [clean(d["location"], 80), "" if years is None else f"{years}+ yrs" if years else "no experience needed"]
        job = f"\n▪️ {clean(d['title'], 150)}\n" + (f"📍 {' · '.join(x for x in extra if x)}\n" if any(extra) else "") + f"{d['url']}\n"
        heading = f"\n*{clean(d['company'], 80)}*"
        if post and len(escape(post + heading + job)) > limit:
            posts.append(post)
            post, last = "", None
        if d["company"] != last:
            post += heading
            last = d["company"]
        post += job
    posts.append(post)
    n = len(queue)
    out = []
    for i, post in enumerate(posts, 1):
        part = f" ({i}/{len(posts)})" if len(posts) > 1 else ""
        text = f"🆕 *{n} new job opening{'s' if n != 1 else ''}*{part}\n{post}".strip()
        out.append(f"📋 <b>For WhatsApp</b>{part}: tap the box to copy, then paste it in your channel\n<pre>{escape(text, quote=False)}</pre>")
    return out


def send_digest(state: dict, send, reply, asked: bool, now: float, where: str = "") -> None:
    """Send the digest to the public group when its time has come or somebody asked for it in the main group."""
    last = state.setdefault("digest_at", now)  # the first time: start collecting, send at the next digest time
    if not asked and last >= digest_slot(now):
        return
    state["digest_at"] = now
    queue = state.get("digest", [])
    if queue:
        for message in digest_messages(queue):
            send(message)
        state["digest"] = []
        if asked:
            reply(f"📋 WhatsApp digest{where} sent to the public group: {len(queue)} jobs.")
    elif asked:
        reply(f"📋 No new jobs{where} for WhatsApp since the last digest.")


# --------------------------------------------------------------------------- run


def load_state(path: Path | None = None) -> dict:
    path = path or STATE_FILE
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {"companies": {}}


def save_state(state: dict, path: Path | None = None) -> None:
    path = path or STATE_FILE
    path.parent.mkdir(exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=1, sort_keys=True), encoding="utf-8")
    tmp.replace(path)


def on_workday(c: Company) -> bool:
    return (detect_ats(c.url) or [""])[0] == "workday"


def _git(*args: str) -> str | None:
    """Output of a git command, or None if it failed. Never opens a window or asks for a password."""
    try:
        done = subprocess.run(["git", *args], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", timeout=120,
                              stdin=subprocess.DEVNULL, env={**os.environ, "GIT_TERMINAL_PROMPT": "0"},
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return done.stdout if done.returncode == 0 else None
    except (OSError, subprocess.TimeoutExpired):
        return None


def load_pc_state() -> tuple[dict, dict] | None:
    """(what this PC has seen, GitHub's latest state), or None when offline. Telegram commands are
    handled on GitHub, so the profiles come from there."""
    if _git("fetch", "-q", "origin") is None:
        return None
    _git("merge", "--ff-only", "-q", "origin/main")  # newer code and company list, for the next run
    shared = json.loads(_git("show", "origin/main:state/seen.json") or "{}")
    if not shared.get("companies"):
        return None
    state = load_state(PC_STATE)
    if not PC_STATE.exists():  # first time: start from what GitHub had already seen
        state["companies"] = {url: {**st, "fails": 0} for url, st in shared["companies"].items()}
        state["searched"] = time.time()
    return state, shared


def read_env_file() -> None:
    """Settings from the git-ignored .env file, for runs on your PC."""
    env = ROOT / ".env"
    for line in env.read_text(encoding="utf-8-sig").splitlines() if env.exists() else []:
        m = re.match(r"\s*(?:\$env:|export\s+)?(TELEGRAM_\w+)\s*=\s*(.*?)\s*$", line, re.I)
        if m and m.group(2).strip("\"' "):
            os.environ.setdefault(m.group(1).upper(), m.group(2).strip("\"' "))


def _fetch(c: Company, st: dict) -> tuple[Company, list[Job] | None, str, str | None]:
    try:
        return c, *get_jobs(c, st.get("feed"))
    except Exception as e:  # one broken site must not stop the others
        if st.get("feed"):
            st.pop("feed", None)  # the remembered feed may have moved; rediscover next run
        return c, None, f"{type(e).__name__}: {str(e)[:160]}", None


def run(check: bool, dry_run: bool, skip_workday: bool = False, pc: bool = False) -> int:
    if not (check or dry_run):
        missing = [v for v in ("TELEGRAM_BOT_TOKEN", "TELEGRAM_CHAT_ID") if not os.environ.get(v)]
        if missing:
            sys.exit(f"Missing {', '.join(missing)} ({'.env file' if pc else 'GitHub repo secrets'}). Use --dry-run to test without them.")

    companies = read_companies()
    all_urls = {c.url for c in companies}
    if skip_workday or pc:
        companies = [c for c in companies if on_workday(c) == pc]
    if pc:
        loaded = load_pc_state()
        if not loaded:
            print("offline: GitHub can't be reached, trying again next time")
            return 0
        state, shared = loaded
    else:
        state = shared = load_state()
    seen_all: dict = state.setdefault("companies", {})
    today = date.today().isoformat()
    forget_before = (date.today() - timedelta(days=FORGET_AFTER_DAYS)).isoformat()
    profiles = load_profiles(shared)

    main_chat = os.environ.get("TELEGRAM_CHAT_ID", "")
    tg_send = Sender(state, dry_run, main_chat)
    public_send = Sender(state, dry_run, os.environ.get("TELEGRAM_PUBLIC_CHAT_ID") or main_chat, "public_outbox")
    searches: list[tuple[str, list[str]]] = []
    digest_asked = False
    if not (check or dry_run):
        tg_send.flush()
        public_send.flush()
    if pc:  # searches asked on Telegram since the last run here; GitHub noted them
        asked = [s for s in shared.get("searches", []) if s["at"] > state.get("searched", 0) and s["profile"] in profiles]
        searches = [(s["profile"], s["terms"]) for s in asked]
        state["searched"] = max([s["at"] for s in asked], default=state.get("searched", 0))
        digest_asked = shared.get("digest_asked", 0) > state.get("digest_asked", 0)
        state["digest_asked"] = shared.get("digest_asked", 0)
    elif not (check or dry_run):
        try:
            texts = read_commands(state)
            remember_taps(state, [t for t in texts if re.fullmatch(r"/prepare [0-9a-f]{16}", t)], tg_send)
            texts = [t for t in texts if not re.fullmatch(r"/prepare [0-9a-f]{16}", t)]
            others = [t for t in texts if not re.match(r"/digest\b", t, re.I)]
            if len(others) < len(texts):
                digest_asked, state["digest_asked"] = True, time.time()  # the saved time tells the PC to send its part
            searches = [s for s in apply_commands(others, profiles, tg_send) if s[0] in profiles]
        except Exception as e:  # never let a Telegram hiccup stop the job check
            print(f"[warn] could not read Telegram commands: {type(e).__name__}")
        recent = [s for s in state.get("searches", []) if s["at"] > time.time() - 86400]
        state["searches"] = recent + [{"at": time.time(), "profile": name, "terms": terms} for name, terms in searches]

    for c in companies:
        c.known = frozenset(seen_all.get(c.url, {}).get("seen", {}))
        c.search = tuple(dict.fromkeys(term.replace(" + ", " ") for _, terms in searches for term in terms))
    # Workday sites wait for each other, so they get their own workers; those that failed last time go first.
    _Workday.start()
    order = sorted(companies, key=lambda c: -seen_all.get(c.url, {}).get("fails", 0))
    with ThreadPoolExecutor(WORKERS) as pool, ThreadPoolExecutor(3) as workday_pool:
        jobs_by_url = {c.url: (workday_pool if on_workday(c) else pool).submit(_fetch, c, seen_all.get(c.url, {})) for c in order}
        results = [jobs_by_url[c.url].result() for c in companies]

    if check:
        print(f"{'Company':28} {'Found via':28} {'Jobs':>5} {'Match':>6}  Note")
        for c, jobs, source, feed in results:
            if jobs is None:
                print(f"{c.name[:28]:28} {'ERROR':28} {'':>5} {'':>6}  {source}")
                continue
            hits = [j for j in jobs if any(matched_keyword(c, j, p) for p in profiles.values())]
            note = "0 jobs: page probably needs a browser, send me the URL" if not jobs else ""
            print(f"{c.name[:28]:28} {source[:28]:28} {len(jobs):>5} {len(hits):>6}  {note}")
            for j in hits[:3]:
                print(f"{'':30}e.g. {j.title[:70]}  [{j.location[:30]}]")
        return 0

    # Read the full posting of jobs somebody may be alerted about. Workday's listed place can't be
    # trusted yet, so there the title decides; elsewhere title, place and seniority already narrow it down.
    def maybe(c: Company, j: Job, p: dict) -> bool:
        return bool(title_keyword(c, j, p) if "/wday/cxs/" in j.detail else matched_keyword(c, j, p))

    new_jobs = [(c, j) for c, jobs, _, _ in results if "started" in seen_all.get(c.url, {}) for j in jobs or []
                if j.id not in c.known and j.fresh]
    personal = [j for c, j in new_jobs if any(maybe(c, j, p) for name, p in profiles.items() if name != PUBLIC)]
    ids = {id(j) for j in personal}
    # PUBLIC is wide, so it comes after the personal profiles and trusts a place it can read in the list.
    read_details(personal + [j for c, j in new_jobs if PUBLIC in profiles and id(j) not in ids and matched_keyword(c, j, profiles[PUBLIC])])
    # Then of those a search will list: enough to fill its message.
    for name, terms in searches:
        read_details([j for _, j, _ in search_hits(terms, results, profiles[name]) if not j.years and not (j.text and j.detail)][:80])
    print(f"[info] Workday: {_Workday.requests} requests, {_Workday.limited} rate-limited")
    state["workday"] = {"requests": _Workday.requests, "rate_limited": _Workday.limited, "retry_after": _Workday.asked}

    started, failing, recovered = [], [], []
    alerts = 0
    for c, jobs, source, feed in results:
        st = seen_all.setdefault(c.url, {})
        if jobs == [] and st.get("count", 0) >= 5:  # a site that had jobs and now shows none has usually changed
            jobs, source = None, f"shows 0 jobs now, it had {st['count']} before. The site may have changed"
            st.pop("feed", None)  # look for its feed again next run
        if jobs is None:
            st["fails"] = st.get("fails", 0) + 1
            st["error"] = source
            print(f"[fail] {c.name}: {source}")
            if st["fails"] == FAIL_WARN_AFTER:
                failing.append(f"• {escape(c.name)}: {escape(source)}")
            continue
        if st.get("fails", 0) >= FAIL_WARN_AFTER:
            recovered.append(f"• {escape(c.name)}")
        st["fails"] = 0
        st.pop("error", None)
        st["count"] = len(jobs)
        if feed:
            st["feed"] = feed

        seen: dict = st.setdefault("seen", {})
        first_time = "started" not in st
        new = [j for j in jobs if j.id not in seen]
        for j in jobs:
            seen[j.id] = today
        st["seen"] = {k: v for k, v in seen.items() if v >= forget_before}
        print(f"[ok]   {c.name}: {len(jobs)} jobs via {source}, {len(new)} new")

        if first_time:
            st["started"] = today
            started.append(f"• {escape(c.name)}: {len(jobs)} open")
            if not jobs:
                started[-1] += " ⚠️ found nothing, the page may need a browser"
            continue

        for name, p in profiles.items():
            hits = [(j, k) for j in new if j.fresh and (k := matched_keyword(c, j, p))]
            if name == PUBLIC:  # strangers read these: leave out jobs whose place is unknown
                digest_add(state, c, [j for j, _ in hits if not _location_unknown(j)])
                continue
            if not hits:
                continue
            alerts += len(hits)
            who = f" · 👤 {escape(name)}" if len(profiles) > 1 else ""
            lines = [f"🆕 <b>{escape(c.name)}</b>{who}: {len(hits)} new job{'s' if len(hits) > 1 else ''}"]
            lines += [job_line(j, k) for j, k in hits[:MAX_JOBS_PER_ALERT]]
            if len(hits) > MAX_JOBS_PER_ALERT:
                lines.append(f'…and {len(hits) - MAX_JOBS_PER_ALERT} more: <a href="{escape(c.url, quote=True)}">careers page</a>')
            lines.append("\n" + people_line(c, [k for _, k in hits]))
            tg_send("\n".join(lines), prepare_buttons(state, c, [j for j, _ in hits[:MAX_JOBS_PER_ALERT]]) if name == APPLY_PROFILE else None)

    send_digest(state, public_send, tg_send, digest_asked, time.time(), " from Workday companies" if pc else "")
    for name, terms in searches:
        found = search_hits(terms, results, profiles[name])
        if found or not pc:
            tg_send(search_message(name, terms, found, " (Workday companies)" if pc else ""))
    if started:
        tip = "" if any(p["keywords"] for p in profiles.values()) else "\n\nNo job titles set yet. Send /help to start alerts."
        tg_send("👀 <b>Now watching</b> (current jobs saved, you'll hear about new ones):\n" + "\n".join(started) + tip)
    if failing:
        tg_send("⚠️ <b>Can't read these career pages</b> (failing for a while):\n" + "\n".join(failing))
    if recovered:
        tg_send("✅ <b>Working again:</b>\n" + "\n".join(recovered))

    # Forget companies removed from the Excel.
    for url in list(seen_all):
        if url not in all_urls or (pc and url not in {c.url for c in companies}):
            del seen_all[url]
    if not dry_run:
        save_state(state, PC_STATE if pc else None)
    print(f"done: {len(companies)} companies, {alerts} new matching jobs alerted, {len(state.get('digest', []))} waiting for the digest")
    if tg_send.failed or public_send.failed:  # state is saved; the red run makes GitHub email you
        print(f"[warn] {len(tg_send.outbox) + len(public_send.outbox)} Telegram messages waiting for the next run")
        return 1
    return 0


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true", help="test the company list, no alerts, no saving")
    ap.add_argument("--dry-run", action="store_true", help="print alerts instead of sending; save nothing")
    ap.add_argument("--telegram-setup", action="store_true", help="print your Telegram chat id")
    ap.add_argument("--skip-workday", action="store_true", help="leave out Workday sites (the PC checks them)")
    ap.add_argument("--pc", action="store_true", help="only Workday sites, remembered in state/workday.json")
    args = ap.parse_args()
    if args.pc or args.telegram_setup:
        read_env_file()
    if args.pc:
        if sys.stdout is None:  # started by the scheduled task, without a window
            PC_LOG.parent.mkdir(exist_ok=True)
            big = PC_LOG.exists() and PC_LOG.stat().st_size > 1_000_000
            sys.stdout = sys.stderr = open(PC_LOG, "w" if big else "a", encoding="utf-8", buffering=1)
            print(f"\n=== {time.strftime('%Y-%m-%d %H:%M:%S')}")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # emoji on Windows consoles
    if args.telegram_setup:
        telegram_setup()
        return
    sys.exit(run(args.check, args.dry_run, args.skip_workday, args.pc))


if __name__ == "__main__":
    main()
