"""Fills in job applications in a browser on this PC and leaves every one for you to check and submit.

  python apply.py              the jobs whose Prepare button you tapped in Telegram
  python apply.py <job link>   one or more jobs from a link
  python apply.py --list       show what is waiting, open nothing

It never presses Submit, never accepts consents and never answers survey questions. Your answers, resume
and history live in the private folder (job-applications, in your user folder), never in this repository.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from html import escape
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import yaml
from playwright.sync_api import Error as BrowserError
from playwright.sync_api import Page, sync_playwright

import watcher

PRIVATE = Path(os.environ.get("JOB_APPLICATIONS_DIR") or Path.home() / "job-applications")
ANSWERS = PRIVATE / "answers.yml"
HISTORY = PRIVATE / "applications.json"
LEARNED = PRIVATE / "learned.json"
REVIEW = PRIVATE / "review.html"

# --------------------------------------------------------------------------- questions

# Left for you every time: what you agree to, and what is personal or legal.
SURVEY = re.compile(
    r"gender|ethnic|\brac(?:e|ial)\b|hispanic|latin[oax]|veteran|disabilit|sexual|orientation|transgender|pronoun|age range|"
    r"date of birth|\bdob\b|religio|caste|marital|self.identif|criminal|convict|aadha?ar|passport|\bpan (?:card|number)", re.I)
CONSENT = re.compile(
    r"consent|privacy|acknowledg|i (?:have )?read|\bagree|certif(?:y|ication that)|declar|terms|confirm that|candidate notice|"
    r"non.?compete|family member|relative|conflict of interest|marketing|future (?:job )?opportunit", re.I)
WHY = re.compile(r"why (?:do|are|would|did|this|us\b|join|work|you|\w+\??$)|what (?:interests|excites|attracts|motivates|draws) you|"
                 r"interest(?:ed)? in (?:this|the|our|working|joining)", re.I)

# (pattern for the question, name of the answer in answers.yml). The first match wins.
RULES = [(re.compile(rx, re.I), key) for rx, key in [
    (r"\breferences?\b|\breferr(?:al|ed|er)|emergency|manager'?s|recruiter", ""),  # about somebody else
    (r"you selected|(?:previous|above|last) (?:response|answer|question)|citizen", ""),  # depends on another answer
    (r"^if (?!you live outside)|\b(?:start|end|from|to) date (?:month|year)", ""),  # depends on another answer, or part of a job history
    (r"^(?:what is your )?(?:legal |preferred )?(?:first|given) name|^(?:what is your )?preferred name", "first_name"),
    (r"^(?:what is your )?(?:legal |preferred )?(?:last|family|sur) ?name", "last_name"),
    (r"^(?:full |legal |your |candidate )*(?:full |legal )?name$", "full_name"),
    (r"^(?:your |personal |primary )?e-?mail(?: address| id)?$", "email"),
    (r"^(?:your |primary |contact )?(?:phone|mobile|contact)(?: ?number| no)?$", "phone"),
    (r"linked ?in", "linkedin"),
    (r"git ?hub", "github"),
    (r"twitter|facebook|instagram", ""),
    (r"portfolio|personal (?:web)?site|^(?:other )?website", "portfolio"),
    (r"notice period", "notice_period"),
    (r"(?:when|how soon|earliest|date).{0,40}(?:start|join|available)|start date|availability to (?:start|join)", "notice_period"),
    (r"(?:expect|desir|salary requirement|target).{0,40}(?:ctc|salary|compensation|pay|package)|(?:ctc|salary|compensation|pay).{0,20}(?:expect|requirement)", "expected_salary"),
    (r"(?:current|present|existing).{0,40}(?:ctc|salary|compensation|package)", "current_salary"),
    # Yes/No questions: only in the plain wording. Anything longer or unusual is left for you.
    (r"^(?:(?:will|do|would) you\b(?!.*(?:authori|eligib|without)).{0,60}\b(?:require|need)\b.{0,60}\bsponsor)", "sponsorship"),
    (r"^are you (?:currently |legally )*(?:authori[sz]ed|eligible|permitted|entitled) to work\b(?!.*(?:sponsor|without|visa|immigra))", "work_authorization"),
    (r"sponsor|immigra|\bvisa\b|(?:authori[sz]|eligib|legal|right).{0,40}work", ""),
    (r"^(?:(?:are|would) you (?:be )?)?(?:willing|open|able|ready|comfortable)\b.{0,30}relocat", "willing_to_relocate"),
    (r"^(?:are|would) you (?:be )?(?:willing|open|able|ready|comfortable)\b.{0,60}(?:hybrid|on-?site|in-?(?:office|person)|office)", "can_work_from_office"),
    (r"relocat|\bhybrid\b|\bon-?site\b|\boffice\b|\bwithin \d+", ""),
    (r"(?:how|where) did you (?:hear|learn|find)|how you heard|source of application", "how_heard"),
    (r"^(?:current |most recent |present |name of )*(?:company|employer|organi[sz]ation)(?: name)?$|(?:current|most recent)\)?,?(?: or (?:previous|most recent)\)?)? (?:company|employer)", "current_company"),
    (r"^(?:current |most recent |present )?(?:job )?title$|current (?:or previous )?(?:role|designation|position|job title)", "current_title"),
    (r"^(?:what is your |your )?(?:total |overall )?(?:years|yrs) of (?:total |overall |work |professional |relevant )*experience$|total (?:years|work|experience)", "years_experience"),
    (r"^(?:school|university|college|institut\w+)(?: name)?$", "school"),
    (r"^(?:highest )?(?:degree|qualification|level of education)$", "degree"),
    (r"^(?:discipline|major|field of study|speciali[sz]ation)$", "discipline"),
    (r"\bc?gpa\b", "cgpa"),
    (r"^country|country.{0,30}(?:reside|live|based|located)|(?:reside|live|based|located).{0,20}country", "country"),
    (r"^state$|^state/province|(?:what|which) state (?:or province )?.{0,20}(?:reside|live)", "state"),
    (r"^(?:current )?(?:location|city|address)(?: \(city\))?$|where are you (?:currently )?(?:located|based)|current (?:city|location)|what city.{0,30}(?:reside|live)", "location"),
]]


def clean(label: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[*✱]|\((?:required|optional)\)", " ", label)).strip(" :?.")


def norm(label: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", clean(label).lower()).strip()


def answer_for(q: dict, job: dict, answers: dict, learned: dict) -> tuple[str, str]:
    """(answer, note). An empty answer means the question is left for you, and the note says why."""
    label = clean(q["label"])
    for rule in answers.get("custom") or []:
        if rule.get("match") and rule.get("answer") not in (None, "") and str(rule["match"]).lower() in label.lower():
            return str(rule["answer"]), "your custom answer"
    if SURVEY.search(label) or SURVEY.search(q["name"]) or "eeoc" in q["name"] or "survey" in q["name"].lower():
        return "", "personal question"
    if CONSENT.search(label) or CONSENT.search(q["name"]):
        return "", "read and decide yourself"
    if norm(label) in learned:
        return learned[norm(label)], "what you answered before, check it still fits"
    if WHY.search(label) and q["kind"] == "text":
        text = str(answers.get("why_company") or "").strip()
        # replace(), not format(): braces in the text must not break anything
        return text.replace("{company}", job["company"]).replace("{title}", job["title"]), "draft from your template, make it specific" if text else "write this one yourself"
    key = next((k for rx, k in RULES if rx.search(label)), None)
    if not key:
        return "", "no saved answer"
    if key == "full_name":
        return f"{answers.get('first_name') or ''} {answers.get('last_name') or ''}".strip(), ""
    if key in LOCAL:
        # True only for jobs in your own country. Anywhere else the answer is yours to give.
        home = str(answers.get("country") or "")
        if not home or not in_country(home, job.get("location", "")) or names_other_place(label, home):
            return "", "depends on the country, answer it yourself"
        value = {"work_authorization": "Yes", "sponsorship": "No"}.get(key) or answers.get(key)
        value = {True: "Yes", False: "No", None: ""}.get(value, value)
        return str(value), f"the job is in {home}, check the wording" if value else f"add {key} to answers.yml"
    value = answers.get(key)
    if isinstance(value, list):  # several wordings of one answer: a dropdown takes the first it has
        value = "|".join(str(v) for v in value)
    value = "" if value is None else str(value).strip()
    if key == "cgpa" and value:
        return value, "check which scale they want"
    return value, "" if value else f"add {key} to answers.yml"


LOCAL = ("work_authorization", "sponsorship", "willing_to_relocate", "can_work_from_office")
ABROAD = re.compile(r"\bU\.?S\.?(?:A\b)?(?![a-z])|\bU\.?K\b|\bE\.?U\b|\bUAE\b|United|America|Canad|Europe|Singapore|German|Austral|Ireland|London|Dubai|Bay Area|New York|Japan|Netherlands")


def in_country(home: str, location: str) -> bool:
    """Every place the job lists is in your country. "Remote" alone doesn't say."""
    places = [p for p in re.split(r"[;|/]", location) if p.strip()]
    here = (lambda p: re.search(rf"\b{re.escape(home)}\b", p, re.I) or (home.lower() == "india" and watcher._INDIA.search(p)))
    return bool(places) and all(here(p) for p in places) and not ABROAD.search(location)


def names_other_place(label: str, home: str) -> bool:
    """The question itself is about somewhere else: "authorized to work in Poland"."""
    if ABROAD.search(label):
        return True
    place = re.search(r"\bwork(?:ing)? (?:\w+ )?in (?:the )?([A-Z]\w+)", label)
    return bool(place) and not in_country(home, place.group(1))


def pick(options: list[str], want: str) -> int | None:
    """The one option that says what you want, or None when that isn't clear."""
    opts, w = [norm(o) for o in options], norm(want)
    if not w:
        return None
    tests = [lambda o: o == w, lambda o: o.startswith(w + " ")]
    if w not in ("yes", "no"):  # a "no" inside a longer sentence is not an answer
        tests.append(lambda o: f" {w} " in f" {o} ")
    for test in tests:
        hits = [i for i, o in enumerate(opts) if o and test(o)]
        if hits:
            return hits[0] if len(hits) == 1 else None
    return None


# --------------------------------------------------------------------------- the page

# Until filling is finished nothing can submit the form, not even a key press or the site's own script.
GUARD = """
window.__applyFilling = true;
const stop = e => { if (window.__applyFilling) { e.preventDefault(); e.stopImmediatePropagation(); } };
addEventListener('submit', stop, true);
addEventListener('click', e => {
  const b = e.target.closest && e.target.closest('button, input[type=submit]');
  if (b && /^\\s*(submit|send|apply)\\b/i.test(b.innerText || b.value || '')) stop(e);
}, true);
for (const f of ['submit', 'requestSubmit']) {
  const real = HTMLFormElement.prototype[f];
  HTMLFormElement.prototype[f] = function (...a) { if (!window.__applyFilling) return real.apply(this, a); };
}
"""

# Lists the questions on the page and marks each control with data-apply, so Python can find it again.
SCAN = r"""() => {
  const text = e => e ? (e.innerText || '').trim() : '';
  const seen = new Map(), out = [];
  let n = 0;
  const boxOf = e => {
    let b = e.closest('.application-question, .select__container, .field-wrapper');
    const f = e.closest('fieldset');
    if (f && (!b || f.contains(b)) && !f.querySelector('input[type=tel]')) b = f;
    const a = e.closest('[class*="fieldEntry"]');
    return a && (!b || a.contains(b)) ? a : b;
  };
  const title = b => {
    if (!b) return '';
    const l = b.querySelector('.application-label, legend, [class*="question-title"], label');
    return (text(l) || text(b)).split('\n')[0];
  };
  const label = e => {
    const by = (e.getAttribute('aria-labelledby') || '').split(' ').map(i => text(document.getElementById(i))).join(' ').trim();
    return (text(e.labels && e.labels[0]).split('\n')[0]) || by || title(boxOf(e)) || e.getAttribute('aria-label') || e.placeholder || '';
  };
  const add = (e, q) => {
    const id = e.dataset.apply || (e.dataset.apply = 'q' + Date.now().toString(36) + n++);
    out.push({id, name: e.name || e.id || '', options: [], value: '', required: false, ...q});
  };
  for (const e of document.querySelectorAll('input, textarea, select')) {
    if (/^(hidden|submit|button|search|image|reset)$/.test(e.type) || /captcha/.test(e.name + e.id)) continue;
    if (e.getAttribute('aria-hidden') === 'true' || e.disabled) continue;
    const box = boxOf(e), req = e.required || e.getAttribute('aria-required') === 'true' || /[*✱]\s*$/.test(title(box));
    if (e.type === 'file') {
      if (/resume|cv\b/i.test(e.id + ' ' + e.name + ' ' + title(box)) && box) add(e, {kind: 'file', label: 'Resume', value: e.files.length ? e.files[0].name : '', required: req});
      continue;
    }
    if (e.type === 'radio' || e.type === 'checkbox') {
      const key = box || e.name;
      const group = e.type === 'radio' && box && new Set([...box.querySelectorAll('input[type=radio]')].map(x => x.name)).size > 1 ? e.name : key;
      if (seen.has(group)) continue;
      seen.set(group, 1);
      const all = box ? [...box.querySelectorAll(`input[type=${e.type}]`)].filter(x => group !== e.name || x.name === e.name) : [e];
      const yesno = box ? [...box.querySelectorAll('button')].filter(b => /^(yes|no)$/i.test(text(b))) : [];
      if (yesno.length === 2) {
        const on = yesno.find(b => /active|selected/i.test(b.className) || b.getAttribute('aria-pressed') === 'true');
        yesno.forEach((b, i) => b.dataset.applyOption = i);
        add(box, {kind: 'buttons', name: e.name, label: title(box), options: yesno.map(text), value: text(on), required: req || !!box.querySelector('[class*="required"]')});
        continue;
      }
      all.forEach((x, i) => x.dataset.applyOption = i);
      const names = all.map(x => text(x.labels && x.labels[0]) || x.value);
      const host = box || e.parentElement;
      add(host, {kind: e.type, name: e.name, label: group === e.name && box ? title(box) + ' ' + names[0] : title(box) || names[0], options: names,
                 value: all.map((x, i) => x.checked ? names[i] : '').filter(Boolean).join(', '), required: req || !!host.querySelector('[class*="required"]')});
      continue;
    }
    const r = e.getBoundingClientRect();
    if (!r.width || !r.height) continue;
    if (e.tagName === 'SELECT') {
      add(e, {kind: 'select', label: title(box) || label(e), options: [...e.options].map(text), value: e.selectedIndex > 0 ? text(e.selectedOptions[0]) : '', required: req});
    } else if (e.getAttribute('role') === 'combobox' || e.id === 'location-input') {
      const shown = box && box.querySelector('[class*="single-value"], [class*="singleValue"]');
      add(e, {kind: 'combo', label: label(e), value: text(shown) || e.value, required: req});
    } else if (e.closest('.select__container') && !e.id) {
      continue;  // Greenhouse's hidden copy of a dropdown
    } else {
      const l = label(e);
      add(e, {kind: 'text', label: l, value: e.value, required: req || /[*✱]/.test(l)});
    }
  }
  return out;
}"""

OPTION = "[role=option]:visible, .dropdown-location:visible"


def fill(page: Page, q: dict, value: str) -> bool:
    """Put one answer in. False when the page didn't take it or no option clearly matches."""
    at = page.locator(f'[data-apply="{q["id"]}"]')
    if q["kind"] == "text":
        at.fill(value)
        return at.input_value().strip() != ""
    if q["kind"] == "select":
        i = pick(q["options"], value)
        if i is None:
            return False
        at.select_option(index=i)
        return True
    if q["kind"] == "combo":
        return choose(page, at, value)
    i = pick(q["options"], value)
    if i is None:
        return False
    option = at.locator(f'[data-apply-option="{i}"]')
    if q["kind"] == "buttons":
        option.click()
    else:
        option.check(force=True)
    return True


def choose(page: Page, box, value: str) -> bool:
    """Pick from a dropdown you type in. Places are searched by city, then matched on the whole answer."""
    parts = [p.strip() for p in value.split(",") if p.strip()]
    box.click()
    box.press_sequentially(parts[0], delay=25)
    options = page.locator(OPTION)
    try:
        options.first.wait_for(timeout=5000)
        page.wait_for_timeout(500)  # the list keeps changing while it searches
    except BrowserError:
        pass
    names = [n.strip() for n in options.all_inner_texts()]
    i = pick(names, value)
    if i is None and len(parts) > 1:  # "Pune, Maharashtra, India": the option that has every part
        hits = [k for k, n in enumerate(names) if all(p.lower() in n.lower() for p in parts)]
        # Some sites shorten the country: "Pune, Maharashtra, IND".
        hits = hits or [k for k, n in enumerate(names) if n.lower().startswith(parts[0].lower() + ",")
                        and n.split(",")[-1].strip().lower().startswith(parts[-1].lower()[:3])]
        i = hits[0] if hits else None
    if i is None:
        box.fill("")
        box.press("Escape")
        return False
    options.nth(i).click()
    return True


def fill_form(page: Page, job: dict, answers: dict, learned: dict, resume: Path | None) -> dict:
    """Fill what we can. Returns {"filled": [(question, answer, note)], "yours": [(question, why, required)]}."""
    filled, yours, done = [], [], set()
    # The resume goes first: some sites read it and overwrite the fields, and ours should win.
    for q in page.evaluate(SCAN):
        if q["kind"] == "file":
            done.add(q["name"])
            if resume:
                page.locator(f'[data-apply="{q["id"]}"]').set_input_files(str(resume))
                page.wait_for_timeout(4000)
                filled.append(("Resume", resume.name, ""))
            else:
                yours.append(("Resume", "attach it yourself", True))
            break
    for _ in range(2):  # a second look: some answers make new questions appear
        for q in page.evaluate(SCAN):
            key = (norm(q["label"]), q["name"])
            if key in done or q["kind"] == "file" or not clean(q["label"]):
                continue
            done.add(key)
            value, note = answer_for(q, job, answers, learned)
            ok, wordings = False, value.split("|") if value and q["kind"] != "text" else [value.split("|")[0]]
            for value in filter(None, wordings):
                try:
                    ok = fill(page, q, value)
                except BrowserError:
                    ok = False
                if ok:
                    break
            if wordings[0] and not ok:
                note = f"couldn't enter “{wordings[0]}”"
            if ok:
                filled.append((clean(q["label"]), value, note))
            elif q["value"] and q["kind"] != "checkbox":
                filled.append((clean(q["label"]), q["value"], "filled by the site, check it"))
            else:
                yours.append((clean(q["label"]), note, q["required"]))
        page.wait_for_timeout(400)
    return {"filled": filled, "yours": yours}


# --------------------------------------------------------------------------- jobs


def form_url(job: dict) -> tuple[str, str]:
    """(kind of site, address of the application form). The kind is "" where only you can fill it in."""
    url, detail = job["url"], job.get("detail") or ""
    m = re.search(r"greenhouse\.io/v1/boards/([^/]+)/jobs/(\d+)", detail) or re.search(r"greenhouse\.io/([\w-]+)/jobs/(\d+)", url)
    if m:
        return "greenhouse", f"https://job-boards.greenhouse.io/embed/job_app?for={m.group(1)}&token={m.group(2)}"
    host, base = urlparse(url).netloc.lower(), re.sub(r"/(?:apply|application)?/?(?:[?#].*)?$", "", url)
    if host in ("jobs.lever.co", "jobs.eu.lever.co"):
        return "lever", base + "/apply"
    if host == "jobs.ashbyhq.com":
        return "ashby", base + "/application"
    if host.endswith("greenhouse.io") and "token" in parse_qs(urlparse(url).query):
        return "greenhouse", url
    return "", url


def read_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


def write_json(path: Path, data: dict) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=1, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)


def tapped_jobs() -> list[dict]:
    """Jobs whose Prepare button you tapped. GitHub records the taps; the jobs come from both checkers."""
    watcher.read_env_file()
    if not os.environ.get("TELEGRAM_BOT_TOKEN"):
        sys.exit("TELEGRAM_BOT_TOKEN is missing from the .env file.")
    if watcher._git("fetch", "-q", "origin") is None:
        print("Can't reach GitHub, using what was last downloaded.")
    shared = json.loads(watcher._git("show", "origin/main:state/seen.json") or "{}")
    jobs = {**read_json(watcher.PC_STATE).get("apply_jobs", {}), **shared.get("apply_jobs", {})}
    taps = shared.get("apply_taps", {})
    found = [(taps[k], {**j, "id": jid}) for jid, j in jobs.items() if (k := watcher.tap_key(jid)) in taps]
    return [j for _, j in sorted(found, key=lambda x: x[0])]


def linked_job(url: str) -> dict:
    parts = [p for p in urlparse(url).path.split("/") if p]
    host = urlparse(url).netloc
    named = host.endswith(("greenhouse.io", "lever.co", "ashbyhq.com")) and parts and parts[0] != "embed"
    return {"id": watcher.apply_id(url), "url": url, "title": "", "location": "",
            "company": parts[0].replace("-", " ").title() if named else host.removeprefix("www.")}


# --------------------------------------------------------------------------- review page


def review_html(rows: list[dict]) -> str:
    def items(r: dict) -> str:
        need = [y for y in r["yours"] if y[2]]
        rest = [y for y in r["yours"] if not y[2]]
        check = [f for f in r["filled"] if f[2]]
        plain = [f for f in r["filled"] if not f[2]]
        out = ""
        if need:
            out += "<h3 class=need>Needs you before you submit</h3><ul>" + "".join(f"<li><b>{escape(q)}</b> <i>{escape(w)}</i></li>" for q, w, _ in need) + "</ul>"
        if check:
            out += "<h3>Check these</h3><ul>" + "".join(f"<li><b>{escape(q)}</b> <i>{escape(n)}</i><p>{escape(v)}</p></li>" for q, v, n in check) + "</ul>"
        if rest:
            out += "<h3>Left empty, optional</h3><ul>" + "".join(f"<li>{escape(q)} <i>{escape(w)}</i></li>" for q, w, _ in rest) + "</ul>"
        if plain:
            out += "<details><summary>Filled from your saved answers</summary><ul>" + "".join(f"<li>{escape(q)}: {escape(v)}</li>" for q, v, _ in plain) + "</ul></details>"
        return out
    body = "".join(
        f"<section><h2>{i}. {escape(r['title'] or r['url'])}</h2><p>{escape(r['company'])}"
        + (f", {escape(r['location'])}" if r.get("location") else "") + f"</p><p class=state>{escape(r['state'])}</p>{items(r)}</section>"
        for i, r in enumerate(rows, 1))
    return f"""<!doctype html><meta charset=utf-8><title>Applications to check</title><style>
body{{font:16px/1.5 "Segoe UI",sans-serif;max-width:760px;margin:32px auto;padding:0 20px;color:#172033}}
section{{border-top:2px solid #172033;margin-top:32px;padding-top:14px}}h2{{font-size:21px;margin:0}}h3{{font-size:16px;margin:16px 0 4px}}
p{{margin:2px 0;white-space:pre-wrap}}ul{{margin:4px 0;padding-left:20px}}i{{color:#5a6780;font-style:normal}}i::before{{content:"("}}i::after{{content:")"}}
.need{{color:#b3261e}}.state{{font-weight:600}}details{{margin-top:12px}}</style>
<h1>{len(rows)} application{"s" if len(rows) != 1 else ""} to check</h1>
<p>Each one is open in its own tab, in this order. Nothing has been submitted. Close this browser window when you are done.</p>{body}"""


# --------------------------------------------------------------------------- session

SUBMITTED = re.compile(r"thank(?:s| you) for (?:applying|your application|submitting|your interest)|application (?:has been |was )?(?:successfully )?(?:submitted|received)", re.I)
DROPPED = ("submitted", "not applying")


def learn(learned: dict, before: list, snapshot: list[dict]) -> int:
    """Remember what you typed into questions we had left empty, for the next form that asks the same."""
    left = {norm(q) for q, why, _ in before if why == "no saved answer"}
    new = {norm(q["label"]): q["value"] for q in snapshot
           if norm(q["label"]) in left and q["value"].strip() and len(q["value"]) < 1500 and q["kind"] != "checkbox"}
    learned.update(new)
    return len(new)


def watch_tabs(browser, tabs: list[tuple[Page, dict]], history: dict, learned: dict) -> None:
    """Wait while you check and submit. Notices the thank-you page and records it."""
    while browser.pages:
        for page, row in tabs:
            if row["status"] == "submitted" or page.is_closed():
                continue
            try:
                questions = page.evaluate(SCAN)
                if len(questions) > 2:
                    row["snapshot"] = questions
                elif row.get("snapshot") and (re.search(r"/(?:confirmation|thanks)\b", page.url) or SUBMITTED.search(page.inner_text("body"))):
                    row["status"] = "submitted"
                    note(history, row)
                    extra = learn(learned, row["yours"], row["snapshot"])
                    write_json(LEARNED, learned)
                    print(f"  Submitted: {row['title']}, {row['company']}" + (f" (remembered {extra} new answers)" if extra else ""))
            except BrowserError:
                continue  # the page is loading or was just closed
        try:
            browser.pages[0].wait_for_timeout(1500)
        except (BrowserError, IndexError):
            time.sleep(0.5)


def note(history: dict, row: dict) -> None:
    history[row["id"]] = {k: row.get(k, "") for k in ("title", "company", "location", "url", "status")} | {"at": time.strftime("%Y-%m-%d %H:%M")}
    write_json(HISTORY, history)


def prepare(browser, job: dict, answers: dict, learned: dict, resume: Path | None) -> tuple[Page, dict]:
    row = {**job, "filled": [], "yours": [], "status": "prepared", "state": ""}
    kind, url = form_url(job)
    page = browser.new_page()
    try:
        page.goto(url, timeout=45000, wait_until="domcontentloaded")
        if not kind:
            row["state"] = "This site isn't supported yet. The job is open for you to apply yourself."
            return page, row
        page.wait_for_selector("input[type=email], input#email, input[name=email]", timeout=20000)
        page.wait_for_timeout(1500)
        if not row["title"]:
            row["title"] = re.sub(r"^Job Application for | - Application$| @ .*$", "", page.title()).strip()
        row |= fill_form(page, row, answers, learned, resume)
        need = sum(1 for y in row["yours"] if y[2])
        row["state"] = f"{len(row['filled'])} answers filled in, " + (f"{need} required left for you" if need else "nothing required is left")
    except BrowserError as e:
        gone = "Timeout" in str(e)
        row["state"] = "No application form found. The job may be closed." if gone else "The page stopped working while filling. Check every field."
    finally:
        try:
            page.evaluate("window.__applyFilling = false")
        except BrowserError:
            pass
    return page, row


def session(jobs: list[dict], answers: dict) -> None:
    history, learned = read_json(HISTORY), read_json(LEARNED)
    resume = PRIVATE / str(answers.get("resume") or "resume.pdf")
    if not resume.is_file():
        print(f"No resume at {resume}: you will have to attach it yourself.")
        resume = None
    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(PRIVATE / "browser", channel="chrome", headless=False, no_viewport=True, args=["--start-maximized"])
        browser.add_init_script(GUARD)
        first = browser.pages[0] if browser.pages else browser.new_page()
        tabs = []
        for i, job in enumerate(jobs, 1):
            print(f"[{i}/{len(jobs)}] {job['title'] or job['url']}, {job['company']}")
            page, row = prepare(browser, job, answers, learned, resume)
            print(f"      {row['state']}")
            tabs.append((page, row))
            note(history, row)
        REVIEW.write_text(review_html([r for _, r in tabs]), encoding="utf-8")
        first.goto(REVIEW.as_uri())
        first.bring_to_front()
        print("\nReady. Check each tab and press Submit yourself. Close the browser when you are done.\n")
        watch_tabs(browser, tabs, history, learned)
    for _, row in tabs:
        if row["status"] != "submitted":
            reply = input(f"{row['title']}, {row['company']}: did you submit it? [y = yes, n = not applying, Enter = later] ").strip().lower()
            row["status"] = {"y": "submitted", "n": "not applying"}.get(reply, "prepared")
            note(history, row)


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("links", nargs="*", help="job links; without any, the jobs you tapped in Telegram")
    ap.add_argument("--list", action="store_true", help="show what is waiting, open nothing")
    ap.add_argument("--limit", type=int, default=10, help="jobs to open at once (default 10)")
    args = ap.parse_args()

    if not ANSWERS.exists():
        PRIVATE.mkdir(parents=True, exist_ok=True)
        ANSWERS.write_text((watcher.ROOT / "answers.example.yml").read_text(encoding="utf-8"), encoding="utf-8")
        sys.exit(f"First time here: fill in {ANSWERS} and put your resume in {PRIVATE} as resume.pdf, then run this again.")
    try:
        answers = yaml.safe_load(ANSWERS.read_text(encoding="utf-8-sig")) or {}
    except yaml.YAMLError as e:
        sys.exit(f"answers.yml can't be read: {e}")

    history = read_json(HISTORY)
    jobs = [linked_job(u) for u in args.links] or [j for j in tapped_jobs() if history.get(j["id"], {}).get("status") not in DROPPED]
    if not jobs:
        print("Nothing waiting. Tap Prepare under a job in Telegram; it can take about 10 minutes to arrive here.")
        return
    if args.list:
        for j in jobs:
            print(f"{'can fill' if form_url(j)[0] else 'open only':10} {j['title']}, {j['company']}")
        return
    if len(jobs) > args.limit:
        print(f"{len(jobs)} waiting, opening the first {args.limit}. Run this again for the rest.")
    session(jobs[: args.limit], answers)


if __name__ == "__main__":
    main()
