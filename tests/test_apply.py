"""python -m unittest discover tests   (needs requirements-apply.txt; opens a hidden Chrome, sends nothing)"""
import http.server
import os
import sys
import tempfile
import threading
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import apply
import watcher

ME = {"first_name": "Test", "last_name": "Person", "email": "test@example.com", "phone": "+91 90000 00000", "country": "India",
      "location": "Pune, Maharashtra, India", "linkedin": "https://linkedin.com/in/x", "notice_period": "30 days", "expected_salary": "10 LPA",
      "current_salary": "5 LPA", "willing_to_relocate": True, "can_work_from_office": True, "years_experience": 1,
      "current_company": "Acme", "why_company": "I like {company}.", "how_heard": ["Company website", "Careers page"], "custom": [{"match": "with python", "answer": 2}]}
INDIA = {"company": "Acme", "title": "Engineer", "location": "Bengaluru"}


def ask(label, job=INDIA, learned=None, name="", kind="text"):
    return apply.answer_for({"label": label, "name": name, "kind": kind}, job, ME, learned or {})[0]


class Questions(unittest.TestCase):
    def test_known(self):
        for q, a in {"First Name*": "Test", "Full name ✱": "Test Person", "Legal Name": "Test Person", "Email": "test@example.com", "Phone Number": "+91 90000 00000",
                     "LinkedIn Profile": "https://linkedin.com/in/x", "What is your official notice period?*": "30 days", "What is your expected CTC?*": "10 LPA",
                     "What is your current CTC? Please share the breakup": "5 LPA", "What are your compensation expectations for this role?": "10 LPA",
                     "Are you open to relocating to Pune?*": "Yes", "How did you hear about this position?": "Company website|Careers page", "When can you start a new role?": "30 days",
                     "Please select the country where you currently reside.": "India", "Location (City)*": "Pune, Maharashtra, India", "Current company": "Acme",
                     "Why Acme?": "I like Acme.", "Years of experience with Python": "2", "Total years of experience": "1",
                     "Please list your most recent Employer here.": "Acme", "Legal First Name": "Test", "Preferred Last Name": "Person",
                     "Who is your current or previous employer": "Acme", "Please provide the name of your current (or most recent) company": "Acme",
                     "Are you willing to work from our Pune office 3 days a week?": "Yes", "In what city/town do you currently reside": "Pune, Maharashtra, India"}.items():
            self.assertEqual(ask(q), a, q)

    def test_left_to_you(self):
        for q in ["Gender", "Are you Hispanic/Latino?", "Veteran Status", "What is your age range?", "Privacy Notice", "I confirm I have read the above.",
                  "Candidate Notice: Please read and accept the Global Personal Data Privacy", "Do you have a family member working here?",
                  "How many years of experience do you have with Kubernetes?", "Reference email", "Manager's name", "Preferred pronouns", "Company name of your referrer",
                  "What's the most complex system you've designed?", "Have you previously worked at Acme?"]:
            self.assertEqual(ask(q), "", q)
        self.assertEqual(ask("anything", name="x__systemfield_eeoc_race"), "")

    def test_work_permit_depends_on_country(self):
        q, s = "Are you authorized to work in the country where the job is located?", "Will you require sponsorship for a work visa?"
        self.assertEqual((ask(q), ask(s)), ("Yes", "No"))
        for place in ["London, United Kingdom", "Remote", "", "San Francisco, US", "Bengaluru; Singapore"]:
            self.assertEqual((ask(q, {**INDIA, "location": place}), ask(s, {**INDIA, "location": place})), ("", ""), place)
        for q in ["Are you authorized to work in the United States?", "Are you currently authorized to work in the U.S.?", "Are you authorized to work in Poland?",
                  "Are you legally eligible to work in the country without sponsorship?", "For Acme to anticipate possible immigration needs, will you require sponsorship?",
                  "Do you live within 80 km of the London office?", "Are you able to work from our Foster City, CA office, United States?",
                  "If not currently in the Bay Area, are you willing to relocate?", "Start date year", "Start date month", "Referred by", "Are you authorized to work in the location(s) you selected in your previous response?",
                  "This is a hybrid role, requiring you to work from the office. Can you?"]:
            self.assertEqual(ask(q), "", q)
        self.assertEqual(ask("Are you authorized to work in India?"), "Yes")

    def test_learned(self):
        self.assertEqual(ask("Favourite editor?", learned={"favourite editor": "Vim"}), "Vim")
        learned = {}
        apply.learn(learned, [("Favourite editor", "no saved answer", True), ("Privacy", "read and decide yourself", True)],
                    [{"label": "Favourite editor?", "value": "Vim", "kind": "text"}, {"label": "Privacy", "value": "Yes", "kind": "text"}])
        self.assertEqual(learned, {"favourite editor": "Vim"})

    def test_pick(self):
        self.assertEqual(apply.pick(["Yes", "No"], "no"), 1)
        self.assertEqual(apply.pick(["Yes, I am", "No, I am not"], "No"), 1)
        self.assertIsNone(apply.pick(["I have no relatives", "I have one"], "no"))
        self.assertIsNone(apply.pick(["Within 30 days notice", "Over 30 days notice"], "30 days"))
        self.assertEqual(apply.pick(["Iceland", "India", "Indonesia"], "India"), 1)
        self.assertIsNone(apply.pick(["British Indian Ocean Territory"], "India"))

    def test_form_links(self):
        self.assertEqual(apply.form_url({"url": "https://stripe.com/jobs/search?gh_jid=5", "detail": "https://boards-api.greenhouse.io/v1/boards/stripe/jobs/5"}),
                         ("greenhouse", "https://job-boards.greenhouse.io/embed/job_app?for=stripe&token=5"))
        self.assertEqual(apply.form_url({"url": "https://jobs.lever.co/cred/abc-1/apply?x=1"}), ("lever", "https://jobs.lever.co/cred/abc-1/apply"))
        self.assertEqual(apply.form_url({"url": "https://jobs.ashbyhq.com/atlan/abc-1"}), ("ashby", "https://jobs.ashbyhq.com/atlan/abc-1/application"))
        self.assertEqual(apply.form_url({"url": "https://x.wd3.myworkdayjobs.com/a/job/b"})[0], "")

    def test_review_escapes(self):
        html = apply.review_html([{"title": "<script>x", "url": "", "company": "A", "state": "", "filled": [("<b>", "<i>", "n")], "yours": []}])
        self.assertNotIn("<script>x", html)


class Telegram(unittest.TestCase):
    def setUp(self):
        self.env = mock.patch.dict(os.environ, {"TELEGRAM_BOT_TOKEN": "t0k", "TELEGRAM_CHAT_ID": "-5"})
        self.env.start()
        self.addCleanup(self.env.stop)
        self.company = watcher.Company("Acme", "https://acme.test", [], [], [])
        self.job = watcher.Job("1", "Backend Engineer " * 5, "Pune", "https://jobs.lever.co/acme/1")

    def updates(self, *items):
        reply = mock.Mock(json=lambda: {"result": [{"update_id": i, **u} for i, u in enumerate(items, 7)]})
        return mock.patch.object(watcher.requests, "get", return_value=reply)

    def test_round_trip(self):
        state = {}
        data = watcher.prepare_buttons(state, self.company, [self.job])[0][0]["callback_data"]
        self.assertLessEqual(len(data.encode()), 64)
        tap = {"callback_query": {"id": "1", "data": data, "message": {"chat": {"id": -5}}}}
        stranger = {"callback_query": {"id": "2", "data": data, "message": {"chat": {"id": 99}}}}
        with self.updates(stranger, tap, {"message": {"chat": {"id": -5}, "text": "/list"}}), mock.patch.object(watcher.requests, "post"):
            texts = watcher.read_commands(state)
        self.assertEqual(texts, ["/prepare " + data[5:], "/list"])
        self.assertEqual(state["tg_offset"], 10)
        sent = []
        watcher.remember_taps(state, texts[:1], sent.append)
        self.assertIn("Backend Engineer", sent[0])
        # The public file must not show which job was picked.
        self.assertEqual(len(state["apply_taps"]), 1)
        self.assertNotIn(data[5:], str(state["apply_taps"]))
        with mock.patch.object(watcher, "_git", side_effect=lambda *a: "" if a[0] == "fetch" else __import__("json").dumps(state)), \
             mock.patch.object(watcher, "PC_STATE", Path("missing")):
            self.assertEqual([j["url"] for j in apply.tapped_jobs()], [self.job.url])

    def test_old_ones_forgotten(self):
        state = {"apply_jobs": {"a": {"at": 1}}, "apply_taps": {"b": 1}}
        watcher.remember_taps(state, [], None)
        watcher.prepare_buttons(state, self.company, [self.job])
        self.assertEqual((list(state["apply_jobs"]), state["apply_taps"]), ([watcher.apply_id(self.job.url)], {}))

    def test_buttons_survive_an_outage(self):
        state = {"outbox": ["older plain text"]}
        send = watcher.Sender(state, False, "-5")
        with mock.patch.object(watcher, "_tg_post", side_effect=ConnectionError):
            send("hi", [[{"text": "x", "callback_data": "prep:1"}]])
        with mock.patch.object(watcher, "_tg_post") as post:
            watcher.Sender(state, False, "-5").flush()
        self.assertEqual([c.args[2] for c in post.call_args_list], [None, [[{"text": "x", "callback_data": "prep:1"}]]])
        self.assertEqual(state["outbox"], [])


FORM = """<title>t</title><form action="/submitted" method=post onsubmit="">
<label>Full name*<input name=name required></label><label>Email*<input type=email name=email required></label>
<div class=application-question><div class=application-label>Resume/CV ✱</div><input type=file name=resume></div>
<div class=application-question><div class=application-label>Willing to relocate?*</div><label><input type=radio name=r value=1>Yes</label><label><input type=radio name=r value=2>No</label></div>
<div class=application-question><div class=application-label>Notice period*</div><select name=n required><option>Select...<option>15 days<option>30 days</select></div>
<div class=application-question><div class=application-label>Favourite editor*</div><textarea name=c></textarea></div>
<div class=application-question><div class=application-label>I consent to data processing*</div><label><input type=checkbox name=ok>I agree</label></div>
<button type=submit>Submit application</button></form>"""


class Site(http.server.BaseHTTPRequestHandler):
    posts = 0

    def do_GET(self):
        self.reply(FORM)

    def do_POST(self):
        Site.posts += 1
        self.rfile.read(int(self.headers.get("Content-Length", 0)))
        self.reply("<title>t</title>Thank you for applying!")

    def reply(self, body):
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(body.encode())

    def log_message(self, *a):
        pass


class Browser(unittest.TestCase):
    def test_fills_but_cannot_submit(self):
        server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Site)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.shutdown)
        with tempfile.TemporaryDirectory() as d, apply.sync_playwright() as p, mock.patch.object(apply, "HISTORY", Path(d) / "h.json"), mock.patch.object(apply, "LEARNED", Path(d) / "l.json"):
            resume = Path(d) / "resume.pdf"
            resume.write_bytes(b"%PDF-1.4 test")
            chrome = p.chromium.launch(channel="chrome")
            ctx = chrome.new_context()
            ctx.add_init_script(apply.GUARD)
            page = ctx.new_page()
            page.goto(f"http://127.0.0.1:{server.server_port}/")
            got = apply.fill_form(page, INDIA, ME, {}, resume)
            self.assertEqual({q: v for q, v, _ in got["filled"]}, {"Resume": "resume.pdf", "Full name": "Test Person", "Email": "test@example.com",
                                                                  "Willing to relocate": "Yes", "Notice period": "30 days"})
            self.assertEqual([y[0] for y in got["yours"]], ["Favourite editor", "I consent to data processing"])
            self.assertFalse(page.locator("[name=ok]").is_checked())
            # Every way of submitting is blocked until filling is finished.
            page.locator("[name=c]").fill("Vim")
            page.locator("[name=name]").press("Enter")
            page.click("button")
            page.evaluate("document.forms[0].submit(); document.forms[0].requestSubmit()")
            page.wait_for_timeout(500)
            self.assertEqual(Site.posts, 0)
            # Then you can, and it is noticed and remembered.
            page.evaluate("window.__applyFilling = false")
            row = {"id": "1", "title": "T", "company": "C", "status": "prepared", **got}
            history, learned = {}, {}
            steps = iter([lambda: None, lambda: page.click("button"), lambda: None])

            class Tabs:  # the browser window: closes after you have submitted
                @property
                def pages(self):
                    step = next(steps, None)
                    if step:
                        step()
                        return [page]
                    return []
            apply.watch_tabs(Tabs(), [(page, row)], history, learned)
            self.assertEqual((Site.posts, row["status"], history["1"]["status"], learned), (1, "submitted", "submitted", {"favourite editor": "Vim"}))
            chrome.close()


if __name__ == "__main__":
    unittest.main()
