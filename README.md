# Job watcher

Checks your companies' career pages every ~10 minutes and sends you a **Telegram message** when
a new job that matches your keywords is posted. It runs free on GitHub Actions, so it keeps
working while your computer is off.

## How it reads career pages

| Career site type | How it's read | Reliability |
|---|---|---|
| Greenhouse, Lever, Ashby, Workday, SmartRecruiters, Workable, Recruitee | their public job feed | very good, sees every job |
| Company's own page that is really one of the above (e.g. stripe.com/jobs, careers.airbnb.com) | finds the feed behind it automatically | very good |
| Big-company portals: Eightfold (Microsoft, Qualcomm, Netflix), Oracle Cloud (Oracle, JPMorgan, TI, Honeywell, Uber, BNY), Jibe (AMD, ZS, Schneider), SuccessFactors (EY, ExxonMobil), Phenom (BCG), and Google, Apple, Amazon, IBM, Goldman Sachs, SAP | each portal's own job data, newest first | very good |
| Any other plain page | reads the job links on the page | OK, but only what's on the first page |
| Pages built entirely by JavaScript (some big-company portals) | not supported yet | `--check` shows **0 jobs**: send me those URLs |

The first time it sees a company it saves the jobs already listed **without alerting** (you get one
"Now watching" summary instead). After that you're alerted only for jobs that are new.

## Choosing what to look for: profiles, from Telegram, any time

Each person (or each kind of job) gets a **profile** with its own titles, places and experience, and
alerts say which profile they are for. Start every command with the profile's name and a colon:

| Send | What happens |
|---|---|
| `/add A: it support, customer success` | alerts for these titles, plus a list of matching jobs open right now |
| `/remove A: customer success` | stop alerts for that title |
| `/location A: india, remote` | only these places (`any` resets) |
| `/experience A: 4` | your years of experience; hides jobs asking for over 1 year more (`any` resets) |
| `/exclude A: director, internship` | never alert on these words (`none` resets) |
| `/search A: data analyst` | one-off list of matching open jobs, nothing saved |
| `/search A` | everything open now for that profile |
| `/clear A` | remove all its titles; its alerts pause |
| `/newprofile C` · `/deleteprofile C` | add or delete a profile |
| `/list` | show all profiles · `/help` shows this list |
| `/digest` | the WhatsApp post now, instead of at 9:00 or 18:00 (see below) |

- **Titles:** `engineer` also matches `Engineering`. `ai + engineer` needs both words, in any order.
- **Places:** `india` includes its main cities, `remote` (or `remote-all`) is remote anywhere, `remote-india` is
  remote in India. A job that doesn't say where it is is always shown.
- **Experience** is read from the job description. If it gives no number, senior titles are guessed (senior 4 years,
  staff/principal/director 8) and anything else is shown.
- `profiles.json` holds the starting profiles. It is read only once; after that Telegram is in charge.
  If the repo is public, so are the profiles: use short labels, not people's names.

Every alert shows the job title (as a link), location, job ID, which title it matched, and the years asked if found.
Each alert ends with a **👥 People there** line: LinkedIn searches for recruiters at that company and for
people in the role that matched (you need to be logged in to LinkedIn). By default it searches by company
name, so it can include former employees. For current employees only, paste the company's LinkedIn page
(e.g. `https://www.linkedin.com/company/stripe`) in the Excel's **LinkedIn** column.

Commands are read at the next check, so replies take up to ~10 minutes (GitHub runs can be late).
With no titles set, no alerts are sent.

`/search` and the list after `/add` cover the jobs the watcher reads: everything for smaller boards,
only the newest 50–200 for the big companies (Google, Amazon, ...), and the newest plus the 20 best matches on Workday sites. New postings
are always caught; old ones deep in a big company's archive may not show up in a search.

## Posting to a WhatsApp channel

The **PUBLIC** profile is for followers, not for you: its jobs never alert the main group. At 9:00 and 18:00 India
time the bot posts them to a second Telegram group as **📋 For WhatsApp** messages. Tap the box to copy it, then paste
it in your WhatsApp channel. If there were no new jobs, nothing is sent. Workday jobs come in a separate message, from your PC.

- Change what goes in from the main group, like any profile: `/add PUBLIC: product manager`, `/experience PUBLIC: 1`.
  The bot ignores commands in the public group.
- Jobs that don't say where they are are left out.
- The group's chat id goes in `TELEGRAM_PUBLIC_CHAT_ID`: a GitHub secret, and a line in `.env` on the PC. To find it, add
  the bot to the group, send `/start` there and run `--telegram-setup` within a few minutes. Without it, posts go to the main group.
- To change the times, edit `DIGEST_HOURS` in `watcher.py`.

Pasting is manual on purpose: tools that post to WhatsApp channels automatically are unofficial, and the number can be banned.

## 1. Company list: `companies.xlsx`

Columns: **Company** and **Career URL** are what matter; rows without a URL are skipped (the
Status column says why). **Keywords / Locations / Exclude / LinkedIn** cells are optional: fill them only to
give one company different rules from your profiles.

Test it on your computer:

```powershell
cd C:\Users\ANAND\job-watcher
.venv\Scripts\python.exe watcher.py --check
```

## 2. Create the Telegram bot (2 minutes)

1. In Telegram, message **@BotFather** → `/newbot` → choose a name. It gives you a **token**.
2. Open your new bot, press **Start**, and send it "hi".
3. Get your chat id:

```powershell
$env:TELEGRAM_BOT_TOKEN = "paste-token-here"; .venv\Scripts\python.exe watcher.py --telegram-setup
```

## 3. Put it on GitHub

1. Create a new repository on github.com, e.g. `job-watcher`.
   - **Public**: free unlimited runs, every 10 min. Your company list is visible to others, but
     your Telegram token is not (it's stored as a secret).
   - **Private**: free plan gives 2,000 minutes a month, and one check of the full list takes
     about 2 minutes, so it can only run about every hour: change the cron in
     `.github/workflows/watch.yml` to `0 * * * *`. Public is strongly recommended.
2. Repository → **Settings → Secrets and variables → Actions → New repository secret**:
   `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID`.
3. Push this folder:

```powershell
git init; git add .; git commit -m "Job watcher"; git branch -M main; git remote add origin https://github.com/YOUR-NAME/job-watcher.git; git push -u origin main
```

4. **Actions** tab → *watch-jobs* → **Run workflow** to start it now. You should get the
   "Now watching" message on Telegram.

## 4. Workday companies: checked from your PC

Workday (Citi, Visa, Cisco, NVIDIA, ...) refuses requests from GitHub's servers, so GitHub skips those sites and
your PC checks them every 15 minutes while you are signed in. Put the bot token and chat id in a file named
`.env` in this folder (git ignores it):

```
TELEGRAM_BOT_TOKEN=...
TELEGRAM_CHAT_ID=...
```

Then create the scheduled task:

```powershell
powershell -ExecutionPolicy Bypass -File pc-task.ps1
```

Profiles and commands still work only through Telegram. After the PC was off, it catches up on jobs posted in the
last 3 days. `state/workday.log` shows what each check did; add `-Remove` to the command to delete the task.

## Applying: the Prepare button and `Apply.cmd`

Alerts for profile **A** have a **📝 Prepare** button under each job. Tap the ones you like, then double-click `Apply.cmd` on
the PC when you have time. It opens each application in Chrome, fills in what it can and shows a list of what is left.
**You check every form and press Submit yourself.** Taps take about 10 minutes to arrive.

One-time setup:

```powershell
.venv\Scripts\python.exe -m pip install -r requirements-apply.txt
```

Then run `Apply.cmd` once. It makes a private folder, `job-applications`, in your user folder. Fill in `answers.yml` there and
add your resume as `resume.pdf`. That folder is outside this repository on purpose: the repository may be public.

- **Fills in:** Greenhouse, Lever and Ashby. Other sites are opened for you to do yourself.
- **Always left for you:** consents, privacy notices, gender, ethnicity and similar surveys, and anything it isn't sure about.
- **Remembers:** when you type an answer it didn't have and submit, it uses it next time a form asks the same question.
- **Before you submit:** these sites receive your resume as soon as it is attached, and Ashby also saves answers as they are typed.
  So only prepare jobs you mean to apply for.
- One job from a link: `Apply.cmd https://jobs.lever.co/company/job-id`. What is waiting: `Apply.cmd --list`.
- Which jobs you tapped can't be read from this repository: `state/seen.json` holds only a code made with your bot token.
- To give another profile the buttons, change `APPLY_PROFILE` in `watcher.py`.
- Tests: `.venv\Scripts\python.exe -m unittest discover tests`

## Changing the list later

Edit `companies.xlsx` and push it again (or upload it on github.com). New companies are picked up
on the next run. Before you edit, run `git pull` because the watcher commits `state/seen.json`.

## Good to know

- GitHub's 10-minute schedule is "best effort": runs can start 5–15 minutes late when GitHub is busy.
- If a page keeps failing, or suddenly shows 0 jobs, for 6 checks in a row (about an hour), you get one ⚠️ message, and a ✅ when it works again.
- If Telegram can't be reached, messages are kept and sent on the next run. That run shows as failed, so
  GitHub emails you; it also does for other problems (e.g. a wrong secret).
- GitHub pauses schedules in repos with no activity for 60 days. The watcher's own commits should
  count as activity, but if alerts stop, check the Actions tab and re-enable the workflow.
