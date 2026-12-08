# Daily SAP Support Job Matcher

Fetches SAP support, SAP C4C, SAP Business ByDesign, SAP ABAP and
application-support jobs posted in the last 48 hours, scores themm against
`profile.json` (70% skills, 15% experience, 10% location, 5% education), appends
new rows to `data/jobs.xlsx`, and sends the workbook to Telegram every day at
6 PM IST.

## Sources

| Source | Cost | Works from |
|---|---|---|
| **LinkedIn** guest job API (direct) | Free, no key | Anywhere; rate-limited on some networks |
| **Apify Google Search Scraper** (web search) | Free Apify plan includes $5/month | Anywhere, including GitHub Actions |
| **Apify LinkedIn Jobs Scraper** (fallback) | Free Apify plan includes $5/month | Anywhere, including GitHub Actions |
| Telegram Bot API | Free | Anywhere |

The default run tries LinkedIn's public guest API first. It then adds the Apify
LinkedIn scraper and the Apify Google Search Scraper (when `APIFY_TOKEN` is set),
because direct LinkedIn is usually throttled after a few pages. The Google
scraper discovers postings on LinkedIn and company career sites (Greenhouse,
Lever, Ashby, Workday, SmartRecruiters, iCIMS, and similar), then opens each
posting and reads its `JobPosting` JSON-LD (Greenhouse postings use their public
JSON API).

## Run budget (why the GitHub job no longer hits 45 minutes)

The run has a hard wall-clock budget:

- `runBudgetMinutes` (default **20**) — after this, the script stops starting new
  searches or detail fetches, then writes the Excel, saves `seen.json` and sends
  Telegram.
- Each LinkedIn request uses a short timeout (15 s) and only 2 tries for job
  detail pages, so a hanging request cannot eat minutes.
- Job details are read through LinkedIn's guest `jobPosting` API, because
  `/jobs/view/...` returns HTTP 999 to guest requests.
- A job must mention a real SAP term (`SAP`, `ABAP`, `C4C`, `Business ByDesign`,
  `ByD`) and stay within 2 years of the profile experience; generic support
  roles without SAP are skipped.
- Per-run caps: `maxDetailsPerRun` 40, `linkedinPagesPerQuery` 1,
  `apify.maxItems` 40, `apify.webMaxPagesPerQuery` 1, `apify.timeoutMs` 5 min.
- The workflow gives the fetch step 28 minutes and the whole job 40 minutes, so
  it finishes and persists state even if something stalls.

## Two ways to run

| Mode | Sources | PC needed at 6 PM? |
|---|---|---|
| **GitHub-hosted** (default) | Direct LinkedIn + Apify LinkedIn + Apify web search | No |
| **Self-hosted runner** | Same sources from your home IP | Yes, PC online |

Both modes use the same workflow and send the Excel file to Telegram.

## 1. Install and test locally

```powershell
cd "D:\OpenCode AI\job-matcher-sangamithra"
npm install
```

Quick web-search test (needs an Apify token):

```powershell
$env:APIFY_TOKEN="apify_api_..."
$env:JOB_SOURCE="web"
npm run dry -- --max-details=3
```

Direct-LinkedIn test (no token needed):

```powershell
$env:JOB_SOURCE="linkedin"
npm run dry -- --max-details=3
```

Full local run (direct LinkedIn + Apify web search):

```powershell
$env:APIFY_TOKEN="apify_api_..."
npm start
```

Output:

- `data/jobs.xlsx` — full workbook, new rows appended each run
- `data/jobs.csv` — same data as CSV
- `data/daily/jobs-YYYY-MM-DD.xlsx` — all jobs posted in the last 48 hours (sent to Telegram)
- `data/seen.json` — job IDs already processed
- `data/last-run.json` — summary used by the Telegram caption
- `data/logs/YYYY-MM-DD.log` — run log

### Seed from an existing CSV

```powershell
node index.js --import-csv="C:\path\to\jobs.csv"
```

## 2. Create the Telegram bot

1. Message **@BotFather** → `/newbot` → copy the token.
2. Send your bot any message.
3. Open this URL (replace `<TOKEN>`):

   ```text
   https://api.telegram.org/bot<TOKEN>/getUpdates
   ```

   Copy `chat.id`. For a group, add the bot, send a message there, and use the
   negative ID (e.g. `-1001234567890`). For a channel, add the bot as admin and
   use `@yourchannel`.

## 3. Create an Apify account and token

1. Sign up at <https://console.apify.com/sign-up> (the Free plan includes $5/month).
2. Open **Settings → Integrations → API tokens** and copy the personal token
   (`apify_api_...`).
3. Keep it as `APIFY_TOKEN`; do not commit it to the repo.

The free plan is enough for this project. If the credit runs out, the Apify
sources are skipped with a log message and the run still writes the Excel file
from direct LinkedIn.

## 4. Push to GitHub and add secrets

```powershell
cd "D:\OpenCode AI\job-matcher-sangamithra"
git branch -M main
git remote add origin https://github.com/<your-user>/<your-repo>.git
git push -u origin main
```

In the repo: **Settings → Secrets and variables → Actions**

> Use a **private** repository: the workflow commits `data/jobs.xlsx` (job-search
> history) back to the repo after every run.

**Secrets** (required):

| Secret | Value |
|---|---|
| `TELEGRAM_BOT_TOKEN` | BotFather token |
| `TELEGRAM_CHAT_ID` | Numeric chat ID |
| `APIFY_TOKEN` | Apify personal API token |

The workflow runs at:

```yaml
schedule:
  - cron: '30 12 * * *'   # 12:30 UTC = 18:00 IST
```

Test with **Actions → Daily SAP support job matcher → Run workflow**.

### What arrives in Telegram

`telegram.js` sends `data/daily/jobs-YYYY-MM-DD.xlsx` with a caption like:

```text
Daily SAP Support Job Matches
2026-12-08 · 4 new · 18 in last 48h
1. Example Enterprise Services — SAP C4C / Business ByDesign Support Engineer (91)
2. Beta Corp — SAP Application Support Analyst (84)
```

The attached file is rebuilt from the master workbook on every run and contains
**every job posted inside the last 48 hours**, not only the rows added that day.
If no job falls inside the window, it sends the full `data/jobs.xlsx` instead.

## 5. Optional: self-hosted runner

A runner on your home PC is useful when LinkedIn blocks GitHub's cloud IPs.

1. GitHub repo → **Settings → Actions → Runners → New self-hosted runner**.
2. Choose **Windows** and run the download/configure commands GitHub shows.
3. To keep it running after logout, install it as a service.
4. In **Settings → Secrets and variables → Actions → Variables**, add:

   | Variable | Value |
   |---|---|
   | `JOB_SOURCE` | `both` |

   Do **not** add `RUNNER_LABELS` unless you accept that the 6 PM run waits for
   your PC to come online.

The workflow uses `runs-on: ubuntu-latest`, so the 6 PM IST schedule starts
without needing this PC. If you want to use a self-hosted runner instead, edit
`.github/workflows/daily-jobs.yml` and replace `ubuntu-latest` with
`["self-hosted","Windows","X64"]`, then keep that PC online at 6 PM IST.

If the PC is off at 6 PM, a self-hosted job stays queued and starts when the
runner comes online — which is why scheduled runs can appear in the morning.

## 6. Configure

### `config.json`

- `source` — `"both"` (default, direct LinkedIn + Apify LinkedIn + Apify web search),
  `"linkedin"`, `"web"`, or `"apify"` (Apify LinkedIn + Apify web search)
- `runBudgetMinutes` — hard limit for the fetch phase (default 20)
- `linkedinPagesPerQuery` — guest-API pages per role/location (10 cards each, default 1)
- `remoteSearch` — also search LinkedIn with the remote-work filter (`f_WT=2`)
- `remoteLocation` — location used for the remote search (default `"India"`)
- `apify.token` — leave empty; use the `APIFY_TOKEN` environment variable or secret
- `apify.linkedinActor` — default `cheap_scraper/linkedin-job-scraper`
- `apify.googleActor` — default `apify/google-search-scraper`
- `apify.maxItems` — cap on LinkedIn jobs requested per run (default 40)
- `apify.maxChargeUsdPerRun` — hard Apify cost cap per actor run (default 1.5)
- `apify.webQueries` — Google queries used to discover job pages
- `apify.webMaxPagesPerQuery` — Google result pages per query (default 1)
- `apify.timeoutMs` — max wait for one Apify actor run (default 5 min)
- `apify.minDirectJobsBeforeApify` — in `linkedin` mode, add the Apify LinkedIn scraper when direct LinkedIn returns fewer than this (default 5)
- `maxDetailsPerRun` — cap on job pages opened per run (default 40)
- `postedWithinHours` — 48
- `maxExperienceYears` — skip roles asking for more than this
- `experienceToleranceYears` — allow at most this many years above the profile (default 2)
- `minMatchScore` — skip low-quality rows (default 50)
- `concurrency` / `requestDelayMs` — lower these if you see HTTP 429

Environment overrides:

- `JOB_SOURCE` — `both`, `linkedin`, `web`, or `apify`
- `APIFY_TOKEN` — Apify API token
- `RUN_BUDGET_MINUTES` — override the fetch budget
- `POSTED_WITHIN_HOURS` — widen the window for testing (e.g. `720`)
- `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID`
- `SMTP_USER`, `SMTP_PASS` (optional email)

### `profile.json`

Update `skills`, `yearsExperience`, and `preferredLocation` when the resume changes.

`preferredLocation` is a list and drives the 10% location score:

```json
"preferredLocation": [
  "Remote",
  "Bengaluru",
  "Coimbatore",
  "Chennai",
  "Madurai",
  "Tamil Nadu"
]
```

- A named preferred city scores 100.
- `Tamil Nadu` alone scores 95.
- A remote or hybrid role scores 100/95 when `Remote` is in the list.
- Jobs outside the list are skipped by the location filter.

`Bangalore` is accepted as an alias for `Bengaluru`.

Search cards that name only `India` are kept as candidates when `Remote` is
preferred; the final filter then keeps them only if the description says remote
or hybrid. `remoteSearch` adds an `f_WT=2` LinkedIn pass for each role so remote
roles actually show up. Cards from that pass are tagged remote even when they
still print a city such as `Pune`, so they are not dropped by the location filter.

## 7. Optional: email the Excel file

```powershell
setx SMTP_USER "yourname@gmail.com"
setx SMTP_PASS "your-16-char-app-password"
```

Then set `email.enabled` to `true` in `config.json`. `setx` affects new processes only.

## 8. Deduplication and state

Three layers:

1. Job ID (`data/seen.json`) — every job whose detail page was processed.
2. Company + normalized title fingerprint — catches re-posts with a new ID.
3. Excel/CSV writer skips rows that already exist.

`data/seen.json` is committed by the workflow, so state survives between runs.
The run saves state **before** sending Telegram, so a Telegram failure does not
cause duplicate jobs next time.

## 9. Troubleshooting

**Only 1-2 jobs in the Excel** — `APIFY_TOKEN` is missing or not added as a
repository secret. Add it under **Settings → Secrets and variables → Actions**.

**LinkedIn returns HTTP 999/429** — the IP is rate-limited. The run automatically
adds the Apify sources; if the token is missing it stops after a few failures.

**Apify 401 / "User was not found or authentication failed"** — the
`APIFY_TOKEN` is wrong or revoked. Create a new token.

**Apify credit exhausted** — the Free plan has $5/month. Reduce
`apify.webQueries`, set `apify.maxItems` lower, or wait for the monthly reset.

**Web search returns few jobs** — Google results vary by day. Add more queries to
`apify.webQueries`.

**Git push fails in Actions** — allow GitHub Actions to write to `main`
(Settings → Actions → General → Workflow permissions), or use a personal access token.

**Telegram 401** — wrong bot token. **400 chat not found** — send the bot a message
first and use the numeric chat ID.

**Job finishes in a few minutes with fewer rows** — the run budget was reached.
Raise `runBudgetMinutes` or lower `maxDetailsPerRun` if you want a faster run.

## 10. Legal

LinkedIn scraping violates LinkedIn's User Agreement. Use this only for personal
job-search research at your own risk.
