# Simple CRM – prospects, clients, funnel, weekly reminders

Flask app. Runs on **Vercel + Postgres** (recommended), or on your own PC/server with SQLite.

## Features
- **Secure login** (Login ID + password): hashed passwords, CSRF protection, 5-failure lockout (15 min), session timeout, forced password change at first login, security headers.
- **Admin controls everything**: add / disable users, reset passwords, unlock accounts, set reminder e-mail IDs and weekday, quarter convention, view the activity log, and delete records (single records, or everything via **Delete data** with a typed confirmation + password). Regular users can add/edit records, import/export and see reports.
- **Prospects**: stage (Lead → Qualified → Proposal → Negotiation, or Lost), probability %, likely closure date, expected value.
- **Clients (converted)**: closed date (quarter derived automatically) or just a closed quarter, deal value. One-click *Convert* from a prospect.
- **Excel upload** (`Prospects` and `Clients` sheets, or one sheet with a `Type` column): downloadable template, validation, dry-run option, row-by-row error report. **Excel export** of everything.
- **Funnel reporting**: dashboard + Reports page (funnel by stage with value and probability-weighted value, forecast by closure quarter, won by quarter, pipeline by owner, by lead source, overdue and upcoming closures).
- **Weekly e-mail reminder** listing every open prospect (overdue flagged) with a funnel summary, to the address(es) the admin sets.

---

## Deploy on Vercel

Vercel has no persistent disk and no always-on process, so this app uses a hosted **Postgres** database and **Vercel Cron** for the weekly e-mail. Both are already wired up.

### 1. Import the project
Vercel dashboard → **Add New… → Project** → import the GitHub repo. Framework preset is detected automatically (Flask); no build settings needed. Don't deploy yet – set up the database and variables first (or deploy, then redeploy after step 3).

### 2. Add a Postgres database
Project → **Storage** (or the **Marketplace**) → add **Neon** (free tier is plenty) and connect it to the project. This adds `DATABASE_URL` / `POSTGRES_URL` automatically. Tables are created on first request.

### 3. Set environment variables
Project → **Settings → Environment Variables** (Production). See `.env.example`.

| Variable | Value |
|---|---|
| `CRM_SECRET_KEY` | **Required.** Long random string: `python -c "import secrets; print(secrets.token_hex(32))"` |
| `CRON_SECRET` | **Required for reminders.** Another random string; Vercel sends it to the cron job automatically |
| `CRM_ADMIN_USER` / `CRM_ADMIN_PASSWORD` | First admin login (created on the first request). You are forced to change the password at first sign-in. Set these **before** the first visit |
| `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASSWORD`, `SMTP_FROM` | Mail account for the reminder (Gmail: use an *App Password*, host `smtp.gmail.com`, port `587`) |

Then **redeploy** so the variables take effect.

### 4. Sign in and configure
Open the deployed URL → sign in as the admin → change the password → **Settings**: enter the reminder e-mail ID(s) and the weekday → **Send reminder now** to test.

### How the weekly reminder works on Vercel
`vercel.json` runs a cron job **daily at 03:30 UTC (09:00 IST)**. The app only sends on the weekday the admin picked in Settings, and at most once per day. To change the time of day, edit the `schedule` in `vercel.json` (UTC) and redeploy. Vercel only runs crons on **Production** deployments. A daily schedule is used because it is accepted on every plan (some plans limit how often, and how precisely, crons fire – check Vercel's current cron limits for yours). The app doesn't depend on the exact minute it fires.
Check **Settings → Last run** to see whether the last send succeeded.

### Limits to know about
- Excel uploads: **4 MB and 5,000 rows per file** (Vercel's request limit); split larger files and upload them one after another – existing records are matched on Company + E-mail, so nothing is duplicated.
- Requests time out after 60 s (`vercel.json`).
- Keep the **Neon database** as your source of truth: use *Export* regularly as an extra backup.

---

## Run locally (SQLite, no setup)
```bash
python -m venv venv && source venv/bin/activate      # Windows: venv\Scripts\activate
pip install -r requirements.txt
python app.py                                         # http://127.0.0.1:5000
```
On the **first run** an admin account is created and its one-time password is printed in the console (or set `CRM_ADMIN_USER` / `CRM_ADMIN_PASSWORD` beforehand). Forgot it? `flask --app app reset-password`.
Data is stored in `instance/crm.db` (git-ignored – back it up). Set `DATABASE_URL` to use Postgres locally too.

Locally the reminder is sent by a built-in scheduler (needs the app running at that time; day/hour from Settings). Or disable it with `CRM_DISABLE_SCHEDULER=1` and run `flask --app app send-reminders` from cron.

## Other hosting (VPS / Docker)
```bash
gunicorn -c gunicorn.conf.py app:app
```
Keep **one worker** (set in `gunicorn.conf.py`) when using SQLite and the built-in scheduler; put it behind HTTPS and set `CRM_SECURE_COOKIES=1`.

## Excel format
Download the template from **Import / Export**.
| Sheet | Columns |
|---|---|
| Prospects | Company*, Contact Name, Email, Phone, Owner, Presales Lead, Region / Country, Product, Product / Service, Source, Stage, Probability (%), Expected Close Date, Expected Value (INR), Expected Value (USD), Notes |
| Clients | Company*, Contact Name, Email, Phone, Owner, Presales Lead, Region / Country, Product, Product / Service, Source, Closed Date, Closed Quarter, Deal Value (INR), Deal Value (USD), Notes |

Each amount goes in its own currency column (nothing is converted); region / country and presales lead are free text (older files without them still import). Dates are read as DD-MM-YYYY. Existing records are matched on **Company + E-mail** and updated; others are added. Bad rows are reported and skipped, good rows still import.

## Tests
```bash
python tests/smoke_test.py                                             # SQLite
TEST_DATABASE_URL=postgresql://user@host/emptydb python tests/smoke_test.py   # Postgres (wipes that DB!)
```

## Files
`app.py` (backend) · `templates/` · `public/` (CSS/JS) · `vercel.json` (function + cron) · `requirements.txt` · `.env.example` · `gunicorn.conf.py` (non-Vercel hosting)

## Analytics & look

- **Dashboard** – KPI tiles (open pipeline, weighted forecast, won this quarter, win rate, needs attention), funnel, forecast by month, region split, overdue / upcoming lists.
- **Analytics page** – pipeline by stage, probability and deal size, closed-won by quarter, win rate by region, pipeline by region / lead source / presales lead / sales owner, records added per month, top open deals, stale deals (30+ days idle), and a data-quality table (click a count to see the records missing that detail).
- INR and USD are always tracked separately (toggle at the top of each page); nothing is converted.
- Theme: sidebar SaaS dashboard style. Font: **Bai Jamjuree** (SIL Open Font License, see `public/fonts/LICENSE-BaiJamjuree-OFL.txt`). Fonts and Chart.js are self-hosted in `public/`, so no external requests are made.

## Products

- Every prospect and client has a **Product** (dropdown) and a **Product / Service** type.
- Admins manage the dropdown under **Product master** (add, rename, hide, delete if unused). It starts with mPower Wealth, mPower Asset Management, Pension admin and RTA.
- In an Excel import, a product that is not in the master yet is added to it automatically (spelling is matched case-insensitively to the master). Columns: `Product`, `Product / Service` (placed after Region / Country in the template).
- Analytics: pipeline by product, product vs service, closed-won by product, win rate by product, and a product scorecard; Reports has the same by product / product vs service.

## Query (simple in-app BI)
**Query** in the sidebar (everyone). Pick *Prospects / Clients / both*, add conditions (field + condition + value; text, number and date aware: contains, is, is not, starts with, is empty, > < between, on/before/after, *in the next/last N days*), match *all* or *any*, optionally **group by** one or two fields (owner, presales lead, region, product, product/service, source, stage, closed or expected quarter such as `Q2-FY27`, or month) to get counts, INR/USD value, probability-weighted value and average probability with totals - or list the records with the columns and sort order you choose. **Export to Excel** downloads every matching row (up to 50,000) with real numbers and dates, plus a *Criteria* sheet describing the query. Ready-made starting points (open pipeline by owner, overdue prospects, ...) sit above the form; the page URL is the query, so it can be bookmarked or shared. Queries are read-only; values never reach SQL except as parameters, and exports are audit-logged.

## Commission
Admin → **Commission**. For each won deal (client) add one or more **billing lines**: invoice reference, currency, billed amount + date, collected amount + date and the commission %.
- **Commission due = collected amount × commission %.** What is still outstanding shows as *commission pending* (outstanding × %).
- The pool is split **Sales 50% · Presales 30% · Management 20%** by default. Change it on the same page (the three must add up to 100%); a change re-prices all lines. Sales goes to the client's *Sales owner*, presales to the *Presales lead*; management is a pool. The management share absorbs rounding so the shares always add up exactly.
- **Quarter tracking:** every line shows the financial quarter it was billed and collected in, as e.g. `Q2-FY27` (quarter of the financial year + the year it ends in; April start: Jul-Sep 2026 = Q2-FY27). A *Quarter-wise collections* table totals collected amount and commission (sales / presales / management) per quarter, and the export has *Billed quarter* / *Collected quarter* columns.
- **Presales split:** on a billing line the presales share can be divided between up to 6 people (e.g. Priya 60%, Rahul 40%); the shares must add up to 100. Leave it empty and the client's *Presales lead* gets the whole presales share. The "By person" table credits each person accordingly; rounding is absorbed by the last person so the amounts add up exactly. In Excel use the optional **Presales Split** column, e.g. `Priya 60%, Rahul 40%`.
- **Bulk entry:** Import / Export → *Import commission*. Download the commission template (a second sheet lists your client names), fill one row per invoice (Client, Invoice, Currency, Billed Amount & Date, Collected Amount & Date, Commission %, Notes) and upload. Use *Dry run* to check first. Re-uploading updates the same invoice (matched on Client + Invoice, or Client + billed date + amount), so you can add collections later; "Export all commission lines" produces a file you can edit and upload back. Admin only.
- View by collected date (default) or billed date, for all time, a financial year or a quarter; totals per person; Excel export. INR and USD are never mixed. Deleting a client removes its billing lines. Everything is audit-logged.

## Notification bell
The bell in the top bar shows how many open prospects are **overdue** (expected closure date passed) or **closing in the next 30 days**; the badge is red when something is overdue. Click it for the list (most overdue first), click a name to open the record, or "View all" for the filtered prospect list. Lost prospects are excluded.

## Global search
The thin search box in the top bar suggests as you type (2+ characters): prospects/clients (company, contact, e-mail, owner, presales, region, product, phone), sales reps and products. Use the arrow keys and Enter, or press `/` anywhere to jump to it. Pressing Enter on plain text opens a results page covering both prospects and clients.

## Locked out of the admin account (Vercel)
In Vercel → Settings → Environment Variables add `CRM_ADMIN_RESET_PASSWORD` (at least 10 characters, letters and numbers; plus `CRM_ADMIN_USER` if the admin's login ID is not `admin`), then **Redeploy**. The next request sets the admin password to that value, unlocks the account and forces a new password at sign-in. It is applied only once per value, so a password you change afterwards is never overwritten on later restarts. **Delete the variable afterwards.**

## Sales targets vs achievement
Admin → **Sales targets** is the master: one row per sales rep, with a target per quarter in INR and/or USD for a financial year.
You can also *copy last year's targets* or upload an Excel (download the template; quarter `Q1`-`Q4`, or `Year` to spread evenly).
- **Achieved** = clients closed in the period whose **Owner** matches the rep (case-insensitive).
- **Pipeline** = open prospects expected to close in the period, weighted by probability; **Projected** = (achieved + weighted pipeline) / target.
- Shown on **Analytics** (chart + table) and **Reports** (table + quarter-by-quarter matrix), with a year/quarter selector. IRIS can answer target questions too.
- Targets are stored against the year the FY *starts* in, so changing the FY start month in Settings reinterprets them.

## IRIS (chat assistant)

IRIS is a read-only assistant in the floating button at the bottom-right of every page: ask things like *"which deals are overdue?"*, *"compare products by pipeline and win rate"*, *"top 5 open deals by value"*.

- It can **only look things up** through a few fixed read-only functions (pipeline summary, breakdowns, record search, record details, product list). It cannot add, change or delete data, and it never converts between INR and USD.
- Uses any OpenAI-compatible AI service with a **free tier**. Default is Groq (model `openai/gpt-oss-120b`, with automatic fallback to other Groq models); Google Gemini and OpenRouter are built in.
- Set these environment variables (Vercel → Settings → Environment Variables), then redeploy:

| Variable | Meaning |
|---|---|
| `LLM_API_KEY` | API key from the provider (free, no card on Groq / Gemini). Without it the page says "not set up". |
| `LLM_PROVIDER` | `groq` (default), `gemini` or `openrouter` |
| `LLM_MODEL` | optional – override the model name if a provider retires one |
| `LLM_BASE_URL` | optional – any other OpenAI-compatible endpoint |
| `CHAT_PER_USER_HOUR` / `CHAT_PER_DAY` | optional limits (default 30 per user per hour, 300 per day in total) to stay inside free quotas |

- Privacy: the question and the CRM rows needed to answer it are sent to the AI provider. Free plans of some providers may use that data to improve their models – check the provider's terms before using real customer data. The app stores only a usage count, never the questions.

## Speed on Vercel

- Put the **Vercel function region** and the **database region** in the same place (Vercel → Settings → Functions → Region; the database region is in the host name of `DATABASE_URL`, e.g. `…ap-southeast-1.aws.neon.tech`). Every page makes a few database round-trips, so distance matters most.
- Use the database's **pooled** connection string. Free databases (e.g. Neon) go to sleep when idle; the first request after a pause is slow while it wakes up (the app retries automatically).
- **Admin → Speed check** measures the real round-trip time from the app to the database and says whether the regions match. Each page's `Server-Timing` header (browser Network tab) shows its server time and number of database calls.
- A pooled database connection that has been idle for more than 20 s is replaced by a fresh one (a frozen serverless function usually has a dead socket, and querying it can hang for many seconds); connections also use TCP keep-alives with a 10 s user timeout.
- `Server-Timing` now reads `init` (first-request setup), `conn` (getting a database connection), `app` (total) and the query count. Requests slower than 2.5 s are logged as `slow request …` in the Vercel function logs with the same breakdown.
- Plain page views run in autocommit mode (no BEGIN/ROLLBACK round trips), which saves two database round trips per page.
- After changing the schema, bump `SCHEMA_VERSION` in `app.py` so existing databases are upgraded once; otherwise a cold start is a single query.

## Screen layout

- **Collapsible menu:** the ☰ button at the top-left folds the sidebar into an icon-only strip (remembered per browser). On phones it slides over the page instead.
- **Choose your columns:** on Prospects and Clients, the **Columns** button lets each user tick which columns to show (Product, Contact, Stage, Probability, Expected close, INR, USD, Owner, Presales lead, Region, Lead source). The choice is remembered in that browser, separately for prospects and clients, and **Reset** restores the defaults. If the table is still wider than the screen, a hint says so.
