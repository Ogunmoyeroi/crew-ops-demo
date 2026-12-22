# Crew Ops — a field operations app for an event rental crew

A phone-first web app that truck, decor, warehouse, sales and office staff use to run each day: load checks, time sheets, on-site times, end-of-day job reports, runbacks, damage review, checkout, a crew scoreboard and a manager dashboard. Built on Google Apps Script and Google Sheets, with the phone app served from GitHub Pages so it installs to the home screen and works offline.

> **Demo version.** I built this for my employer, an event rental company in Indianapolis. This repository is a cleaned copy: the company appears as **Tentwell Event Rentals**, a made-up name, and every person, job, truck, address, contract number, PIN, email, rate and ID has been replaced with sample data. The code and logic are otherwise the real thing.

**Try it:** open [`demo/index.html`](demo/index.html) in a browser and sign in with crew PIN **1111**. It's the real app with a small fake server ([`demo/fake-server.js`](demo/fake-server.js)) answering its data calls with sample data.

| Today | Job report | Runback | Scores |
|---|---|---|---|
| ![Today](docs/screenshots/today.png) | ![Job report](docs/screenshots/report.png) | ![Runback](docs/screenshots/runback.png) | ![Scores](docs/screenshots/scores.png) |

![Operations board](docs/screenshots/ops.png)

## The problem

Crews finished long days and filled out paper sheets, if anything. Delays, return trips for missing items ("runbacks") and damage were lost, so nobody could see patterns or which department a problem traced back to. The company already ran on Google Sheets plus a rental platform with no API, and there was no budget for new software.

## What I built

I'm the only developer: I gathered requirements from each team, designed the screens and the data, wrote the code, set up the deploy pipeline and support it day to day.

- **Crew in the field:** Today board read straight from the office's schedule sheet; start/pause/end day with odometer, fuel and truck-bed photos; arrive and leave taps; delays; an 8-step end-of-day report that autosaves and sends later if there's no signal; photos and 60-second walkthrough videos; client signatures; pit stops; runback reports; site maps; scores. English and Spanish, light and dark.
- **Warehouse:** load checks (Loaded by a lead, Verified by a manager); rental-platform PDF pull sheets read on the phone into item checklists; truck checkout with pickup counts; a task board and shop TV page; customer pick-up and drop-off orders; tent IDs.
- **Managers:** an Operations board; report review and fixes; damage review routed to the job's sales lead with a 48-hour window; runback review with a change log; weekly department participation sign-off; employee profiles and private crew records; live truck locations.
- **Owner:** a dashboard of sales and payments (from rental-platform exports) next to the crew's data; refunds and delay money; accounts and permissions; an AI ops assistant built on the Claude API.
- **Automation:** 12 scheduled jobs: a 7 AM missing-report check, evening nudges and push reminders, Homebase clock-in sync every 15 minutes, schedule-change texts, scoreboard refresh, nightly archive and syncs.

## Architecture

![Architecture](docs/architecture.png)

- **Phone app** (`src/Index.html`, `src/js_*.html`, `src/Styles.html`): plain JavaScript, no framework. `tools/build-web.js` bundles it into one page for GitHub Pages with a service worker, so it opens instantly and offline. Reports, photos and taps queue on the phone until there's signal.
- **Data API** (`src/42 Data API.gs`): one `doPost` endpoint. The page sends `{ fn, args }`; only the 181 actions listed in `src/43 API list.gs` can run. The build writes that list from the code, so it always matches.
- **Server** (`src/01`–`52 *.gs`): 52 modules, about 16,000 lines. Google Sheets is the database (47 tabs), Drive holds photos and videos in one folder per contract, and Script Properties hold keys and PIN fingerprints.
- **Integrations:** Homebase (clock-ins, staff), Linxup and Geotab (truck GPS), RingCentral (texts, call volume), OneSignal (push), Claude API (ops assistant), Google Maps (drive time), Gmail (alerts, sign-in codes), rental-platform exports and PDFs.

## Data model

![Data model](docs/data-model.png)

Records hang off keys the office already uses: a **visit** is `date | contract # | truck`, a **truck day** is `date | truck`, and contract-level records (pull sheets, site maps, refunds, runbacks) use the contract number. Logs that matter (load checks, pull-sheet taps, runback changes, manager fixes) are append-only: an undo marks a row Removed instead of deleting it.

## Analytics

- **Crew score** (`src/13 Crew scores.gs`): 10 weighted categories adding to 100. Each is the share of a person's chances they got right, so days worked don't matter; categories with nothing to count drop out and the rest scale up. Monthly reset, ranked after 3 days, manager credits and voids logged with reasons.
- **Department success rate** on the deliveries and pickups each department took part in, with a weekly sign-off (`src/33 Participation.gs`).
- **Delay money** (`src/45 Refunds and delay money.gs`): minutes × crew size × labor rate, split into company-caused, client-caused (billed vs collected) and weather.
- **Attendance** (`src/12 On time and Homebase.gs`): clock-ins vs each person's start time, with grace minutes, weekly rules and excuses.
- **Load size** (`src/03 Dates and schedule.gs`): item lists grouped by pattern into points so a truck reads as Light, Mid or Large.

## Security and privacy

- Personal 6-digit PINs stored only as SHA-256 fingerprints; 5 wrong tries lock the person for 15 minutes, 10 lock the phone.
- Managers and owners sign in with a one-time code by email or text.
- Sign-in tokens are HMAC-SHA256 signed and expire at 4 AM unless the person chooses to stay signed in.
- Seven positions; every server call checks permission. The owner edits who can do what.
- The data API runs only allow-listed actions, with size limits.
- API keys for outside services live in Script Properties, never in a sheet or in code.
- HR write-ups and documents live in a separate private spreadsheet and folder and are handed out only after an access check.
- Phone error reports are rate-limited; the AI assistant only proposes records, and nothing is saved until a person taps Save.

## How it ships

`deploy.cmd` does it in one double-click:

1. `node tools/build-web.js` writes the API allowlist and builds the offline web copy
2. `git commit` saves a snapshot with a one-line change note
3. `clasp push` uploads the code to Apps Script
4. `clasp redeploy` updates the live app on the same link
5. `publish-web.cmd` puts the web copy on GitHub Pages

186 numbered releases went out between Oct 27 and Dec 21, 2026.

## Run your own copy

1. Make a Google Sheet with a schedule tab, open **Extensions → Apps Script**, and copy the Script ID from Project Settings.
2. Copy `.clasp.json.example` to `.clasp.json` and paste the Script ID. Copy `deployment-id.example.txt` to `deployment-id.txt`.
3. Run `setup.cmd` (Windows) or install Node.js and `npm i -g @google/clasp`, then `clasp login`.
4. `clasp push`, then in the editor: **Deploy → New deployment → Web app**, and paste its Deployment ID into `deployment-id.txt`.
5. Add your own icons to `home-app/` (`icon-192.png`, `icon-512.png`, `apple-touch-icon.png`, `favicon-32.png`, `tw-mark.svg`) if you use the home-screen site.
6. Put real settings (alert emails, warehouse address, connection keys) in the app's Settings tab or the Owner's App settings, not in code.

## Tech

Google Apps Script (V8 JavaScript), HTML, CSS, Google Sheets, Google Drive, Node.js build script, Git, clasp, GitHub Pages, service workers, REST APIs (Homebase, Linxup, Geotab, RingCentral, OneSignal, Anthropic, Google Maps).

---

Israel Ogunmoyero · Indianapolis · [LinkedIn](https://www.linkedin.com/in/israel-ogunmoyero-b52572294) · israelogunmoyero13@icloud.com
