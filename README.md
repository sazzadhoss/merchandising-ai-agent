# Merchandising AI Agent

ERP, Outlook and merchandising workflow scripts by Sazzad Hossen.

Pages:
- `index.html` — HOME
- `outlook.html` — OUTLOOK scripts
- `erp.html` — ERP scripts
- `merchandising.html` — MERCHANDISING scripts
- `sop.html` — SOP & plan PDFs (files in `sop/`)
- `daily-task.html` — DAILY TASK: full important mail of the day (data in `daily-task-data.json`)

Downloads in `scripts/` are sanitized (no credentials/personal data/private buy data). Private builders are catalogued without download.

SOP update rule: new SOP PDF hole `sop/`-e add kore `sop.html` DATA update kore GitHub-e push.

Update rule: new script version hole `scripts/`-e add kore `catalog.json` + category page DATA update kore GitHub-e push.

Daily Task update rule: protidin important mail check kore `daily-task-data.json` (date, last_updated, items: time/sender/subject/detail/action/priority/status/cat) + `daily-task.html` DATA update kore GitHub-e push. Password/token/personal phone/email kokhono na.

## Android app install (PWA)
Live site Android Chrome-e khulle **Install App** button / Chrome menu → **Install app** (ba Add to Home screen) diye phone-e app hisabe install kora jabe. Name: Merchandising AI Agent (Merch AI), standalone display, offline page cache service worker diye.
