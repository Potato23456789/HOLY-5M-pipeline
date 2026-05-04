# HOLY_5M Pipeline

Cloud-scheduled trading signal pipeline. Scans EMA50/MA200 5m crossovers across 33 forex/metals/crypto symbols, checks 2H/4H/8H confluence, sends alerts to Telegram, exports daily XLSX/PDF.

## Schedule
Runs every 15 min, Sun-Fri (forex hours), via GitHub Actions cron.

## Secrets required
- `TELEGRAM_BOT_TOKEN`
- `TELEGRAM_CHAT_ID`

Set in repo Settings, Secrets and variables, Actions.

## Manual run
Actions tab, "HOLY_5M Pipeline", Run workflow.

## State
Daily dedup state and exports live in `alerts/`. Committed back automatically each run.
