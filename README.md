# Auto-Bulletin: Automated Judicial Bulletin Monitor

Python tool that replaces the daily manual review of a law firm's court cases on BuhoLegal (Mexican judicial bulletin service).

## Problem
Every morning, someone had to open each case page one by one to check whether a new court ruling (*acuerdo*) had been published, and copy the changes into a control spreadsheet.

## What it does
1. Reads the list of cases (URLs) from the control sheet: Google Sheets (`gspread`) or a local Excel file (`openpyxl`).
2. Logs in with a headless browser (`Playwright`) and visits each case page.
3. Extracts the latest publication date and ruling text, and compares them with the spreadsheet.
4. Updates and highlights only the rows that changed.
5. Sends an HTML email summary of the changes (`smtplib`); optional WhatsApp alert.

## Robustness features
- Distributes cases across sessions and redistributes them automatically if a login fails.
- Retries with timeouts; saves HTML snapshots of failed pages for debugging.
- Per-run log files and a final report separating site outages, login failures and unreadable cases.

## Runs in the cloud
A GitHub Actions workflow (`.github/workflows/boletin.yml`) runs it daily at 10:00 (Mexico City). Credentials live in encrypted GitHub Secrets; Google access uses Workload Identity Federation (no downloaded keys). Step-by-step guide (Spanish): [CONFIGURACION_NUBE.md](CONFIGURACION_NUBE.md).

## Privacy by design
- No credentials file exists: everything comes from encrypted GitHub Secrets.
- Run logs are public in a public repo, so in GitHub Actions the script prints only row numbers and error types (no case numbers, courts or URLs). Full failure details go by email to the administrator.
- The control sheet stays private in Google Sheets; the bot can open only that one sheet.

Author: Alejandro Carrillo Gil
