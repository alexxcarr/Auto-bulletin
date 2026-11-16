# Auto-Bulletin: Automated Judicial Bulletin Monitor

Python tool that replaces the daily manual review of a law firm's court cases on BuhoLegal (Mexican judicial bulletin service).

## Problem
Every morning, someone had to open each case page one by one to check whether a new court ruling (*acuerdo*) had been published, and copy the changes into a control spreadsheet.

## What it does
1. Reads the list of cases (URLs) from an Excel control file (`openpyxl`).
2. Logs in with a headless browser (`Playwright`) and visits each case page.
3. Extracts the latest publication date and ruling text, and compares them with the spreadsheet.
4. Updates and highlights only the rows that changed.
5. Sends an HTML email summary of the changes (`smtplib`); optional WhatsApp alert.

## Robustness features
- Distributes cases across sessions and redistributes them automatically if a login fails.
- Retries with timeouts; saves HTML snapshots of failed pages for debugging.
- Per-run log files and a final report separating site outages, login failures and unreadable cases.

## Setup
```bash
pip install -r requirements.txt
playwright install chromium
cp config_ejemplo.py config.py   # then fill in your own data
python actualizar_boletin.py
```

`config.py`, spreadsheets and logs are excluded via `.gitignore`.

Author: Alejandro Carrillo Gil
