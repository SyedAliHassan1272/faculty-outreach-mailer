# Mail Merge

Personalized faculty outreach by email, with Gmail API sending, Excel-based contact lists, and a local read-only web dashboard to track campaign progress.

Built for large spreadsheets (for example university contacts in China) where you need rate-limited sends, skip rules, duplicate protection, and a clear view of sent / skipped / error / pending rows.

## Features

- **Gmail API** — OAuth2 sign-in; sends HTML + plain-text messages with a PDF CV attachment.
- **Excel workflow** — Reads `China.xlsx` (or saved progress in `China_progress.xlsx`) and writes status back to the progress file after each row.
- **Smart filtering** — Optional AI/ML keyword filter on the `Interest` column; skips own addresses, duplicates, and configurable blocked domains.
- **Safe pacing** — Daily send cap, random delay between messages, and automatic stop on repeated errors or quota limits.
- **Progress dashboard** — `dashboard.py` serves a browser UI at `http://127.0.0.1:8765` with summary cards, search, status filters, pagination, and 15-second auto-refresh (read-only; never sends email).

## Repository layout

| File | Purpose |
|------|---------|
| `send.py` | Main mail-merge sender |
| `dashboard.py` | Local progress dashboard (HTTP server + embedded UI) |
| `requirements.txt` | Python dependencies |

Files you add locally (not committed — see `.gitignore`):

- `credentials.json` — Google Cloud OAuth client (Gmail send scope)
- `token.json` — Saved OAuth token after first login
- `China.xlsx` / `China_progress.xlsx` — Contact data and send status
- `CV.pdf` — Attachment for outreach emails

## Excel columns

Your workbook should include at least:

| Column | Description |
|--------|-------------|
| `Name` | University or institution name |
| `School` | Short school label (e.g. `cs`, `ai`) used in the email template |
| `Email` | Recipient address |
| `Interest` | Research interest text (used when `FILTER_AI` is enabled) |
| `Sent` | Status: empty, `Sent`, `Skipped (...)` , or `Error: ...` |

## Setup

1. **Python 3.10+** recommended.

2. **Install dependencies:**

   ```bash
   pip install -r requirements.txt
   ```

3. **Google Cloud / Gmail API**

   - Create a project in [Google Cloud Console](https://console.cloud.google.com/).
   - Enable the **Gmail API**.
   - Create **OAuth 2.0 Client ID** (Desktop app) and download `credentials.json` into this folder.

4. **Data files**

   - Place `China.xlsx` (and optionally `China_progress.xlsx`) and `CV.pdf` in the project root.

5. **Configure `send.py`** (top of file)

   - `DAILY_LIMIT`, `START_ROW`, `END_ROW`, `FILTER_AI`, `TEST_EMAIL` (set to your email for a dry run; leave empty for production sends)
   - `SRC`, `PROGRESS`, `CV` filenames if yours differ
   - `BLOCKED`, `BLOCKED_DOMAINS` as needed

## Usage

**Send emails**

```bash
python send.py
```

On first run, a browser window opens for Gmail authorization; `token.json` is saved for later runs. Close `China_progress.xlsx` in Excel while sending so progress can be saved.

**Watch progress**

```bash
python dashboard.py
```

Open [http://127.0.0.1:8765](http://127.0.0.1:8765). While `send.py` is running, the dashboard avoids reading the workbook during an active send and shows the last saved snapshot afterward.

## Status legend

| Status | Meaning |
|--------|---------|
| **Sent** | Message sent successfully |
| **Skipped (not AI/ML)** | Interest text did not match AI/ML keywords |
| **Skipped (duplicate email)** | Address already marked sent elsewhere |
| **Skipped (own email)** | Address in block list |
| **Error: …** | Send failed; see message in cell |
| *(empty)* | Not processed yet |

## Privacy & security

- Do not commit `credentials.json`, `token.json`, or `.xlsx` files (they stay in `.gitignore`).
- This tool sends real email only when `TEST_EMAIL` is empty; test with your own address first.

## Author

**Sayed Ali Hassan Naqvi**

- GitHub: [@SyedAliHassan1272](https://github.com/SyedAliHassan1272)
- LinkedIn: [sayed-alihassan-naqvi](https://linkedin.com/in/sayed-alihassan-naqvi)

## License

Private / personal use unless you add an explicit license.

---

## Screenshots

Campaign overview — progress bar, summary cards, and read-only dashboard:

![Campaign overview](docs/screenshots/dashboard-overview.png)

Contact activity — per-row status including skipped (not AI/ML) and sent:

![Contact activity](docs/screenshots/contact-activity.png)

Search, status filters, and sent rows:

![Search and filters](docs/screenshots/search-and-filters.png)