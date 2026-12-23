# Internship Application & Lead Tracker

Automation toolkit for scraping Malaysian internship listings, generating personalized DOCX/PDF cover letters (`SLI-02`), staging or sending email applications via Gmail, reconciling replies/bounces over IMAP, and syncing an Excel tracking workbook.

## Privacy & Local Configuration

All personal details, credentials, university documents, leads, and generated outputs are excluded from Git via `.gitignore`:

- `.env` — Gmail address and App Password (`GMAIL_USER`, `GMAIL_APP_PASSWORD`)
- `profile.json` — Personal profile, placement dates, bio snippets, template paths, and attachment paths
- `docs/` — Resume, university placement letters, transcripts, and `SLI-02` DOCX templates
- `leads.csv`, `Internship_Leads_Tracker.xlsx`, `generated_sli02/` — Local leads and outputs

## Setup

1. Install dependencies using `uv`:
   ```bash
   uv sync
   ```
2. Copy the example config files and fill in your own details:
   ```bash
   cp .env.example .env
   cp profile.example.json profile.json
   ```
3. Place your PDFs and DOCX templates in `docs/` matching the paths in `profile.json`.

## Usage

### Scrape Internship Leads
```bash
uv run python lead_scraper.py
uv run python lead_scraper.py --check-existing
```

### Audit Gmail & Sync Tracker
Reconciles `Sent Mail`, `Drafts`, `INBOX` replies/ATS updates, and bounces against `leads.csv` and updates `Internship_Leads_Tracker.xlsx`:
```bash
uv run python -u auto_apply.py --audit
```

### Draft, Follow Up, or Send Applications
```bash
uv run python -u auto_apply.py --draft --dry-run
uv run python -u auto_apply.py --draft
uv run python -u auto_apply.py --followup --dry-run
uv run python -u auto_apply.py --send --limit 5
uv run python -u auto_apply.py --sync-tracker
```
