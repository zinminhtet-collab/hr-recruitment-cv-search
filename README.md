# HR Recruitment CV Search Automation

A privacy-conscious CV collection and candidate matching system for Marathon Myanmar.

## Modules

- `cv_email_fetcher` — Gmail API integration and CV attachment download
- `cv_parser` — PDF/DOCX text extraction and candidate field parsing
- `candidate_database` — Google Sheets-backed candidate storage and deduplication
- `cv_search_engine` — ranked keyword and skill search
- `candidate_matching` — job requirement matching
- `hr_review_dashboard` — Streamlit review interface

## Security and privacy

- Keep the repository and Google Sheet private.
- Never send candidate emails or messages without HR approval.
- Store OAuth credentials as environment variables or a secret manager.
- Do not commit CV files or Gmail credentials.
- Record HR decisions and timestamps.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
streamlit run app.py
```

Set up Google Cloud OAuth for Gmail and Google Sheets, then place the downloaded credentials in `credentials.json` (do not commit it).

## Streamlit Community Cloud

1. Push this repository to GitHub and open Streamlit Community Cloud.
2. Select `app.py` as the main file.
3. Add these values under **App settings > Secrets**:

```toml
GOOGLE_SHEET_NAME = "Marathon Myanmar CV Database"
GOOGLE_SERVICE_ACCOUNT_JSON = """{"type":"service_account","project_id":"..."}"""
```

The service-account JSON must be pasted as a TOML multiline string. Share the configured Google Sheet with the service account's `client_email` address and grant it Editor access.
