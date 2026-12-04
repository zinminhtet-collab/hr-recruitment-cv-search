# HR Recruitment CV Search

An internal CV search and review app for Marathon Myanmar.

## Modules

- `candidate_database` — Google Sheets-backed candidate storage and review updates
- `cv_search_engine` — ranked keyword and skill search
- `candidate_matching` — job requirement matching
- `cv_parser` — PDF/DOCX text extraction
- `import_local_cvs.py` — imports metadata from local PDF/DOCX CV files

## Security and privacy

- Sign-in is required before the app reads the candidate sheet.
- Only verified `@marathonmyanmar.com` Google accounts are authorized. This permits all accounts in that domain, as requested.
- Keep the Google Sheet private and share it only with the app's Google service account.
- Never send candidate emails or messages without HR approval.
- Store OIDC and service-account credentials in Streamlit secrets, never in the repository.
- Do not commit CV files or Gmail credentials.
- The app searches candidate metadata; it does not fetch Gmail or read the local CV folder.
- The local importer stores extracted candidate metadata and the CV's local path in the private Google Sheet; it does not upload the CV file itself.
- HR can manually record candidate details and a source profile/CV link after confirming the candidate gave permission for recruitment use. The app records who confirmed permission and when, and does not fetch, scrape, or copy content from social or job platforms.
- The LinkedIn sourcing assistant builds Boolean keyword queries for LinkedIn. It can include the public `#OpenToWork` text, but it does not access LinkedIn's private recruiter signal, log in, read profiles, or import candidate data.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

For local development, create `.streamlit/secrets.toml` with the Google OIDC and Google Sheets service-account settings below. Use `http://localhost:8501/oauth2callback` as the local `redirect_uri` and register it with the Google OIDC client. Keep this file private.

## Streamlit Community Cloud

In **App settings > Secrets**, configure:

```toml
[auth]
redirect_uri = "https://hr-recruitment-cv-search-4hnxvqrellkzxfhtzfdmfy.streamlit.app/oauth2callback"
cookie_secret = "<generate-a-long-random-secret>"
client_id = "<Google-OIDC-client-id>"
client_secret = "<Google-OIDC-client-secret>"
server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"

GOOGLE_SHEET_ID = "<Google Sheet ID from the spreadsheet URL>"
GOOGLE_SHEET_NAME = "Marathon Myanmar CV Database"
GOOGLE_SERVICE_ACCOUNT_JSON = """{"type":"service_account","project_id":"..."}"""
```

Add the exact redirect URI above to the Google OIDC client. The app checks the verified email domain after Google sign-in; the Google sign-in alone does not grant access to candidate data.

Set `GOOGLE_SHEET_ID` to the ID between `/d/` and `/edit` in the sheet URL. This avoids requiring Drive API access just to find the sheet by name. Share the private Google Sheet with the service account's `client_email` address and grant it Editor access so review decisions can be saved. Do not paste credentials into chat or commit them.

The local CV parser currently supports PDF and DOCX files only. The app does not import files automatically; image and ZIP files require a separate supported import step.

Optional AI-assisted extraction runs against the local Ollama service only. It fills fields that the text parser could not identify and sets those records to `REVIEW_REQUIRED` for HR verification; it does not rank candidates or make hiring decisions.

Preview local CVs without writing any records to Google Sheets:

```bash
python import_local_cvs.py "C:\path\to\Marathon Myanmar\CV" --ai --dry-run
```

After confirming the preview and configuring the private Google Sheet/service-account access, import supported files:

```bash
python import_local_cvs.py "C:\path\to\Marathon Myanmar\CV" --ai
```

The AI-assisted importer sends extracted CV text only to Ollama at `127.0.0.1` on this computer, skips files with no extractable text, and reports unsupported file types. AI-filled fields are marked in the review note and must be checked against the original CV. No Gmail or social-media content is fetched. Image and ZIP files are not parsed.
