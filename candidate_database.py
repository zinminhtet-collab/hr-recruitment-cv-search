import os
import re
from google.oauth2.service_account import Credentials
import gspread

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
]

HEADERS = [
    "candidate_id", "name", "email", "phone", "education", "experience",
    "skills", "status", "source_message_id", "cv_path", "created_at", "review_note"
]


def get_sheet():
    credentials_file = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "service_account.json")
    sheet_name = os.getenv("GOOGLE_SHEET_NAME", "Marathon Myanmar CV Database")
    credentials = Credentials.from_service_account_file(credentials_file, scopes=SCOPES)
    client = gspread.authorize(credentials)
    return client.open(sheet_name).sheet1


def normalize(value):
    return re.sub(r"[^a-z0-9]+", "", str(value).lower())


def ensure_headers(sheet):
    if not sheet.row_values(1):
        sheet.append_row(HEADERS)
    else:
        headers = sheet.row_values(1)
        for header in HEADERS:
            if header not in headers:
                sheet.add_cols(1)
                sheet.update_cell(1, len(headers) + 1, header)


def save_candidate(candidate):
    sheet = get_sheet()
    ensure_headers(sheet)
    records = sheet.get_all_records()
    email_key = normalize(candidate.get("email", ""))
    phone_key = normalize(candidate.get("phone", ""))

    for index, record in enumerate(records, start=2):
        duplicate = bool(email_key and email_key == normalize(record.get("email", "")))
        duplicate = duplicate or bool(phone_key and phone_key == normalize(record.get("phone", "")))
        if duplicate:
            sheet.update_cell(index, HEADERS.index("cv_path") + 1, candidate.get("cv_path", ""))
            return normalize(record.get("candidate_id", "")), True

    candidate_id = f"CAND-{len(records) + 1:05d}"
    row = [candidate_id]
    row.extend(candidate.get(field, "") for field in HEADERS[1:-3])
    row.extend([candidate.get("status", "NEW"), candidate.get("source_message_id", ""), candidate.get("cv_path", ""), candidate.get("created_at", ""), ""])
    sheet.append_row(row)
    return candidate_id, False
