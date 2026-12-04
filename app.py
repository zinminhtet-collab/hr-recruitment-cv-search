import logging

import gspread
import streamlit as st
from google.auth.exceptions import GoogleAuthError

from access_control import is_authorized_user
from candidate_database import ensure_headers, get_sheet
from cv_search_engine import search_candidates

st.set_page_config(page_title="HR CV Review", layout="wide")
st.title("Marathon Myanmar — CV Search")

logger = logging.getLogger(__name__)

auth_config = st.secrets.get("auth", {})
required_auth_settings = (
    "redirect_uri",
    "cookie_secret",
    "client_id",
    "client_secret",
    "server_metadata_url",
)
if not auth_config or any(key not in auth_config for key in required_auth_settings):
    st.error("Company sign-in is not configured.")
    st.caption("Configure the Google OIDC settings in Streamlit app secrets before connecting candidate data.")
    st.stop()

if not st.user.is_logged_in:
    st.info("Sign in with your Marathon Myanmar Google Workspace account to search CVs.")
    st.button("Sign in with Google", on_click=st.login)
    st.stop()

user_email = st.user.get("email", "")
if not is_authorized_user(user_email, st.user.get("email_verified")):
    st.error("Access is limited to verified @marathonmyanmar.com accounts.")
    st.stop()

with st.sidebar:
    st.caption("Signed in with an authorized company account.")
    st.button("Sign out", on_click=st.logout)

try:
    sheet = get_sheet()
    ensure_headers(sheet)
    records = sheet.get_all_records()
except (
    FileNotFoundError,
    GoogleAuthError,
    KeyError,
    TypeError,
    ValueError,
    gspread.exceptions.GSpreadException,
) as exc:
    logger.exception("Unable to load the CV database")
    st.error(f"Unable to load the CV database ({type(exc).__name__}).")
    st.caption("Check the Google service-account secret, sheet name, and sheet sharing settings.")
    st.stop()

st.caption("Search is limited to authorized company accounts. Use candidate information only for recruitment.")

with st.form("candidate-search"):
    query = st.text_input("Search by name, skills, education, or experience")
    skills_text = st.text_input("Skills to match (comma-separated)")
    status_filter = st.selectbox(
        "Candidate status",
        ["All", "REVIEW_REQUIRED", "NEW", "SHORTLISTED", "INTERVIEW", "REJECTED"],
    )
    st.form_submit_button("Search")

skills = [skill.strip() for skill in skills_text.split(",") if skill.strip()]
records_with_rows = [
    {**record, "_sheet_row": row_number}
    for row_number, record in enumerate(records, start=2)
]

if not records_with_rows:
    st.info("No candidates are in the database yet.")
    st.stop()

results = search_candidates(records_with_rows, query, skills)
if query.strip() or skills:
    results = results[(results["keyword_score"] + results["skill_score"]) > 0]
if status_filter != "All":
    results = results[results["status"].fillna("").astype(str).str.upper() == status_filter]

st.write(f"{len(results)} candidate(s) found.")
if results.empty:
    st.info("No candidates matched your search.")
    st.stop()

headers = sheet.row_values(1)
missing_review_headers = [header for header in ("status", "review_note") if header not in headers]
if missing_review_headers:
    st.error("The CV database is missing required review columns.")
    st.stop()
status_column = headers.index("status") + 1
review_note_column = headers.index("review_note") + 1
status_options = ["REVIEW_REQUIRED", "NEW", "SHORTLISTED", "INTERVIEW", "REJECTED"]

for record in results.to_dict("records"):
    sheet_row = record["_sheet_row"]
    name = record.get("name") or "Unknown"
    saved_status = str(record.get("status") or "NEW").upper()
    with st.expander(f"{name} — {saved_status}", expanded=False):
        st.write("Email:", record.get("email", ""))
        st.write("Phone:", record.get("phone", ""))
        st.write("Education:", record.get("education", ""))
        st.write("Experience:", record.get("experience", ""))
        st.write("Skills:", record.get("skills", ""))
        cv_path = str(record.get("cv_path", "")).replace("\\", "/")
        if cv_path:
            st.write("CV file:", cv_path.rsplit("/", 1)[-1])

        status = st.selectbox(
            "Decision",
            status_options,
            index=status_options.index(saved_status) if saved_status in status_options else 0,
            key=f"status-{sheet_row}",
        )
        note = st.text_area(
            "HR review note",
            value=record.get("review_note", ""),
            key=f"note-{sheet_row}",
        )

        if st.button("Save decision", key=f"save-{sheet_row}"):
            sheet.update_cell(sheet_row, status_column, status)
            sheet.update_cell(sheet_row, review_note_column, note)
            st.success("HR decision saved.")
