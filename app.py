import logging
from datetime import datetime, timezone
from urllib.parse import quote, urlparse

import gspread
import streamlit as st
from google.auth.exceptions import GoogleAuthError

from access_control import is_authorized_user
from candidate_database import ensure_headers, get_sheet, save_candidate
from cv_search_engine import search_candidates
from linkedin_sourcing_agent import build_linkedin_query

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

st.caption(
    "External profiles are not fetched or scraped. Add a candidate only when you have "
    "their permission to use the information for recruitment."
)

with st.expander("LinkedIn sourcing agent — build a Recruiter search", expanded=False):
    with st.form("linkedin-sourcing-agent"):
        linkedin_titles = st.text_input(
            "Job title(s) *",
            placeholder="Accountant, Finance Officer",
            help="Separate titles with commas.",
        )
        linkedin_location = st.text_input("Location filter", placeholder="Yangon, Myanmar")
        linkedin_required = st.text_input(
            "Must-have skills",
            placeholder="Excel, budgeting",
            help="Candidates should match every term. Separate with commas.",
        )
        linkedin_preferred = st.text_input(
            "Nice-to-have skills",
            placeholder="QuickBooks, ERP",
            help="Keep these as optional filters to try after reviewing the first results.",
        )
        linkedin_exclude = st.text_input(
            "Exclude terms",
            placeholder="Intern, trainee",
            help="Candidates matching these terms are excluded.",
        )
        public_open_to_work = st.checkbox(
            "Profile မှာ #OpenToWork ကို အများမြင်အောင်ရေးထားသူတွေကို ထည့်ရှာရန်",
            value=True,
            help="Profile ပေါ်က public hashtag ကိုသာ ရှာပါတယ်။ Recruiter-only signal ကို မဖတ်ပါဘူး။",
        )
        build_query = st.form_submit_button("Build LinkedIn query")

    if build_query:
        try:
            linkedin_search = build_linkedin_query(
                linkedin_titles,
                linkedin_required,
                linkedin_preferred,
                linkedin_exclude,
                public_open_to_work,
            )
        except ValueError as exc:
            st.error(str(exc))
        else:
            st.write("LinkedIn မှာ ရှာဖွေရန် စာသား:")
            st.code(linkedin_search["query"])
            if linkedin_location.strip():
                st.write(f"Set the Location filter to: **{linkedin_location.strip()}**")
            if linkedin_search["preferred_skills"]:
                st.write(
                    "Optional skills to try as additional LinkedIn filters: "
                    + ", ".join(linkedin_search["preferred_skills"])
                )
            st.caption(
                "#OpenToWork нь profile дээр олон нийтэд бичထားမှ л таарна. Энэ хайлт нь LinkedIn-ийн "
                "private Open to Work signal-ийг ашиглахгүй. Profile/CV автоматаар импортлохгүй; "
                "зөвшөөрөлтэй мэдээллийг л app-д бүртгэнэ."
            )
            linkedin_people_search = (
                "https://www.linkedin.com/search/results/people/?keywords="
                + quote(linkedin_search["query"])
            )
            st.link_button("Open this search in LinkedIn", linkedin_people_search)

with st.expander("Add candidate from a shared CV or profile", expanded=False):
    with st.form("candidate-intake"):
        source_platform = st.selectbox(
            "Source platform",
            ["LinkedIn", "GitHub", "Facebook", "Viber", "Telegram", "TikTok",
             "JobNet", "JobSpace", "JobFind", "Other"],
        )
        source_url = st.text_input("CV or profile link (HTTPS)")
        candidate_name = st.text_input("Candidate name *")
        candidate_email = st.text_input("Email")
        candidate_phone = st.text_input("Phone")
        candidate_education = st.text_area("Education")
        candidate_experience = st.text_area("Experience")
        candidate_skills = st.text_area("Skills")
        consent_confirmed = st.checkbox(
            "I confirm the candidate gave permission for this information to be used for recruitment. *"
        )
        submitted = st.form_submit_button("Save candidate for HR review")

    if submitted:
        parsed_url = urlparse(source_url.strip())
        if not candidate_name.strip():
            st.error("Enter the candidate's name.")
        elif parsed_url.scheme != "https" or not parsed_url.netloc:
            st.error("Enter a valid HTTPS profile or CV link.")
        elif not consent_confirmed:
            st.error("Confirm the candidate's permission before saving their information.")
        else:
            candidate = {
                "name": candidate_name.strip(),
                "email": candidate_email.strip(),
                "phone": candidate_phone.strip(),
                "education": candidate_education.strip(),
                "experience": candidate_experience.strip(),
                "skills": candidate_skills.strip(),
                "status": "REVIEW_REQUIRED",
                "source_platform": source_platform,
                "source_url": source_url.strip(),
                "consent_confirmed_at": datetime.now(timezone.utc).isoformat(),
                "consent_confirmed_by": user_email,
                "created_at": datetime.now(timezone.utc).isoformat(),
                "review_note": "Entered manually from a shared source; verify details with the candidate.",
            }
            try:
                candidate_id, duplicate = save_candidate(candidate)
            except (GoogleAuthError, KeyError, TypeError, ValueError, gspread.exceptions.GSpreadException):
                logger.exception("Unable to save manually entered candidate")
                st.error("Unable to save candidate details. Check the private Google Sheet settings.")
            else:
                if duplicate:
                    st.success(f"Existing candidate {candidate_id} updated with the source and permission record.")
                else:
                    st.success(f"Candidate {candidate_id} saved for HR review.")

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
        source_url = str(record.get("source_url", "")).strip()
        if source_url.startswith("https://"):
            st.write("Source platform:", record.get("source_platform", ""))
            st.link_button("Open source profile", source_url)
        if record.get("consent_confirmed_at"):
            st.caption(
                "Recruitment permission recorded on "
                f"{record.get('consent_confirmed_at')} by {record.get('consent_confirmed_by', '')}."
            )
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
