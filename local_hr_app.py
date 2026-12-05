"""Local-only HR CV dashboard for the Marathon Myanmar Dropbox folders."""

import os
import re
import unicodedata
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml.ns import qn

from cv_parser import parse_candidate
from sourcing_sources import load_sourcing_sources


ROOT = Path(os.environ["MARATHON_MYANMAR_ROOT"]) if os.environ.get("MARATHON_MYANMAR_ROOT") else None
SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".rtf", ".jpg", ".jpeg", ".png"}
NAME_TITLES = {"mg", "ma", "u", "daw", "ko", "mr", "mrs", "ms", "miss", "dr"}
MANUAL_CV_NAME_OVERRIDES = {
    "CV/20261118 - U Si Thu Phyo - CV.pdf": "Mg Nyi Lwin Moe",
    "CV/Programs & Partnership Manager.pdf": "Thu Zar Aung",
    "CV/Sale and Admin/May Lwin Thwe.png": "May Lwin Thew",
}
EMPLOYEE_COLUMNS = [
    "Employee ID",
    "Employee Name",
    "Myanmar Name",
    "Status",
    "Designation",
    "Department",
    "Branch / Location",
    "Joined Date",
    "Exit Date",
]


def source_signature(sources):
    """Return a cheap fingerprint for files that can change the dashboard."""
    entries = []
    for source in sources:
        if source.is_dir():
            paths = sorted(path for path in source.rglob("*") if path.is_file())
        elif source.is_file():
            paths = [source]
        else:
            paths = []
        for path in paths:
            try:
                stat = path.stat()
            except OSError:
                continue
            entries.append((str(path), stat.st_size, stat.st_mtime_ns))
    return hash(tuple(entries))


def normalize_name(value):
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    words = re.findall(r"[^\W_]+", text, flags=re.UNICODE)
    while words and words[0].rstrip(".") in NAME_TITLES:
        words.pop(0)
    while words and words[-1] in {"cv", "resume"}:
        words.pop()
    return "".join(words)


def clean_candidate_name(value):
    text = unicodedata.normalize("NFKC", str(value or "")).strip()
    text = re.split(r"(?i)\b(?:objective|professional summary|profile|curriculum vitae|resume)\b", text, maxsplit=1)[0]
    text = re.split(r"(?i)\b(?:phone|mobile|email|address)\b", text, maxsplit=1)[0]
    text = re.split(r"@", text, maxsplit=1)[0]
    if len(text) > 60 or sum(character.isdigit() for character in text) > 2:
        return ""
    text = re.sub(r"[^A-Za-z\u1000-\u109f\u102a\s'-]", " ", text)
    text = " ".join(text.split()).strip(" -'")
    if len(text.split()) > 6 or normalize_name(text) in {"", "professionalsummary", "curriculumvitae"}:
        return ""
    return text


def candidate_name_from_filename(path):
    value = path.stem
    value = re.sub(r"^\d{8}\s*[-_ ]*", "", value)
    value = re.sub(r"(?i)^cv[_ -]*form[_ -]*", "", value)
    value = re.sub(r"(?i)[_ -]*cv(?:[_ -].*)?$", "", value)
    value = re.sub(r"(?i)[_ -]*resume(?:[_ -].*)?$", "", value)
    value = re.sub(
        r"(?i)[_ -]+(?:sale and admin|sales admin|procurement manager|assistant manager|cashier|executive secretary|driver)$",
        "",
        value,
    )
    if re.match(r"(?i)^(?:viber|screenshot|img|image|photo)[_ -]*", value):
        return ""
    return clean_candidate_name(value.replace("_", " "))


def _is_blank(value):
    if value is None or pd.isna(value):
        return True
    return str(value).strip().casefold() in {"", "-", "—", "n/a", "na", "none", "null"}


def load_employee_roster(path):
    # Read only the minimum fields needed from the consolidated master roster.
    frame = pd.read_excel(
        path,
        sheet_name="Employment Master",
        header=0,
        usecols=EMPLOYEE_COLUMNS,
        engine="openpyxl",
    )
    return [
        {
            "employee_id": "" if _is_blank(row["Employee ID"]) else str(row["Employee ID"]).strip(),
            "name": "" if _is_blank(row["Employee Name"]) else str(row["Employee Name"]).strip(),
            "myanmar_name": "" if _is_blank(row["Myanmar Name"]) else str(row["Myanmar Name"]).strip(),
            "status": "" if _is_blank(row["Status"]) else str(row["Status"]).strip(),
            "designation": "" if _is_blank(row["Designation"]) else str(row["Designation"]).strip(),
            "department": "" if _is_blank(row["Department"]) else str(row["Department"]).strip(),
            "location": "" if _is_blank(row["Branch / Location"]) else str(row["Branch / Location"]).strip(),
            "joined_date": row["Joined Date"],
            "exit_date": row["Exit Date"],
        }
        for _, row in frame.iterrows()
        if not _is_blank(row["Employee Name"]) or not _is_blank(row["Myanmar Name"])
    ]


def load_public_intake_data(recruitment_csv, tracking_cv_file):
    """Load public/intake records into one filterable, review-only table."""
    rows = []
    errors = []

    def text_frame(frame):
        # Convert to object before replacing blanks so pandas does not warn about
        # inserting strings into numeric columns.
        return frame.astype(object).where(pd.notna(frame), "")

    if recruitment_csv.is_file():
        try:
            frame = text_frame(pd.read_csv(recruitment_csv, encoding="utf-8-sig"))
            for _, source in frame.iterrows():
                rows.append({
                    "name": str(source.get("Full Name", "")).strip(),
                    "position": str(source.get("Position", "")).strip(),
                    "experience_skills": str(source.get("Public Post Excerpt", "")).strip(),
                    "education": "",
                    "location": "",
                    "status": str(source.get("HR Review Status", "")).strip(),
                    "public_link": str(source.get("CV or Public Link", "")).strip(),
                    "source": str(source.get("Source Platform", "")).strip(),
                    "post_date": str(source.get("Applied or Found Date", "")).strip(),
                    "review_status": str(source.get("HR Review Status", "")).strip(),
                    "contact_status": "",
                    "notes": str(source.get("HR Notes", "")).strip(),
                })
        except Exception as exc:
            errors.append((recruitment_csv.name, type(exc).__name__))

    if tracking_cv_file.is_file():
        try:
            frame = text_frame(pd.read_excel(tracking_cv_file, sheet_name="Cashier Candidates", engine="openpyxl"))
            for _, source in frame.iterrows():
                rows.append({
                    "name": str(source.get("Candidate Name", "")).strip(),
                    "position": "Cashier",
                    "experience_skills": str(source.get("Experience / Skills", "")).strip(),
                    "education": "",
                    "location": str(source.get("Location (as stated)", "")).strip(),
                    "status": str(source.get("Job-seeking confirmed?", "")).strip(),
                    "public_link": str(source.get("CV Link", "")).strip(),
                    "source": "Cashier tracking CV",
                    "post_date": "",
                    "review_status": str(source.get("Job-seeking confirmed?", "")).strip(),
                    "contact_status": str(source.get("Contacted?", "")).strip(),
                    "notes": str(source.get("Notes", "")).strip(),
                })
        except Exception as exc:
            errors.append((tracking_cv_file.name, type(exc).__name__))

    cleaned = []
    seen = set()
    for row in rows:
        if not any(row[field] for field in ("name", "public_link", "notes")):
            continue
        key = (normalize_name(row["name"]), row["position"].casefold(), row["public_link"], row["source"])
        if key in seen:
            continue
        seen.add(key)
        cleaned.append(row)
    return cleaned, errors


def employee_record_key(employee):
    if employee["employee_id"]:
        return ("id", employee["employee_id"].casefold())
    return (
        normalize_name(employee["name"]),
        normalize_name(employee["designation"]),
        normalize_name(employee["department"]),
        str(employee["joined_date"] or ""),
    )


def match_employee(candidate_names, employee_index, position=""):
    matches = []
    for candidate_name in candidate_names:
        key = normalize_name(candidate_name)
        if key:
            matches.extend(employee_index.get(key, []))
    unique_matches = {}
    for employee in matches:
        unique_matches.setdefault(employee_record_key(employee), employee)
    matches = list(unique_matches.values())
    if len(matches) == 1:
        employee = matches[0]
        return "Matched by name", employee
    if len(matches) > 1:
        wanted_role = role_key(position)
        role_matches = [
            row for row in matches
            if role_key(row["designation"])
            and wanted_role
            and (
                role_key(row["designation"]) == wanted_role
                or wanted_role.startswith(role_key(row["designation"]))
            )
        ]
        if len(role_matches) == 1:
            return "Review needed · duplicate name; role suggests this record", role_matches[0]
        return "Review needed · duplicate employee name", matches
    return "No Master File match", None


def scan_cv_folders(roots, employee_rows):
    employee_index = {}
    for employee in employee_rows:
        for employee_name in (employee["name"], employee["myanmar_name"]):
            key = normalize_name(employee_name)
            if key:
                bucket = employee_index.setdefault(key, [])
                if all(employee_record_key(row) != employee_record_key(employee) for row in bucket):
                    bucket.append(employee)

    candidates = []
    unsupported = []
    errors = []
    for root in roots:
        if not root.is_dir():
            continue
        for path in sorted(root.rglob("*")):
            if not path.is_file():
                continue
            if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
                unsupported.append(path)
                continue

            parsed = {}
            if path.suffix.lower() in {".pdf", ".docx", ".rtf"}:
                try:
                    parsed = parse_candidate(path)
                except Exception as exc:  # Keep a damaged file visible for manual follow-up.
                    errors.append((path, type(exc).__name__))

            relative = path.relative_to(ROOT).as_posix()
            manual_name = MANUAL_CV_NAME_OVERRIDES.get(relative)
            filename_name = candidate_name_from_filename(path)
            parsed_name = clean_candidate_name(parsed.get("name", ""))
            if manual_name:
                name = manual_name
                name_source = "Manually checked against CV"
                name_options = [manual_name]
            else:
                name = parsed_name or filename_name or "Name needs manual review"
                name_source = "CV text" if parsed_name else ("Filename only" if filename_name else "Name needs manual review")
                name_options = list(dict.fromkeys(
                    candidate_name for candidate_name in (name, filename_name) if candidate_name
                ))

            relative_to_root = path.relative_to(root)
            position = (
                relative_to_root.parts[0]
                if len(relative_to_root.parts) > 1
                else f"Unsorted ({root.name})"
            )
            employee_state, employee = match_employee(name_options, employee_index, position)
            candidates.append({
                "name": name,
                "name_source": name_source,
                "position": position,
                "email": parsed.get("email", ""),
                "phone": parsed.get("phone", ""),
                "education": parsed.get("education", ""),
                "experience": parsed.get("experience", ""),
                "skills": parsed.get("skills", ""),
                "employee_state": employee_state,
                "employee": employee,
                "cv_path": path,
            })
    return candidates, unsupported, errors


def role_key(value):
    words = re.findall(r"[^\W_]+", unicodedata.normalize("NFKC", str(value or "")).casefold())
    if words[:2] == ["shwe", "zay"]:
        words = words[2:]
    aliases = {"and": "", "junior": "jr", "sale": "sales"}
    return "".join(aliases.get(word, word) for word in words)


def find_jd_file(position, jd_files):
    target = role_key(position)
    matches = [path for path in jd_files if role_key(path.stem) == target]
    return matches[0] if len(matches) == 1 else None


def extract_cell_images(document, cell):
    images = []
    for blip in cell._tc.xpath(".//a:blip"):
        relation_id = blip.get(qn("r:embed"))
        part = document.part.related_parts.get(relation_id)
        if part and part.content_type.startswith("image/"):
            images.append(part.blob)
    return images


def load_recruitment_dashboard(path):
    document = Document(path)
    paragraphs = [paragraph.text.strip() for paragraph in document.paragraphs if paragraph.text.strip()]
    prepared = next((re.search(r"Prepared date:\s*(.+)", line, re.I).group(1) for line in paragraphs if re.search(r"Prepared date:\s*(.+)", line, re.I)), "")
    declared = next((int(match.group(1)) for line in paragraphs if (match := re.search(r"Total current vacant posts:\s*(\d+)", line, re.I))), None)

    vacancies = []
    for row in document.tables[0].rows[1:]:
        cells = [cell.text.strip() for cell in row.cells]
        if len(cells) >= 3 and cells[1]:
            try:
                posts = int(cells[2])
            except ValueError:
                continue
            vacancies.append({"Department": cells[0], "Position": cells[1], "Open posts": posts})

    qr_positions = []
    if len(document.tables) > 1:
        for row in document.tables[1].rows[1:]:
            cells = [cell.text.strip() for cell in row.cells]
            if len(cells) < 4:
                continue
            links = [url.rstrip(".,;)") for url in re.findall(r"https?://[^\s<>]+", cells[3])]
            application_url = next((url for url in links if "tally.so/r/" in url.casefold()), "")
            jd_urls = [url for url in links if url != application_url]
            qr_images = extract_cell_images(document, row.cells[2])
            qr_positions.append({
                "department": cells[0],
                "position": cells[1],
                "application_url": application_url,
                "jd_urls": jd_urls,
                "qr_image": qr_images[0] if qr_images else None,
            })
    return vacancies, qr_positions, prepared, declared


def display_date(value):
    if _is_blank(value):
        return ""
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return value.strftime("%Y-%m-%d")
    parsed = pd.to_datetime(str(value).strip(), dayfirst=True, errors="coerce")
    return str(value).strip() if pd.isna(parsed) else parsed.strftime("%Y-%m-%d")


def employee_status_label(employee):
    if employee["status"]:
        status = employee["status"].casefold()
        translated = {
            "active": "လက်ရှိဝန်ထမ်း (Active)",
            "resigned": "အလုပ်မှနုတ်ထွက် (Resigned)",
            "terminated": "အလုပ်ရပ်စဲ (Terminated)",
        }
        return translated.get(status, employee["status"])
    return "Master File မှာ status မဖြည့်ထား"


def display_match_label(candidate):
    if candidate["employee_state"].startswith("Review needed"):
        return "အမည်တူ record များရှိ၍ ထပ်စစ်ရန်"
    if candidate["employee_state"] == "Matched by name":
        return "အမည်ကိုက်ညီ"
    return "Master File ထဲတွင် အမည်မတွေ့"


def candidate_table(rows):
    return pd.DataFrame([
        {
            "Candidate": row["name"],
            "Name source": row["name_source"],
            "Employee Master": (
                employee_status_label(row["employee"])
                if isinstance(row["employee"], dict)
                else display_match_label(row)
            ),
            "Skills": row["skills"],
            "Education": row["education"],
            "Experience": row["experience"],
        }
        for row in rows
    ])


def match_table_row(candidate, employee):
    return {
        "CV အမည်": candidate["name"],
        "Master File အမည်": employee["name"],
        "အမည်စစ်ဆေးမှု": display_match_label(candidate),
        "Employee ID": employee["employee_id"],
        "အခြေအနေ": employee_status_label(employee),
        "ရာထူး": employee["designation"],
        "ဌာန": employee["department"],
        "အလုပ်ဝင်ရက်": display_date(employee["joined_date"]),
        "CV ဖိုင်": candidate["cv_path"].name,
    }


st.set_page_config(page_title="Marathon Myanmar — HR Recruitment Dashboard", layout="wide")
st.title("Marathon Myanmar — HR Recruitment Dashboard")
st.caption(
    "ဒီ dashboard က ဒီကွန်ပျူတာထဲက CV နဲ့ ဝန်ထမ်းဖိုင်တွေကိုသာ ဖတ်ပါတယ်။ "
    "Master File မှာ အမည်ကိုက်ညီတာက ဝန်ထမ်းမှတ်တမ်းရှိကြောင်းပြပြီး၊ အလုပ်ရခဲ့တဲ့ CV အရင်းအမြစ်ဖြစ်ကြောင်း သီးခြားအတည်မပြုနိုင်ပါ။"
)

if ROOT is None:
    st.error("Local data folder is not configured. Start the app with start_local_hr_app.ps1 and enter the Marathon Myanmar folder path.")
    st.stop()

CV_ROOT = ROOT / "CV"
CV_RECEIVED_ROOT = ROOT / "04_Recruitment" / "CV_Received"
EMPLOYEE_FILE = ROOT / "02_Employee_Data" / "ManpowerList-MasterData-ZHTE-MERGED-FINAL.xlsx"
JD_DIR = ROOT / "04_Recruitment" / "JD_JR_All_Positions"
RECRUITMENT_ROOT = ROOT / "04_Recruitment"
VACANCY_MASTER_FILE = RECRUITMENT_ROOT / "Marathon - All Position JD JR Master - ZMH - Finance Manager Updated.docx"
PUBLIC_RECRUITMENT_FILE = RECRUITMENT_ROOT / "data.csv"
TRACKING_CV_FILE = RECRUITMENT_ROOT / "tracking CV.xlsx"
JD_MASTER_FILES = [
    VACANCY_MASTER_FILE,
    RECRUITMENT_ROOT / "Marathon_Verified_Current_JD_JR_By_Department.docx",
    RECRUITMENT_ROOT / "Marathon_Current_Vacancies_JD_JR_By_Department.docx",
    RECRUITMENT_ROOT / "Marathon_All_Positions_JD_JR_Master.docx",
]

if not EMPLOYEE_FILE.is_file():
    st.error(f"Employee Master File not found: {EMPLOYEE_FILE}")
    st.stop()
if not CV_ROOT.is_dir():
    st.error(f"CV folder မတွေ့ပါ: {CV_ROOT}")
    st.stop()
if not JD_DIR.is_dir():
    st.error(f"JD/JR folder not found: {JD_DIR}")
    st.stop()
if not VACANCY_MASTER_FILE.is_file():
    st.error(f"လက်ရှိ Vacancy / QR source master မတွေ့ပါ: {VACANCY_MASTER_FILE.name}")
    st.stop()

@st.fragment(run_every="20s")
def watch_local_sources():
    """Refresh the full dashboard when a watched local source file changes."""
    watched_sources = [
        CV_ROOT,
        CV_RECEIVED_ROOT,
        EMPLOYEE_FILE,
        VACANCY_MASTER_FILE,
        JD_DIR,
        PUBLIC_RECRUITMENT_FILE,
        TRACKING_CV_FILE,
    ]
    current_signature = source_signature(watched_sources)
    previous_signature = st.session_state.get("hr_source_signature")
    if previous_signature is None:
        st.session_state.hr_source_signature = current_signature
    elif current_signature != previous_signature:
        # Store first so the app does not repeatedly rerun while the same file is being copied.
        st.session_state.hr_source_signature = current_signature
        st.session_state.hr_last_auto_update = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        st.rerun(scope="app")

    last_update = st.session_state.get("hr_last_auto_update")
    if last_update:
        st.caption(f"CV / Master ဖိုင်ပြောင်းလဲမှုကို အလိုအလျောက်စစ်နေပါတယ် · နောက်ဆုံး update {last_update}")
    else:
        st.caption("CV folder, Employee Master, Vacancy/QR master နဲ့ JD/JR folder ကို 20 စက္ကန့်တိုင်း အလိုအလျောက်စစ်ပြီး update လုပ်ပါတယ်။")


watch_local_sources()

try:
    employee_rows = load_employee_roster(EMPLOYEE_FILE)
except Exception as exc:
    st.error(f"Unable to read the Employment Master sheet ({type(exc).__name__}).")
    st.caption("The workbook should contain an 'Employment Master' sheet with column headings on row 1.")
    st.stop()

candidates, unsupported_files, scan_errors = scan_cv_folders(
    [CV_ROOT, CV_RECEIVED_ROOT], employee_rows
)
public_rows, public_data_errors = load_public_intake_data(
    PUBLIC_RECRUITMENT_FILE,
    TRACKING_CV_FILE,
)
try:
    sourcing_sources = load_sourcing_sources()
    sourcing_error = None
except ValueError as exc:
    sourcing_sources = []
    sourcing_error = str(exc)
jd_files = sorted(
    path for path in JD_DIR.rglob("*")
    if path.is_file() and path.suffix.lower() in {".rtf", ".docx", ".csv"}
)
vacancy_rows, qr_positions, vacancy_prepared_date, declared_vacancy_total = load_recruitment_dashboard(VACANCY_MASTER_FILE)
for candidate in candidates:
    candidate["jd_file"] = find_jd_file(candidate["position"], jd_files)

matched_hires = [
    row for row in candidates
    if isinstance(row["employee"], dict) and not row["employee_state"].startswith("Review needed")
]
ambiguous_hires = [row for row in candidates if row["employee_state"].startswith("Review needed")]
unnamed_files = [row for row in candidates if row["name"] == "Name needs manual review"]
position_names = {row["position"] for row in candidates}
position_names.update(path.name for path in CV_ROOT.iterdir() if path.is_dir())
if CV_RECEIVED_ROOT.is_dir():
    position_names.update(path.name for path in CV_RECEIVED_ROOT.iterdir() if path.is_dir())
positions = sorted(position_names, key=str.casefold)

vacancy_total = sum(row["Open posts"] for row in vacancy_rows)
if declared_vacancy_total is not None and declared_vacancy_total != vacancy_total:
    st.warning(
        f"Master document total ({declared_vacancy_total}) and vacancy table sum ({vacancy_total}) differ; HR should reconcile."
    )

st.caption(f"Vacancy source: {VACANCY_MASTER_FILE.name} · prepared {vacancy_prepared_date or 'date not stated'}")
metric_cols = st.columns(5)
metric_cols[0].metric("လစ်လပ်နေရာ စုစုပေါင်း", vacancy_total)
metric_cols[1].metric("ခေါ်ယူနေသည့် ရာထူး", len(vacancy_rows))
metric_cols[2].metric("ရှိပြီးသား QR Code", sum(bool(row["qr_image"]) for row in qr_positions))
metric_cols[3].metric("Master File အမည်ကိုက် CV", len(matched_hires))
metric_cols[4].metric("ထပ်စစ်ရန်", len(ambiguous_hires) + len(unnamed_files))

overview_tab, vacancy_tab, position_tab, hired_tab, qr_tab, jd_tab, scan_tab, sourcing_tab = st.tabs(
    ["ခြုံငုံသုံးသပ်ချက်", "Current Vacancies", "CV ရာထူးအလိုက်", "အလုပ်ဝင်မှတ်တမ်းနှင့် CV", "QR Code / Apply", "ရာထူး JD/JR အားလုံး", "ဖိုင်စစ်ဆေးချက်", "Sourcing sources"]
)

public_tab = st.tabs(["Public CV data"])[0]

with overview_tab:
    st.subheader("လက်ရှိခေါ်ယူနေသောရာထူးများ")
    st.dataframe(
        pd.DataFrame(vacancy_rows),
        alt="ဌာနအလိုက် လစ်လပ်နေရာအရေအတွက်",
        hide_index=True,
    )
    st.caption("Vacancy အရေအတွက်ကို 4 December 2026 ပြင်ဆင်ထားသော All Position master မှ ဖတ်ထားပါတယ်။")
    st.subheader("CV နဲ့ Employee Master တိုက်စစ်ချက်")
    st.caption("အမည်ကိုက်တဲ့ CV တွေကို အောက်က ‘အလုပ်ဝင်မှတ်တမ်းနှင့် CV’ tab မှာကြည့်ပါ။ Master File မှာ status မဖြည့်ထားတဲ့ record များကို သီးခြားမှတ်သားထားပါတယ်။")

with position_tab:
    st.caption("PDF, DOCX, JPG, PNG များကို CV folder နှင့် Recruitment/CV_Received မှ ဖတ်ထားပါတယ်။ ပုံ CV များအတွက် အမည်ကို filename သို့မဟုတ် ကိုယ်တိုင်စစ်ထားသောအမည်မှ ဖတ်ပါတယ်။")
    if not positions:
        st.info("CV ဖိုင်မတွေ့ပါ။")
    else:
        selected_position = st.selectbox("CV ရာထူး folder", positions)
        rows = [row for row in candidates if row["position"] == selected_position]
        if rows:
            st.dataframe(candidate_table(rows), alt=f"{selected_position} folder ထဲရှိ CV များနှင့် employee match status", hide_index=True)
        else:
            st.info("ဒီ folder ထဲမှာ PDF, DOCX, JPG သို့မဟုတ် PNG CV မတွေ့ပါ။")
        jd_match = find_jd_file(selected_position, jd_files)
        if jd_match:
            st.download_button(
                f"ကိုက်ညီသော JD/JR ကို download: {jd_match.name}",
                data=jd_match.read_bytes(),
                file_name=jd_match.name,
                key=f"jd-{selected_position}",
            )
        else:
            st.info("Folder အမည်နဲ့တိတိကျကျကိုက်တဲ့ JD/JR ဖိုင်မတွေ့ပါ။ JD/JR အားလုံး tab မှာရှာနိုင်ပါတယ်။")
        for index, row in enumerate(rows):
            with st.expander(f"{row['name']} — {row['employee_state']}"):
                st.write("အမည်ဖတ်ယူပုံ:", row["name_source"])
                st.write("CV ရာထူး folder:", row["position"])
                st.write("Email:", row["email"])
                st.write("Phone:", row["phone"])
                st.write("Skills:", row["skills"])
                st.write("CV ဖိုင်:", row["cv_path"].name)
                st.download_button(
                    "CV ကို download",
                    data=row["cv_path"].read_bytes(),
                    file_name=row["cv_path"].name,
                    key=f"cv-{selected_position}-{index}",
                )
                if row["employee"]:
                    if isinstance(row["employee"], list):
                        st.warning("Master File မှာ အမည်တူ record များရှိပါတယ်။ အောက်ပါ employee records ကို လူကိုယ်တိုင်အတည်ပြုပါ။")
                        for employee in row["employee"]:
                            st.write(match_table_row(row, employee))
                    else:
                        st.write("Master File record:", match_table_row(row, row["employee"]))

with public_tab:
    st.subheader("Public CV data / candidate intake")
    st.caption("Public link, form submission, and consent/review records ကို position နဲ့ location အလိုက် filter လုပ်နိုင်ပါတယ်။ Auto-scraping မလုပ်ပါ။")
    if public_data_errors:
        st.warning("Public data source အချို့ ဖတ်မရပါ: " + ", ".join(f"{name} ({error})" for name, error in public_data_errors))
    if public_rows:
        public_positions = sorted({row["position"] or "Position not provided" for row in public_rows}, key=str.casefold)
        public_locations = sorted({row["location"] or "Location not provided" for row in public_rows}, key=str.casefold)
        filter_cols = st.columns(2)
        selected_public_position = filter_cols[0].selectbox(
            "Position",
            ["All positions", *public_positions],
            key="public-position-filter",
        )
        selected_public_location = filter_cols[1].selectbox(
            "Location",
            ["All locations", *public_locations],
            key="public-location-filter",
        )

        filtered_public_rows = [
            row for row in public_rows
            if (selected_public_position == "All positions" or (row["position"] or "Position not provided") == selected_public_position)
            and (selected_public_location == "All locations" or (row["location"] or "Location not provided") == selected_public_location)
        ]
        st.metric("Matching public/intake records", len(filtered_public_rows))
        public_table = pd.DataFrame([
            {
                "Name": row["name"] or "Name not provided",
                "Job title / applied position": row["position"] or "Position not provided",
                "Experience / skills": row["experience_skills"],
                "Education / certificate": row["education"],
                "Location": row["location"] or "Location not provided",
                "Open to Work / status": row["status"],
                "Public CV / post link": row["public_link"],
                "Source platform": row["source"],
                "Post / submitted date": row["post_date"],
                "HR review status": row["review_status"],
                "Contact status": row["contact_status"],
                "Notes": row["notes"],
            }
            for row in filtered_public_rows
        ])
        st.dataframe(
            public_table,
            column_config={
                "Public CV / post link": st.column_config.LinkColumn("Public CV / post link", display_text="Open link"),
            },
            alt="Position နှင့် location filter လုပ်ထားသော public CV နှင့် candidate intake records",
            hide_index=True,
        )
    else:
        st.info("Public CV/intake source record မတွေ့ပါ။ data.csv သို့မဟုတ် tracking CV.xlsx ထည့်ပါ။")

with hired_tab:
    st.caption("အမည်ကိုက်ညီတဲ့ CV များကို Employment Master နဲ့စစ်ထားပါတယ်။ Master File ထဲက status ကွက်လပ်ဖြစ်နိုင်ပြီး၊ အမည်ကိုက်ညီမှုတစ်ခုတည်းက CV ဖြင့်ခန့်ထားကြောင်းကို အတည်မပြုပါ။")
    if matched_hires:
        st.dataframe(pd.DataFrame([
            match_table_row(row, row["employee"])
            for row in matched_hires
        ]), alt="Employment Master နဲ့ အမည်ကိုက်ညီသော CV နှင့် employee မှတ်တမ်းများ", hide_index=True)
    else:
        st.info("Employment Master နဲ့ အမည်တိတိကျကျကိုက်တဲ့ CV မတွေ့ပါ။")
    if ambiguous_hires:
        st.subheader("အမည်တူ၍ အတည်ပြုရန်လိုသော CV များ")
        review_rows = []
        for row in ambiguous_hires:
            employees = row["employee"] if isinstance(row["employee"], list) else [row["employee"]]
            for employee in employees:
                review = match_table_row(row, employee)
                review["အတည်ပြုရန်အကြောင်းရင်း"] = row["employee_state"]
                review_rows.append(review)
        st.dataframe(pd.DataFrame(review_rows), alt="အမည်တူဝန်ထမ်းများထဲမှ လူကိုယ်တိုင်ရွေးချယ်ရန်လိုသော CV နှင့် employee records", hide_index=True)
    if unnamed_files:
        st.subheader("CV အမည်ကို မဖတ်နိုင်သေးသောဖိုင်များ")
        st.dataframe(pd.DataFrame([
            {"CV ဖိုင်": row["cv_path"].name, "ရာထူး folder": row["position"], "အခြေအနေ": "အမည်ကို CV မှ ကိုယ်တိုင်စစ်ရန်"}
            for row in unnamed_files
        ]), alt="CV အမည်ကို filename သို့မဟုတ်စာသားမှ မရသဖြင့် ကိုယ်တိုင်စစ်ရန်လိုသောဖိုင်များ", hide_index=True)

with vacancy_tab:
    st.subheader(f"လက်ရှိလစ်လပ်ရာထူးများ — {vacancy_prepared_date}")
    st.metric("လစ်လပ်နေရာ စုစုပေါင်း", vacancy_total)
    st.dataframe(pd.DataFrame(vacancy_rows), alt="လက်ရှိလစ်လပ်နေရာအရေအတွက်ကို ဌာနနှင့်ရာထူးအလိုက်ပြထားသောစာရင်း", hide_index=True)
    st.caption("ဒီစာရင်းကို 4 December 2026 ရက်စွဲပါ All Position master မှယူထားပါတယ်။ Dropbox master ဖိုင်ပြောင်းပါက app ကို refresh လုပ်ပါ။")
    st.download_button("Current vacancy master ကို download", data=VACANCY_MASTER_FILE.read_bytes(), file_name=VACANCY_MASTER_FILE.name, key="vacancy-master-download")

with qr_tab:
    st.caption("QR ပုံတွေကို နောက်ဆုံး All Position master ထဲက embedded QR images အတိုင်းပြထားပါတယ်။ လျှောက်လွှာ URL ရှိမှသာ Apply ခလုတ်ကိုပြပါတယ်။")
    st.metric("Master ထဲက QR Code", sum(bool(row["qr_image"]) for row in qr_positions))
    for index, row in enumerate(qr_positions):
        with st.container(border=True):
            qr_col, info_col = st.columns([1, 3], vertical_alignment="center")
            if row["qr_image"]:
                qr_col.image(BytesIO(row["qr_image"]), width=180, alt=f"{row['position']} အလုပ်လျှောက်လွှာ QR Code")
            else:
                qr_col.info("Master ထဲတွင် QR ပုံမတွေ့ပါ။")
            info_col.subheader(row["position"])
            info_col.caption(row["department"])
            if row["application_url"]:
                info_col.link_button("လျှောက်လွှာဖောင်ဖွင့်ရန်", row["application_url"], key=f"apply-{index}")
            else:
                info_col.info("Master ထဲတွင် apply URL မပါပါ။")
            for jd_index, url in enumerate(row["jd_urls"]):
                info_col.link_button("JD/JR ကိုကြည့်ရန်", url, key=f"qr-jd-{index}-{jd_index}")

with jd_tab:
    position_docs = [path for path in jd_files if path.suffix.lower() in {".rtf", ".docx"}]
    st.metric("ရာထူး JD/JR ဖိုင်", len(position_docs))
    st.dataframe(pd.DataFrame([
        {"ဖိုင်အမည်": path.name, "ဖိုင်အမျိုးအစား": path.suffix.lstrip(".").upper()}
        for path in jd_files
    ]), alt="JD/JR folder ထဲရှိ ရာထူးစာတမ်းများနှင့် index ဖိုင်", hide_index=True)
    if jd_files:
        selected_jd = st.selectbox("ဖွင့်/Download လုပ်မည့် JD/JR ဖိုင်", jd_files, format_func=lambda path: path.name)
        st.download_button("ရွေးထားသောဖိုင်ကို download", data=selected_jd.read_bytes(), file_name=selected_jd.name, key="selected-jd-download")
    st.subheader("Master နှင့် vacancy စာတမ်းများ")
    for path in JD_MASTER_FILES:
        if path.is_file():
            st.download_button(f"Download: {path.name}", data=path.read_bytes(), file_name=path.name, key=f"master-{path.name}")

with scan_tab:
    st.write(f"CV folder: `{CV_ROOT}`")
    st.write(f"Recruitment CV folder: `{CV_RECEIVED_ROOT}`")
    st.write(f"Employee Master source: `{EMPLOYEE_FILE}` (Employment Master sheet)")
    st.write(f"Vacancy and QR source: `{VACANCY_MASTER_FILE}`")
    st.write(f"JD/JR folder: `{JD_DIR}`")
    st.caption("PDF/DOCX မှ စာသားကိုဖတ်ပြီး JPG/PNG အမည်မသိလျှင် filename ဖြင့်သာမှတ်တမ်းတင်ပါတယ်။ OCR မလုပ်ထားသောပုံဖိုင်များကို ကိုယ်တိုင်စစ်ရန်လိုပါတယ်။")
    if unsupported_files:
        st.subheader("CV folder ထဲက မထောက်ပံ့သောဖိုင်များ")
        st.dataframe(pd.DataFrame([
            {"ဖိုင်": path.name, "Folder": str(path.parent)}
            for path in unsupported_files
        ]), alt="CV folder ထဲက ဖတ်မရသော ZIP နှင့် အခြားဖိုင်များ", hide_index=True)
    if scan_errors:
        st.subheader("စာသားထုတ်မရသောဖိုင်များ")
        st.dataframe(pd.DataFrame([
            {"ဖိုင်": path.name, "အမှားအမျိုးအစား": error}
            for path, error in scan_errors
        ]), alt="စာသားထုတ်ရာတွင် error ရှိသော CV ဖိုင်များ", hide_index=True)

with sourcing_tab:
    st.caption("Where CVs come from. Open a source while signed in, ask candidates to send their CV with consent, then save each file into a position folder under the CV folder.")
    if sourcing_error:
        st.error(f"sourcing_sources.json could not be read: {sourcing_error}")
    if not sourcing_sources:
        st.info("No sourcing sources are configured yet. Add them to sourcing_sources.json in this repository folder.")
    for index, source in enumerate(sourcing_sources):
        with st.container(border=True):
            title_col, action_col = st.columns([3, 1], vertical_alignment="center")
            title_col.subheader(source["name"])
            if source["platform"]:
                title_col.caption(source["platform"])
            action_col.link_button("Open source", source["url"], key=f"sourcing-open-{index}")
            if source["note"]:
                st.write(source["note"])
            if source["positions"]:
                position_rows = []
                for position in source["positions"]:
                    folder = CV_ROOT / position
                    file_count = len([path for path in folder.rglob("*") if path.is_file()]) if folder.is_dir() else 0
                    position_rows.append(
                        {
                            "Position folder": position,
                            "CV files": file_count,
                            "Folder": "Found" if folder.is_dir() else "Not found",
                        }
                    )
                st.dataframe(pd.DataFrame(position_rows), hide_index=True)
    st.divider()
    st.caption(f"CV folders live under: `{CV_ROOT}`")
    st.caption("Save each CV as '<candidate name> - <role>.<pdf/docx/rtf>' so the filename fallback can read the name.")
