"""Local-only HR CV dashboard for the Marathon Myanmar Dropbox folders."""

import os
import re
import unicodedata
from pathlib import Path

import pandas as pd
import streamlit as st

from cv_parser import parse_candidate


ROOT = Path(os.environ["MARATHON_MYANMAR_ROOT"]) if os.environ.get("MARATHON_MYANMAR_ROOT") else None
SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".rtf"}
EMPLOYEE_COLUMNS = [
    "Employee Name",
    "Designation",
    "Department",
    "Resignation Date",
]


def normalize_name(value):
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return "".join(character for character in text if character.isalnum())


def _is_blank(value):
    if value is None or pd.isna(value):
        return True
    return str(value).strip().casefold() in {"", "-", "—", "n/a", "na", "none", "null"}


def load_employee_roster(path):
    # Row 1 is a title; row 2 contains column names. Load only matching fields.
    frame = pd.read_excel(
        path,
        header=1,
        usecols=EMPLOYEE_COLUMNS,
        engine="openpyxl",
    )
    return [
        {
            "name": "" if _is_blank(row["Employee Name"]) else str(row["Employee Name"]).strip(),
            "designation": "" if _is_blank(row["Designation"]) else str(row["Designation"]).strip(),
            "department": "" if _is_blank(row["Department"]) else str(row["Department"]).strip(),
            "resignation_date": row["Resignation Date"],
        }
        for _, row in frame.iterrows()
        if not _is_blank(row["Employee Name"])
    ]


def match_employee(candidate_name, employee_index):
    key = normalize_name(candidate_name)
    matches = employee_index.get(key, []) if key else []
    if len(matches) == 1:
        employee = matches[0]
        state = "Hired · current" if _is_blank(employee["resignation_date"]) else "Hired · resigned"
        return state, employee
    if len(matches) > 1:
        return "Possible match · duplicate name", None
    return "No employee-list match", None


def scan_cv_folder(root, employee_rows):
    employee_index = {}
    for employee in employee_rows:
        employee_index.setdefault(normalize_name(employee["name"]), []).append(employee)

    candidates = []
    unsupported = []
    errors = []
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            unsupported.append(path)
            continue
        try:
            parsed = parse_candidate(path)
        except Exception as exc:  # A single damaged CV should not stop the folder scan.
            errors.append((path, type(exc).__name__))
            continue

        relative = path.relative_to(root)
        position = relative.parts[0] if len(relative.parts) > 1 else "Unsorted at CV root"
        name = (parsed.get("name") or path.stem).strip()
        employee_state, employee = match_employee(name, employee_index)
        candidates.append({
            "name": name,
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


def candidate_table(rows):
    return pd.DataFrame([
        {
            "Candidate": row["name"],
            "Employee status": row["employee_state"],
            "Skills": row["skills"],
            "Education": row["education"],
            "Experience": row["experience"],
        }
        for row in rows
    ])


st.set_page_config(page_title="Local HR CV Dashboard", layout="wide")
st.title("Marathon Myanmar — Local CV Dashboard")
st.caption(
    "Local-only view. CVs and employee records are read from this computer and are not uploaded. "
    "Employee matches use exact normalized names; HR should confirm them."
)

if ROOT is None:
    st.error("Local data folder is not configured. Start the app with start_local_hr_app.ps1 and enter the Marathon Myanmar folder path.")
    st.stop()

CV_ROOT = ROOT / "CV"
EMPLOYEE_FILE = ROOT / "02_Employee_Data" / "Employee List_HR & Admin.xlsx"
JD_DIR = ROOT / "04_Recruitment" / "JD_JR_All_Positions"
JD_MASTER_FILES = [
    ROOT / "04_Recruitment" / "Marathon_Verified_Current_JD_JR_By_Department.docx",
    ROOT / "04_Recruitment" / "Marathon_Current_Vacancies_JD_JR_By_Department.docx",
    ROOT / "04_Recruitment" / "Marathon_All_Positions_JD_JR_Master.docx",
]

if not CV_ROOT.is_dir():
    st.error(f"CV folder not found: {CV_ROOT}")
    st.stop()
if not EMPLOYEE_FILE.is_file():
    st.error(f"Employee list not found: {EMPLOYEE_FILE}")
    st.stop()
if not JD_DIR.is_dir():
    st.error(f"JD/JR folder not found: {JD_DIR}")
    st.stop()

try:
    employee_rows = load_employee_roster(EMPLOYEE_FILE)
except Exception as exc:
    st.error(f"Unable to read the employee list ({type(exc).__name__}).")
    st.caption("The workbook should have its column headings on row 2.")
    st.stop()

candidates, unsupported_files, scan_errors = scan_cv_folder(CV_ROOT, employee_rows)
jd_files = sorted(path for path in JD_DIR.rglob("*") if path.is_file() and path.suffix.lower() in {".rtf", ".docx"})
for candidate in candidates:
    candidate["jd_file"] = find_jd_file(candidate["position"], jd_files)

current_hires = [row for row in candidates if row["employee_state"] == "Hired · current"]
former_hires = [row for row in candidates if row["employee_state"] == "Hired · resigned"]
positions = sorted(
    {row["position"] for row in candidates}
    | {path.name for path in CV_ROOT.iterdir() if path.is_dir()},
    key=str.casefold,
)

count_cols = st.columns(4)
count_cols[0].metric("Supported CVs", len(candidates))
count_cols[1].metric("Position folders", len(positions))
count_cols[2].metric("Current employee matches", len(current_hires))
count_cols[3].metric("Unsupported files", len(unsupported_files))

position_tab, hired_tab, jd_tab, scan_tab = st.tabs(
    ["By position", "Employee matches", "JD/JR files", "Scan details"]
)

with position_tab:
    if not positions:
        st.info("No PDF or DOCX CV files were found.")
    else:
        selected_position = st.selectbox("Position folder", positions)
        rows = [row for row in candidates if row["position"] == selected_position]
        if rows:
            st.dataframe(candidate_table(rows), use_container_width=True, hide_index=True)
        else:
            st.info("No supported PDF or DOCX CVs were found in this position folder.")
        jd_match = find_jd_file(selected_position, jd_files)
        if jd_match:
            st.download_button(
                f"Download matching JD/JR: {jd_match.name}",
                data=jd_match.read_bytes(),
                file_name=jd_match.name,
                key=f"jd-{selected_position}",
            )
        else:
            st.info("No exact JD/JR filename match for this folder. The master JD/JR documents are available in the JD/JR files tab.")
        for index, row in enumerate(rows):
            with st.expander(f"{row['name']} — {row['employee_state']}"):
                st.write("Position folder:", row["position"])
                st.write("Email:", row["email"])
                st.write("Phone:", row["phone"])
                st.write("Skills:", row["skills"])
                st.write("CV filename:", row["cv_path"].name)
                st.caption(str(row["cv_path"]))
                st.download_button(
                    "Download CV",
                    data=row["cv_path"].read_bytes(),
                    file_name=row["cv_path"].name,
                    key=f"cv-{selected_position}-{index}",
                )
                if row["employee"]:
                    st.write("Employee designation:", row["employee"]["designation"])
                    st.write("Employee department:", row["employee"]["department"])
                elif row["employee_state"].startswith("Possible match"):
                    st.warning("Several employee records have this name. Confirm the match manually.")

with hired_tab:
    st.caption("Exact name matches against the employee list. Confirm before treating a match as final.")
    hired_rows = current_hires + former_hires
    if hired_rows:
        st.dataframe(pd.DataFrame([
            {
                "Candidate": row["name"],
                "CV position folder": row["position"],
                "Employee status": row["employee_state"],
                "Employee designation": row["employee"]["designation"],
                "Employee department": row["employee"]["department"],
                "CV filename": row["cv_path"].name,
            }
            for row in hired_rows
        ]), use_container_width=True, hide_index=True)
    else:
        st.info("No exact candidate-name matches were found in the employee list.")

with jd_tab:
    st.caption("Individual JD/JR files are linked to CV folders when their role names match exactly.")
    for position in positions:
        match = find_jd_file(position, jd_files)
        st.write(f"**{position}:** {match.name if match else 'No exact file match'}")
        if match:
            st.download_button(
                f"Download {match.name}",
                data=match.read_bytes(),
                file_name=match.name,
                key=f"jd-list-{position}",
            )
    st.subheader("Master JD/JR documents")
    for path in JD_MASTER_FILES:
        if path.is_file():
            st.download_button(
                f"Download {path.name}",
                data=path.read_bytes(),
                file_name=path.name,
                key=f"master-{path.name}",
            )

with scan_tab:
    st.write(f"CV folder: `{CV_ROOT}`")
    st.write(f"Employee source: `{EMPLOYEE_FILE}`")
    st.write(f"JD/JR folder: `{JD_DIR}`")
    st.caption("PDF, DOCX, and RTF CVs are parsed. Images, ZIP files, and other formats are listed as unsupported.")
    if unsupported_files:
        st.subheader("Unsupported files")
        st.dataframe(pd.DataFrame([
            {"File": path.name, "Folder": str(path.parent.relative_to(CV_ROOT))}
            for path in unsupported_files
        ]), use_container_width=True, hide_index=True)
    if scan_errors:
        st.subheader("Files that could not be parsed")
        st.dataframe(pd.DataFrame([
            {"File": path.name, "Error": error}
            for path, error in scan_errors
        ]), use_container_width=True, hide_index=True)
