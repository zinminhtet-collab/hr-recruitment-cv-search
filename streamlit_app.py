"""Streamlit Cloud entry point for the Marathon Myanmar HR CV Dashboard.

This app runs locally by reading CV, employee, and JD/JR folders from your
Marathon Myanmar Dropbox directory. Set the MARATHON_MYANMAR_ROOT environment
variable to your local Marathon Myanmar folder path before running.

On Streamlit Community Cloud, local Dropbox files are not accessible. Use the
local dashboard (start_local_hr_app.ps1) instead to read CVs from your computer.
"""

import os
import streamlit as st

from local_hr_app import ROOT, scan_cv_folder, load_employee_roster, candidate_table
from local_hr_app import CV_ROOT, EMPLOYEE_FILE, JD_DIR, JD_MASTER_FILES
from local_hr_app import find_jd_file


st.set_page_config(page_title="Marathon Myanmar — HR CV Dashboard", layout="wide")
st.title("Marathon Myanmar — HR CV Dashboard")
st.caption(
    "Local-only view. CVs and employee records are read from this computer and are not uploaded. "
    "Employee matches use exact normalized names; HR should confirm them."
)

if ROOT is None:
    st.error(
        "Local data folder is not configured. Set the MARATHON_MYANMAR_ROOT environment "
        "variable to your Marathon Myanmar folder path, then restart the app."
    )
    st.stop()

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
jd_files = sorted(
    path for path in JD_DIR.rglob("*")
    if path.is_file() and path.suffix.lower() in {".rtf", ".docx"}
)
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
        st.info("No PDF, DOCX, or RTF CV files were found.")
    else:
        selected_position = st.selectbox("Position folder", positions)
        rows = [row for row in candidates if row["position"] == selected_position]
        if rows:
            st.dataframe(candidate_table(rows), use_container_width=True, hide_index=True)
        else:
            st.info("No supported CVs were found in this position folder.")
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
        st.dataframe(
            {
                "Candidate": row["name"],
                "CV position folder": row["position"],
                "Employee status": row["employee_state"],
                "Employee designation": row["employee"]["designation"],
                "Employee department": row["employee"]["department"],
                "CV filename": row["cv_path"].name,
            }
            for row in hired_rows
        )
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
        st.dataframe(
            {
                "File": path.name,
                "Folder": str(path.parent.relative_to(CV_ROOT)),
            }
            for path in unsupported_files
        )
    if scan_errors:
        st.subheader("Files that could not be parsed")
        st.dataframe(
            {
                "File": path.name,
                "Error": error,
            }
            for path, error in scan_errors
        )
