import streamlit as st

from candidate_database import get_sheet

st.set_page_config(page_title="HR CV Review", layout="wide")
st.title("Marathon Myanmar — HR CV Review")

try:
    sheet = get_sheet()
    records = sheet.get_all_records()
except Exception:
    st.error("The CV database is not configured.")
    st.caption("Add the Google service account and sheet name to Streamlit secrets, then restart the app.")
    st.stop()

if not records:
    st.info("No candidates in the CV database yet.")
else:
    for index, record in enumerate(records, start=2):
        with st.expander(f"{record.get('name', 'Unknown')} — {record.get('status', 'NEW')}", expanded=False):
            st.write("Email:", record.get("email", ""))
            st.write("Phone:", record.get("phone", ""))
            st.write("Education:", record.get("education", ""))
            st.write("Experience:", record.get("experience", ""))
            st.write("Skills:", record.get("skills", ""))

            status_options = ["NEW", "SHORTLISTED", "INTERVIEW", "REJECTED"]
            saved_status = record.get("status", "NEW")
            status = st.selectbox(
                "Decision",
                status_options,
                index=status_options.index(saved_status) if saved_status in status_options else 0,
                key=f"status-{index}",
            )
            note = st.text_area("HR review note", value=record.get("review_note", ""), key=f"note-{index}")

            if st.button("Save decision", key=f"save-{index}"):
                sheet.update_cell(index, 8, status)
                sheet.update_cell(index, 12, note)
                st.success("HR decision saved.")
