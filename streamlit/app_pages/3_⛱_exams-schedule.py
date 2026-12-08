from pathlib import Path

from utils.exams_data import default_period_index, discover_exam_periods, load_data
from utils.exams_views import render_exam_views

import streamlit as st

st.set_page_config(
    layout="wide",
    page_title="Πρόγραμμα Εξετάσεων",
    page_icon="🗓️",
)

from shared.branding import apply_branding  # noqa: E402

apply_branding()

EXAMS_DIR = Path(__file__).parent.parent.parent / "files" / "exams"

exam_periods = discover_exam_periods(EXAMS_DIR)
if not exam_periods:
    st.error(
        "❌ Δεν βρέθηκαν αρχεία εξεταστικής (exams-yyyy-mm.xlsm) στον φάκελο files/exams."
    )
    st.stop()

period_labels = [p["label"] for p in exam_periods]
selected_label: str = st.radio(
    "Επιλέξτε εξεταστική περίοδο:",
    options=period_labels,
    index=default_period_index(exam_periods),
    key="exams_period_file",
)
selected_period = exam_periods[period_labels.index(selected_label)]

period_selection = selected_period["name"]
exam_period = f"{selected_period['name']} {selected_period['academic_year']}"

st.title(f"🗓️ Πρόγραμμα Εξετάσεων - {exam_period}")

program_selection: str = st.radio(
    "Επιλογή προγράμματος σπουδών:",
    options=["ΔΙΠΑΕ", "ΤΕΙ"],
    index=0,
    key="program_selection",
)

st.markdown(f"Έχετε επιλέξει το πρόγραμμα σπουδών: **{program_selection}**")

INPUT_SHEET = program_selection
INPUT_EXCEL = selected_period["path"]


extra_column = "students_total" if program_selection == "ΔΙΠΑΕ" else "φοιτΤΕΙ"
df = load_data(INPUT_EXCEL, INPUT_SHEET, extra_column=extra_column)

render_exam_views(
    df,
    extra_column,
    period_selection=period_selection,
    academic_year=selected_period["academic_year"],
    program_selection=program_selection,
)
