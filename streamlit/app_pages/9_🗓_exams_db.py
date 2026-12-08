"""Πρόγραμμα εξετάσεων από τη βάση — the exam schedule from Postgres.

The database counterpart of page 3, the way page 8 was for the weekly
timetable: the same six views (``utils.exams_views``), fed by
``exams.data.load_period`` instead of a workbook, plus a conflict check. Only
viewing so far (steps 1–2 of ``plans/exams-database.md``); editing comes next,
for ``coordinator_emails``.

Public, as page 3 is: an exam schedule carries no personal data. When it is
trusted it takes page 3's filename, and with it ``/exams-schedule``.
"""

import sys
from pathlib import Path

import streamlit as st

st.set_page_config(
    layout="wide",
    page_title="Πρόγραμμα Εξετάσεων (βάση)",
    page_icon="🗓",
)

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from exams import data as xdb  # noqa: E402
from shared import database as db  # noqa: E402
from shared.branding import apply_branding  # noqa: E402
from utils.exams_data import default_period_index, shape_exams  # noqa: E402
from utils.exams_views import render_exam_views  # noqa: E402

apply_branding()
db.bootstrap()

if not db.is_available():
    st.title("🗓 Πρόγραμμα εξετάσεων")
    st.error(
        "Η σελίδα λειτουργεί μόνο με σύνδεση στη βάση δεδομένων, "
        "η οποία είναι προσβάσιμη μόνο μέσα από το Railway. "
        "Το πρόγραμμα από τα αρχεία Excel βρίσκεται στη σελίδα «Πρόγραμμα Εξετάσεων»."
    )
    st.stop()

periods = xdb.stored_periods()
if not periods:
    st.title("🗓 Πρόγραμμα εξετάσεων")
    st.warning("Δεν υπάρχουν αποθηκευμένες εξεταστικές.")
    st.stop()


def period_option(index: int) -> str:
    period = periods[index]
    suffix = " — σε προετοιμασία" if period["status"] == xdb.OPEN else ""
    return period["label"] + suffix


index = st.radio(
    "Επιλέξτε εξεταστική περίοδο:",
    options=range(len(periods)),
    index=default_period_index(periods),
    format_func=period_option,
    key="exams_db_period",
)
period = periods[index]

st.title(f"🗓 Πρόγραμμα εξετάσεων - {period['name']} {period['academic_year']}")
if period["status"] == xdb.OPEN:
    st.info(
        "Η εξεταστική αυτή είναι **σε προετοιμασία**: ό,τι φαίνεται εδώ μπορεί ακόμη να αλλάξει."
    )

programme = st.segmented_control(
    "Πρόγραμμα σπουδών",
    options=list(xdb.PROGRAMMES),
    default=xdb.DIPAE,
    required=True,
    key="exams_db_programme",
)

extra_column = xdb.STUDENTS_COLUMN[programme]
raw = xdb.load_period(period["id"], programme)
df = shape_exams(raw, extra_column)

render_exam_views(
    df,
    extra_column,
    period_selection=period["name"],
    academic_year=period["academic_year"],
    program_selection=programme,
)

st.subheader("Έλεγχος συγκρούσεων")
found = xdb.conflicts(raw, xdb.load_course_types())
if found.empty:
    st.success("Δεν βρέθηκαν συγκρούσεις.")
else:
    st.caption(
        "Προειδοποιήσεις, όχι απαγορεύσεις. Οι «Διαδοχικές μέρες» είναι αποδεκτές "
        "όταν δεν γίνεται αλλιώς."
    )
    st.dataframe(found, hide_index=True)
