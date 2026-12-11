"""The exam schedule in Postgres: workbook reading and conflicts without a
database, then the seed, ``load_period`` and page 9 against a throwaway
Postgres (``pixeltable_pgserver``, skipped where it is not installed — see
``test_db_rename.py``)."""

from __future__ import annotations

import os
import re
import sys
from datetime import date, time
from pathlib import Path

import pandas as pd
import pytest
from sqlalchemy import text as sa_text

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "streamlit"))

from exams import data as xdb  # noqa: E402
from exams import seed  # noqa: E402
from shared import database as db  # noqa: E402
from shared.settings import get_secret  # noqa: E402
from utils.exams_data import load_data, shape_exams  # noqa: E402

WORKBOOK = seed.WORKBOOKS[(2027, 1)][0]


# --------------------------------------------------------------------------
# No database
# --------------------------------------------------------------------------

@pytest.fixture(scope="module")
def sheets():
    return seed.read_workbook(WORKBOOK)


def test_workbook_counts(sheets):
    dipae, tei = sheets[xdb.DIPAE], sheets[xdb.TEI]
    assert len(dipae) == 96 and sum(r["exam_date"] is not None for r in dipae) == 79
    assert len(tei) == 44
    assert len({r["course_code"] for r in dipae}) == len(dipae)
    assert len({r["course_code"] for r in tei}) == len(tei)


def test_tei_rows_follow_dipae_by_name(sheets):
    """A ΤΕΙ row of three VLOOKUPs follows a ΔΙΠΑΕ course; any typed value makes it its own."""
    names = {r["course_name"] for r in sheets[xdb.DIPAE]}
    tei = {r["course_code"]: r for r in sheets[xdb.TEI]}
    followers = [r for r in tei.values() if r["follows"]]
    assert all(r["follows"] in names for r in followers)
    assert all(r["exam_date"] is None and not r["instructors"] for r in followers)
    # 202Ε types its instructor; 303 and ΥΠ704 lost their ΔΙΠΑΕ course in 2027-01
    for code in ("202Ε", "303", "ΥΠ704", "305"):
        assert not tei[code]["follows"] and tei[code]["exam_date"] is not None
    assert tei["303"]["instructors"] == ["Μιχαηλίδης"]


def test_names_are_split_and_aliased():
    assert seed.split_names("Παπαϊωάννου, Βοζίκης") == ["Παπαϊωάννου", "Βοζίκης"]
    assert seed.split_names("Σαφούρη") == ["Σαφούρη Γ."]
    assert seed.split_names(float("nan")) == []


def test_only_the_four_slots():
    assert seed._hour(time(12, 0)) == 12
    with pytest.raises(ValueError):
        seed._hour(time(10, 0))


def _frame(rows):
    columns = ["course_id", "semester", "instructor", "exam_date", "start_time", "epitirites"]
    frame = pd.DataFrame(rows, columns=columns)
    frame["exam_date"] = pd.to_datetime(frame["exam_date"])
    return frame


TYPES = {"Κ1": ["ΚΥ"], "Γ1": ["ΓΥ"], "Υ1": ["ΥΥ"], "ΓΥ1": ["ΓΕ", "ΥΥ"]}


def test_conflicts():
    frame = _frame(
        [
            ("Κ1", 9, "Α", "2027-01-18", time(9), None),
            ("Γ1", 9, "Α", "2027-01-18", time(9), "Β"),      # same instructor, same slot, same day
            ("Υ1", 9, "Β", "2027-01-20", time(9), None),
            ("ΓΥ1", 9, "Γ", "2027-01-21", time(12), None),   # Υ after Υ1 the day before
            ("Χ", 3, "Επιτροπή", "2027-01-23", time(9), None),  # Saturday
            ("Ψ", 3, "Επιτροπή", "2027-01-25", time(9), None),
        ]
    )
    found = xdb.conflicts(frame, TYPES)
    kinds = sorted(zip(found["Είδος"], found["Μάθημα Α"], found["Μάθημα Β"]))
    assert ("Ίδιος διδάσκων", "Κ1", "Γ1") in kinds
    assert ("Ίδια μέρα", "Κ1", "Γ1") in kinds
    assert ("Διαδοχικές μέρες", "Υ1", "ΓΥ1") in kinds
    assert ("Σαββατοκύριακο", "Χ", "") in kinds
    # Επιτροπή is a placeholder, and Χ–Ψ are two days apart
    assert not any(k == "Ίδιος διδάσκων" and a == "Χ" for k, a, _ in kinds)


def test_disjoint_electives_may_share_a_day():
    frame = _frame(
        [
            ("Γ1", 9, "Α", "2027-01-18", time(9), None),
            ("Υ1", 9, "Β", "2027-01-18", time(9), None),
        ]
    )
    assert xdb.conflicts(frame, TYPES).empty


def test_page_3_reads_the_file_as_before():
    """The views moved to utils.exams_views; page 3's own frame is unchanged."""
    df = load_data(WORKBOOK, xdb.DIPAE, extra_column="students_total")
    assert len(df) == 79
    assert set(df["start_time"]) <= {"09:00:00", "12:00:00", "15:00:00", "18:00:00"}


# --------------------------------------------------------------------------
# Against a throwaway Postgres
# --------------------------------------------------------------------------

pgserver = pytest.importorskip("pixeltable_pgserver")


@pytest.fixture(scope="module")
def server(tmp_path_factory):
    instance = pgserver.get_server(tmp_path_factory.mktemp("pgdata"))
    yield instance
    instance.cleanup()


@pytest.fixture(scope="module")
def database(server, tmp_path_factory):
    """One seeded database for the module: the seed takes a while."""
    name = "exams_" + re.sub(r"\W", "_", tmp_path_factory.mktemp("x").name).lower()[:40]
    server.psql(f"CREATE DATABASE {name}")
    url = server.get_uri(database=name)
    previous = os.environ.get("DATABASE_URL")
    os.environ["DATABASE_URL"] = url
    if get_secret("DATABASE_URL") != url:
        pytest.skip("DATABASE_URL is set in secrets.toml and shadows the test one")
    db.get_engine.clear()
    db.bootstrap.clear()
    status = db.bootstrap()
    assert "Σφάλμα" not in status, status
    yield status
    engine = db.get_engine()
    if engine is not None:
        engine.dispose()
    db.get_engine.clear()
    db.bootstrap.clear()
    if previous is None:
        del os.environ["DATABASE_URL"]
    else:
        os.environ["DATABASE_URL"] = previous


def test_seed_loads_january_2027_open(database):
    assert "01/2027" in database
    periods = xdb.stored_periods()
    assert [(p["year"], p["month"], p["status"]) for p in periods] == [(2027, 1, xdb.OPEN)]
    period = periods[0]
    assert period["start_date"] == date(2027, 1, 18)
    assert period["end_date"] == date(2027, 2, 10)
    assert period["label"] == "Χειμερινό 2026-2027 (Ιανουαρίου 2027)"


def test_seed_runs_once(database):
    assert "ήδη" in seed.seed_exams(db.get_engine())


def test_missing_names_are_added_to_the_staff(database):
    """The 2027-01 names the staff CSV lacks; «Επιτροπή» as a placeholder."""
    with db.get_engine().connect() as conn:
        rows = dict(
            conn.execute(
                sa_text("SELECT short_name, placeholder FROM timetable_staff WHERE category = 'ΑΛΛΟ'")
            ).all()
        )
    assert rows["Επιτροπή"] is True
    assert {"Σταυρίδης", "Μελίδης", "Καραγιάννης", "Ζαχαράκη"} <= rows.keys()


@pytest.mark.parametrize("programme", xdb.PROGRAMMES)
def test_database_reads_back_what_the_file_says(database, programme):
    """What page 9 shows equals what page 3 shows from the same workbook."""
    extra = xdb.STUDENTS_COLUMN[programme]
    from_file = load_data(WORKBOOK, programme, extra_column=extra)
    period_id = xdb.stored_periods()[0]["id"]
    from_db = shape_exams(xdb.load_period(period_id, programme), extra)

    columns = ["course_id", "course_name", "semester", "instructor", "exam_date", "start_time", "day_of_week"]
    file_rows = from_file[columns].assign(
        instructor=from_file["instructor"].replace({"Σαφούρη": "Σαφούρη Γ."})
    )
    key = ["course_id"]
    left = file_rows.sort_values(key).reset_index(drop=True)
    right = from_db[columns].sort_values(key).reset_index(drop=True)
    left["course_name"] = left["course_name"].str.strip()
    pd.testing.assert_frame_equal(left, right, check_dtype=False, check_column_type=False)
    assert from_db[extra].notna().sum() == from_file[extra].notna().sum()


def test_followers_take_the_dipae_values(database):
    period_id = xdb.stored_periods()[0]["id"]
    tei = xdb.load_period(period_id, xdb.TEI).set_index("course_id")
    dipae = xdb.load_period(period_id, xdb.DIPAE).set_index("course_id")
    # 101 Μαθηματικά Ι follows ΓΕΝ001 Απειροστικός Λογισμός Ι
    assert tei.loc["101", "follows_code"] == "ΓΕΝ001"
    for column in ("exam_date", "start_time", "instructor"):
        assert tei.loc["101", column] == dipae.loc["ΓΕΝ001", column]


def test_no_conflicts_beyond_the_accepted_ones(database):
    """2027-01 rev. 2 (CP-SAT): 9 consecutive-day pairs, and one same-day pair the
    restraints ask for — Αποστολάκη's two exams, both 9th-semester Γ electives."""
    period_id = xdb.stored_periods()[0]["id"]
    found = xdb.conflicts(xdb.load_period(period_id, xdb.DIPAE), xdb.load_course_types())
    assert found["Είδος"].value_counts().to_dict() == {"Διαδοχικές μέρες": 9, "Ίδια μέρα": 1}
    same_day = found[found["Είδος"] == "Ίδια μέρα"].iloc[0]
    assert {same_day["Μάθημα Α"], same_day["Μάθημα Β"]} == {"ΓΕΩ013", "ΓΕΩ015"}


def _set_revision(revision: int) -> None:
    with db.get_engine().begin() as conn:
        conn.execute(sa_text("UPDATE exams_periods SET seed_revision = :r"), {"r": revision})


def test_newer_revision_replaces_an_untouched_period(database):
    """How production moves from rev. 1 to rev. 2: the old copy is dropped and reloaded."""
    old = xdb.stored_periods()[0]["id"]
    _set_revision(1)
    status = seed.seed_exams(db.get_engine())
    assert "αντικατέστησε" in status, status
    period = xdb.stored_periods()[0]
    assert period["id"] != old
    with db.get_engine().connect() as conn:
        assert conn.execute(sa_text("SELECT seed_revision FROM exams_periods")).scalar_one() == 2
    assert len(xdb.load_period(period["id"], xdb.DIPAE)) == 96


def test_edited_period_is_never_replaced(database):
    period_id = xdb.stored_periods()[0]["id"]
    _set_revision(1)
    engine = db.get_engine()
    with engine.begin() as conn:
        conn.execute(
            sa_text(
                "INSERT INTO exams_changes (period_id, action, author) "
                "VALUES (:id, 'ΑΛΛΑΓΗ', 'someone@ihu.gr')"
            ),
            {"id": period_id},
        )
    try:
        assert "κρατήθηκε" in seed.seed_exams(engine)
        assert xdb.stored_periods()[0]["id"] == period_id
    finally:
        with engine.begin() as conn:
            conn.execute(sa_text("DELETE FROM exams_changes WHERE period_id = :id"), {"id": period_id})
        _set_revision(2)


def test_page_renders(database):
    from streamlit.testing.v1 import AppTest

    page = ROOT / "streamlit" / "app_pages" / "9_🗓_exams_db.py"
    app = AppTest.from_file(str(page), default_timeout=300)
    app.run()
    assert not app.exception, [str(e.value) for e in app.exception]
    assert not app.error, [e.value for e in app.error]
    assert len(app.tabs) == 6
    assert "Ιανουαρίου 2027" in app.radio[0].options[0]
