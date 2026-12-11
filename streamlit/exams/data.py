"""Πρόγραμμα εξετάσεων — schema, periods, entries and conflicts.

A *period* is one exam session, named by the year and month of its file:
``(2027, 1)`` is the January 2027 session that ``exams-2027-01.xlsm`` held.
The labels page 3 prints («Χειμερινό 2026-2027 (Ιανουαρίου 2027)») are derived
from those two numbers by ``utils.exams_data``, as they always were.

Tables (all ``exams_*``):

- ``exams_periods`` — the sessions, open (being prepared) or locked.
- ``exams_entries`` — one row per course per programme (ΔΙΠΑΕ or ΤΕΙ), what a
  workbook row was. ``exam_date IS NULL`` is a course with no exam this
  session. A ΤΕΙ entry may *follow* a ΔΙΠΑΕ one (``follows_id``): it then
  has no date, hour or instructors of its own and takes the followed entry's —
  the ``VLOOKUP`` the ΤΕΙ sheet used.
- ``exams_entry_instructors`` / ``exams_invigilators`` — people, from
  ``timetable_staff``: one list of people for the whole app.
- ``exams_changes`` — who did what in an open period.

Course names are kept as written, not read from the περιγράμματα: the exam
schedule prints the name the students registered under, old ones included,
and ΤΕΙ courses have no περίγραμμα at all.
"""

from __future__ import annotations

import json
from datetime import time
from itertools import combinations
from pathlib import Path

import pandas as pd
from shared import database as db
from sqlalchemy import text
from timetable.data import STAFF_TABLE
from utils.exams_data import GREEK_MONTHS_GENITIVE, _academic_year, _period_name

PERIODS_TABLE = "exams_periods"
ENTRIES_TABLE = "exams_entries"
ENTRY_INSTRUCTORS_TABLE = "exams_entry_instructors"
INVIGILATORS_TABLE = "exams_invigilators"
CHANGES_TABLE = "exams_changes"

DIPAE = "ΔΙΠΑΕ"
TEI = "ΤΕΙ"
PROGRAMMES = (DIPAE, TEI)
# The column page 3 shows as the student count, per programme.
STUDENTS_COLUMN = {DIPAE: "students_total", TEI: "φοιτΤΕΙ"}

OPEN = "ΑΝΟΙΧΤΗ"
LOCKED = "ΚΛΕΙΔΩΜΕΝΗ"

# Every workbook since 2026-01 uses these four slots and nothing else.
START_HOURS = (9, 12, 15, 18)

ADD, MODIFY, DELETE, OPENED, LOCKED_ACTION = (
    "ΠΡΟΣΘΗΚΗ", "ΑΛΛΑΓΗ", "ΔΙΑΓΡΑΦΗ", "ΑΝΟΙΓΜΑ", "ΚΛΕΙΔΩΜΑ",
)
ACTIONS = (ADD, MODIFY, DELETE, OPENED, LOCKED_ACTION)

# Must run after the timetable schema: the link tables reference its staff.
SCHEMA_SQL = f"""
CREATE TABLE IF NOT EXISTS {PERIODS_TABLE} (
    id         SERIAL PRIMARY KEY,
    year       INTEGER NOT NULL,
    month      INTEGER NOT NULL CHECK (month BETWEEN 1 AND 12),
    status     TEXT    NOT NULL CHECK (status IN ('{OPEN}', '{LOCKED}')),
    created_by TEXT,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
    locked_by  TEXT,
    locked_at  TIMESTAMPTZ,
    UNIQUE (year, month)
);

CREATE TABLE IF NOT EXISTS {ENTRIES_TABLE} (
    id          BIGSERIAL PRIMARY KEY,
    period_id   INTEGER NOT NULL REFERENCES {PERIODS_TABLE}(id) ON DELETE CASCADE,
    programme   TEXT    NOT NULL CHECK (programme IN {PROGRAMMES}),
    course_code TEXT    NOT NULL,
    course_name TEXT    NOT NULL,
    semester    INTEGER NOT NULL CHECK (semester BETWEEN 1 AND 10),
    exam_date   DATE,
    start_hour  INTEGER CHECK (start_hour IN {START_HOURS}),
    room        TEXT,
    notes       TEXT,
    students    INTEGER,
    follows_id  BIGINT REFERENCES {ENTRIES_TABLE}(id) ON DELETE SET NULL,
    sort_order  INTEGER,
    updated_by  TEXT,
    updated_at  TIMESTAMPTZ NOT NULL DEFAULT now(),
    UNIQUE (period_id, programme, course_code),
    -- dated entirely or not at all
    CHECK ((exam_date IS NULL) = (start_hour IS NULL)),
    -- a follower has nothing of its own to show
    CHECK (follows_id IS NULL OR exam_date IS NULL)
);

CREATE TABLE IF NOT EXISTS {ENTRY_INSTRUCTORS_TABLE} (
    entry_id BIGINT  NOT NULL REFERENCES {ENTRIES_TABLE}(id) ON DELETE CASCADE,
    staff_id INTEGER NOT NULL REFERENCES {STAFF_TABLE}(id),
    position INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (entry_id, staff_id)
);

CREATE TABLE IF NOT EXISTS {INVIGILATORS_TABLE} (
    entry_id BIGINT  NOT NULL REFERENCES {ENTRIES_TABLE}(id) ON DELETE CASCADE,
    staff_id INTEGER NOT NULL REFERENCES {STAFF_TABLE}(id),
    position INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (entry_id, staff_id)
);

CREATE TABLE IF NOT EXISTS {CHANGES_TABLE} (
    id         BIGSERIAL PRIMARY KEY,
    period_id  INTEGER NOT NULL REFERENCES {PERIODS_TABLE}(id) ON DELETE CASCADE,
    entry_id   BIGINT,
    action     TEXT    NOT NULL CHECK (action IN {ACTIONS}),
    detail     TEXT,
    author     TEXT,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

-- Which revision of its workbook (exams.seed.WORKBOOKS) a period was loaded
-- from; periods stored before the column existed were revision 1.
ALTER TABLE {PERIODS_TABLE} ADD COLUMN IF NOT EXISTS seed_revision INTEGER NOT NULL DEFAULT 1;
"""


# --------------------------------------------------------------------------
# Periods
# --------------------------------------------------------------------------

def period_label(year: int, month: int) -> str:
    """«Χειμερινό 2026-2027 (Ιανουαρίου 2027)» — what page 3 prints."""
    return (
        f"{_period_name(month)} {_academic_year(year, month)} "
        f"({GREEK_MONTHS_GENITIVE[month]} {year})"
    )


_PERIODS_SQL = f"""
SELECT p.id, p.year, p.month, p.status,
       min(e.exam_date) AS start_date, max(e.exam_date) AS end_date
FROM {PERIODS_TABLE} p
LEFT JOIN {ENTRIES_TABLE} e ON e.period_id = p.id
GROUP BY p.id
ORDER BY p.year, p.month
"""


def stored_periods() -> list[dict]:
    """Every period, oldest first, shaped like ``discover_exam_periods``'s items.

    Same keys (``name``, ``academic_year``, ``label``, ``start_date``,
    ``end_date``…) so ``default_period_index`` picks the period the same way,
    plus ``id`` and ``status`` in place of ``path``.
    """
    engine = db.get_engine()
    if engine is None:
        return []
    with engine.connect() as conn:
        rows = conn.execute(text(_PERIODS_SQL)).mappings().all()
    return [
        {
            "id": row["id"],
            "year": row["year"],
            "month": row["month"],
            "status": row["status"],
            "name": _period_name(row["month"]),
            "academic_year": _academic_year(row["year"], row["month"]),
            "label": period_label(row["year"], row["month"]),
            "start_date": row["start_date"],
            "end_date": row["end_date"],
        }
        for row in rows
    ]


# --------------------------------------------------------------------------
# Entries
# --------------------------------------------------------------------------

def _people_sql(table: str, entry: str) -> str:
    return (
        f"(SELECT string_agg(s.short_name, ', ' ORDER BY l.position) "
        f"FROM {table} l JOIN {STAFF_TABLE} s ON s.id = l.staff_id "
        f"WHERE l.entry_id = {entry})"
    )


_LOAD_PERIOD_SQL = f"""
SELECT e.id,
       e.course_code AS course_id,
       e.course_name,
       e.semester,
       {_people_sql(ENTRY_INSTRUCTORS_TABLE, "COALESCE(e.follows_id, e.id)")} AS instructor,
       CASE WHEN e.follows_id IS NULL THEN e.exam_date ELSE f.exam_date END AS exam_date,
       CASE WHEN e.follows_id IS NULL THEN e.start_hour ELSE f.start_hour END AS start_hour,
       e.room,
       e.notes,
       {_people_sql(INVIGILATORS_TABLE, "e.id")} AS epitirites,
       e.students,
       e.follows_id,
       f.course_code AS follows_code
FROM {ENTRIES_TABLE} e
LEFT JOIN {ENTRIES_TABLE} f ON f.id = e.follows_id
WHERE e.period_id = :period_id AND e.programme = :programme
ORDER BY e.sort_order, e.id
"""


def load_period(period_id: int, programme: str) -> pd.DataFrame:
    """One programme of one period, under the workbook's column names.

    ``utils.exams_data.shape_exams`` and every view of page 3 take it as it
    is: ``start_time`` is a ``datetime.time`` as pandas reads it from the
    workbook, and the student count sits in the programme's own column
    (``students_total`` / ``φοιτΤΕΙ``). A ΤΕΙ entry that follows a ΔΙΠΑΕ one
    shows that entry's date, hour and instructors.
    """
    engine = db.get_engine()
    if engine is None:
        return pd.DataFrame()
    with engine.connect() as conn:
        frame = pd.read_sql(
            text(_LOAD_PERIOD_SQL), conn, params={"period_id": period_id, "programme": programme}
        )
    return shape_period(frame, programme)


def shape_period(frame: pd.DataFrame, programme: str) -> pd.DataFrame:
    """Pure: the raw query result → the workbook's columns."""
    frame = frame.copy()
    frame["exam_date"] = pd.to_datetime(frame["exam_date"])
    frame["start_time"] = [
        time(int(hour), 0) if pd.notna(hour) else None for hour in frame["start_hour"]
    ]
    frame[STUDENTS_COLUMN[programme]] = frame["students"].astype("Int64")
    return frame.drop(columns=["start_hour", "students"])


# --------------------------------------------------------------------------
# Conflicts
# --------------------------------------------------------------------------

ELECTIVE_TYPES = frozenset({"ΔΥ", "ΓΥ", "ΣΥ", "ΥΥ", "ΔΕ", "ΓΕ", "ΣΕ", "ΥΕ"})
COURSE_TYPES_JSON = Path(__file__).resolve().parents[2] / "files" / "exams" / "input" / "all_courses.json"


def load_course_types(path: Path = COURSE_TYPES_JSON) -> dict[str, list[str]]:
    """code → its types («ΚΥ», «ΔΥ», «ΓΕ»…), as the schedulers used them.

    The περιγράμματα say only «Κατεύθυνσης», not which κατεύθυνση, so the
    types come from the file the 2026-09 schedule was built from. A code it
    lacks (the 2025 programme's new courses) counts as compulsory, which is the
    safe side: it conflicts with everything in its εξάμηνο.
    """
    if not path.exists():
        return {}
    with path.open(encoding="utf-8") as handle:
        return {c["code"]: c["types"] for c in json.load(handle)}


def directions(types: list[str] | None) -> frozenset[str]:
    """The κατευθύνσεις an elective belongs to; empty for a compulsory course."""
    return frozenset(t[0] for t in (types or []) if t in ELECTIVE_TYPES)


def _names(value) -> set[str]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return set()
    return {name.strip() for name in str(value).split(",") if name.strip()}


PLACEHOLDERS = frozenset({"ΔΕΠ", "Επιτροπή"})


def conflicts(
    frame: pd.DataFrame, course_types: dict[str, list[str]], placeholders=PLACEHOLDERS
) -> pd.DataFrame:
    """Every problem in one programme's schedule, as a table. Pure.

    Takes what ``load_period`` returns (only the dated rows are looked at):

    - «Ίδιος διδάσκων» — one person examining two courses at the same hour;
    - «Ίδιος επιτηρητής» — one person invigilating, or examining, two at once;
    - «Ίδια μέρα» — two exams of one εξάμηνο on the same day, unless both are
      electives of disjoint κατευθύνσεις;
    - «Διαδοχικές μέρες» — the same, on consecutive days: allowed, but worth
      seeing (Ιανουάριος 2026 had 14 such pairs);
    - «Σαββατοκύριακο» — an exam on a Saturday or Sunday.

    Warnings, not constraints: a period being prepared may be inconsistent.
    """
    dated = frame[frame["exam_date"].notna()]
    rows = []

    def add(kind, a, b, detail):
        rows.append(
            {
                "Είδος": kind,
                "Μάθημα Α": a["course_id"],
                "Μάθημα Β": b["course_id"] if b is not None else "",
                "Ημερομηνία": pd.Timestamp(a["exam_date"]).date(),
                "Λεπτομέρεια": detail,
            }
        )

    records = dated.to_dict("records")
    for a in records:
        if pd.Timestamp(a["exam_date"]).weekday() >= 5:
            add("Σαββατοκύριακο", a, None, "")
    for a, b in combinations(records, 2):
        day_a, day_b = pd.Timestamp(a["exam_date"]).date(), pd.Timestamp(b["exam_date"]).date()
        same_slot = day_a == day_b and a["start_time"] == b["start_time"]
        if same_slot:
            shared = (_names(a["instructor"]) & _names(b["instructor"])) - placeholders
            if shared:
                add("Ίδιος διδάσκων", a, b, ", ".join(sorted(shared)))
            people_a = _names(a["instructor"]) | _names(a["epitirites"])
            people_b = _names(b["instructor"]) | _names(b["epitirites"])
            guards = ((_names(a["epitirites"]) & people_b) | (_names(b["epitirites"]) & people_a))
            guards -= placeholders
            if guards:
                add("Ίδιος επιτηρητής", a, b, ", ".join(sorted(guards)))
        if a["semester"] != b["semester"]:
            continue
        dirs_a = directions(course_types.get(a["course_id"]))
        dirs_b = directions(course_types.get(b["course_id"]))
        common = not dirs_a or not dirs_b or bool(dirs_a & dirs_b)
        if not common:
            continue
        gap = abs((day_a - day_b).days)
        if gap == 0:
            add("Ίδια μέρα", a, b, f"εξάμηνο {a['semester']}")
        elif gap == 1:
            add("Διαδοχικές μέρες", a, b, f"εξάμηνο {a['semester']}")
    return pd.DataFrame(
        rows, columns=["Είδος", "Μάθημα Α", "Μάθημα Β", "Ημερομηνία", "Λεπτομέρεια"]
    )
