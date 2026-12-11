"""Load exam sessions from their workbooks into Postgres, once each.

``WORKBOOKS`` is an explicit list, not the glob page 3 uses: drafts such as
«exams-2026-09 - before edip.xlsm» sit in the same folder and must never be
seeded, and a session already in the database is re-read only when its
``WORKBOOKS`` revision is raised *and* nobody has touched it in the database
(see ``seed_exams``): once the page edits a period, the page owns it. Only Ιανουάριος 2027 is loaded (decided 2026-12-08):
the database starts with the first session prepared in it; the older ones stay
in their files, which page 3 keeps showing.

Values are read with pandas, i.e. **the cached results of the workbook's
formulas** — so a workbook must have been saved by Excel. A file written by
openpyxl carries no cached values, and the ΤΕΙ sheet's ``VLOOKUP``s would read
as empty. The formulas themselves are read with openpyxl only to tell which
ΤΕΙ rows follow a ΔΙΠΑΕ course.

Names are matched to ``timetable_staff.short_name``. A name found nowhere is
*added* there (category ΑΛΛΟ) and listed in the log line, rather than raising
as the timetable seed does: the staff list in production is edited from
page 8, and a seed that refuses to start over a name typed into a workbook
would block every later start.
"""

from __future__ import annotations

from datetime import datetime, time
from pathlib import Path

import openpyxl
import pandas as pd
from sqlalchemy import Engine, text
from timetable.data import STAFF_TABLE

from exams.data import (
    CHANGES_TABLE,
    DIPAE,
    ENTRIES_TABLE,
    ENTRY_INSTRUCTORS_TABLE,
    INVIGILATORS_TABLE,
    OPEN,
    PERIODS_TABLE,
    PLACEHOLDERS,
    START_HOURS,
    STUDENTS_COLUMN,
    TEI,
)

ROOT = Path(__file__).resolve().parents[2]
EXAMS_DIR = ROOT / "files" / "exams"

# (year, month) -> (workbook, status it is stored with, revision).
# Raise the revision to replace a stored period with a new version of its
# workbook. 2027-01 rev. 2 (2026-12-11): the CP-SAT schedule of
# files/exams/input/_schedule_2027_01.py; rev. 1 is in "drafts for january".
WORKBOOKS = {(2027, 1): (EXAMS_DIR / "exams-2027-01.xlsm", OPEN, 2)}

# Spellings the workbooks use for a person the staff list names otherwise.
NAME_ALIASES = {"Σαφούρη": "Σαφούρη Γ."}  # the drawing lab, ΔΟΜ007 (as in the timetable)

ADDED_NOTE = "Προστέθηκε από το πρόγραμμα εξετάσεων ({file})."


def _text(value) -> str | None:
    """Cell → stripped text; codes such as 101 arrive as 101.0."""
    if value is None or (isinstance(value, float) and pd.isna(value)) or value is pd.NaT:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    value = str(value).strip()
    return value or None


def split_names(value) -> list[str]:
    """«Παπαϊωάννου, Βοζίκης» → both, in order, aliases applied."""
    names = [name.strip() for name in (_text(value) or "").split(",")]
    return [NAME_ALIASES.get(name, name) for name in names if name]


def _hour(value) -> int | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        value = value.time()
    if not isinstance(value, time):
        value = datetime.strptime(str(value).strip(), "%H:%M:%S").time()
    if value.minute or value.hour not in START_HOURS:
        raise ValueError(f"Ώρα έναρξης εκτός ζωνών {START_HOURS}: {value}")
    return value.hour


def _date(value):
    stamp = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(stamp) else stamp.date()


def _students(value) -> int | None:
    number = pd.to_numeric(value, errors="coerce")
    return None if pd.isna(number) else int(number)


def _is_lookup(cell_value) -> bool:
    return isinstance(cell_value, str) and cell_value.upper().startswith("=VLOOKUP")


def read_workbook(path: Path) -> dict[str, list[dict]]:
    """Both sheets of one session, as rows ready to insert.

    A ΤΕΙ row *follows* a ΔΙΠΑΕ course when its instructor, date and hour are
    all ``VLOOKUP``s; its ``follows`` is then the ΔΙΠΑΕ ``course_name`` it
    looks up (the row's ``notes``), and its own date, hour and instructors are
    left empty. A row with any of the three typed in is an override and keeps
    the values as they read.
    """
    formulas = openpyxl.load_workbook(path, read_only=True)[TEI]
    lookup_rows = {
        row[0].row
        for row in formulas.iter_rows(min_row=2, min_col=4, max_col=6)
        if all(_is_lookup(cell.value) for cell in row)
    }

    result: dict[str, list[dict]] = {}
    for programme in (DIPAE, TEI):
        sheet = pd.read_excel(path, sheet_name=programme)
        rows = []
        for index, record in sheet.iterrows():
            code = _text(record["course_id"])
            if code is None:
                continue
            excel_row = index + 2
            follows = _text(record["notes"]) if excel_row in lookup_rows and programme == TEI else None
            exam_date = None if follows else _date(record["exam_date"])
            start_hour = None if follows else _hour(record["start_time"])
            if (exam_date is None) != (start_hour is None):
                raise ValueError(f"{path.name} {programme} {code}: ημερομηνία χωρίς ώρα ή αντίστροφα")
            rows.append(
                {
                    "course_code": code,
                    "course_name": _text(record["course_name"]),
                    "semester": int(record["semester"]),
                    "exam_date": exam_date,
                    "start_hour": start_hour,
                    "room": _text(record["room"]),
                    "notes": _text(record["notes"]),
                    "students": _students(record.get(STUDENTS_COLUMN[programme])),
                    "instructors": [] if follows else split_names(record["instructor"]),
                    "invigilators": split_names(record["epitirites"]),
                    "follows": follows,
                    "sort_order": excel_row,
                }
            )
        result[programme] = rows
    return result


def _staff_ids(conn, names: set[str], file_name: str) -> tuple[dict[str, int], list[str]]:
    """short_name → id for every name, adding the ones the staff list lacks."""
    known = {
        row[0]: row[1] for row in conn.execute(text(f"SELECT short_name, id FROM {STAFF_TABLE}"))
    }
    added = []
    for name in sorted(names - known.keys()):
        known[name] = conn.execute(
            text(
                f"INSERT INTO {STAFF_TABLE} (short_name, last_name, category, placeholder, "
                "notes, updated_by) VALUES (:name, :name, 'ΑΛΛΟ', :placeholder, :note, 'seed') "
                "RETURNING id"
            ),
            {
                "name": name,
                "placeholder": name in PLACEHOLDERS,
                "note": ADDED_NOTE.format(file=file_name),
            },
        ).scalar_one()
        added.append(name)
    return known, added


def _insert_period(
    engine: Engine, year: int, month: int, path: Path, status: str, revision: int,
    replace: int | None = None,
) -> str:
    """Store one workbook as a period; ``replace`` is a period id deleted first, in the
    same transaction, so a failed reload leaves the old period in place."""
    sheets = read_workbook(path)
    names = {
        name
        for rows in sheets.values()
        for row in rows
        for name in row["instructors"] + row["invigilators"]
    }
    with engine.begin() as conn:
        if replace is not None:
            # entries, their people and the change log go with it (ON DELETE CASCADE)
            conn.execute(text(f"DELETE FROM {PERIODS_TABLE} WHERE id = :id"), {"id": replace})
        staff, added = _staff_ids(conn, names, path.name)
        period_id = conn.execute(
            text(
                f"INSERT INTO {PERIODS_TABLE} (year, month, status, created_by, seed_revision) "
                "VALUES (:year, :month, :status, 'seed', :revision) RETURNING id"
            ),
            {"year": year, "month": month, "status": status, "revision": revision},
        ).scalar_one()

        by_name: dict[str, int] = {}
        for programme in (DIPAE, TEI):
            for row in sheets[programme]:
                follows_id = None
                if row["follows"]:
                    follows_id = by_name.get(row["follows"])
                    if follows_id is None:
                        raise ValueError(
                            f"{path.name} ΤΕΙ {row['course_code']}: δεν υπάρχει μάθημα ΔΙΠΑΕ "
                            f"«{row['follows']}» να ακολουθήσει"
                        )
                entry_id = conn.execute(
                    text(
                        f"INSERT INTO {ENTRIES_TABLE} (period_id, programme, course_code, "
                        "course_name, semester, exam_date, start_hour, room, notes, students, "
                        "follows_id, sort_order, updated_by) VALUES (:period_id, :programme, "
                        ":course_code, :course_name, :semester, :exam_date, :start_hour, :room, "
                        ":notes, :students, :follows_id, :sort_order, 'seed') RETURNING id"
                    ),
                    {
                        **{k: row[k] for k in (
                            "course_code", "course_name", "semester", "exam_date",
                            "start_hour", "room", "notes", "students", "sort_order",
                        )},
                        "period_id": period_id,
                        "programme": programme,
                        "follows_id": follows_id,
                    },
                ).scalar_one()
                if programme == DIPAE and row["course_name"]:
                    by_name[row["course_name"]] = entry_id
                for table, people in (
                    (ENTRY_INSTRUCTORS_TABLE, row["instructors"]),
                    (INVIGILATORS_TABLE, row["invigilators"]),
                ):
                    # dict.fromkeys: a name written twice is one link
                    for position, name in enumerate(dict.fromkeys(people)):
                        conn.execute(
                            text(
                                f"INSERT INTO {table} (entry_id, staff_id, position) "
                                "VALUES (:entry, :staff, :position)"
                            ),
                            {"entry": entry_id, "staff": staff[name], "position": position},
                        )
    counts = ", ".join(f"{p} {len(sheets[p])}" for p in (DIPAE, TEI))
    note = f" (νέα ονόματα στο προσωπικό: {', '.join(added)})" if added else ""
    action = f" (αναθ. {revision}, αντικατέστησε την προηγούμενη)" if replace else ""
    return f"{month:02d}/{year}{action}: {counts}{note}"


def _untouched(conn, period_id: int) -> bool:
    """Nothing in the period was written by anyone but the seed."""
    changes = conn.execute(
        text(f"SELECT count(*) FROM {CHANGES_TABLE} WHERE period_id = :id"), {"id": period_id}
    ).scalar_one()
    edited = conn.execute(
        text(
            f"SELECT count(*) FROM {ENTRIES_TABLE} WHERE period_id = :id "
            "AND updated_by IS DISTINCT FROM 'seed'"
        ),
        {"id": period_id},
    ).scalar_one()
    return changes == 0 and edited == 0


def seed_exams(engine: Engine) -> str:
    """Load every workbook in ``WORKBOOKS`` whose session is not stored yet, and
    reload one whose revision is newer than the stored copy — only while that
    copy is ΑΝΟΙΧΤΗ and untouched. Otherwise the database keeps its version
    and the log line says so."""
    with engine.connect() as conn:
        stored = {
            (row.year, row.month): row
            for row in conn.execute(
                text(f"SELECT id, year, month, status, seed_revision FROM {PERIODS_TABLE}")
            )
        }
        kept = []
        todo = []
        for (year, month), (path, status, revision) in sorted(WORKBOOKS.items()):
            if not path.exists():
                continue
            row = stored.get((year, month))
            if row is None:
                todo.append((year, month, path, status, revision, None))
            elif row.seed_revision < revision:
                if row.status == OPEN and _untouched(conn, row.id):
                    todo.append((year, month, path, status, revision, row.id))
                else:
                    kept.append(f"{month:02d}/{year} κρατήθηκε (έχει αλλαγές στη βάση)")
    loaded = [_insert_period(engine, *args) for args in todo]
    parts = loaded and ["φορτώθηκαν " + "; ".join(loaded)]
    parts = (parts or []) + kept
    if parts:
        return "Εξετάσεις: " + "; ".join(parts)
    return f"Εξετάσεις: {len(stored)} εξεταστικές ήδη στη βάση"
