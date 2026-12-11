# Πρόγραμμα εξετάσεων — από Excel σε Postgres

Status: **steps 1–2 implemented 2026-12-08** on branch `exams-database`
(schema, seed, `load_period`, `conflicts`, page 9 read-only). The package
notes, [streamlit/exams/CLAUDE.md](../streamlit/exams/CLAUDE.md), are the
reference for what exists.
The first period to live in the database is the Ιανουάριος 2027
(`files/exams/exams-2027-01.xlsm`, prepared 2026-12-08).

Same road the weekly timetable took (`plans/timetable-v2-database.md`): a
`exams_*` table group in its own package, seeded once from the workbooks, a
new page beside the old one, and the old page retired when the new one is
trusted.

## What the workbooks hold

Four periods, one `exams-YYYY-MM.xlsm` each, all with the same layout:

| file | ΔΙΠΑΕ rows (dated) | ΤΕΙ rows (dated) | with επιτηρητές |
|---|---|---|---|
| exams-2026-01.xlsm | 101 (83) | 44 (44) | 32 |
| exams-2026-06.xlsm | 101 (84) | 44 (44) | 36 |
| exams-2026-09.xlsm | 101 (84) | 44 (44) | 29 |
| exams-2027-01.xlsm | 96 (79) | 44 (44) | 0 |

Sheets that matter: `ΔΙΠΑΕ` (an Excel table, `Table1`, columns `course_id`,
`course_name`, `semester`, `instructor`, `exam_date`, `start_time`, `room`,
`epitirites`, `notes`, `students_total`) and `ΤΕΙ` (same columns, `φοιτΤΕΙ` for
the students). `Instructors` is the list behind the data validation; the
rest (`2026-01 (init)`, `slots`, `Sheet1`, the student-count side tables in
columns K–Z) is working material and is **not** imported.

Facts the schema has to respect:

- **Start times are 09:00 / 12:00 / 15:00 / 18:00 only**, in every file.
  Duration is not stored; page 3 assumes 2 hours.
- **A ΤΕΙ row is mostly a pointer to a ΔΙΠΑΕ course.** Its `instructor`,
  `exam_date`, `start_time` are `VLOOKUP`s on `notes` (= the ΔΙΠΑΕ
  `course_name`). A few rows are literals: no equivalent ΔΙΠΑΕ course (305,
  405, ΥΠ705), an override (102, 202Ε, ΔΟΜ703), or — since 2027-01 — an
  equivalent that is no longer taught (303 Υδραυλική, ΥΠ704).
- ΤΕΙ codes are numbers (101, 202Ε) or prefixed (ΔΟΜ606, ΥΠ703); they are not
  in the περιγράμματα, so ΤΕΙ names stay text.
- `instructor` is one name, except «Παπαϊωάννου, Βοζίκης» (ΓΕΝ007, 2027-01).
  Placeholders: «ΔΕΠ», «Επιτροπή».
- `epitirites` is a comma-separated list of names.
- Names are surnames as in `timetable_staff.short_name`, with these gaps
  against `files/timetables/staff.csv`: «Σαφούρη» (= Σαφούρη Γ.),
  «Επιτροπή» (placeholder), and Ευστρατίου, Νάσσου, Ζαχαράκη, Καραγιάννης,
  Μελίδης, Σταυρίδης (the last three were added to the production staff
  table from page 8; the first three are not there as far as we know).
- Rows without `exam_date` are courses with no exam this period (no
  instructor, or not offered); 17 such ΔΙΠΑΕ rows in 2027-01.

## Proposed tables (prefix `exams_`)

People come from `timetable_staff` — one list of people for the whole app,
not a second one that drifts. Missing names are added there by the seed (see
"Seed").

### `exams_periods`

```
id          SERIAL PRIMARY KEY
year        INT  NOT NULL            -- 2027
month       INT  NOT NULL            -- 1 | 6 | 9: the file name's month
status      TEXT NOT NULL CHECK IN ('ΑΝΟΙΧΤΗ','ΚΛΕΙΔΩΜΕΝΗ')
created_by, created_at, locked_by, locked_at
UNIQUE (year, month)
```

Name and academic year stay derived (`_period_name`, `_academic_year` in
`utils/exams_data.py`), so the labels page 3 prints do not change. Start and
end dates are derived from the entries, as now.

### `exams_entries` — one row per course per programme

```
id            SERIAL PRIMARY KEY
period_id     INT  NOT NULL REFERENCES exams_periods ON DELETE CASCADE
programme     TEXT NOT NULL CHECK IN ('ΔΙΠΑΕ','ΤΕΙ')
course_code   TEXT NOT NULL          -- ΔΙΠΑΕ: περιγράμματα code; ΤΕΙ: its own code
course_name   TEXT NOT NULL          -- kept as written in the workbook
semester      INT  NOT NULL
exam_date     DATE                   -- NULL = no exam this period
start_hour    INT  CHECK IN (9,12,15,18)
room          TEXT
notes         TEXT
students      INT                    -- students_total / φοιτΤΕΙ
follows_id    INT  REFERENCES exams_entries ON DELETE SET NULL
              -- ΤΕΙ only: the ΔΙΠΑΕ entry whose date, hour and instructors it takes
sort_order    INT                    -- the workbook's row order
UNIQUE (period_id, programme, course_code)
```

`follows_id` is the `VLOOKUP`: a ΤΕΙ entry that follows a ΔΙΠΑΕ one has no
date or instructors of its own, and `load_period` fills them from the entry it
follows. Overriding a ΤΕΙ row is clearing `follows_id` and typing its own
values. ΔΙΠΑΕ course names are kept as typed rather than read from the
περιγράμματα: page 3 has always printed the workbook's name, and the exam
schedule is where an old name («Οργάνωση Εργοταξίου…» for ΣΥΓ017) must still
appear for the students who sit it.

### `exams_entry_instructors` / `exams_invigilators`

```
entry_id  INT REFERENCES exams_entries ON DELETE CASCADE
staff_id  INT REFERENCES timetable_staff
position  INT                         -- keep the order the names were written in
PRIMARY KEY (entry_id, staff_id)
```

Two link tables, same shape. Invigilators are a list because the workbooks
already have 1–4 per exam.

### `exams_changes` — the log

Same as `timetable_changes`: who, when, action (`ΠΡΟΣΘΗΚΗ` / `ΑΛΛΑΓΗ` /
`ΔΙΑΓΡΑΦΗ` / `ΑΝΟΙΓΜΑ` / `ΚΛΕΙΔΩΜΑ`), entry, before/after as JSON.

## Code layout

`streamlit/exams/` — `data.py` (schema, `load_period`, edits, open/lock,
`conflicts`; imported as `xdb`), `seed.py`, `CLAUDE.md`. Wired into
`shared/database.py` like the others: `SCHEMA_SQL` in `get_engine` **after**
the timetable schema (the link tables reference `timetable_staff`),
`seed_exams` in `bootstrap` **after** `seed_timetable` (it needs the staff
rows).

`load_period(period_id, programme)` returns **the workbook's column names**
(`course_id`, `course_name`, `semester`, `instructor`, `exam_date`,
`start_time` as «09:00:00», `room`, `notes`, `epitirites`, plus
`students_total` / `φοιτΤΕΙ`), joined with «, » where there are several, so
`utils/exams_data.load_data`'s shaping and `utils/exams_export.py` work
unchanged — the trick that let page 8 reuse the timetable Word export.

## Conflicts (warnings, never blocking)

Pure `conflicts(frame)`, the checks used to build 2027-01:

- one instructor in two exams at the same day and hour (placeholders exempt);
- same εξάμηνο on the same day, unless both are electives of disjoint
  κατευθύνσεις (types from the περιγράμματα; ΚΥ/ΧΥ conflict with everything);
- same εξάμηνο on consecutive days (a softer warning: 14 such pairs in
  Ιανουάριος 2026 were accepted);
- an invigilator in two places at once, or invigilating an exam they also
  examine elsewhere at that hour;
- an exam on a weekend.

## Seed

`seed_exams` loads `files/exams/exams-YYYY-MM.xlsm` for an explicit list
`WORKBOOKS` (not the glob page 3 uses: drafts such as
«exams-2026-09 - before edip.xlsm» must never be seeded), each only while its
`(year, month)` is absent. Only 2027-01, as `ΑΝΟΙΧΤΗ` (see "Decisions").

Values are read with pandas, so the workbook **must have been saved by Excel**
(openpyxl-written files have no cached formula values; the ΤΕΙ `VLOOKUP`s
would read as empty). `follows_id` is set where the ΤΕΙ row's `D` cell is a
`VLOOKUP` formula (read with openpyxl alongside), pointing at the ΔΙΠΑΕ row whose
`course_name` equals the ΤΕΙ `notes`; literal rows get no link. Names are
matched to `timetable_staff.short_name` through an alias map («Σαφούρη» →
«Σαφούρη Γ.»); a name found nowhere is **added** to `timetable_staff`
(category ΑΛΛΟ, or `placeholder` for «Επιτροπή») and listed in the log line
— raising, as the timetable seed does, would block the seed in production for
a name typed in a workbook.

## The page

A new page 9 «Πρόγραμμα εξετάσεων» (DB), public to view like page 3, editing
for `coordinator_emails` — the same role that edits the timetable. Tabs:

1. The five views of page 3, unchanged, on `load_period` (period radio,
   ΔΙΠΑΕ / ΤΕΙ radio, table, per instructor, per semester, per invigilator,
   calendar, Word export).
2. **Προετοιμασία** (coordinators): edit an entry (date, hour, instructors,
   room, notes, students), conflicts table, add/remove a course, lock the
   period.
3. **Επιτηρήσεις** (coordinators): assign invigilators per exam, with a
   per-person count, so the load can be balanced.
4. **Νέα εξεταστική** (coordinators): open `(year, month)` as a copy of the
   same month a year earlier, dates shifted by 52 weeks (same weekday and
   hour — how 2027-01 was built by hand), invigilators cleared, and — the
   step done by hand on 2026-12-08 — instructors of the courses in the
   matching timetable term replaced by that term's instructors, listed for
   review before saving.

When the page is trusted: rename it to take `/exams-schedule` (the
`8_📅_weekly_timetable.py` move of 2026-09-18), page 3 goes to
`LEGACY_PAGES`, and the workbooks become the historical record.

Locally and on Streamlit Cloud there is no database, so the new page stops
with a message there; page 3 keeps working from the files until it is
retired.

## Order of work

1. `exams/data.py` schema + `load_period` + `conflicts`, `exams/seed.py`;
   tests against the embedded Postgres (copy the `database` fixture of
   `tests/test_db_rename.py`), including "seeded 2026-01 reads back exactly
   what page 3 reads from the file".
2. Page 9, read-only views.
3. Προετοιμασία + Επιτηρήσεις editing.
4. Νέα εξεταστική (copy + shift + instructors from the timetable).
5. Commit `exams-2027-01.xlsm` with step 1 — not before: page 3 publishes
   every `exams-YYYY-MM.xlsm` it finds.

## Decisions (2026-12-08)

- **Seed only Ιανουάριος 2027**, as an open period. 2026-01/06/09 stay in
  their files and on page 3. So «Νέα εξεταστική» (copy of the same month a
  year earlier) has nothing to copy until Ιανουάριος 2028; until then a new
  period is opened by seeding a prepared workbook, or by copying the
  previous session of any month.
- **New page 9** beside page 3, not page 3 switching source.
- **Editing for `coordinator_emails`**, the same role as the timetable.
- Implement steps 1–2 first, on a branch; editing after the data are seen to
  read correctly on Railway.

## Session 2026-12-08

How the January 2027 draft was made, so the next session can repeat or adjust
it without re-deriving anything.

**Source data**
- Base: `exams-2026-01.xlsm`; every date shifted by +364 days (same weekday
  and slot), giving 18/1–10/2/2027.
- Winter courses: instructors from the 2026-27 winter timetable (page 8, read
  from the public «Πίνακας» tab; the term is open). Changes: ΓΕΝ002 Σταυρίδης,
  ΓΕΝ007 «Παπαϊωάννου, Βοζίκης», ΔΟΜ014 and ΔΟΜ021 Μπακάλης, ΔΟΜ020 Μελίδης,
  ΣΥΓ018/ΣΥΓ019 Καραγιάννης, ΥΔΡ015 Τσιαράπας.
- Spring courses (εξ. 2, 4, 6, 8): instructors from `exams-2026-09.xlsm`.
- New 2025-programme εξ. 3: ΔΟΜ038 (Δροσόπουλος) in ΔΟΜ006's slot, Mon 18/1
  09:00; ΥΔΡ018 (Τσιαράπας) in ΥΔΡ001's, Thu 28/1 18:00.
- Removed (not taught in winter 2026-27): ΔΟΜ006, ΔΟΜ008, ΥΔΡ001, ΥΔΡ003,
  ΓΕΩ007, ΣΥΓ008, ΥΔΡ006.
- Kept although not in the winter timetable: ΓΕΩ001 (not taught this year,
  examined by a committee; Κοκκαλά for now), Fri 5/2 09:00.
- ΥΔΡ015 had no 2026 date: Fri 5/2 15:00 (no Γ/Υ exam of εξ. 9 on 4/2 or
  8/2; Τσιαράπας also has ΥΔΡ009 at 12:00 that day).
- ΤΕΙ rows whose ΔΙΠΑΕ course was removed keep their own values: 303
  Υδραυλική (Thu 28/1 09:00) and ΥΠ704 (Thu 28/1 18:00), both Μιχαηλίδης for
  now. 203 Γεωλογία follows ΓΕΩ001 again.
- Κολιόπουλος is on leave but continues; kept on ΔΟΜ012 / ΔΟΜ015, to be
  changed in the final version if needed.

**Checks** (instructor clash, same εξάμηνο on one day, κατευθύνσεις): none.
14 same-εξάμηνο pairs on consecutive days, identical to January 2026.

**Scripts:**
`files/exams/input/_build_2027_01.py` (copied into the repo) copies the 2026-01 workbook and applies the above;
`check.py` is the conflict check, now `exams.data.conflicts`. The workbook was
then opened and saved in Excel so the formulas carry values.

**Database** (deployed 2026-12-08, commit 839c25c): page 9 `/exams_db`;
the seed loaded 01/2027 (ΔΙΠΑΕ 96, ΤΕΙ 44) and added «Επιτροπή» and
Ζαχαράκη to `timetable_staff` (category ΑΛΛΟ — Ζαχαράκη's category to fix
on page 8).

**Waiting for** the discussion with colleagues; then either edit the xlsm
(page 3) or build step 3 and edit in the database — see OPENISSUES.md.

## Session 2026-12-11

Version 2 of Ιανουάριος 2027, from the rules in
`files/exams/input/restraints_2027-01.md`, by
`files/exams/input/_schedule_2027_01.py` (CP-SAT; `uv run --with ortools`).
It starts from v1 and minimises moves: 20 of 85 exams moved (the ΤΕΙ rows with
their own dates are scheduled too). Report of every move:
`files/exams/drafts for january/exams-2027-01 v2.md`; v1 kept beside it.

- Stricter than the file: electives sharing a κατεύθυνση never share a slot
  across semesters either; same εξάμηνο never on one day — except
  Αποστολάκη's ΓΕΩ013/ΓΕΩ015, which the restraints require on one day.
- v2 was recalculated in Excel (COM) and copied over `exams-2027-01.xlsm`, so
  page 3 shows it. The database follows through `seed.WORKBOOKS` revision 2:
  an open, untouched period with a lower revision is reloaded at start.
