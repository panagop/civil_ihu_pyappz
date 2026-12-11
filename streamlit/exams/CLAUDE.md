# Πρόγραμμα εξετάσεων (page 9)

Loaded by Claude Code when files in this folder are read. App-wide rules (deployment, database, settings, auth, navigation) are in the root [CLAUDE.md](../../CLAUDE.md). The design and what is still to come: [plans/exams-database.md](../../plans/exams-database.md).

## State (2026-12-08)

Steps 1–2 of the plan: schema, seed, `load_period`, `conflicts`, and page 9
(`app_pages/9_🗓_exams_db.py`, `/exams_db`) showing page 3's views from the
database. **No editing yet.** Page 3 still reads the workbooks and stays the
public exam schedule until page 9 is trusted; then page 9 takes its filename
(and `/exams-schedule`), as page 8 did for the timetable.

Tables in [data.py](data.py): `exams_periods` · `exams_entries` ·
`exams_entry_instructors` · `exams_invigilators` · `exams_changes`.

## Rules worth knowing

- **A period is `(year, month)` of its file**: `(2027, 1)` is
  `exams-2027-01.xlsm`. Name and academic year are derived by
  `utils.exams_data` exactly as page 3 derives them, so the labels agree.
- **One row per course per programme.** A ΤΕΙ entry may `follows_id` a ΔΙΠΑΕ
  one — the ΤΕΙ sheet's `VLOOKUP` on `notes`. A follower stores no date, hour
  or instructors; `load_period` shows the followed entry's. A CHECK forbids a
  follower with a date of its own.
- **People are `timetable_staff`**, one list for the app. `exams.data.SCHEMA_SQL`
  therefore runs **after** the timetable schema in `db.get_engine`, and
  `seed_exams` **after** `seed_timetable` in `db.bootstrap`.
- **`load_period` returns the workbook's column names** (`course_id`,
  `instructor`, `start_time` as a `datetime.time`, `students_total` /
  `φοιτΤΕΙ`…) and goes through `utils.exams_data.shape_exams`, the same
  function page 3's `load_data` ends in. The six tabs live in
  `utils/exams_views.py` (moved out of page 3 unchanged), so both pages render
  identically. `test_database_reads_back_what_the_file_says` holds them to it.
- **Course names are stored as written**, not read from the περιγράμματα: the
  schedule prints the name students registered under, and ΤΕΙ courses have no
  περίγραμμα.
- **Start hours are 9/12/15/18 only** (CHECK). Every workbook since 2026-01
  used those four.

## Seed

`seed.WORKBOOKS` is explicit — only Ιανουάριος 2027, stored `ΑΝΟΙΧΤΗ`
(decided 2026-12-08: the database starts with the first session prepared in
it; older sessions stay in their files). Never a glob: drafts such as
«exams-2026-09 - before edip.xlsm» live in the same folder.

- **A new version of a stored period** is loaded by raising its revision in
  `WORKBOOKS` (the third value; column `exams_periods.seed_revision`). The
  seed then deletes and reloads the period in one transaction — but only while
  it is ΑΝΟΙΧΤΗ and untouched (no `exams_changes` row, every entry
  `updated_by = 'seed'`); otherwise it keeps the database's copy and logs
  «κρατήθηκε». 2027-01 is at revision 2 (2026-12-11).
- **The workbook must have been saved by Excel.** pandas reads the cached
  values of formulas; a file written by openpyxl has none, and the ΤΕΙ
  `VLOOKUP`s read as empty. openpyxl reads the formulas only to tell which ΤΕΙ
  rows follow (all three of instructor, date, hour are `VLOOKUP`s).
- **Unknown names are added** to `timetable_staff` (category ΑΛΛΟ, note
  «Προστέθηκε από το πρόγραμμα εξετάσεων…»; «Επιτροπή» as a placeholder) and
  listed in the `[db.bootstrap]` line — not raised, because production's staff
  list is edited from page 8. «Σαφούρη» is aliased to «Σαφούρη Γ.».
- `test_seed_staff_and_rooms` in the timetable tests discounts those added
  rows, since `bootstrap` seeds both.

## Conflicts

`conflicts(frame, course_types)` is pure: same instructor at the same slot,
an invigilator in two places, same εξάμηνο on the same day (unless electives
of disjoint κατευθύνσεις), same εξάμηνο on consecutive days (a softer
warning — Ιανουάριος 2026 had 14; 2027-01 rev. 2 has 9, plus one accepted
same-day pair, ΓΕΩ013/ΓΕΩ015), weekends.
Course types come from `files/exams/input/all_courses.json`, since the
περιγράμματα do not say which κατεύθυνση; a code it lacks counts as
compulsory.
