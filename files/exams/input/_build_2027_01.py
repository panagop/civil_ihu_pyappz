"""Build files/exams/exams-2027-01.xlsm from exams-2026-01.xlsm.

- dates shifted by +364 days (same weekday, same slot)
- instructors: winter courses from the 2026-27 winter timetable (page 8),
  spring courses (sem 2,4,6,8) from exams-2026-09.xlsm
- new programme sem 3: ΔΟΜ038, ΥΔΡ018 added; ΓΕΩ001, ΔΟΜ006, ΔΟΜ008,
  ΥΔΡ001, ΥΔΡ003, ΓΕΩ007, ΣΥΓ008, ΥΔΡ006 removed
- epitirites cleared
"""
import re
import sys
import io
import shutil
import warnings
from datetime import datetime, timedelta, time

import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

ROOT = "D:/mypython_projects/civil_ihu_pyappz/files/exams/"
SRC, SEPT, DST = ROOT + "exams-2026-01.xlsm", ROOT + "exams-2026-09.xlsm", ROOT + "exams-2027-01.xlsm"
SHIFT = timedelta(days=364)

# winter 2026-27 timetable (page 8, read 2026-12-08), Θ instructors
WINTER = {
    "ΓΕΝ001": "Παπαϊωάννου", "ΓΕΝ002": "Σταυρίδης", "ΓΕΝ003": "Βοζίκης", "ΓΕΝ009": "ΔΕΠ",
    "ΔΟΜ001": "Βλαχονάσιου", "ΔΟΜ002": "Φαναραδέλλη", "ΣΥΓ001": "Καλαμάκης",
    "ΓΕΝ007": "Παπαϊωάννου, Βοζίκης", "ΔΟΜ007": "Σαφούρη", "ΔΟΜ038": "Δροσόπουλος",
    "ΣΥΓ003": "Μίκικη", "ΥΔΡ018": "Τσιαράπας",
    "ΓΕΩ003": "Κίρτας", "ΔΟΜ011": "Δανιήλ", "ΔΟΜ013": "Παναγόπουλος", "ΔΟΜ014": "Μπακάλης",
    "ΣΥΓ004": "Γαλάνης",
    "ΓΕΩ005": "Κίρτας", "ΓΕΩ006": "Φωτοπούλου", "ΓΕΩ008": None, "ΔΟΜ017": "Καζαντζή",
    "ΔΟΜ018": "Αναστασιάδης", "ΔΟΜ019": None, "ΔΟΜ020": "Μελίδης", "ΔΟΜ021": "Μπακάλης",
    "ΔΟΜ022": "Βλαχονάσιου", "ΣΥΓ007": "Καλαμάκης", "ΣΥΓ009": "Μίκικη", "ΣΥΓ010": None,
    "ΣΥΓ011": None, "ΥΔΡ007": "Καπαγιαννίδης", "ΥΔΡ008": "Μιχαηλίδης",
    "ΓΕΩ013": "Αποστολάκη", "ΓΕΩ014": "Φωτοπούλου", "ΓΕΩ015": "Αποστολάκη", "ΓΕΩ016": None,
    "ΓΕΩ017": None, "ΔΟΜ031": "Παναγόπουλος", "ΔΟΜ032": "Καζαντζή", "ΔΟΜ033": "Δροσόπουλος",
    "ΔΟΜ034": "Δανιήλ", "ΔΟΜ035": None, "ΔΟΜ036": None, "ΣΥΓ016": "Γαλάνης",
    "ΣΥΓ017": "Λιαλιαμπής", "ΣΥΓ018": "Καραγιάννης", "ΣΥΓ019": "Καραγιάννης", "ΣΥΓ020": None,
    "ΣΥΓ021": None, "ΥΔΡ013": "Μιχαηλίδης", "ΥΔΡ014": "Κόκκινος", "ΥΔΡ015": "Τσιαράπας",
    "ΥΔΡ016": "Κόκκινος", "ΥΔΡ017": None,
}
REMOVE = {"ΔΟΜ006", "ΔΟΜ008", "ΥΔΡ001", "ΥΔΡ003", "ΓΕΩ007", "ΣΥΓ008", "ΥΔΡ006"}
# new course -> (row it replaces, name, date/time in 2027)
NEW = {
    "ΔΟΜ006": ("ΔΟΜ038", "Μηχανική Παραμορφώσιμου Σώματος"),
    "ΥΔΡ001": ("ΥΔΡ018", "Περιβαλλοντική Μηχανική"),
}
# slots chosen for courses without a 2026 date
EXTRA_SLOTS = {"ΥΔΡ015": (datetime(2027, 2, 5), time(15, 0))}

sept = pd.read_excel(SEPT, sheet_name="ΔΙΠΑΕ").set_index("course_id")["instructor"]
sept_instr = {k: (None if pd.isna(v) else v) for k, v in sept.items()}

shutil.copyfile(SRC, DST)
wb = openpyxl.load_workbook(DST, keep_vba=True)
ws = wb["ΔΙΠΑΕ"]
NCOL = 14  # A..N belong to the rows; O..Z are side tables, left alone

old_rows = []
for r in range(2, ws.max_row + 1):
    vals = [ws.cell(r, c).value for c in range(1, NCOL + 1)]
    if vals[0] is None:
        continue
    old_rows.append((r, vals))

new_rows, removed_names = [], {}
for r, v in old_rows:
    cid = v[0]
    if cid in REMOVE:
        removed_names[v[1]] = cid
        if cid not in NEW:
            continue
        ncid, nname = NEW[cid]
        v = v[:]
        v[0], v[1] = ncid, nname
        v[10] = v[12] = v[13] = None  # student counts: unknown for the new code
        cid = ncid
    v = v[:]
    sem = v[2]
    if cid in WINTER:
        v[3] = WINTER[cid]
    elif sem % 2 == 0 and cid in sept_instr:
        v[3] = sept_instr[cid]
    elif sem % 2 == 1:
        print("WARN odd-semester course not in winter timetable:", cid)
    if isinstance(v[4], datetime):
        v[4] = v[4] + SHIFT
    if cid in EXTRA_SLOTS:
        v[4], v[5] = EXTRA_SLOTS[cid]
    if v[3] is None:
        v[4] = v[5] = None
    v[7] = None  # epitirites
    new_rows.append((r, v))

for r in range(2, ws.max_row + 1):
    for c in range(1, NCOL + 1):
        ws.cell(r, c).value = None
for i, (oldr, v) in enumerate(new_rows):
    r = i + 2
    for c, val in enumerate(v, start=1):
        if isinstance(val, str) and val.startswith("="):
            val = re.sub(rf"(?<=[A-Z]){oldr}(?!\d)", str(r), val)
        ws.cell(r, c).value = val
last = len(new_rows) + 1
ws["K1"] = f"=SUM(K2:K{last})"

# ΤΕΙ: shift literal dates; rows pointing to a removed course become literals
wt = wb["ΤΕΙ"]
jan = pd.read_excel(SRC, sheet_name="ΔΙΠΑΕ").set_index("course_name")
for r in range(2, wt.max_row + 1):
    e = wt.cell(r, 5).value
    if isinstance(e, datetime):
        wt.cell(r, 5).value = e + SHIFT
    note = wt.cell(r, 9).value
    if note in removed_names:
        src = jan.loc[note]
        wt.cell(r, 4).value = "Μιχαηλίδης"  # temporary, per user 2026-12-08
        wt.cell(r, 5).value = src["exam_date"].to_pydatetime() + SHIFT
        wt.cell(r, 6).value = src["start_time"]
        print("ΤΕΙ row kept as literal:", wt.cell(r, 1).value, wt.cell(r, 2).value, "<-", removed_names[note])

# Instructors list: the September list plus the new names
wi = wb["Instructors"]
names = list(pd.read_excel(SEPT, sheet_name="Instructors", header=None)[0])
for n in ("Σταυρίδης", "Μελίδης", "Καραγιάννης"):
    if n not in names:
        names.append(n)
for r in range(1, max(wi.max_row, len(names)) + 1):
    wi.cell(r, 1).value = names[r - 1] if r <= len(names) else None

wb.save(DST)
print("rows:", len(new_rows), "saved", DST)
