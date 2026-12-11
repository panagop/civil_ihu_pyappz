"""January 2027 exam schedule with CP-SAT, from restraints_2027-01.md.

Starting point: files/exams/exams-2027-01.xlsm (January 2026 shifted by 52
weeks, with the 2026-27 instructors). The solver keeps every exam where it is
unless a rule forces it out, and writes a new workbook beside the drafts:
    files/exams/drafts for january/exams-2027-01 v2.xlsm
(outside the folder page 3 globs, so nothing is published).

Items scheduled
  - ΔΙΠΑΕ rows with a real instructor (blank / ΔΕΠ stay unscheduled).
    Types and semester from all_courses.json; ΔΟΜ038 / ΥΔΡ018 (new programme,
    not in the json yet) are ΚΥ of semester 3.
  - ΤΕΙ rows whose date is a literal (not a VLOOKUP on a ΔΙΠΑΕ course): their
    own exams, with an instructor but no semester. Rows sharing instructor and
    slot (405 + ΥΠ705) move together.
  - A ΤΕΙ row that follows a ΔΙΠΑΕ course but names another instructor (202Ε,
    Βοζίκης, follows ΓΕΝ006) adds that instructor to the ΔΙΠΑΕ item.

Hard
  - weekdays 18/1-10/2/2027, slots 09/12/15/18;
  - ΚΥ / ΧΥ alone in their slot; at most 4 exams in one slot;
  - electives sharing a κατεύθυνση (Δ Γ Σ Υ) never in the same slot, whatever
    the semester (a 9th-semester student may still owe a 7th-semester elective);
  - same semester on the same day only for electives of disjoint κατευθύνσεις
    (the rule exams.data.conflicts checks);
  - one instructor never in two places; «Επιτροπή» is an instructor;
  - Δανιήλ Tue/Fri; Βλαχονάσιου, Φωτοπούλου, Δανιήλ, Καζαντζή never 18:00;
    Βοζίκης 12:00 or 15:00; Αναστασιάδης 18:00;
  - grouping instructors: at most 2 a day;
  - Αποστολάκη, Τσιαράπας, Μπακάλης, Παπαϊωάννου, Φαναραδέλλη: at least one
    day with 2 of their exams;
  - Γαλάνης: only in week 1 (18-22/1) and week 3 (1-5/2), at least one in each;
  - Λιαλιαμπής on a day with Βλαχονάσιου, in an adjacent slot;
  - Καραγιάννης: one at 18:00, the other the next calendar day at 09 or 12.

Soft (weights in W)
  - grouping instructors: as few lone exams in a day as possible;
  - Γαλάνης: as few distinct days as possible (each period compact);
  - fewest moves from the draft (a day change costs more than a slot change);
  - same semester / κατεύθυνση on consecutive days.

Run:  uv run --with ortools python files/exams/input/_schedule_2027_01.py
      (TLIM=480 for a longer search; 120 s found 598, 480 s found 580.)
Diagnose an infeasible model with SKIP=<rule>[,<rule>]: alone, dirs, sem,
pair, gal, lia, kar, or a stream name such as 9Γ.
"""
import io
import json
import shutil
import sys
import warnings
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

import openpyxl
import pandas as pd
from ortools.sat.python import cp_model

warnings.filterwarnings("ignore")
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

EXAMS = Path(__file__).resolve().parents[1]
SRC = EXAMS / "exams-2027-01.xlsm"
DST = EXAMS / "drafts for january" / "exams-2027-01 v2.xlsm"
REPORT = DST.with_suffix(".md")

START, END = date(2027, 1, 18), date(2027, 2, 10)
SLOTS = [time(9), time(12), time(15), time(18)]
DAYS = [o for o in range((END - START).days + 1) if (START + timedelta(o)).weekday() < 5]
WEEK1 = [o for o in DAYS if o <= 4]
WEEK3 = [o for o in DAYS if 14 <= o <= 18]
ELECTIVE = {"ΔΥ", "ΓΥ", "ΣΥ", "ΥΥ", "ΔΕ", "ΓΕ", "ΣΕ", "ΥΕ"}
DIRS = "ΔΓΣΥ"
NEW_COURSES = {"ΔΟΜ038": (3, ["ΚΥ"]), "ΥΔΡ018": (3, ["ΚΥ"])}

TUE_FRI = {"Δανιήλ"}
NO_1800 = {"Βλαχονάσιου", "Φωτοπούλου", "Δανιήλ", "Καζαντζή"}
ONLY_12_15 = {"Βοζίκης"}
ONLY_18 = {"Αναστασιάδης"}
GROUP = {"Αυγέρης", "Κοκκαλά", "Κόκκινος", "Μπακάλης", "Παπαϊωάννου", "Σαπίδης",
         "Τσιαράπας", "Φαναραδέλλη", "Βοζίκης", "Βλαχονάσιου", "Δανιήλ", "Μιχαηλίδης"}
MUST_PAIR = {"Αποστολάκη", "Τσιαράπας", "Μπακάλης", "Παπαϊωάννου", "Φαναραδέλλη"}
import os
SKIP = set(os.environ.get("SKIP", "").split(","))
W = dict(lone=40, same_sem=50,galanis_day=8, move_day=10, move_slot=4, consecutive=2)


def d2o(d):
    return (d.date() - START).days


def o2d(o):
    return START + timedelta(o)


def names(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return []
    out = [s.strip() for s in str(v).split(",") if s.strip()]
    return [] if out == ["ΔΕΠ"] else out


# ---- items --------------------------------------------------------------------
by_code = {c["code"]: c for c in json.loads((EXAMS / "input" / "all_courses.json").read_text("utf-8"))}
wb_f = openpyxl.load_workbook(SRC)                    # formulas
wb_v = openpyxl.load_workbook(SRC, data_only=True)    # cached values (saved by Excel)
dv, tf, tv = wb_v["ΔΙΠΑΕ"], wb_f["ΤΕΙ"], wb_v["ΤΕΙ"]

items = []          # dict(key, label, instr:set, sem, types, alone, dirs, base=(o, s), rows)
by_name = {}
for r in range(2, dv.max_row + 1):
    cid = dv.cell(r, 1).value
    if not cid:
        continue
    by_name[dv.cell(r, 2).value] = len(items) if names(dv.cell(r, 4).value) else None
    instr = names(dv.cell(r, 4).value)
    if not instr:
        continue
    sem, types = NEW_COURSES.get(cid) or (by_code[cid]["semester"], by_code[cid]["types"])
    alone = bool({"ΚΥ", "ΧΥ", "ΠΥ"} & set(types))
    dirs = {t[0] for t in types if t in ELECTIVE}
    base = (d2o(dv.cell(r, 5).value), SLOTS.index(dv.cell(r, 6).value))
    items.append(dict(key=cid, label=f"{cid} {dv.cell(r, 2).value}", instr=set(instr), sem=sem,
                      types=types, alone=alone, dirs=dirs, base=base, rows=[("ΔΙΠΑΕ", r)]))

tei_lit = {}
for r in range(2, tf.max_row + 1):
    if not tv.cell(r, 2).value:
        continue
    d_cell, e_cell = tf.cell(r, 4).value, tf.cell(r, 5).value
    instr = names(tv.cell(r, 4).value)
    if isinstance(e_cell, str) and e_cell.startswith("="):
        i = by_name.get(tv.cell(r, 9).value)
        if i is not None and not (isinstance(d_cell, str) and d_cell.startswith("=")):
            items[i]["instr"] |= set(instr)          # 202Ε: Βοζίκης at ΓΕΝ006's slot
        continue
    base = (d2o(tv.cell(r, 5).value), SLOTS.index(tv.cell(r, 6).value))
    code = tv.cell(r, 1).value
    k = (tuple(instr), base)
    if k in tei_lit:
        it = items[tei_lit[k]]
        it["rows"].append(("ΤΕΙ", r))
        it["label"] += f" + ΤΕΙ {code}"
        continue
    tei_lit[k] = len(items)
    items.append(dict(key=f"ΤΕΙ {code}", label=f"ΤΕΙ {code} {tv.cell(r, 2).value}", instr=set(instr),
                      sem=None, types=["ΤΕΙ"], alone=False, dirs=set(), base=base, rows=[("ΤΕΙ", r)]))

N = len(items)
by_instr = defaultdict(list)
for i, it in enumerate(items):
    for p in it["instr"]:
        by_instr[p].append(i)
print(f"{N} items ({sum(it['alone'] for it in items)} alone, "
      f"{sum(it['types'] == ['ΤΕΙ'] for it in items)} ΤΕΙ literal)")

# ---- model --------------------------------------------------------------------
m = cp_model.CpModel()
x = {}
for i, it in enumerate(items):
    days = DAYS
    slots = range(4)
    if it["instr"] & TUE_FRI:
        days = [o for o in days if o2d(o).weekday() in (1, 4)]
    if "Γαλάνης" in it["instr"] and "gal" not in SKIP:
        days = [o for o in days if o in WEEK1 or o in WEEK3]
    if it["instr"] & NO_1800:
        slots = [s for s in slots if s != 3]
    if it["instr"] & ONLY_12_15:
        slots = [s for s in slots if s in (1, 2)]
    if it["instr"] & ONLY_18:
        slots = [3]
    for o in days:
        for s in slots:
            x[i, o, s] = m.NewBoolVar(f"x{i}_{o}_{s}")
    m.AddExactlyOne(x[i, o, s] for o in days for s in slots)


def X(i, o, s):
    return x.get((i, o, s), 0)


def on_day(i, o):
    return sum(X(i, o, s) for s in range(4))


cells = [(o, s) for o in DAYS for s in range(4)]
for o, s in cells:
    alone = [X(i, o, s) for i, it in enumerate(items) if it["alone"]]
    others = [X(i, o, s) for i, it in enumerate(items) if not it["alone"]]
    used = m.NewBoolVar("")
    for v in others:
        m.Add(v <= used)
    if "alone" not in SKIP:
        m.Add(sum(alone) + used <= 1)
    m.Add(sum(alone) + sum(others) <= 4)
    for d in ("" if "dirs" in SKIP else DIRS):   # electives of one κατεύθυνση never together
        m.Add(sum(X(i, o, s) for i, it in enumerate(items) if d in it["dirs"]) <= 1)
    for p, ids in by_instr.items():
        m.Add(sum(X(i, o, s) for i in ids) <= 1)

# same semester on the same day
streams = []
for sem in sorted({it["sem"] for it in items if it["sem"]}):
    core = [i for i, it in enumerate(items) if it["sem"] == sem and it["alone"]]
    el = [i for i, it in enumerate(items) if it["sem"] == sem and not it["alone"]]
    if not el:
        streams.append((f"{sem}", core))
    for d in DIRS:
        sd = [i for i in el if d in items[i]["dirs"]]
        if sd:
            streams.append((f"{sem}{d}", core + sd))
# Hard between different instructors. Two exams of the same instructor may share
# a day at a cost (W["same_sem"]): the restraints ask Αποστολάκη for a pair, and
# her only two exams, ΓΕΩ013 and ΓΕΩ015, are both 9th-semester Γ electives.
same_sem, pairs_seen = [], set()
for _nm, ids in ([] if "sem" in SKIP else streams):
    if _nm in SKIP:
        continue
    for a in range(len(ids)):
        for b in range(a + 1, len(ids)):
            i, j = ids[a], ids[b]
            if (i, j) in pairs_seen:
                continue
            pairs_seen.add((i, j))
            shared = items[i]["instr"] & items[j]["instr"]
            for o in DAYS:
                if shared:
                    v = m.NewBoolVar("")
                    m.Add(v >= on_day(i, o) + on_day(j, o) - 1)
                    same_sem.append((v, i, j))
                else:
                    m.Add(on_day(i, o) + on_day(j, o) <= 1)

# soft: consecutive days within a stream
consec = []
for name, ids in streams:
    used = {o: m.NewBoolVar("") for o in DAYS}
    for o in DAYS:
        m.AddMaxEquality(used[o], [on_day(i, o) for i in ids])
    for o in DAYS:
        if o + 1 in used:
            b = m.NewBoolVar("")
            m.Add(b >= used[o] + used[o + 1] - 1)
            consec.append(b)

# grouping instructors
lone = []
for p in GROUP:
    ids = by_instr.get(p, [])
    if len(ids) < 2:
        continue
    twos = []
    for o in DAYS:
        one, two = m.NewBoolVar(""), m.NewBoolVar("")
        m.Add(sum(on_day(i, o) for i in ids) == one + 2 * two)
        m.Add(one + two <= 1)
        lone.append(one)
        twos.append(two)
    if p in MUST_PAIR and "pair" not in SKIP:
        m.Add(sum(twos) >= 1)
for p in MUST_PAIR - GROUP:   # Αποστολάκη: no daily cap stated, still one pair
    ids = by_instr.get(p, [])
    pair = []
    for o in DAYS:
        b = m.NewBoolVar("")
        m.Add(sum(on_day(i, o) for i in ids) >= 2).OnlyEnforceIf(b)
        pair.append(b)
    m.AddBoolOr(pair)

# Γαλάνης: both weeks, few days
gal = by_instr.get("Γαλάνης", [])
if "gal" not in SKIP:
  m.Add(sum(on_day(i, o) for i in gal for o in WEEK1) >= 1)
if "gal" not in SKIP:
  m.Add(sum(on_day(i, o) for i in gal for o in WEEK3) >= 1)
gal_days = []
for o in WEEK1 + WEEK3:
    b = m.NewBoolVar("")
    for i in gal:
        m.Add(on_day(i, o) <= b)
    gal_days.append(b)

# Λιαλιαμπής next to Βλαχονάσιου
vla = by_instr["Βλαχονάσιου"]
for li in ([] if "lia" in SKIP else by_instr.get("Λιαλιαμπής", [])):
    for o in DAYS:
        for s in range(4):
            if (li, o, s) in x:
                nb = [X(v, o, t) for v in vla for t in (s - 1, s + 1) if 0 <= t < 4]
                m.Add(x[li, o, s] <= sum(nb))

# Καραγιάννης: 18:00, then 09/12 the next calendar day
kar = by_instr.get("Καραγιάννης", [])
if len(kar) == 2 and "kar" not in SKIP:
    a, b = kar
    first_a = m.NewBoolVar("")
    for p, q, lit in ((a, b, first_a), (b, a, first_a.Not())):
        for o in DAYS:
            nxt = [X(q, o + 1, 0), X(q, o + 1, 1)]
            m.Add(X(p, o, 3) <= sum(nxt)).OnlyEnforceIf(lit)
        m.Add(sum(X(p, o, 3) for o in DAYS) == 1).OnlyEnforceIf(lit)

# moves from the draft
moved_day, moved_slot = [], []
for i, it in enumerate(items):
    bo, bs = it["base"]
    moved_day.append(1 - on_day(i, bo))
    moved_slot.append(1 - X(i, bo, bs))

m.Minimize(W["lone"] * sum(lone) + W["galanis_day"] * sum(gal_days)
           + W["move_day"] * sum(moved_day) + W["move_slot"] * sum(moved_slot)
           + W["consecutive"] * sum(consec) + W["same_sem"] * sum(v for v, _, _ in same_sem))

solver = cp_model.CpSolver()
solver.parameters.max_time_in_seconds = float(os.environ.get("TLIM", "120"))
solver.parameters.num_search_workers = 8
st = solver.Solve(m)
print("status:", solver.StatusName(st), "objective:", solver.ObjectiveValue())
if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
    sys.exit("no schedule satisfies the hard rules")

where = {}
for (i, o, s), v in x.items():
    if solver.Value(v):
        where[i] = (o, s)
n_lone = sum(solver.Value(v) for v in lone)
n_consec = sum(solver.Value(v) for v in consec)
same_sem_hit = [(items[i]["key"], items[j]["key"]) for v, i, j in same_sem if solver.Value(v)]
print("same semester, same day (same instructor):", same_sem_hit)
moves = [i for i in range(N) if where[i] != items[i]["base"]]
print(f"moved {len(moves)} of {N}; lone exams of grouping instructors {n_lone}; "
      f"consecutive-day stream pairs {n_consec}; Γαλάνης days {sum(solver.Value(v) for v in gal_days)}")


# ---- report -------------------------------------------------------------------
def fmt(o, s):
    d = o2d(o)
    return f"{'ΔΤΤΠΠ'[d.weekday()]}{'ευρεα'[d.weekday()]} {d:%d/%m} {SLOTS[s]:%H:%M}"


lines = ["# Εξεταστική Ιανουαρίου 2027 — εκδοχή 2 (CP-SAT)", "",
         f"Από `exams-2027-01.xlsm` με τους κανόνες του `input/restraints_2027-01.md`. "
         f"Μετακινήθηκαν {len(moves)} από {N} εξετάσεις.", "",
         "## Μετακινήσεις", "", "| Μάθημα | Διδάσκων | Από | Σε |", "|---|---|---|---|"]
for i in sorted(moves, key=lambda i: where[i]):
    it = items[i]
    lines.append(f"| {it['label']} | {', '.join(sorted(it['instr']))} | {fmt(*it['base'])} | {fmt(*where[i])} |")
lines += ["", "## Πρόγραμμα", "", "| Ημέρα | Ώρα | Μάθημα | Εξ. | Τύπος | Διδάσκων | |", "|---|---|---|---|---|---|---|"]
for i in sorted(range(N), key=lambda i: where[i]):
    it = items[i]
    o, s = where[i]
    d = o2d(o)
    lines.append(f"| {'ΔΤΤΠΠ'[d.weekday()]}{'ευρεα'[d.weekday()]} {d:%d/%m} | {SLOTS[s]:%H:%M} | {it['label']} "
                 f"| {it['sem'] or ''} | {','.join(it['types'])} | {', '.join(sorted(it['instr']))} "
                 f"| {'↻' if i in moves else ''} |")
lines += ["", "## Ανά διδάσκοντα (ομαδοποίηση)", ""]
for p in sorted(by_instr):
    per = defaultdict(list)
    for i in sorted(by_instr[p], key=lambda i: where[i]):
        per[where[i][0]].append(f"{SLOTS[where[i][1]]:%H}")
    lines.append(f"- **{p}**: " + "; ".join(f"{o2d(o):%d/%m} ({', '.join(v)})" for o, v in sorted(per.items())))
DST.parent.mkdir(exist_ok=True)
REPORT.write_bytes(("\n".join(lines) + "\n").encode())
print("wrote", REPORT)

# ---- workbook -----------------------------------------------------------------
shutil.copyfile(SRC, DST)
wb = openpyxl.load_workbook(DST, keep_vba=True)
for i, it in enumerate(items):
    o, s = where[i]
    for sheet, r in it["rows"]:
        ws = wb[sheet]
        ws.cell(r, 5).value = datetime.combine(o2d(o), time())
        ws.cell(r, 6).value = SLOTS[s]
wb.save(DST)
print("wrote", DST, "— open and save it in Excel so the ΤΕΙ formulas carry values")
