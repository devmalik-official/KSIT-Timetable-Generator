"""Minimal 3-sheet template (Setup, Teachers, Courses) -> the same problem dict the solver uses.

Setup    : working days, period times, rooms, two small settings
Teachers : name, optional max periods a day, optional availability text
Courses  : one row per subject, one column per section, the cell holds the teacher(s)
Everything else (IDs, lab/theory split, batches, room options, home rooms) is worked out here.
"""
import io, re, math, difflib
from itertools import combinations
import openpyxl
import datetime as dt
from core import mins, s, allowed, DAYS, MIN_PER_DAY

SECTION_COL = 5            # sections start in column E of the Courses sheet
NONE = "\x00nofaculty"          # internal marker: this subject has no teacher but must still be timetabled
NO_TEACHER = {"-", "--", "---", "none", "nil", "na", "n/a", "tba", "no faculty", "no teacher", "nofaculty", "self"}
NEXT_BATCH = "--- next batch ---"   # dropdown entry that starts the teacher group of the next lab batch
DEFAULT_STUDENTS = 60
UNLIMITED = 9999
DAY_KEY = {d[:3].lower(): d for d in DAYS}


def expand_days(spec):
    """'Mon-Fri', 'Mon,Wed', 'All' -> list of day names (or ['All days'])."""
    spec = spec.strip(" ,")
    if not spec or spec.lower() in ("all", "all days", "daily", "every day"):
        return ["All days"]
    out = []
    for tok in re.split(r"\s*,\s*", spec):
        m = re.fullmatch(r"([A-Za-z]+)\s*(?:-|–|to)\s*([A-Za-z]+)", tok)
        names = [m[1], m[2]] if m else [tok]
        keys = []
        for n in names:
            k = n[:3].lower()
            if k not in DAY_KEY: raise ValueError(f"'{n}' is not a weekday")
            keys.append(k)
        order = [d[:3].lower() for d in DAYS]
        i, j = order.index(keys[0]), order.index(keys[-1])
        if j < i: raise ValueError(f"day range '{tok}' goes backwards")
        out += [DAYS[x] for x in range(i, j + 1)]
    return list(dict.fromkeys(out))


def parse_avail(text):
    """'Mon-Fri 09:30-12:45; Sat 09:00-11:00' -> [(day, from_min, to_min)]."""
    wins = []
    for part in re.split(r"[;\n]+", text):
        part = part.strip()
        if not part: continue
        m = re.fullmatch(r"(.*?)\s*(\d{1,2}:\d\d)\s*(?:-|–|to)\s*(\d{1,2}:\d\d)", part, re.I)
        if not m: raise ValueError(f"cannot read '{part}' (write it like: Mon-Fri 09:30-12:45)")
        a, b = mins(m[2]), mins(m[3])
        if b <= a: raise ValueError(f"'{part}': the end time must be after the start time")
        wins += [(d, a, b) for d in expand_days(m[1])]
    return wins


def parse_ltp(v):
    """'3-0-2' -> (3,0,2); '4' or 4 -> (4,0,0)."""
    if isinstance(v, (dt.datetime, dt.date)):
        raise ValueError("Excel turned this into a date. Format the L-T-P column as Text and type it again, e.g. 3-0-2")
    if isinstance(v, (int, float)):
        if v == int(v) and v >= 0: return int(v), 0, 0
        raise ValueError("must look like 3-0-2 (lecture-tutorial-practical periods a week)")
    t = s(v)
    m = re.fullmatch(r"(\d+)\s*[-:/]\s*(\d+)\s*[-:/]\s*(\d+)", t)
    if m: return tuple(int(x) for x in m.groups())
    if re.fullmatch(r"\d+", t): return int(t), 0, 0
    raise ValueError("must look like 3-0-2 (lecture-tutorial-practical periods a week)")


def is_next_batch(t):
    return "next batch" in t.lower()


def lab_block(p):
    return 2 if p % 2 == 0 else 3 if p % 3 == 0 else 1


def parse(data):
    issues, notes = [], []
    def err(sheet, row, msg, sev="error"): issues.append(dict(severity=sev, sheet=sheet, row=row, message=msg))
    try: wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception:
        err("File", 0, "Not a readable .xlsx file"); return None, issues, notes
    for name in ("Setup", "Teachers", "Courses"):
        if name not in wb.sheetnames: err(name, 0, "Sheet is missing")
    if issues: return None, issues, notes

    # ---------- Setup ----------
    ws = wb["Setup"]
    days = []
    for i in range(2, 9):
        name, on = s(ws.cell(i, 1).value), s(ws.cell(i, 2).value).lower()
        if on not in ("", "yes", "no"): err("Setup", i, "Working? must be Yes or No")
        if on == "yes":
            if name[:3].lower() not in DAY_KEY: err("Setup", i, f"'{name}' is not a weekday")
            else: days.append(DAY_KEY[name[:3].lower()])
    if not days: err("Setup", 2, "Mark at least one weekday as working (Yes)")
    periods = []
    for n in range(2, 12):
        label, a, b = [ws.cell(n, c).value for c in range(5, 8)]
        if not (s(label) or s(a) or s(b)): break
        try:
            a, b = mins(a), mins(b)
            if b <= a or (periods and a < periods[-1]["end"]): raise ValueError("Periods must be in order and end after they start")
            periods.append(dict(label=s(label) or f"P{len(periods)+1}", start=a, end=b))
        except ValueError as e: err("Setup", n, str(e))
    if not periods: err("Setup", 2, "Fill the period Start and End times in columns F and G")

    batches_n, min_day = 2, MIN_PER_DAY
    for i in range(2, 12):
        key, val = s(ws.cell(i, 13).value).lower(), ws.cell(i, 14).value
        if not key: continue
        try: x = int(float(val)); assert x >= 0
        except (TypeError, ValueError, AssertionError):
            err("Setup", i, f"'{s(ws.cell(i,13).value)}' must be a whole number"); continue
        if "batch" in key: batches_n = max(1, x)
        elif "minimum" in key or "min" in key: min_day = x

    rooms = {}
    for n in range(2, 62):
        name = s(ws.cell(n, 9).value)
        if not name: break
        typ = s(ws.cell(n, 10).value).lower()
        kind = "Laboratory" if typ.startswith("lab") else "Classroom" if typ.startswith(("class", "room", "lecture")) else None
        if not kind: err("Setup", n, f"Room type of {name} must be Classroom or Lab"); kind = "Classroom"
        cap = s(ws.cell(n, 11).value)
        try: cap = int(float(cap)) if cap else UNLIMITED; assert cap >= 1
        except (ValueError, AssertionError): err("Setup", n, "Capacity must be a whole number (or leave it empty)"); cap = UNLIMITED
        if name in rooms: err("Setup", n, f"Duplicate room {name}")
        rooms[name] = dict(type=kind, cap=cap)
    if not rooms: err("Setup", 2, "List at least one room in columns I to K")
    if any(v["cap"] == UNLIMITED for v in rooms.values()):
        notes.append("Room capacity left empty: those rooms are treated as big enough for any class")

    # ---------- Teachers ----------
    ws = wb["Teachers"]
    fac, lower = {}, {}
    for n, r in enumerate(ws.iter_rows(min_row=2, max_col=3, values_only=True), 2):
        name = s(r[0])
        if not name: break
        if name.lower() in lower: err("Teachers", n, f"Duplicate teacher {name}"); continue
        cap = None
        if s(r[1]):
            try: cap = int(float(r[1])); assert cap >= 1
            except (ValueError, AssertionError): err("Teachers", n, "Max periods a day must be a whole number (or leave it empty)")
        windows = []
        if s(r[2]):
            try: windows = parse_avail(s(r[2]))
            except ValueError as e: err("Teachers", n, str(e))
        fac[name] = dict(name=name, active=True, row=n, windows=windows, th=None, lab=None, day=cap)
        lower[name.lower()] = name
    if not fac: err("Teachers", 2, "List at least one teacher in column A")

    def find_teacher(raw, sheet, row):
        k = raw.strip().lower()
        if k in lower: return lower[k]
        near = difflib.get_close_matches(k, list(lower), n=1, cutoff=0.6)
        err(sheet, row, f"Unknown teacher '{raw.strip()}'" + (f". Did you mean {lower[near[0]]}?" if near else ". Add them on the Teachers sheet"))
        return None

    # ---------- Courses ----------
    ws = wb["Courses"]
    if not s(ws.cell(2, 1).value).lower().startswith("students") or not s(ws.cell(3, 1).value).lower().startswith("home"):
        err("Courses", 2, "Row 2 must be the 'Students' row and row 3 the 'Home room' row, as in the template")
    ct_row = 4 if s(ws.cell(4, 1).value).lower().startswith("class teacher") else 0   # optional 'Class teacher' row
    first_row = 5 if ct_row else 4
    merged = {}       # column -> first column of the merged header cell it belongs to (row 1)
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= 1 <= rng.max_row:
            for c in range(rng.min_col, rng.max_col + 1): merged[c] = rng.min_col
    code_col = 0      # optional 'Subject code' column: found by its header, in any column after D; the other headers are sections
    sections, seen = [], set()
    for c in range(SECTION_COL, SECTION_COL + 150):
        name = s(ws.cell(1, c).value)
        if not name:
            if sections and merged.get(c) == sections[-1]["col"]: sections[-1]["cols"].append(c); continue   # rest of a merged header
            break
        if not code_col and "code" in name.lower(): code_col = c; continue
        if sections and name == sections[-1]["name"]: sections[-1]["cols"].append(c); continue                 # same name repeated = more teacher columns
        if name in seen: err("Courses", 1, f"Duplicate section {name}"); continue
        seen.add(name)
        stu = s(ws.cell(2, c).value)
        try: stu = int(float(stu)) if stu else DEFAULT_STUDENTS; assert stu >= 1
        except (ValueError, AssertionError): err("Courses", 2, f"Students for {name} must be a whole number"); stu = DEFAULT_STUDENTS
        if not s(ws.cell(2, c).value): notes.append(f"Students for {name} left empty: using {DEFAULT_STUDENTS}")
        home = s(ws.cell(3, c).value)
        if home and (home not in rooms or rooms[home]["type"] != "Classroom"): err("Courses", 3, f"Home room '{home}' for {name} is not a Classroom on the Setup sheet"); home = ""
        ctn = ""
        if ct_row and s(ws.cell(ct_row, c).value): ctn = find_teacher(s(ws.cell(ct_row, c).value), "Courses", ct_row) or ""
        sections.append(dict(col=c, cols=[c], name=name, students=stu, home=home, ct=ctn))
    if not sections: err("Courses", 1, "Write the section names (for example 5A, 5B) in row 1 from column E onwards (the Subject code column can be anywhere in row 1)")

    def teacher_cell(n, sec, bad):
        """All teacher columns of a section on one row -> 'A, B; C' (',' = together, ';' = next lab batch)."""
        groups, cur, marked = [], [], False
        for c in sec["cols"]:
            t = s(ws.cell(n, c).value)
            if not t: continue
            if t.lower() in NO_TEACHER: t = NONE
            if is_next_batch(t): groups.append(cur); cur = []; marked = True
            else: cur.append(t)
        groups.append(cur)
        if marked and not all(groups): bad.append(sec["name"])
        return "; ".join(", ".join(g) for g in groups) if any(groups) else ""

    raw_of = {}
    comps, rows = {}, []      # rows: (comp, section name, faculty groups, row number)
    for n in range(first_row, min(ws.max_row, 400) + 1):
        subj = s(ws.cell(n, 1).value)
        bad = []
        cells = {sec["name"]: teacher_cell(n, sec, bad) for sec in sections}
        if not subj:
            if any(cells.values()): err("Courses", n, "A teacher is given but the Subject name (column A) is empty")
            continue
        for b in bad: err("Courses", n, f"{subj}, {b}: put a teacher before and after '{NEXT_BATCH}'")
        try: L, T, P = parse_ltp(ws.cell(n, 2).value)
        except ValueError as e: err("Courses", n, f"L-T-P: {e}"); continue
        if L + T + P == 0: err("Courses", n, "L-T-P must add up to more than 0"); continue
        short = s(ws.cell(n, 3).value) or subj
        code = s(ws.cell(n, code_col).value) if code_col else ""
        block = None
        if s(ws.cell(n, 4).value):
            try: block = int(float(ws.cell(n, 4).value)); assert 1 <= block <= 3
            except (ValueError, AssertionError): err("Courses", n, "Block must be 1, 2 or 3 (or leave it empty)"); continue
        parts = []   # (id, kind, periods, block, credits, display, tutorial)
        th = L + T
        if th:
            b = block if block and not P else 1
            if th % b: err("Courses", n, f"{subj}: {th} periods cannot be split into blocks of {b}"); continue
            parts.append((subj, "Theory", th, b, th, short, bool(T and not L and not P)))
        if P:
            b = block if block else lab_block(P)
            if P % b: err("Courses", n, f"{subj}: {P} practical periods cannot be split into blocks of {b}"); continue
            disp = short + (" Lab" if th and "lab" not in short.lower() else "")
            parts.append((subj + " Lab" if th else subj, "Laboratory", P, b, max(1, P // 2), disp, False))
        if not any(cells.values()):
            # no teacher anywhere (e.g. a skill lab): still timetable it for every section, without a teacher
            cells = {sec["name"]: NONE for sec in sections}
            notes.append(f"{subj} (row {n}) has no teacher, so it is timetabled for all sections without a teacher. To leave a section out, give it a teacher or type '-' in the sections that have it")
        for cid, kind, per, b, cr, disp, tut in parts:
            if cid in comps: err("Courses", n, f"Duplicate subject {cid}"); break
            comps[cid] = dict(name=cid, display=disp, type=kind, tutorial=tut, credits=cr, periods=per, block=b, code=code)
            for sec in sections:
                raw = cells[sec["name"]]
                if not raw: continue
                groups = []
                for g in raw.split(";"):
                    names = [find_teacher(x, "Courses", n) for x in re.split(r"[,&/]|\band\b|\+", g) if x.strip() and x.strip() != NONE]
                    if g.strip(): groups.append([x for x in dict.fromkeys(names) if x])
                raw_of[(cid, sec["name"])] = raw
                rows.append(dict(comp=cid, kind=kind, sec=sec["name"], groups=groups, row=n))

    # ---------- batches, rooms, assignments ----------
    sec_by = {x["name"]: x for x in sections}
    lab_classes = sorted({r["sec"] for r in rows if r["kind"] == "Laboratory"})
    if lab_classes and batches_n > 1:
        notes.append(f"Lab sessions: each class is split into {batches_n} batches (B1 to B{batches_n}). Change 'Lab batches per class' on the Setup sheet")
    elif lab_classes:
        notes.append("Lab sessions: whole class together (Lab batches per class = 1)")

    # home rooms: use the ones given, hand out the remaining classrooms to the other sections
    home = {x["name"]: x["home"] for x in sections}
    active = sorted({r["sec"] for r in rows})
    free = [k for k in sorted((k for k, v in rooms.items() if v["type"] == "Classroom"), key=lambda k: -rooms[k]["cap"]) if k not in home.values()]
    for name in sorted((x for x in active if not home[x]), key=lambda x: -sec_by[x]["students"]):
        pick = next((k for k in free if rooms[k]["cap"] >= sec_by[name]["students"]), None)
        if pick:
            home[name] = pick; free.remove(pick)
            notes.append(f"{name} gets {pick} as its home classroom")
        else:
            notes.append(f"No spare classroom for {name}: it may be moved between rooms. Add a classroom or write a Home room")
    for name in active:
        if home[name] and rooms[home[name]]["cap"] < sec_by[name]["students"]:
            err("Courses", 3, f"Home room {home[name]} holds {rooms[home[name]]['cap']} but {name} has {sec_by[name]['students']} students")

    options = {k: dict(rooms=[k], type=v["type"], cap=v["cap"]) for k, v in rooms.items()}
    for a, b in combinations([k for k, v in rooms.items() if v["type"] == "Laboratory"], 2):
        options[f"{a} + {b}"] = dict(rooms=[a, b], type="Laboratory", cap=rooms[a]["cap"] + rooms[b]["cap"])

    assigns = []
    for r in rows:
        C, sec = comps[r["comp"]], sec_by[r["sec"]]
        groups = r["groups"]
        if groups and not groups[0] and NONE in raw_of.get((r["comp"], r["sec"]), ""): pass      # deliberately without a teacher
        elif not groups or not groups[0]:
            if not any(i["sheet"] == "Courses" and i["row"] == r["row"] and i["severity"] == "error" for i in issues):
                err("Courses", r["row"], f"{r['sec']}: no valid teacher for {C['display']}")
            continue
        if C["type"] == "Laboratory" and batches_n > 1:
            if len(groups) not in (1, batches_n):
                err("Courses", r["row"], f"{r['sec']} {C['display']}: choose the teachers once for all batches, or use '{NEXT_BATCH}' to give each of the {batches_n} batches its own teachers"); continue
            targets = [(f"B{i+1}", groups[i if len(groups) > 1 else 0], math.ceil(sec["students"] / batches_n)) for i in range(batches_n)]
        else:
            if len(groups) > 1: err("Courses", r["row"], f"{r['sec']} {C['display']}: '{NEXT_BATCH}' is only for labs split into batches"); continue
            targets = [("", groups[0], sec["students"])]
        for bname, staff, size in targets:
            typ = "Laboratory" if C["type"] == "Laboratory" else "Classroom"
            bid = f"{sec['name']}-{bname}" if bname else ""
            pin = home[sec["name"]] if (not bid and typ == "Classroom") else ""
            if pin: opts = [pin]
            else:
                opts = [o for o, v in options.items() if len(v["rooms"]) == 1 and v["type"] == typ and v["cap"] >= size]
                opts = opts or [o for o, v in options.items() if v["type"] == typ and v["cap"] >= size]
            if not opts: err("Courses", r["row"], f"No {typ.lower()} room holds {size} students ({sec['name']} {C['display']}). Add a bigger room or more batches"); continue
            assigns.append(dict(id=f"{sec['name']} {r['comp']}" + (f" {bname}" if bname else ""), cls=sec["name"], batch=bid, comp=r["comp"], faculty=list(staff), options=opts))
    if not assigns: err("Courses", 0, "No valid subject-section pairs found")

    # ---------- sanity checks ----------
    slots = len(days) * len(periods)
    for f, v in fac.items():
        mine = [comps[a["comp"]] for a in assigns if f in a["faculty"]]
        load = sum(c["periods"] for c in mine)
        free_p = sum(allowed(v, d, p) for d in days for p in periods)
        if load > free_p: err("Teachers", v["row"], f"{f} has {load} periods to teach but is only available for {free_p}. The app will still place every period; those it cannot fit are marked 'substitute needed'", "warning")
        if v["day"] and days and load > v["day"] * len(days): err("Teachers", v["row"], f"{f} has {load} periods, above {v['day']} a day over {len(days)} days. The app will still place every period; those above the limit are marked 'substitute needed'", "warning")
        if not mine: err("Teachers", v["row"], f"{f} is not given any subject", "warning")
    for c in active:
        mine = [a for a in assigns if a["cls"] == c]
        tot = lambda b: sum(comps[a["comp"]]["periods"] for a in mine if a["batch"] == b)
        need = tot("") + max([tot(a["batch"]) for a in mine if a["batch"]], default=0)
        if need > slots: err("Courses", 0, f"{c} needs {need} periods a week but the week has only {slots}. The app will place as many as fit and list the {need - slots} left over on the Timetable step", "warning")
        elif min_day and need < min_day * len(days):
            err("Courses", 0, f"{c} has {need} periods a week but 'Minimum periods per day' ({min_day}) needs {min_day*len(days)}. Lower that setting on the Setup sheet", "warning")

    P = dict(days=days, periods=periods, faculty=fac, components=comps, options=options, assignments=assigns, min_per_day=min_day,
             class_teachers={x["name"]: x["ct"] for x in sections if x["ct"] and x["name"] in active})
    if ct_row and active:
        got = len(P["class_teachers"])
        if got < len(active): notes.append(f"Class teacher read for {got} of {len(active)} sections. Empty ones can be typed in the Timetable details box")
        else: notes.append(f"Class teacher read from your file for all {got} sections")
    elif active: notes.append("No 'Class teacher' row found in the Courses sheet, so the class teacher is empty on the timetable. Use the new template, or type it in the Timetable details box")
    if comps:      # tell the user what happened to the optional subject codes
        missing = [c["display"] for c in comps.values() if not c["code"]]
        if not code_col: notes.append("No 'Subject code' column found, so the Subject Code column of the timetable is empty. Add a column headed 'Subject code' to your Courses sheet (or type the codes in the Timetable details box)")
        elif missing: notes.append(f"Subject code read for {len(comps) - len(missing)} of {len(comps)} subjects. Missing: " + ", ".join(missing[:8]) + (" ..." if len(missing) > 8 else ""))
        else: notes.append(f"Subject codes read from your file for all {len(comps)} subjects")
    return P, issues, notes
