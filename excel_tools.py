"""Builds the easy-input Courses sheet and upgrades older input files to it.

New Courses layout (what simple.py reads):
  row 1  Subject | L-T-P | Short name | Block | Subject code | one merged header per section (5A, 5B ...)
  row 2  Students >        row 3  Home room >        row 4  Class teacher >
  row 5+ one subject per row; every section has several teacher columns, all dropdowns fed by the Teachers sheet.
         Co-teachers: pick one teacher per column.   Lab batches with different teachers: '--- next batch ---' between them.

Use from the command line:   python excel_tools.py old_file.xlsx [new_file.xlsx]
"""
import re, sys
from pathlib import Path
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L

NEXT_BATCH = "--- next batch ---"
FIRST_SECTION_COL = 6          # F
LAST_ROW = 300
MAX_TEACHERS = 200
ROOM_ROWS = 60                 # rooms read from Setup!I2:I61

HEAD_FILL = PatternFill("solid", fgColor="172B55")
LABEL_FILL = PatternFill("solid", fgColor="F3E3A6")
BAND = [PatternFill("solid", fgColor="FFFFFF"), PatternFill("solid", fgColor="EEF3FA")]
EDGE = Border(left=Side(style="medium", color="172B55"))
S = lambda v: "" if v is None else str(v).strip()


def _teacher_slots(text):
    """'A, B; C' -> ['A', 'B', NEXT_BATCH, 'C'] (old single-cell style -> one name per column)."""
    out = []
    for gi, g in enumerate(str(text).split(";")):
        names = [x.strip() for x in re.split(r"[,&/]|\band\b|\+", g) if x.strip()]
        if gi and (out or names): out.append(NEXT_BATCH)
        out += names
    return out


def is_new_format(ws):
    return S(ws.cell(4, 1).value).lower().startswith("class teacher")


def read_old_courses(ws):
    """Old layout -> (sections [(name, students, home)], subject rows [dict])."""
    code_col, sec_cols = 0, []
    for c in range(5, 5 + 60):
        name = S(ws.cell(1, c).value)
        if not name: break
        if not code_col and "code" in name.lower(): code_col = c
        else: sec_cols.append((c, name))
    sections = [(n, ws.cell(2, c).value, S(ws.cell(3, c).value)) for c, n in sec_cols]
    rows = []
    for r in range(4, ws.max_row + 1):
        subj = S(ws.cell(r, 1).value)
        cells = [S(ws.cell(r, c).value) for c, _ in sec_cols]
        if not subj and not any(cells): continue
        rows.append(dict(subject=ws.cell(r, 1).value, ltp=ws.cell(r, 2).value, short=ws.cell(r, 3).value, block=ws.cell(r, 4).value,
                         code=ws.cell(r, code_col).value if code_col else None, teachers=cells))
    return sections, rows


def add_lists(wb):
    """Hidden 'Lists' sheet + named ranges so the dropdowns always follow the Teachers sheet."""
    if "Lists" in wb.sheetnames: del wb["Lists"]
    ws = wb.create_sheet("Lists")
    ws["A1"] = "Dropdown source: filled automatically from the Teachers sheet. Do not edit."
    rng = f"Teachers!$A$2:$A${MAX_TEACHERS + 1}"
    n = f"COUNTA({rng})"
    for k in range(1, MAX_TEACHERS + 2):
        ws.cell(k + 1, 1).value = f'=IF({k}<={n},INDEX({rng},{k}),IF({k}={n}+1,"{NEXT_BATCH}",""))'
    # classrooms (not labs) from the room table on the Setup sheet: column C numbers them, column B lists them
    ws["B1"], ws["C1"] = "Classrooms", "n"
    for k in range(1, ROOM_ROWS + 1):
        ws.cell(k + 1, 3).value = f'=IF(AND(Setup!I{k+1}<>"",LEFT(LOWER(Setup!J{k+1}),3)<>"lab"),MAX(C$1:C{k})+1,"")'
        ws.cell(k + 1, 2).value = f'=IFERROR(INDEX(Setup!$I$2:$I${ROOM_ROWS+1},MATCH({k},$C$2:$C${ROOM_ROWS+1},0)),"")'
    ws.sheet_state = "hidden"
    for name, ref in (("TeacherNames", f"OFFSET(Lists!$A$2,0,0,MAX(1,{n}),1)"), ("TeacherPick", f"OFFSET(Lists!$A$2,0,0,{n}+1,1)"),
                      ("ClassRoomList", f"OFFSET(Lists!$B$2,0,0,MAX(1,MAX(Lists!$C$2:$C${ROOM_ROWS+1})),1)")):
        dn = DefinedName(name, attr_text=ref)
        try: wb.defined_names[name] = dn
        except TypeError: wb.defined_names.append(dn)


def _blocks(ws):
    """[(first col, last col)] of every section block, read from the merged headers in row 1."""
    spans = sorted((m.min_col, m.max_col) for m in ws.merged_cells.ranges if m.min_row == 1 and m.max_row >= 1 and m.min_col >= FIRST_SECTION_COL)
    if spans: return spans
    last = max([c for c in range(FIRST_SECTION_COL, FIRST_SECTION_COL + 60) if ws.cell(1, c).value] or [FIRST_SECTION_COL - 1])
    return [(c, c) for c in range(FIRST_SECTION_COL, last + 1)]


def polish(ws):
    """Readable spacing + all dropdowns on a Courses sheet in the new layout (safe to run again on an already converted file)."""
    blocks = _blocks(ws)
    if not blocks: return
    ncol = blocks[-1][1]
    first_data = 5
    pad, mid = Alignment(horizontal="left", vertical="center", indent=1), Alignment(horizontal="center", vertical="center")
    wrap = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    for col, w in zip("ABCDE", (32, 10, 26, 16, 34)): ws.column_dimensions[col].width = w
    for c0, c1 in blocks:
        for c in range(c0, c1 + 1): ws.column_dimensions[L(c)].width = 25
    for r in range(1, 5): ws.row_dimensions[r].height = 24
    for c in range(1, 6): ws.cell(1, c).alignment = Alignment(horizontal="left" if c in (1, 3, 5) else "center", vertical="center", indent=1 if c in (1, 3, 5) else 0)
    for r in range(2, 5): ws.cell(r, 1).alignment = pad
    for r in range(first_data, LAST_ROW + 1):
        code = S(ws.cell(r, 5).value)
        ws.row_dimensions[r].height = 36 if len(code) > 30 else 22
        ws.cell(r, 1).alignment, ws.cell(r, 3).alignment, ws.cell(r, 5).alignment = pad, pad, wrap
        ws.cell(r, 2).alignment = ws.cell(r, 4).alignment = mid
        for c0, c1 in blocks:
            for c in range(c0, c1 + 1): ws.cell(r, c).alignment = pad
    for c0, c1 in blocks:
        for r in (2, 3, 4): ws.cell(r, c0).alignment = mid

    ws.data_validations.dataValidation = [d for d in ws.data_validations.dataValidation
                                         if (d.formula1 or "") not in ("TeacherPick", "TeacherNames", "ClassRoomList")]
    msg = dict(showErrorMessage=True, errorStyle="stop", showInputMessage=True, allow_blank=True)
    pick = DataValidation(type="list", formula1="TeacherPick", errorTitle="Pick a teacher from the list",
                          error="Choose a name from the dropdown. Add new teachers on the Teachers sheet first.", promptTitle="Teacher",
                          prompt="Pick a teacher. Co-teachers go in the next column. For labs use '--- next batch ---' to start the next batch's teachers.", **msg)
    ctd = DataValidation(type="list", formula1="TeacherNames", errorTitle="Pick a teacher from the list",
                         error="Choose a name from the dropdown. Add new teachers on the Teachers sheet first.", promptTitle="Class teacher", prompt="Pick the class teacher.", **msg)
    room = DataValidation(type="list", formula1="ClassRoomList", errorTitle="Pick a classroom from the list",
                          error="Choose a room from the dropdown. Rooms come from the room table on the Setup sheet (type Classroom).",
                          promptTitle="Home room", prompt="Pick a classroom from the room table on the Setup sheet.", **msg)
    span = f"{L(FIRST_SECTION_COL)}%d:{L(ncol)}%d"
    pick.add(span % (first_data, LAST_ROW)); ctd.add(span % (4, 4)); room.add(span % (3, 3))
    for d in (pick, ctd, room): ws.add_data_validation(d)


def build_courses(wb, sections, rows, class_teachers=None, slots=4):
    """Replace the Courses sheet by the new layout. sections: [(name, students, home)]."""
    class_teachers = class_teachers or {}
    need = max([len(_teacher_slots(t)) for r in rows for t in r["teachers"]] + [slots])
    slots = min(need, 8)
    idx = wb.sheetnames.index("Courses") if "Courses" in wb.sheetnames else len(wb.sheetnames)
    if "Courses" in wb.sheetnames: del wb["Courses"]
    ws = wb.create_sheet("Courses", idx)

    white = Font(bold=True, color="FFFFFF")
    for c, t in enumerate(["Subject", "L-T-P", "Short name (optional)", "Block (optional)", "Subject code (optional)"], 1):
        x = ws.cell(1, c, t); x.fill, x.font = HEAD_FILL, white
    for r, t in ((2, "Students >"), (3, "Home room (optional) >"), (4, "Class teacher (optional) >")):
        x = ws.cell(r, 1, t); x.fill, x.font = LABEL_FILL, Font(bold=True)
    centre = Alignment(horizontal="center", vertical="center")
    first_data = 5
    for i, (name, students, home) in enumerate(sections):
        c0 = FIRST_SECTION_COL + i * slots
        c1 = c0 + slots - 1
        for r in range(1, 5):
            if slots > 1: ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
        h = ws.cell(1, c0, name or None); h.fill, h.font, h.alignment = HEAD_FILL, white, centre
        for c in range(c0, c1 + 1): ws.cell(1, c).fill = HEAD_FILL
        if students not in (None, ""): ws.cell(2, c0, students).alignment = centre
        if home: ws.cell(3, c0, home).alignment = centre
        if class_teachers.get(name): ws.cell(4, c0, class_teachers[name]).alignment = centre
        for r in range(2, 5):
            for c in range(c0, c1 + 1): ws.cell(r, c).fill = BAND[i % 2]
        for r in range(first_data, LAST_ROW + 1):
            for c in range(c0, c1 + 1): ws.cell(r, c).fill = BAND[i % 2]
            ws.cell(r, c0).border = EDGE
        for r in range(1, 5): ws.cell(r, c0).border = EDGE
        for c in range(c0, c1 + 1): ws.column_dimensions[L(c)].width = 21
    ncol = FIRST_SECTION_COL + len(sections) * slots - 1

    for r in range(first_data, LAST_ROW + 1): ws.cell(r, 2).number_format = "@"
    for k, row in enumerate(rows):
        r = first_data + k
        ws.cell(r, 1, row["subject"]); ws.cell(r, 2, None if row["ltp"] is None else str(row["ltp"]))
        ws.cell(r, 3, row["short"]); ws.cell(r, 4, row["block"]); ws.cell(r, 5, row["code"])
        for i, t in enumerate(row["teachers"]):
            for j, name in enumerate(_teacher_slots(t) if t else []):
                ws.cell(r, FIRST_SECTION_COL + i * slots + j, name)
    polish(ws)
    return ws


INSTRUCTIONS = {
    "   Row 1:": "   Row 1: section names (5A, 5B ...), each with several teacher columns. Row 2: students (empty = 60). Row 3: home classroom (optional). Row 4: class teacher (pick from the list, optional).",
    "   From row 4:": "   From row 5: one row per subject. L-T-P = periods per week, e.g. 3-0-2. A single number such as 4 means 4 lecture periods.",
    "   Type the teacher": "   Pick teachers from the dropdown (the list comes from the Teachers sheet, so add every teacher there first). Leave the section empty if it does not have the subject.",
    "   Two teachers teaching together:": "   Teachers teaching together:  pick the first in the first column of the section, the second in the next column, and so on.",
    "   Lab split into batches": "   Lab split into batches with a different teacher per batch:  pick the first batch's teacher(s), then '--- next batch ---', then the second batch's teacher(s).",
    "   A row like 3-0-2": "   A row like 3-0-2 creates a theory part (3) and a lab part (2). Both use the teachers picked in that section.",
}


def update_instructions(wb):
    if "Instructions" not in wb.sheetnames: return
    for row in wb["Instructions"].iter_rows(min_col=1, max_col=1):
        c = row[0]
        for start, new in INSTRUCTIONS.items():
            if isinstance(c.value, str) and c.value.startswith(start): c.value = new


def upgrade(path_in, path_out=None, class_teachers=None, slots=4):
    """Convert an old-format input file (one cell per section) to the easy-input layout; a file already in it just gets the latest spacing and dropdowns."""
    wb = openpyxl.load_workbook(path_in)
    if "Courses" not in wb.sheetnames or "Teachers" not in wb.sheetnames:
        raise ValueError("This does not look like an input file: it needs Setup, Teachers and Courses sheets")
    add_lists(wb)
    if is_new_format(wb["Courses"]):          # already converted: only refresh spacing and dropdowns
        polish(wb["Courses"])
    else:
        sections, rows = read_old_courses(wb["Courses"])
        build_courses(wb, sections, rows, class_teachers, slots)
    update_instructions(wb)
    out = path_out or str(Path(path_in).with_name(Path(path_in).stem + "-new-format.xlsx"))
    wb.save(out)
    return out


if __name__ == "__main__":
    if len(sys.argv) < 2: sys.exit(__doc__)
    print("Saved", upgrade(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None))
