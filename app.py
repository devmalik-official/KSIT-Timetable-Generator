import io, re, colorsys, threading, uuid, time
from pathlib import Path
import openpyxl
import openpyxl.worksheet.properties
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from fastapi import FastAPI, UploadFile, HTTPException
from fastapi.responses import FileResponse, Response, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
import core, rules, simple

app = FastAPI()
ROOT = Path(__file__).parent
app.mount("/static", StaticFiles(directory=ROOT / "static"), name="static")


@app.get("/")
def home(): return FileResponse(ROOT / "static/index.html", headers={"Cache-Control": "no-cache"})


@app.get("/favicon.ico", include_in_schema=False)
def favicon(): return FileResponse(ROOT / "static/favicon.svg", media_type="image/svg+xml")


@app.get("/api/template")
def template(kind: str = "simple"):
    name = "Timetable_Input_Template_Detailed.xlsx" if kind == "detailed" else "Timetable_Input_Template.xlsx"
    return FileResponse(ROOT / name, filename=name)


@app.post("/api/parse")
def parse(file: UploadFile):
    data = file.file.read(5_000_001)
    if not (file.filename or "").lower().endswith(".xlsx") or len(data) > 5_000_000:
        raise HTTPException(400, "Upload an .xlsx file up to 5 MB")
    try: names = openpyxl.load_workbook(io.BytesIO(data), read_only=True).sheetnames
    except Exception: return dict(problem=None, issues=[dict(severity="error", sheet="File", row=0, message="Not a readable .xlsx file")], assumptions=[])
    if "Courses" in names:
        problem, issues, notes = simple.parse(data)
    else:   # the older, detailed template
        problem, issues = core.parse(data); notes = []
    if problem: issues = issues + core.capacity_notes(problem)
    seen, unique = set(), []                       # one line per distinct problem (batches repeat the same message)
    for i in issues:
        k = (i["severity"], i["sheet"], i["row"], i["message"])
        if k not in seen: seen.add(k); unique.append(i)
    return dict(problem=problem, issues=unique, assumptions=notes)


class Gen(BaseModel):
    problem: dict
    seconds: int = Field(60, ge=10, le=300)
    seed: int = 1
    one_per_day: bool = True
    rules: list[dict] = []


@app.post("/api/generate")
def generate(g: Gen):
    try: prob, use = rules.split(g.problem, g.rules)
    except (ValueError, TypeError) as e: raise HTTPException(400, f"Invalid rule: {e}")
    except (KeyError, AttributeError): raise HTTPException(400, "The project data is incomplete. Upload your Excel file again")
    try:
        with SOLVE: return core.solve_any(g.problem, prob if prob is not g.problem else None, g.seconds, g.seed, g.one_per_day, use)
    except (KeyError, TypeError, IndexError): raise HTTPException(400, "The project data is damaged. Upload your Excel file again")


SOLVE = threading.Semaphore(1)      # one solver at a time: two at once would double the memory on a small server
JOBS = {}      # id -> dict(status, result, error, t). Generation runs in a background thread so the host's request time limit (502) is never hit


def _run_job(jid, g, prob, use):
    try:
      with SOLVE: JOBS[jid].update(result=core.solve_any(g.problem, prob if prob is not g.problem else None, g.seconds, g.seed, g.one_per_day, use), status="done")
    except (KeyError, TypeError, IndexError): JOBS[jid].update(status="error", error="The project data is damaged. Upload your Excel file again")
    except Exception as e: JOBS[jid].update(status="error", error=f"The generator stopped: {str(e)[:200]}")


@app.post("/api/generate/start")
def generate_start(g: Gen):
    try: prob, use = rules.split(g.problem, g.rules)
    except (ValueError, TypeError) as e: raise HTTPException(400, f"Invalid rule: {e}")
    except (KeyError, AttributeError): raise HTTPException(400, "The project data is incomplete. Upload your Excel file again")
    for k in [k for k, v in JOBS.items() if time.time() - v["t"] > 600]: JOBS.pop(k, None)
    jid = uuid.uuid4().hex
    JOBS[jid] = dict(status="running", t=time.time())
    threading.Thread(target=_run_job, args=(jid, g, prob, use), daemon=True).start()
    return dict(id=jid)


@app.get("/api/generate/result/{jid}")
def generate_result(jid: str):
    j = JOBS.get(jid)
    if not j: raise HTTPException(404, "This generation was lost (the server restarted). Generate again")
    if j["status"] == "error": raise HTTPException(500, j["error"])
    if j["status"] == "done": JOBS.pop(jid, None)       # hand the result over once and free the memory
    return dict(status=j["status"], result=j.get("result"))


class Diag(BaseModel):
    problem: dict
    seconds: int = Field(10, ge=5, le=30)
    one_per_day: bool = True
    rules: list[dict] = []


@app.post("/api/diagnose")
def diagnose(g: Diag):
    try: prob, use = rules.split(g.problem, g.rules)
    except (ValueError, TypeError) as e: raise HTTPException(400, f"Invalid rule: {e}")
    except (KeyError, AttributeError): raise HTTPException(400, "The project data is incomplete. Upload your Excel file again")
    with SOLVE: return core.diagnose(core.ensure_rooms(prob), g.one_per_day, use, g.seconds)


class Rep(BaseModel):
    problem: dict
    sessions: list[dict]
    rules: list[dict] = []
    seconds: int = Field(15, ge=5, le=60)


@app.post("/api/repair")
def repair(g: Rep):
    """Re-checks a timetable with the independent verifier and repairs it by itself until no clash is left."""
    try:
        prob, use = rules.split(g.problem, g.rules); prob = core.ensure_rooms(prob)
        use = [dict(r, hard=False) for r in use]
        with SOLVE: ss, fixes, used, log = core.heal(prob, g.sessions, use, seconds=g.seconds)
        full = dict(prob, options={**prob["options"], **used})
        real, soft = core.split_clashes(full, ss, use)
        return dict(sessions=ss, fixes=fixes, extra_options=used, clashes=real, notes_soft=soft, self_check=log, unplaced=core.unplaced_report(prob, ss))
    except (ValueError, TypeError) as e: raise HTTPException(400, f"Invalid rule: {e}")
    except (KeyError, AttributeError, IndexError): raise HTTPException(400, "The timetable does not match the project. Generate it again")


# ---------------------------------------------------------------- Excel export
class Export(BaseModel):
    problem: dict
    sessions: list[dict]


NAVY, GOLD = "172B55", "D4AF37"
THIN = Side(style="thin", color="B8B8B8")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def pastel(text):
    h = sum(ord(c) * 31 ** i for i, c in enumerate(reversed(text))) % 360
    r, g, b = colorsys.hls_to_rgb(h / 360, 0.88, 0.75)
    return "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))


@app.post("/api/export")
def export(e: Export):
    try: return _export(e)
    except (KeyError, TypeError, IndexError, AttributeError): raise HTTPException(400, "The timetable data does not match the project. Generate the timetable again")


def _export(e: Export):
    P = e.problem
    A = {a["id"]: a for a in P["assignments"]}
    per = P["periods"]
    hm = lambda m: f"{m // 60:02}:{m % 60:02}"
    # grid columns: Day, then each period, with a narrow column wherever there is a break
    cols, c = [], 2
    for q, p in enumerate(per):
        if q and p["start"] > per[q - 1]["end"]: cols.append(("break", c)); c += 1
        cols.append((q, c)); c += 1
    last_col = c - 1
    colof = {q: c for q, c in cols if q != "break"}

    wb = openpyxl.Workbook(); wb.remove(wb.active)
    used = set()

    def sheet(title, heading, keep, label, legend=None, merge=True):
        t = re.sub(r"[\[\]:*?/\\]", "-", title)[:31]
        while t in used: t = t[:28] + str(len(used))
        used.add(t)
        ws = wb.create_sheet(t)
        ws.sheet_view.showGridLines = False
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        ws["A1"] = "K.S. Institute of Technology"; ws["A1"].font = Font(bold=True, size=15, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor=NAVY); ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        ws["A2"] = heading; ws["A2"].font = Font(bold=True, size=12, color=NAVY)
        ws["A2"].fill = PatternFill("solid", fgColor=GOLD); ws["A2"].alignment = Alignment(horizontal="center")
        ws.row_dimensions[1].height = 26
        ws.cell(3, 1, "Day")
        for q, col in colof.items():
            ws.cell(3, col, f"{per[q]['label']}\n{hm(per[q]['start'])}-{hm(per[q]['end'])}")
        for cell in ws[3]:
            cell.font = Font(bold=True, color="FFFFFF"); cell.fill = PatternFill("solid", fgColor=NAVY)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); cell.border = BOX
        ws.row_dimensions[3].height = 32
        ws.column_dimensions["A"].width = 12
        for kind, col in cols:
            ws.column_dimensions[get_column_letter(col)].width = 3 if kind == "break" else 24
            if kind == "break":
                for r in range(3, 4 + len(P["days"])):
                    ws.cell(r, col).fill = PatternFill("solid", fgColor="E6DACB")
        for i, d in enumerate(P["days"]):
            r = 4 + i
            ws.cell(r, 1, d).font = Font(bold=True, color=NAVY)
            ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center"); ws.cell(r, 1).border = BOX
            ws.row_dimensions[r].height = 62
            slot = {q: [x for x in e.sessions if x["day"] == d and x["start"] <= q < x["start"] + x["length"] and keep(A[x["assign"]], x)] for q in range(len(per))}
            q = 0
            while q < len(per):
                here = slot[q]; key = tuple(sorted((x["assign"], x["start"]) for x in here)); end = q
                while merge and here and end + 1 < len(per) and tuple(sorted((x["assign"], x["start"]) for x in slot[end + 1])) == key and key:
                    end += 1
                cell = ws.cell(r, colof[q])
                if here:
                    cell.value = "\n".join(label(A[x["assign"]], x) for x in here)
                    cell.data_type = "s"
                    cell.fill = PatternFill("solid", fgColor=pastel(P["components"][A[here[0]["assign"]]["comp"]]["display"]))
                    cell.font = Font(color=NAVY, size=10)
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                for cc in range(colof[q], colof[end] + 1): ws.cell(r, cc).border = BOX
                if end > q: ws.merge_cells(start_row=r, start_column=colof[q], end_row=r, end_column=colof[end])
                q = end + 1
        if legend:
            r = 5 + len(P["days"])
            ws.cell(r, 1, "Subject"); ws.cell(r, 3, "Faculty"); ws.cell(r, 5, "Periods / week")
            for cc in (1, 3, 5): ws.cell(r, cc).font = Font(bold=True, color=NAVY)
            for row in legend:
                r += 1; ws.cell(r, 1, row[0]); ws.cell(r, 3, row[1]); ws.cell(r, 5, row[2])
                for cc in (1, 3): ws.cell(r, cc).alignment = Alignment(wrap_text=False)
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
        ws.freeze_panes = "B4"
        return ws

    comp = lambda a: P["components"][a["comp"]]["display"]
    batch = lambda a: (" " + a["batch"].split("-")[-1]) if a["batch"] else ""
    names = lambda a: ", ".join(P["faculty"][f]["name"] for f in a["faculty"])

    sheet("Master", "Master timetable (all classes)", lambda a, x: True,
          lambda a, x: f"{a['cls']}{batch(a)} {comp(a)} ({x['option']})", merge=False)
    for cl in sorted({a["cls"] for a in A.values()}):
        legend, seen = [], set()
        for a in A.values():
            if a["cls"] != cl or (a["comp"], tuple(a["faculty"])) in seen and not a["batch"]: continue
            seen.add((a["comp"], tuple(a["faculty"])))
            legend.append((comp(a) + batch(a), names(a), P["components"][a["comp"]]["periods"]))
        sheet(cl, f"Class {cl}", lambda a, x, cl=cl: a["cls"] == cl,
              lambda a, x: f"{batch(a).strip() + ': ' if a['batch'] else ''}{comp(a)}\n{x['option']}", legend=sorted(legend))
    for f in sorted({f for a in A.values() for f in a["faculty"]}, key=lambda f: P["faculty"][f]["name"]):
        sheet("T " + P["faculty"][f]["name"], f"Faculty: {P['faculty'][f]['name']}", lambda a, x, f=f: f in a["faculty"] and not x.get("sub"),
              lambda a, x: f"{a['cls']}{batch(a)} {comp(a)}\n{x['option']}")
    for rm in sorted({r for x in e.sessions for r in P["options"][x["option"]]["rooms"]}):
        sheet("R " + rm, f"Room: {rm}", lambda a, x, rm=rm: rm in P["options"][x["option"]]["rooms"],
              lambda a, x: f"{a['cls']}{batch(a)} {comp(a)}\n{names(a)}")
    b = io.BytesIO(); wb.save(b)
    return Response(b.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": "attachment; filename=timetable.xlsx"})
