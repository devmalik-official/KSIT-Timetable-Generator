"""Template parsing + validation, CP-SAT solver, independent clash checker."""
import io, re, gc, datetime as dt
from itertools import combinations
import openpyxl
from ortools.sat.python import cp_model
import rules as R

# Exact template headers; a trailing " (optional)" is ignored.
H = {
 "Faculty": ["Faculty ID","Faculty Name","Active","Max theory periods per week","Max lab periods per week","Max periods per day","Department","Employment type"],
 "Availability": ["Faculty ID","Day","Available from (HH:MM)","Available to (HH:MM)"],
 "Subjects": ["Component ID","Subject Code","Subject Name","Display Name","Semester","Component Type","L","T","P","Block Duration"],
 "Classes": ["Class ID","Semester","Section","Students","Home classroom","Active"],
 "Batches": ["Batch ID","Class ID","Batch","Students","Active"],
 "Rooms": ["Room ID","Room Name","Room Type","Capacity"],
 "Assignments": ["Assign ID","Class ID","Component ID","Batch (All/B1/B2)","Batch ID","Faculty 1 ID","Co-faculty 2 ID","Co-faculty 3 ID","Pinned room","Active"],
}
DAYS = "Monday Tuesday Wednesday Thursday Friday Saturday Sunday".split()

# Activity courses, judged from the name. These go to the end of the day even if they are labs.
ACTIVITY = r"\b(nss|ncc|physical education|yoga|music|sports|skills?|mentoring|library|seminar|mini[ -]?project|major[ -]?project|project[ -]?work|capstone|tutorials?)\b"

def end_of_day(comp, faculty):
    if comp.get("tutorial"): return True
    if re.search(ACTIVITY, comp["name"]+" "+comp["display"], re.I): return True
    if comp["type"]=="Laboratory": return False
    return comp["block"]>=3 or len(faculty)>=2

# Every batch of every class gets at least this many periods on each working day.
MIN_PER_DAY = 4

def groups_of(assigns):
    """(class, batch) pairs; batch is "" for a class without batches."""
    for c in sorted({a["cls"] for a in assigns}):
        for b in sorted({a["batch"] for a in assigns if a["cls"]==c and a["batch"]}) or [""]:
            yield c,b

def s(v): return "" if v is None else str(v).strip()
def mins(v):
    if isinstance(v,(dt.time,dt.datetime)): return v.hour*60+v.minute
    if isinstance(v,float) and 0<=v<1: return round(v*1440)
    m = re.fullmatch(r"(\d{1,2}):(\d\d)(:00)?", s(v))
    if not m or int(m[1])>23 or int(m[2])>59: raise ValueError(f"'{s(v)}' is not a HH:MM time")
    return int(m[1])*60+int(m[2])

def parse(data):
    issues=[]
    def err(sheet,row,msg,sev="error"): issues.append(dict(severity=sev,sheet=sheet,row=row,message=msg))
    try: wb=openpyxl.load_workbook(io.BytesIO(data),data_only=True)
    except Exception:
        err("File",0,"Not a readable .xlsx file"); return None,issues
    for name in ["Settings",*H]:
        if name not in wb.sheetnames: err(name,0,"Sheet is missing")
    if issues: return None,issues
    T={}
    for name,head in H.items():
        ws=wb[name]
        got=[re.sub(r"\s*\(optional\)$","",s(ws.cell(1,i+1).value)) for i in range(len(head))]
        if got!=head: err(name,1,"Headers differ from the template: expected "+", ".join(head)); continue
        T[name]=[]
        for n,r in enumerate(ws.iter_rows(min_row=2,max_col=len(head),values_only=True),2):
            if not s(r[0]): break
            T[name].append((n,dict(zip(head,r))))
    ws=wb["Settings"]
    want=["Day","Working?",None,"Period #","Label","Start (HH:MM)","End (HH:MM)"]
    if any(w and s(ws.cell(1,i+1).value)!=w for i,w in enumerate(want)): err("Settings",1,"Headers differ from the template")
    if issues: return None,issues

    def num(sheet,n,row,key,blank=None,low=0):
        v=row[key]
        if s(v)=="":
            if blank=="req": err(sheet,n,f"{key} is required"); return low
            return blank
        try:
            x=float(v)
            if x!=int(x) or x<low: raise ValueError
            return int(x)
        except ValueError:
            err(sheet,n,f"{key} must be a whole number >= {low}"); return low
    def table(sheet,required):
        out={}
        for n,r in T[sheet]:
            key=s(r[H[sheet][0]])
            for c in required:
                if not s(r[c]): err(sheet,n,f"{c} is required")
            if key in out: err(sheet,n,f"Duplicate ID {key}")
            out[key]=(n,r)
        return out
    def active(sheet,n,r):
        v=s(r["Active"]).lower()
        if v not in ("yes","no"): err(sheet,n,"Active must be Yes or No")
        return v=="yes"

    days=[s(ws.cell(i,1).value) for i in range(2,9) if s(ws.cell(i,2).value).lower()=="yes"]
    if not days or any(d not in DAYS for d in days): err("Settings",2,"Mark at least one valid weekday as working")
    periods=[]
    for n in range(2,12):
        _,label,a,b=[ws.cell(n,c).value for c in range(4,8)]
        if not (s(label) or s(a) or s(b)): break
        try:
            a,b=mins(a),mins(b)
            if b<=a or (periods and a<periods[-1]["end"]): raise ValueError("Periods must be in order and end after they start")
            periods.append(dict(label=s(label) or f"P{len(periods)+1}",start=a,end=b))
        except ValueError as e: err("Settings",n,str(e))
    if not periods: err("Settings",2,"Fill period Start and End times in columns F and G")

    fac={}
    for k,(n,r) in table("Faculty",["Faculty Name"]).items():
        fac[k]=dict(name=s(r["Faculty Name"]),active=active("Faculty",n,r),row=n,windows=[],
          th=num("Faculty",n,r,"Max theory periods per week"),lab=num("Faculty",n,r,"Max lab periods per week"),
          day=num("Faculty",n,r,"Max periods per day",low=1))
    for n,r in T["Availability"]:
        f,d=s(r["Faculty ID"]),s(r["Day"])
        if f not in fac: err("Availability",n,f"Unknown faculty {f}"); continue
        if d not in ["All days",*DAYS]: err("Availability",n,f"Unknown day '{d}'"); continue
        try: fac[f]["windows"].append((d,mins(r["Available from (HH:MM)"]),mins(r["Available to (HH:MM)"])))
        except ValueError as e: err("Availability",n,str(e))
    comp={}
    for k,(n,r) in table("Subjects",["Subject Code","Subject Name","Display Name","Component Type"]).items():
        L,Tu,P=(num("Subjects",n,r,x,0) for x in "LTP")
        c=dict(name=s(r["Subject Name"]),code=s(r["Subject Code"]),display=s(r["Display Name"]),type=s(r["Component Type"]),tutorial=bool(Tu and not L and not P),credits=L+Tu+P//2,
               periods=L+Tu+P,block=num("Subjects",n,r,"Block Duration","req",1))
        num("Subjects",n,r,"Semester","req",1)
        if c["type"] not in ("Theory","Laboratory"): err("Subjects",n,"Component Type must be Theory or Laboratory")
        if c["block"]>3: err("Subjects",n,"Block Duration must be 1 to 3")
        if not c["periods"] or c["periods"]%c["block"]: err("Subjects",n,"L+T+P must be above 0 and divisible by Block Duration")
        comp[k]=c
    rooms={}
    for k,(n,r) in table("Rooms",["Room Name","Room Type"]).items():
        rooms[k]=dict(type=s(r["Room Type"]),cap=num("Rooms",n,r,"Capacity","req",1))
        if rooms[k]["type"] not in ("Classroom","Laboratory"): err("Rooms",n,"Room Type must be Classroom or Laboratory")
    classes={}
    for k,(n,r) in table("Classes",["Section"]).items():
        num("Classes",n,r,"Semester","req",1)
        classes[k]=dict(students=num("Classes",n,r,"Students","req",1),home=s(r["Home classroom"]),active=active("Classes",n,r))
        if classes[k]["home"] and classes[k]["home"] not in rooms: err("Classes",n,"Unknown home classroom")
    batches={}
    for k,(n,r) in table("Batches",["Class ID","Batch"]).items():
        c=s(r["Class ID"])
        if c not in classes: err("Batches",n,f"Unknown class {c}")
        batches[k]=dict(cls=c,name=s(r["Batch"]),students=num("Batches",n,r,"Students","req",1),active=active("Batches",n,r))

    options={k:dict(rooms=[k],type=v["type"],cap=v["cap"]) for k,v in rooms.items()}
    for a,b in combinations([k for k,v in rooms.items() if v["type"]=="Laboratory"],2):
        options[f"{a} + {b}"]=dict(rooms=[a,b],type="Laboratory",cap=rooms[a]["cap"]+rooms[b]["cap"])
    assigns,groups=[],{}
    for k,(n,r) in table("Assignments",["Class ID","Component ID","Batch (All/B1/B2)","Faculty 1 ID"]).items():
        if not active("Assignments",n,r): continue
        c,m,b=s(r["Class ID"]),s(r["Component ID"]),s(r["Batch (All/B1/B2)"])
        bid="" if b=="All" else s(r["Batch ID"]) or f"{c}-{b}"
        staff=[s(r[x]) for x in H["Assignments"][5:8] if s(r[x])]
        bad=[]
        if c not in classes or not classes[c]["active"]: bad.append(f"Unknown or inactive class {c}")
        if m not in comp: bad.append(f"Unknown component {m}")
        if bid and (bid not in batches or not batches[bid]["active"] or batches[bid]["cls"]!=c or batches[bid]["name"]!=b): bad.append(f"Invalid batch {bid}")
        bad+=[f"Unknown or inactive faculty {f}" for f in staff if f not in fac or not fac[f]["active"]]
        for x in bad: err("Assignments",n,x)
        if bad: continue
        C=comp[m]; typ="Laboratory" if C["type"]=="Laboratory" else "Classroom"
        size=batches[bid]["students"] if bid else classes[c]["students"]
        pin=s(r["Pinned room"]) or (classes[c]["home"] if not bid and typ=="Classroom" else "")
        if pin:
            opts=[pin] if pin in options and options[pin]["type"]==typ and options[pin]["cap"]>=size else []
        else:
            opts=[o for o,v in options.items() if len(v["rooms"])==1 and v["type"]==typ and v["cap"]>=size]
            opts=opts or [o for o,v in options.items() if v["type"]==typ and v["cap"]>=size]
        if not opts: err("Assignments",n,f"No suitable {typ} room for {size} students"+(f" (pinned {pin})" if pin else ""))
        assigns.append(dict(id=k,cls=c,batch=bid,comp=m,faculty=list(dict.fromkeys(staff)),options=opts))
        groups[(c,m,bid)]=groups.get((c,m,bid),0)+1
    for (c,m,b),count in groups.items():
        if count>1: err("Assignments",0,f"{c} {m} {b or 'All'} has {count} active rows; the template allows one row per group (use co-faculty columns)")
    if not assigns: err("Assignments",0,"No valid active assignments")
    slots=len(days)*len(periods)
    for f,v in fac.items():
        mine=[comp[a["comp"]] for a in assigns if f in a["faculty"]]
        for typ,cap in (("Theory",v["th"]),("Laboratory",v["lab"])):
            load=sum(c["periods"] for c in mine if c["type"]==typ)
            if cap is not None and load>cap: err("Faculty",v["row"],f"{f} has {load} {typ} periods, above the cap of {cap}. The app will still place every period; those above the cap are marked 'substitute needed'","warning")
        free=sum(allowed(v,d,p) for d in days for p in periods)
        if sum(c["periods"] for c in mine)>free: err("Faculty",v["row"],f"{f} has more load than available periods ({free}). The app will still place every period; those it cannot fit are marked 'substitute needed'","warning")
        if v["active"] and not mine: err("Faculty",v["row"],f"{f} has no load","warning")
    for c,v in classes.items():
        mine=[a for a in assigns if a["cls"]==c]
        total=lambda b:sum(comp[a["comp"]]["periods"] for a in mine if a["batch"]==b)
        need=total("")+max([total(a["batch"]) for a in mine if a["batch"]],default=0)
        if need>slots: err("Classes",0,f"{c} needs {need} periods but the week has {slots}. The app will place as many as fit and list the rest on the Timetable step","warning")
        sizes=[b["students"] for b in batches.values() if b["cls"]==c and b["active"]]
        if sizes and sum(sizes)!=v["students"]: err("Batches",0,f"{c}: batch students do not add up to class strength","warning")
    return dict(days=days,periods=periods,faculty=fac,components=comp,options=options,assignments=assigns),issues

def allowed(f,day,p):
    return not f["windows"] or any(d in (day,"All days") and a<=p["start"] and p["end"]<=b for d,a,b in f["windows"])
def crosses_break(periods,start,length):
    """A session may not run across a long break (30 minutes or more, e.g. lunch); short tea breaks are allowed."""
    return any(periods[i+1]["start"]-periods[i]["end"]>=30 for i in range(start,start+length-1))

import os, time, copy

def _ram_mb():
    """RAM this app may use: the container limit or the machine's total, whichever is smaller (0 = unknown)."""
    best = []
    for f in ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory/memory.limit_in_bytes"):
        try:
            v = open(f).read().strip()
            if v.isdigit() and int(v) < 1 << 40: best.append(int(v) // 1048576)
        except OSError: pass
    try:
        for line in open("/proc/meminfo"):
            if line.startswith("MemTotal"): best.append(int(line.split()[1]) // 1024); break
    except (OSError, ValueError, IndexError): pass
    return min(best) if best else 0


def _workers():
    """Solver threads. Every thread holds its own copy of the model, so a small server gets ONE (set TT_WORKERS to use more)."""
    try: return max(1, min(8, int(os.environ["TT_WORKERS"])))
    except (KeyError, ValueError): pass
    ram = _ram_mb()
    return 1 if ram < 1500 else 2 if ram < 4000 else 4


def _memory_mb():
    """The solver stops itself at about 55% of the RAM instead of being killed by the host (TT_MEMORY_MB overrides)."""
    try: return max(1, int(os.environ["TT_MEMORY_MB"]))
    except (KeyError, ValueError): pass
    ram = _ram_mb()
    return max(150, int(ram * 0.55)) if ram else 0


def capacity_notes(P):
    """Fast checks that need no solver. Returns issue dicts (errors are provable impossibilities)."""
    out = []
    A = P["assignments"]; opts = P["options"]
    slots = len(P["days"]) * len(P["periods"])
    lab = [a for a in A if a["options"] and all(opts[o]["type"] == "Laboratory" for o in a["options"])]
    rooms = [k for k, v in opts.items() if v["type"] == "Laboratory" and len(v["rooms"]) == 1]
    if lab:
        demand = sum(P["components"][a["comp"]]["periods"] for a in lab)
        supply = len(rooms) * slots
        if not rooms or demand > supply:
            out.append(dict(severity="warning", sheet="Setup", row=0, message=f"Labs need {demand} lab-room periods a week but {len(rooms)} lab room(s) give only {supply}. Not every lab can be placed; the app will place as many as it can and list the rest. Add lab rooms or reduce lab periods to fit everything"))
        elif demand > 0.7 * supply:
            need = -(-demand * 10 // (7 * slots))
            out.append(dict(severity="warning", sheet="Setup", row=0, message=f"Lab rooms are {round(100*demand/supply)}% full ({demand} of {supply} lab-room periods, {len(rooms)} rooms). Above about 70% it is hard to fit every lab in a real room because lab sessions are blocks of 2-3 periods and batches must rotate. The app will still finish: any lab that does not fit goes into an Extra Lab room, and the Timetable step tells you how many to add. For a fully real timetable, consider at least {max(need, len(rooms)+1)} lab rooms"))
    return out


def theory_cap(P, comp):
    """Most sessions of one subject allowed on one day: 1, unless the week has more sessions than days."""
    c = P["components"][comp]
    return max(1, -(-(c["periods"] // c["block"]) // max(1, len(P["days"]))))


def joint_key(P, a):
    """Batches of one lab that have exactly the same teachers (for example a project period with two guides for both
    batches) can run at the same time: the teachers teach them together, so that is one teaching event and not a clash.
    Returns a key shared by those batches, or None."""
    if not a["batch"] or not a["faculty"]: return None
    comp = P["components"][a["comp"]]
    # Only project/seminar type periods may run for all batches together. A normal lab must NOT: while one batch is in it,
    # the other batch has to be in a different lab, even when the same teacher is listed for both batches.
    if not re.search(ACTIVITY, comp["name"] + " " + comp["display"], re.I): return None
    fs = frozenset(a["faculty"])
    for b in P["assignments"]:
        if b is not a and b["cls"] == a["cls"] and b["comp"] == a["comp"] and b["batch"] and b["batch"] != a["batch"] and frozenset(b["faculty"]) == fs:
            return (a["cls"], a["comp"], fs)
    return None


# Prices used when the exact settings cannot all be met (see solve_relaxed). The order of the prices is the order of what the
# timetable office minds most: a period that is not placed at all, then a teacher who would have to be in two places,
# then a room that does not exist yet, then two lab batches that do not run side by side.
SKIP_W, SUB_W, VIRT_W, ROOM_W, UNPAIR_W, FLOOR_W = 1_000_000, 8000, 1500, 6000, 400, 200


def _build(P, one_per_day, rules, soft, pooled, partial=False, relax=False, allow_sub=True):
    """Returns (model, info) or (None, failure dict). soft=False builds only the hard constraints.
    relax=True builds the 'never give up' model: every period is placed; where the real teachers, rooms or batch pairing do
    not allow it, a session may use a substitute (sub), a virtual extra room, or run beside no other batch, each at a price."""
    if relax: partial = True; pooled = False
    sub_ok = relax and allow_sub          # may a session be taught by a substitute (teacher double-booked or outside their hours)?
    m = cp_model.CpModel(); per = P["periods"]; D = P["days"]
    busy_f = P.get("busy_fac") or (); busy_r = P.get("busy_room") or ()      # slots taken by classes that stay as they are (see lns_repair)
    X = []; Xy = []; Xk = []; fac = {}; facj = {}; room = {}; sets = {}; cls = {}; daily = {}; cost = []; late = {}; lows = set(); skips = []; skipw = []
    comp_cost = []; ysub = []; unpair = []; endall = {}
    for a in P["assignments"]:
        c = P["components"][a["comp"]]; k = c["block"]
        low = end_of_day(c, a["faculty"])
        if low: lows.add(c["display"])
        weight = 2 * max(1, c.get("credits", c["periods"]))
        if c["type"] == "Laboratory": weight = max(weight, 8)
        pool_key = frozenset(r for o in a["options"] for r in P["options"][o]["rooms"])
        jk = joint_key(P, a)
        for ui in range(c["periods"] // k):
            mine = []
            y = None
            if sub_ok and a["faculty"]:
                y = m.NewBoolVar(""); comp_cost.append(SUB_W * k * y)       # this session needs a substitute teacher
            for d in D:
                for p in range(len(per) - k + 1):
                    span = range(p, p + k)
                    if crosses_break(per, p, k): continue
                    t_ok = all(allowed(P["faculty"][f], d, per[q]) and (f, d, q) not in busy_f for f in a["faculty"] for q in span)
                    if not t_ok and not sub_ok: continue
                    broken = [r for r in rules if r["type"] in ("block", "only") and R.matches(r, a, c) and R.breaks(r, d, span)]
                    if any(r["hard"] for r in broken): continue
                    here = []
                    for o in ([a["options"][0]] if pooled else a["options"]):
                        if busy_r and any((r, d, q) in busy_r for r in P["options"][o]["rooms"] for q in span): continue
                        v = m.NewBoolVar(""); mine.append(v); here.append(v); X.append((v, a, d, p, o, k)); Xy.append(y); Xk.append((a["id"], ui, d, p, o))
                        daily.setdefault((a["cls"], a["comp"], a["batch"], d), []).append(v)
                        if y is not None and not t_ok: m.AddImplication(v, y)        # outside the teacher's hours: only with a substitute
                        if relax and P["options"][o].get("virtual"):
                            comp_cost.append((VIRT_W * k + 25 * int(o.rsplit(" ", 1)[-1])) * v)
                        if soft:
                            cost.append(500 * len(broken) * v)
                            cost.append(v * sum(6 * (len(per) - 1 - q) if low else weight * q for q in span))
                        for q in span:
                            endall.setdefault((a["cls"], a["batch"], d, q), []).append((bool(re.search(ACTIVITY, c["name"] + " " + c["display"], re.I)), v))
                            if soft:
                                rank = -1 if low else 99 if c["type"] == "Laboratory" else c.get("credits", c["periods"])
                                late.setdefault((a["cls"], a["batch"], d, q), []).append((rank, v))
                            if not sub_ok:
                                for f in a["faculty"]: fac.setdefault((f, d, q), []).append(v); facj.setdefault((f, d, q), []).append((jk, v))
                            if pooled: sets.setdefault((pool_key, d, q), []).append(v)
                            else:
                                for r in P["options"][o]["rooms"]: room.setdefault((r, d, q), []).append(v)
                            cls.setdefault((a["cls"], d, q), {}).setdefault(a["batch"], []).append(v)
                    if relax and y is not None and here:
                        tv = m.NewBoolVar(""); m.Add(tv >= sum(here) - y)           # the real teachers are busy here unless a substitute teaches
                        for q in span:
                            for f in a["faculty"]: fac.setdefault((f, d, q), []).append(tv); facj.setdefault((f, d, q), []).append((jk, tv))
            if not mine:
                if partial: continue          # cannot be placed at all: it simply stays unplaced
                return None, dict(status="INFEASIBLE", sessions=[], proven=True, reason=f"{a['id']}: no valid slot (check availability, block length and your rules)")
            if partial:
                # a session may stay unplaced at a price; activity subjects are given up before real classes
                skip = m.NewBoolVar(""); m.AddExactlyOne(mine + [skip]); skips.append(skip); skipw.append(SKIP_W * k if relax else (400 if low else 1000) * k)
            else: m.AddExactlyOne(mine)
    batches = {}
    for a in P["assignments"]:
        if a["batch"]:
            batches.setdefault(a["cls"], set()).add(a["batch"])
    # a class can only rotate its batches over different labs if it has at least as many different labs as batches
    must_differ = {cl: len({a["comp"] for a in P["assignments"] if a["cls"] == cl and a["batch"] and P["components"][a["comp"]]["type"] == "Laboratory"}) >= len(bs)
                   for cl, bs in batches.items()}
    labs = {}
    for v, a, d, p, o, k in X:
        if P["components"][a["comp"]]["type"] == "Laboratory":
            labs.setdefault((a["cls"], a["batch"], d, p, k), []).append((a["comp"], v, joint_key(P, a)))
    for (c, b, d, p, k), entries in labs.items():
        peers = batches[c] - {b}
        for comp, v, jk_v in entries:
            for other in peers:
                other_entries = labs.get((c, other, d, p, k), [])
                matching = [w for _, w, _ in other_entries]
                if relax:
                    u = m.NewBoolVar(""); m.Add(v <= sum(matching) + u); comp_cost.append(UNPAIR_W * k * u); unpair.append((v, u))
                else: m.Add(v <= sum(matching))
                if b < other:
                    for other_comp, w, jk_w in other_entries:
                        if other_comp == comp and not (jk_v and jk_v == jk_w):
                            # Institution rule: while one batch has a lab, the other batch must have a DIFFERENT lab.
                            if must_differ.get(c) and not relax and P.get("lab_differ", True): m.AddBoolOr([v.Not(), w.Not()])
                            elif soft:
                                same_lab = m.NewBoolVar("")
                                m.AddMultiplicationEquality(same_lab, [v, w])
                                cost.append((5000 if relax else 10000) * same_lab)
    for items in facj.values():
        terms, groups = [], {}
        for key, v in items:
            if key is None: terms.append(v)
            else: groups.setdefault(key, []).append(v)
        for vs in groups.values():
            if len(vs) == 1: terms.append(vs[0])
            else:
                g = m.NewBoolVar(""); m.AddMaxEquality(g, vs); terms.append(g)      # the same teachers teaching both batches together count once
        if len(terms) > 1: m.AddAtMostOne(terms)
    if pooled:
        # Rooms are a shared pool: for every group of rooms G, sessions that can only use rooms of G need at most |G| at once.
        keys = {k for k, _, _ in sets}; byslot = {}
        for (k, d, q), vs in sets.items(): byslot.setdefault((d, q), []).append((k, vs))
        for lst in byslot.values():
            for G in keys:
                vs = [v for k, l in lst if k <= G for v in l]
                if len(vs) > len(G):
                    if len(G) == 1: m.AddAtMostOne(vs)
                    else: m.Add(sum(vs) <= len(G))
    else:
        for v in room.values(): m.AddAtMostOne(v)
    for g in cls.values():
        whole = g.get("", [])
        for b in [b for b in g if b] or [""]: m.AddAtMostOne(whole + (g[b] if b else []))
    for (c_, comp_, b_, d_), vs in daily.items():
        if P["components"][comp_]["type"] != "Laboratory" or one_per_day:
            m.Add(sum(vs) <= theory_cap(P, comp_))
    floor = P.get("min_per_day", MIN_PER_DAY) or 0
    for c, b in groups_of(P["assignments"]):
        have = sum(P["components"][a["comp"]]["periods"] for a in P["assignments"] if a["cls"] == c and a["batch"] in ("", b))
        fl = floor
        if have < fl * len(D):
            if not relax: return None, dict(status="INFEASIBLE", sessions=[], proven=True, reason=f"{b or c} has {have} periods a week, but {floor} a day over {len(D)} days needs {floor*len(D)}. Lower 'Minimum periods per day' on the Generate step")
            fl = have // len(D)
        if fl:
            for d in D:
                day = sum(v for q in range(len(per)) for key, vs in cls.get((c, d, q), {}).items() if key in ("", b) for v in vs)
                if relax:
                    short = m.NewIntVar(0, fl, ""); m.Add(day + short >= fl); comp_cost.append(FLOOR_W * short)
                else: m.Add(day >= fl)
    for r in rules:
        if r["type"] != "max_per_day": continue
        for vs in R.daily_groups(r, [(a, d, k, v * k) for v, a, d, p, o, k in X], P).values():
            if r["hard"]: m.Add(sum(vs) <= r["max"])
            elif soft:
                over = m.NewIntVar(0, 1000, ""); m.Add(over >= sum(vs) - r["max"]); cost.append(500 * over)
    for r in rules:
        if r["type"] == "max_consecutive":
            n = r["max"]
            for f in R.teacher_scope(r, P):
                for d in D:
                    occ = [sum(fac.get((f, d, q), [])) for q in range(len(per))]
                    for q0 in range(len(per) - n):
                        win = sum(occ[q0:q0 + n + 1])
                        if r["hard"]: m.Add(win <= n)
                        elif soft:
                            over = m.NewBoolVar(""); m.Add(win <= n + over * (n + 1)); cost.append(500 * over)
        elif r["type"] == "max_days":
            used_all = []
            for f in R.teacher_scope(r, P):
                used = []
                for d in D:
                    vs = [v for q in range(len(per)) for v in fac.get((f, d, q), [])]
                    u = m.NewBoolVar("")
                    for v in vs: m.AddImplication(v, u)
                    used.append(u)
                if not any(fac.get((f, d, q)) for d in D for q in range(len(per))): continue
                if r["hard"]: m.Add(sum(used) <= r["max"])
                elif soft:
                    over = m.NewIntVar(0, len(D), ""); m.Add(over >= sum(used) - r["max"]); cost.append(800 * over)
    if P.get("end_hard", True):
        # Skill lab, mini project, NSS/PE/Yoga etc. must be the LAST thing of the day for the class/batch: no normal period after them.
        for c_, b_ in groups_of(P["assignments"]):
            for d in D:
                seen = None
                for q in range(len(per)):
                    items = [x for key in {"", b_} for x in endall.get((c_, key, d, q), [])]
                    normal = [v for act, v in items if not act]
                    if seen is not None and normal:
                        if relax:       # never give up: breaking it costs a lot, but the block is still placed WHOLE
                            viol = m.NewBoolVar(""); m.Add(sum(normal) + seen <= 1 + viol); comp_cost.append(30000 * viol)
                        else:
                            for v in normal: m.AddImplication(v, seen.Not())
                    now = m.NewBoolVar("")
                    for act, v in items:
                        if act: m.AddImplication(v, now)
                    if seen is not None: m.AddImplication(seen, now)
                    seen = now
    peak = m.NewIntVar(0, len(per), "peak") if soft else None
    for f, info in P["faculty"].items():
        for d in D:
            load = sum(v for q in range(len(per)) for v in fac.get((f, d, q), []))
            if peak is not None: m.Add(load <= peak)
            if info["day"]: m.Add(load <= info["day"])
    if soft:
        def any_of(vs):
            b = m.NewBoolVar("")
            if vs: m.AddMaxEquality(b, vs)
            else: m.Add(b == 0)
            return b
        for c in {a["cls"] for a in P["assignments"]}:
            for d in D:
                occ = [any_of([v for l in cls.get((c, d, q), {}).values() for v in l]) for q in range(len(per))]
                for q in range(1, len(per) - 1):
                    gap = m.NewBoolVar(""); m.Add(gap >= any_of(occ[:q]) + any_of(occ[q+1:]) - 1 - occ[q]); cost.append(10 * gap)
        # Order within a day: labs, then theory by credits, then end-of-day subjects.
        ranks = sorted({r for vs in late.values() for r, _ in vs if r >= 0})
        for c, b in groups_of(P["assignments"]):
            for d in D:
                day = [[x for key in {"", b} for x in late.get((c, key, d, q), [])] for q in range(len(per))]
                order = [(lambda r: r < 0, lambda r: r >= 0, 12000)]
                order += [(lambda r, h=h: 0 <= r < h, lambda r, h=h: r >= h, 100) for h in ranks[1:]]
                for early, later, weight in order:
                    seen = []
                    for q in range(len(per)):
                        now = [v for r, v in day[q] if later(r)]
                        if seen and now:
                            bad = m.NewBoolVar(""); m.Add(bad >= sum(now) + any_of(seen) - 1); cost.append(weight * bad)
                        seen += [v for r, v in day[q] if early(r)]
        m.Minimize(sum(cost) + 5 * peak)
    if relax:        # every distinct extra room that is needed at all costs extra, so as few as possible are asked for
        byroom = {}
        for v, a, d, p, o, k in X:
            if P["options"][o].get("virtual"): byroom.setdefault(o, []).append(v)
        for o, vs in byroom.items():
            used = m.NewBoolVar(""); m.AddMaxEquality(used, vs); comp_cost.append(ROOM_W * used)
    info = dict(X=X, Xy=Xy, Xk=Xk, lows=lows, skips=skips, ysub=ysub, unpair=unpair)
    if partial:
        info["unplaced"] = sum(s * w for s, w in zip(skips, skipw))
        if relax:
            info["compromise"] = info["unplaced"] + sum(comp_cost)
            m.Minimize(info["compromise"] + (sum(cost) + 5 * peak if soft else 0))
        elif not soft: m.Minimize(info["unplaced"])
    return m, info


def assign_rooms(P, sessions):
    """Second step of the pooled model: give every session a concrete room (small CP-SAT). None if impossible."""
    A = {a["id"]: a for a in P["assignments"]}
    m = cp_model.CpModel(); use = {}; pick = []
    for x in sessions:
        vs = []
        for o in A[x["assign"]]["options"]:
            v = m.NewBoolVar(""); vs.append((o, v))
            for q in range(x["start"], x["start"] + x["length"]):
                for r in P["options"][o]["rooms"]: use.setdefault((r, x["day"], q), []).append(v)
        m.AddExactlyOne([v for _, v in vs]); pick.append(vs)
    for v in use.values(): m.AddAtMostOne(v)
    S = cp_model.CpSolver(); S.parameters.max_time_in_seconds = 20; S.parameters.num_workers = 1
    if S.Solve(m) not in (cp_model.OPTIMAL, cp_model.FEASIBLE): return None
    return [next(o for o, v in vs if S.Value(v)) for vs in pick]


def _sessions(X, S, pooled, P):
    ses = [dict(assign=a["id"], day=d, start=p, length=k, option=o) for v, a, d, p, o, k in X if S.Value(v)]
    if pooled:
        rooms = assign_rooms(P, ses)
        if rooms is None: return None
        for x, o in zip(ses, rooms): x["option"] = o
    return ses


def _solver(seconds, seed):
    S = cp_model.CpSolver(); S.parameters.max_time_in_seconds = max(1.0, seconds)
    S.parameters.random_seed = seed; S.parameters.num_workers = _workers()
    if _memory_mb(): S.parameters.max_memory_in_mb = _memory_mb()
    return S


def _solve_mode(P, seconds, seed, one_per_day, rules, pooled, t0, phase1=None):
    left = lambda: seconds - (time.time() - t0)
    # Step 1: hard constraints only. Stops at the first timetable, so soft preferences cannot get in the way.
    m, info = _build(P, one_per_day, rules, False, pooled)
    if m is None: return info
    X = info["X"]
    S = _solver(phase1 if phase1 else 0.7 * left(), seed); st = S.Solve(m); name = S.StatusName(st)
    if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        if name == "INFEASIBLE":
            reason = "The solver proved that these rooms, teachers and settings cannot all fit together. Use 'Find out why' to see which one to change."
        else:
            reason = f"No timetable found in {round(time.time() - t0)}s. The data is probably over-booked (lab rooms are the usual cause). Use 'Find out why' to see which resource to add or relax."
        return dict(status=name, sessions=[], reason=reason, proven=name == "INFEASIBLE", diagnose=True)
    first = _sessions(X, S, pooled, P)
    if first is None: return dict(retry=True)
    best = dict(status="FEASIBLE", objective=None, seconds=round(time.time() - t0, 1), sessions=first, end_of_day=sorted(info["lows"]))
    # Step 2: improve the timetable (preferences: labs early, no gaps, ...) starting from the first one.
    if left() >= 4:
        hint = [S.Value(v) for v, *_ in X]
        del m, S, X, info; gc.collect()          # free the first model before the second one is built (low-RAM servers)
        m2, info2 = _build(P, one_per_day, rules, True, pooled)
        for (v, *_), h in zip(info2["X"], hint): m2.AddHint(v, h)
        S2 = _solver(left(), seed)
        try: S2.parameters.repair_hint = True
        except Exception: pass
        st2 = S2.Solve(m2)
        if st2 in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            better = _sessions(info2["X"], S2, pooled, P)
            if better: best.update(status=S2.StatusName(st2), objective=S2.ObjectiveValue(), sessions=better, end_of_day=sorted(info2["lows"]))
    best["seconds"] = round(time.time() - t0, 1)
    return best


def solve(P, seconds=60, seed=1, one_per_day=True, rules=(), phase1=None):
    t0 = time.time()
    pooled = all(len(P["options"][o]["rooms"]) == 1 for a in P["assignments"] for o in a["options"])
    res = None
    for pool in ([True, False] if pooled else [False]):
        res = _solve_mode(P, seconds, seed, one_per_day, rules, pool, t0, phase1)
        if not res.get("retry"): return res
    return dict(status="UNKNOWN", sessions=[], reason="Rooms could not be assigned to the sessions found", diagnose=True)


def diagnose(P, one_per_day=True, rules=(), seconds=10):
    """Try each relaxation on its own (hard constraints only, short time) and report which ones make a timetable possible."""
    hard = [r for r in rules if r["hard"]]
    def feasible(Q, one, rl):
        pooled = all(len(Q["options"][o]["rooms"]) == 1 for a in Q["assignments"] for o in a["options"])
        m, info = _build(Q, one, rl, False, pooled)
        if m is None: return "infeasible"
        S = _solver(seconds, 1); st = S.Solve(m)
        return "yes" if st in (cp_model.OPTIMAL, cp_model.FEASIBLE) else "infeasible" if st == cp_model.INFEASIBLE else "unknown"
    def extra_lab(Q):
        n = "Extra lab room"; Q["options"][n] = dict(rooms=[n], type="Laboratory", cap=10**6)
        for a in Q["assignments"]:
            if a["options"] and all(Q["options"][o]["type"] == "Laboratory" for o in a["options"]): a["options"] = a["options"] + [n]
    def no_floor(Q): Q["min_per_day"] = 0
    def no_avail(Q):
        for f in Q["faculty"].values(): f["windows"] = []; f["day"] = None
    has_lab = any(a["options"] and all(P["options"][o]["type"] == "Laboratory" for o in a["options"]) for a in P["assignments"])
    plan = []
    if has_lab: plan.append(("Add one more lab room", extra_lab, one_per_day, rules, "Add another Laboratory row on the Setup sheet (or move some lab periods elsewhere)."))
    if (P.get("min_per_day", MIN_PER_DAY) or 0): plan.append(("Set 'Minimum periods per day' to 0", no_floor, one_per_day, rules, "Lower the minimum on the Generate step."))
    if one_per_day: plan.append(("Allow a subject more than once a day", lambda Q: None, False, rules, "Untick 'Each subject at most once a day'."))
    if any(f["windows"] or f["day"] for f in P["faculty"].values()): plan.append(("Ignore teacher availability and daily caps", no_avail, one_per_day, rules, "Widen teacher availability or raise their daily caps."))
    if hard: plan.append(("Drop your 'Must' rules", lambda Q: None, one_per_day, [], "Change some 'Must' rules to 'Prefer'."))
    base = feasible(copy.deepcopy(P), one_per_day, rules)
    tests = []
    for label, fn, one, rl, advice in plan:
        Q = copy.deepcopy(P); fn(Q)
        tests.append(dict(label=label, result=feasible(Q, one, rl), advice=advice))
    notes = [i["message"] for i in capacity_notes(P)]
    return dict(base=base, tests=tests, notes=notes)


def unplaced_report(P, sessions):
    got = {}
    for x in sessions: got[x["assign"]] = got.get(x["assign"], 0) + x["length"]
    out = []
    for a in P["assignments"]:
        comp = P["components"][a["comp"]]; miss = comp["periods"] - got.get(a["id"], 0)
        if miss > 0:
            out.append(dict(assign=a["id"], cls=a["cls"], batch=a["batch"].split("-")[-1] if a["batch"] else "", subject=comp["display"],
                            type=comp["type"], missing=miss, faculty=[P["faculty"][f]["name"] for f in a["faculty"]]))
    return out


def solve_partial(P, rules, seconds, seed):
    """Always succeeds: places as many periods as possible (never a clash). Real classes are kept before activity subjects."""
    t0 = time.time(); left = lambda: seconds - (time.time() - t0)
    pooled = all(len(P["options"][o]["rooms"]) == 1 for a in P["assignments"] for o in a["options"])
    for pool in ([True, False] if pooled else [False]):
        m, info = _build(P, False, rules, False, pool, partial=True)
        if m is None: continue
        S = _solver(0.6 * left(), seed); st = S.Solve(m)
        if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE): continue
        best = _sessions(info["X"], S, pool, P)
        if best is None: continue
        status = "PARTIAL"; limit = int(S.ObjectiveValue()); hint = [S.Value(v) for v, *_ in info["X"]]; hs = [S.Value(v) for v in info["skips"]]
        if left() >= 4:
            m2, info2 = _build(P, False, rules, True, pool, partial=True)
            m2.Add(info2["unplaced"] <= limit)          # keep what step 1 achieved, then improve the look
            for (v, *_), h in zip(info2["X"], hint): m2.AddHint(v, h)
            for v, h in zip(info2["skips"], hs): m2.AddHint(v, h)
            S2 = _solver(left(), seed)
            if S2.Solve(m2) in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                better = _sessions(info2["X"], S2, pool, P)
                if better: best = better; info = info2
        return dict(status=status, sessions=best, end_of_day=sorted(info["lows"]), seconds=round(time.time() - t0, 1))
    return dict(status="UNKNOWN", sessions=[], reason="No timetable could be built")


def _virtual(P, n):
    """Extra rooms that exist only on paper, so nothing is ever double-booked when real rooms run out."""
    out = {}
    for typ, label in (("Laboratory", "Extra Lab"), ("Classroom", "Extra Room")):
        i = 0
        while sum(1 for o in out.values() if o["type"] == typ) < n:
            i += 1; name = f"{label} {i}"
            if name not in P["options"]: out[name] = dict(rooms=[name], type=typ, cap=10**6, virtual=True)
    return out


def ensure_rooms(P):
    """An assignment with no suitable room (too few seats, wrong type, bad pin) must never crash or block the solver:
    it gets a virtual room that is flagged in the result. Works on a copy."""
    if all(a["options"] for a in P["assignments"]): return P
    P = copy.deepcopy(P)
    for typ, name in (("Laboratory", "Extra Lab 1"), ("Classroom", "Extra Room 1")):
        P["options"].setdefault(name, dict(rooms=[name], type=typ, cap=10**6, virtual=True))
    for a in P["assignments"]:
        if not a["options"]:
            lab = P["components"][a["comp"]]["type"] == "Laboratory"
            a["options"] = ["Extra Lab 1" if lab else "Extra Room 1"]
    return P


def opts_virtual(P, x): return P["options"].get(x["option"], {}).get("virtual", False)


def keep_whole(P, a):
    """Lab sessions and activity blocks (skill lab, mini project, NSS/PE/Yoga ...) must stay in one continuous block."""
    comp = P["components"][a["comp"]]
    return comp["type"] == "Laboratory" or bool(re.search(ACTIVITY, comp["name"] + " " + comp["display"], re.I))


def complete(P, sessions, seconds=20, seed=1):
    """Guaranteed last step. Places every period that is still missing without any class, room or teacher clash:
    a room that is free if there is one, else a virtual 'Extra' room; the real teacher if free, else a session marked
    'substitute needed' (it is left out of that teacher's own timetable). Returns (all sessions, fixes, extra options, still missing)."""
    A = {a["id"]: a for a in P["assignments"]}; per = P["periods"]; D = P["days"]; nq = len(per)
    got = {}
    for x in sessions: got[x["assign"]] = got.get(x["assign"], 0) + x["length"]
    todo = []
    for a in P["assignments"]:
        c = P["components"][a["comp"]]; miss = c["periods"] - got.get(a["id"], 0)
        if miss > 0: todo.append((a, c["block"], miss))
    if not todo and not any(opts_virtual(P, x) for x in sessions): return sessions, [], {}, []
    n_units = sum(-(-m // k) for _, k, m in todo)
    extra = _virtual(P, max(2, min(8, n_units)))
    opts = dict(P["options"]); opts.update(extra)
    room_busy, fac_busy, cls_busy = set(), set(), {}
    for x in sessions:
        a = A[x["assign"]]
        for q in range(x["start"], x["start"] + x["length"]):
            for r in opts[x["option"]]["rooms"]: room_busy.add((r, x["day"], q))
            if not x.get("sub"):
                for f in a["faculty"]: fac_busy.add((f, x["day"], q))
            cls_busy.setdefault((a["cls"], x["day"], q), set()).add(a["batch"])
    sday = {}
    for x in sessions:
        a_ = A[x["assign"]]; kk = (a_["cls"], a_["comp"], a_["batch"], x["day"]); sday[kk] = sday.get(kk, 0) + 1
    fday = {}
    for x in sessions:
        if not x.get("sub"):
            for f in A[x["assign"]]["faculty"]: fday[(f, x["day"])] = fday.get((f, x["day"]), 0) + x["length"]
    def cls_free(a, d, q):
        s = cls_busy.get((a["cls"], d, q), set()); b = a["batch"]
        return not s or (b != "" and "" not in s and b not in s)

    def attempt(split, once=True):
        # split False: whole blocks.  split 1: a lab / activity block becomes its two largest pieces (3 -> 2+1, 4 -> 2+2), theory single periods.
        # split True: single periods (last resort).  A period is only ever left out when the class has no free period at all.
        units = []
        for a, k, miss in todo:
            whole = k > 1 and keep_whole(P, a)
            lab = whole and P["components"][a["comp"]]["type"] == "Laboratory" and not re.search(ACTIVITY, P["components"][a["comp"]]["name"] + " " + P["components"][a["comp"]]["display"], re.I)
            if not whole and split: units += [(a, 1, True)] * miss                                   # theory: single periods are the last resort
            elif split and not lab: units += [(a, (k + 1) // 2, True), (a, k // 2, True)] * (miss // k) + ([(a, miss % k, True)] if miss % k else [])    # activity: two big pieces
            else: units += [(a, k, False)] * (miss // k) + ([(a, miss % k, True)] if miss % k else [])                                                  # labs: ALWAYS in one go
        m = cp_model.CpModel(); V = []; cost = []; room = {}; fac = {}; cls = {}; load = {}; perday = {}; lost = []; skipv = []
        for u, (a, k, sp) in enumerate(units):
            typ = "Laboratory" if P["components"][a["comp"]]["type"] == "Laboratory" else "Classroom"
            choices = list(a["options"]) + [o for o, v in extra.items() if v["type"] == typ]
            mine = []
            for d in D:
                for p in range(nq - k + 1):
                    span = range(p, p + k)
                    if crosses_break(per, p, k) or not all(cls_free(a, d, q) for q in span): continue
                    free_t = all((f, d, q) not in fac_busy and allowed(P["faculty"][f], d, per[q]) for f in a["faculty"] for q in span)
                    for o in choices:
                        if any((r, d, q) in room_busy for r in opts[o]["rooms"] for q in span): continue
                        for sub in ((0, 1) if free_t and a["faculty"] else (1,) if a["faculty"] else (0,)):
                            v = m.NewBoolVar(""); mine.append(v); V.append((v, u, a, d, p, k, o, sub, sp))
                            if once and P["components"][a["comp"]]["type"] != "Laboratory": perday.setdefault((a["cls"], a["comp"], a["batch"], d), []).append(v)
                            cost.append(v * ((nq - p if keep_whole(P, a) and re.search(ACTIVITY, P["components"][a["comp"]]["name"] + " " + P["components"][a["comp"]]["display"], re.I) else p) + ((60 + 25 * int(o.rsplit(" ", 1)[-1])) if opts[o].get("virtual") else 0) + (300 * k if sub else 0) + (40 if sp else 0)))
                            for q in span:
                                for r in opts[o]["rooms"]: room.setdefault((r, d, q), []).append(v)
                                if not sub:
                                    for f in a["faculty"]: fac.setdefault((f, d, q), []).append(v); load.setdefault((f, d), []).append(v)
                                cls.setdefault((a["cls"], d, q), {}).setdefault(a["batch"], []).append(v)
            if not mine: lost.append((a, k)); continue                      # this one has no free place; the others are still placed
            sk = m.NewBoolVar(""); m.AddExactlyOne(mine + [sk]); skipv.append((sk, a, k)); cost.append(10 ** 6 * k * sk)
        for g in (room, fac):
            for vs in g.values(): m.AddAtMostOne(vs)
        for (c_, comp_, b_, d_), vs in perday.items(): m.Add(sum(vs) <= max(0, theory_cap(P, comp_) - sday.get((c_, comp_, b_, d_), 0)))
        for (f, d), vs in load.items():
            cap = P["faculty"][f]["day"]
            if cap: m.Add(sum(vs) <= max(0, cap - fday.get((f, d), 0)))
        for g in cls.values():
            whole = g.get("", [])
            for b in [b for b in g if b] or [""]: m.AddAtMostOne(whole + (g[b] if b else []))
        m.Minimize(sum(cost))
        S = cp_model.CpSolver(); S.parameters.max_time_in_seconds = seconds; S.parameters.random_seed = seed; S.parameters.num_workers = _workers()
        if S.Solve(m) not in (cp_model.OPTIMAL, cp_model.FEASIBLE): return None
        lost += [(a, k) for sk, a, k in skipv if S.Value(sk)]
        return [dict(assign=a["id"], day=d, start=p, length=k, option=o, late=True, **(dict(sub=True) if sub else {}), **(dict(split=True) if sp else {}),
                     **(dict(virtual=True) if opts[o].get("virtual") else {})) for v, u, a, d, p, k, o, sub, sp in V if S.Value(v)], lost
    best = None
    for split_, once_ in (((False, True), (1, True), (True, True), (False, False), (1, False), (True, False)) if todo else ()):
        r = attempt(split_, once_)
        if r is not None and (best is None or sum(k for _, k in r[1]) < sum(k for _, k in best[1])): best = r
        if best is not None and not best[1]: break
    if todo and best is None: return sessions, [], {o: opts[o] for o in {x['option'] for x in sessions if opts[x['option']].get('virtual')}}, todo
    new, lost_units = best if todo else ([], [])
    still = []
    for a_, k_ in lost_units:
        for i_, (b_, kk_, mm_) in enumerate(still):
            if b_ is a_: still[i_] = (b_, kk_, mm_ + k_); break
        else: still.append((a_, 1, k_))
    hm = lambda x: f"{x['day'][:3]} P{x['start']+1}" + (f"-P{x['start']+x['length']}" if x["length"] > 1 else "")
    name = lambda a: f"{a['cls']}{' ' + a['batch'].split('-')[-1] if a['batch'] else ''} {P['components'][a['comp']]['display']}"
    fixes, used = [], {}
    for x in sessions + new:
        if opts[x["option"]].get("virtual"): used.setdefault(x["option"], []).append(f"{name(A[x['assign']])} ({hm(x)})")
    for x in new:
        a = A[x["assign"]]
        if x.get("sub"):
            who = ", ".join(P["faculty"][f]["name"] for f in a["faculty"])
            fixes.append(dict(kind="teacher", text=f"{name(a)} on {hm(x)}: {who} is already teaching or not available then. A substitute or an extra teacher is needed for this period; it is left out of {who}'s own timetable."))
    peak = {}
    for x in sessions + new:
        if opts[x["option"]].get("virtual"):
            for q in range(x["start"], x["start"] + x["length"]): peak.setdefault((opts[x["option"]]["type"], x["day"], q), set()).add(x["option"])
    for typ, what in (("Laboratory", "lab room"), ("Classroom", "classroom")):
        n = max([len(v) for k, v in peak.items() if k[0] == typ], default=0)
        if n: fixes.insert(0, dict(kind="summary", text=f"Add at least {n} more {what}{'s' if n > 1 else ''} to fit everything with real rooms."))
    for o, items in sorted(used.items()):
        what = "lab room" if opts[o]["type"] == "Laboratory" else "classroom"
        fixes.insert(0, dict(kind="room", text=f"'{o}' is a {what} that does not exist yet. It is used for: " + "; ".join(items) + f". Add a real {what} (or free one up) to remove it."))
    if any(x.get("split") for x in new):
        fixes.append(dict(kind="split", text="Some multi-period sessions were split into single periods because no free block was long enough: " + "; ".join(sorted({name(A[x['assign']]) for x in new if x.get('split')}))))
    return sessions + new, fixes, {o: opts[o] for o in used}, still


def with_virtual(P, n_lab=4, n_room=1):
    """Copy of the problem in which every assignment may also use a few virtual 'Extra' rooms (at a price in the solver)."""
    Q = copy.deepcopy(P); extra = {}
    for typ, label, n in (("Laboratory", "Extra Lab", n_lab), ("Classroom", "Extra Room", n_room)):
        for i in range(1, n + 1):
            name = f"{label} {i}"
            if name not in Q["options"]: extra[name] = dict(rooms=[name], type=typ, cap=10 ** 6, virtual=True)
    Q["options"].update(extra)
    for a in Q["assignments"]:
        typ = "Laboratory" if Q["components"][a["comp"]]["type"] == "Laboratory" else "Classroom"
        a["options"] = list(dict.fromkeys(list(a["options"]) + [o for o, v in Q["options"].items() if v.get("virtual") and v["type"] == typ]))
    return Q


def _relaxed_sessions(info, S, P):
    late = {id(v) for v, u in info["unpair"] if S.Value(u)}
    out = []
    for (v, a, d, p, o, k), y in zip(info["X"], info["Xy"]):
        if not S.Value(v): continue
        x = dict(assign=a["id"], day=d, start=p, length=k, option=o)
        if y is not None and S.Value(y): x["sub"] = True
        if P["options"][o].get("virtual"): x["virtual"] = True
        if id(v) in late: x["late"] = True
        out.append(x)
    return out


def fit_activity_blocks(P):
    """An activity block (mini project, skill lab, NSS ...) can only be the LAST thing of the day if it fits in the last stretch of the day
    (3 periods after the lunch break). A longer block is planned as equal shorter sessions (4 -> 2+2), each at the end of a day."""
    per = P["periods"]; nq = len(per); run = 0
    for k in range(1, nq + 1):
        if crosses_break(per, nq - k, k): break
        run = k
    out = None
    for cid, c in P["components"].items():
        if re.search(ACTIVITY, c["name"] + " " + c["display"], re.I) and c["block"] > run >= 1:
            b = max([d for d in range(1, run + 1) if c["periods"] % d == 0] or [1])
            if b != c["block"]:
                if out is None: out = copy.deepcopy(P)
                out["components"][cid]["block"] = b
    return out or P


def lns_repair(P, rules, sessions, seconds, seed):
    """Improves a finished plan by RE-PLANNING instead of only filling gaps. A class and (up to two) classes sharing its teachers are
    planned again from scratch while every other class stays exactly as it is (their teachers and rooms stay busy). The new plan is
    accepted only if it is better and no clash was added. Phase 1 places periods that are still missing. Phase 2 removes invented
    resources: sessions that use an 'Extra' room or a substitute are re-planned with REAL rooms and teachers only.
    Lab and activity blocks stay whole. P is the relaxed problem (it already has the extra rooms)."""
    t0 = time.time(); left = lambda: seconds - (time.time() - t0)
    A = {a["id"]: a for a in P["assignments"]}
    isv = lambda x: bool(x.get("sub") or (P["options"].get(x["option"]) or {}).get("virtual"))
    lost = lambda ss: sum(u["missing"] for u in unplaced_report(P, ss))
    virt = lambda ss: sum(x["length"] for x in ss if isv(x))
    bad = lambda ss: sum(1 for b in verify(P, ss) if b["kind"] != "repeat")
    worth = lambda ss: 1000 * lost(ss) + virt(ss)
    cur = list(sessions); cur_w, cur_bad = worth(cur), bad(cur)

    def replan(k0, teachers, real_only, n):
        nonlocal cur, cur_w, cur_bad
        share = {}
        for a in P["assignments"]:
            if a["cls"] != k0 and teachers & set(a["faculty"]): share[a["cls"]] = share.get(a["cls"], 0) + 1
        group = {k0} | {k for k, _ in sorted(share.items(), key=lambda kv: -kv[1])[:2]}
        keep = [x for x in cur if A[x["assign"]]["cls"] not in group]
        busy_f, busy_r = set(), set()
        for x in keep:
            for q in range(x["start"], x["start"] + x["length"]):
                for r in P["options"][x["option"]]["rooms"]: busy_r.add((r, x["day"], q))
                if not x.get("sub"):
                    for f in A[x["assign"]]["faculty"]: busy_f.add((f, x["day"], q))
        Q = copy.deepcopy(P); Q["assignments"] = [a for a in Q["assignments"] if a["cls"] in group]
        if real_only:
            for a in Q["assignments"]: a["options"] = [o for o in a["options"] if not Q["options"][o].get("virtual")]
        Q["busy_fac"], Q["busy_room"] = busy_f, busy_r
        m, info = _build(Q, False, rules, False, False, relax=True, allow_sub=False)
        if m is None: return
        S = _solver(max(4, min(left(), seconds / 3)), seed + n)
        if S.Solve(m) in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            new = keep + _relaxed_sessions(info, S, Q); nw, nb = worth(new), bad(new)
            if nw < cur_w and nb <= cur_bad: cur, cur_w, cur_bad = new, nw, nb
        m = S = info = Q = None; gc.collect()

    tries = {}
    while lost(cur) and left() > 8:                                    # phase 1: periods that are still missing
        miss = unplaced_report(P, cur); by = {}
        for u in miss: by[u["cls"]] = by.get(u["cls"], 0) + u["missing"]
        order = [k for k, _ in sorted(by.items(), key=lambda kv: -kv[1]) if tries.get(k, 0) < 3]
        if not order: break
        k0 = order[0]; tries[k0] = tries.get(k0, 0) + 1
        replan(k0, {f for u in miss if u["cls"] == k0 for f in A[u["assign"]]["faculty"]}, False, tries[k0])
    done = set()
    while virt(cur) and left() > 8:                                    # phase 2: replace invented rooms / substitutes by real ones
        by = {}
        for x in cur:
            if isv(x): k = A[x["assign"]]["cls"]; by[k] = by.get(k, 0) + x["length"]
        order = [k for k, _ in sorted(by.items(), key=lambda kv: -kv[1]) if k not in done]
        if not order: break
        k0 = order[0]; done.add(k0)
        replan(k0, {f for x in cur if isv(x) and A[x["assign"]]["cls"] == k0 for f in A[x["assign"]]["faculty"]}, True, 7)
    return cur


def solve_relaxed(P, rules, seconds, seed):
    """The 'never give up' solve: ONE model that places every period and, where the real teachers and rooms cannot hold it,
    chooses the fewest compromises across the whole week at once (extra rooms, lab batches not side by side, and only if
    nothing else works, substitute-needed periods). Step 1 minimises the compromises; step 2 keeps that and makes the
    timetable look better. Returns None only if no timetable was found in time."""
    t0 = time.time(); left = lambda: seconds - (time.time() - t0)
    Q = with_virtual(P); rl = [dict(r, hard=False) for r in rules]
    chosen = None; warm = {}
    def hints(m_, info_, warm_):
        for (v, *_), key in zip(info_["X"], info_["Xk"]): m_.AddHint(v, warm_.get(key, 0))
    for allow_sub, share in ((False, 0.25), (True, 0.8)):           # a substitute teacher is the last thing to ask for
        m, info = _build(Q, False, rl, False, False, relax=True, allow_sub=allow_sub)
        if m is None: continue
        if warm: hints(m, info, warm)                              # start from the best timetable found so far and repair it
        S = _solver(max(3, share * left()), seed)
        try: S.parameters.repair_hint = True
        except Exception: pass
        if S.Solve(m) not in (cp_model.OPTIMAL, cp_model.FEASIBLE): continue
        ses = _relaxed_sessions(info, S, Q); lost = sum(u["missing"] for u in unplaced_report(Q, ses))
        mine = {key: S.Value(v) for (v, *_), key in zip(info["X"], info["Xk"])}
        if chosen is None or lost < chosen["lost"]:
            chosen = dict(lost=lost, sub=allow_sub, ses=ses, limit=int(round(S.ObjectiveValue())), lows=info["lows"], hint=mine)
        warm = mine
        if not lost: break
    if chosen is None: return None
    best, lows = chosen["ses"], chosen["lows"]
    m = S = info = None; gc.collect()
    if left() >= 4:
        m2, info2 = _build(Q, False, rl, True, False, relax=True, allow_sub=chosen["sub"])
        m2.Add(info2["compromise"] <= chosen["limit"])             # keep what step 1 achieved
        hints(m2, info2, chosen["hint"])
        S2 = _solver(left(), seed)
        try: S2.parameters.repair_hint = True
        except Exception: pass
        if S2.Solve(m2) in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            best = _relaxed_sessions(info2, S2, Q); lows = info2["lows"]
    return dict(P=Q, sessions=best, end_of_day=sorted(lows), seconds=round(time.time() - t0, 1))


def explain(P, sessions):
    """What to add so that the timetable needs only real rooms and teachers. Returns (fixes, extra options in use)."""
    A = {a["id"]: a for a in P["assignments"]}
    hm = lambda x: f"{x['day'][:3]} P{x['start']+1}" + (f"-P{x['start']+x['length']}" if x["length"] > 1 else "")
    name = lambda a: f"{a['cls']}{' ' + a['batch'].split('-')[-1] if a['batch'] else ''} {P['components'][a['comp']]['display']}"
    used, peak, fixes = {}, {}, []
    for x in sessions:
        o = P["options"][x["option"]]
        if o.get("virtual"):
            used.setdefault(x["option"], []).append(f"{name(A[x['assign']])} ({hm(x)})")
            for q in range(x["start"], x["start"] + x["length"]): peak.setdefault((o["type"], x["day"], q), set()).add(x["option"])
    for typ, what in (("Laboratory", "lab room"), ("Classroom", "classroom")):
        n = max([len(v) for k, v in peak.items() if k[0] == typ], default=0)
        if n: fixes.append(dict(kind="summary", text=f"Add at least {n} more {what}{'s' if n > 1 else ''} to fit everything with real rooms."))
    for o, items in sorted(used.items()):
        what = "lab room" if P["options"][o]["type"] == "Laboratory" else "classroom"
        fixes.append(dict(kind="room", text=f"'{o}' is a {what} that does not exist yet. It is used for: " + "; ".join(items) + f". Add a real {what} (or free one up) to remove it."))
    for x in sessions:
        if x.get("sub"):
            a = A[x["assign"]]; who = ", ".join(P["faculty"][f]["name"] for f in a["faculty"])
            fixes.append(dict(kind="teacher", text=f"{name(a)} on {hm(x)}: {who} is already teaching or not available then. A substitute or an extra teacher is needed for this period; it is left out of {who}'s own timetable."))
    return fixes, {o: P["options"][o] for o in used}


def verify(P, sessions):
    """Strict, independent clash finder. Counts only REAL clashes: a class in two places, a teacher teaching two
    sessions (sessions marked 'substitute needed' are not that teacher's), a room used twice, a teacher outside
    their availability, a session outside the week or across a long break. Returns a list of dicts
    (kind, day, period, who, sessions) so each can be repaired."""
    A = {a["id"]: a for a in P["assignments"]}; per = P["periods"]; out = []
    JK = {a["id"]: joint_key(P, a) for a in P["assignments"]}
    occ = {}
    for i, x in enumerate(sessions):
        a = A.get(x["assign"])
        if a is None: out.append(dict(kind="unknown", day=x.get("day"), period=0, who=x["assign"], sessions=[i])); continue
        span = range(x["start"], x["start"] + x["length"])
        if x["day"] not in P["days"] or x["start"] < 0 or span[-1] >= len(per):
            out.append(dict(kind="outside", day=x["day"], period=x["start"], who=a["cls"], sessions=[i])); continue
        if crosses_break(per, x["start"], x["length"]): out.append(dict(kind="break", day=x["day"], period=x["start"], who=a["cls"], sessions=[i]))
        for q in span:
            for r in P["options"][x["option"]]["rooms"]: occ.setdefault(("room", r, x["day"], q), []).append(i)
            if not x.get("sub"):
                for f in a["faculty"]:
                    occ.setdefault(("teacher", f, x["day"], q), []).append(i)
                    if not allowed(P["faculty"][f], x["day"], per[q]): out.append(dict(kind="unavailable", day=x["day"], period=q, who=f, sessions=[i]))
            occ.setdefault(("class", a["cls"], x["day"], q), []).append((i, a["batch"]))
    rep_ = {}
    for i, x in enumerate(sessions):
        a = A.get(x["assign"])
        if a and x["day"] in P["days"] and P["components"][a["comp"]]["type"] != "Laboratory": rep_.setdefault((a["cls"], a["comp"], a["batch"], x["day"]), []).append(i)
    for (c_, comp_, b_, d_), ids in rep_.items():
        if len(ids) > theory_cap(P, comp_): out.append(dict(kind="repeat", day=d_, period=0, who=f"{c_} {P['components'][comp_]['display']}", sessions=ids))
    for key, items in occ.items():
        if key[0] == "class":
            bad = sorted({i for i, b in items for j, c in items if i != j and (b == "" or c == "" or b == c)})
            if bad: out.append(dict(kind="class", day=key[2], period=key[3], who=key[1], sessions=bad))
        elif key[0] == "teacher":
            if len({JK.get(sessions[i]["assign"]) or ("solo", i) for i in set(items)}) > 1: out.append(dict(kind="teacher", day=key[2], period=key[3], who=key[1], sessions=sorted(set(items))))
        elif len(items) > 1: out.append(dict(kind=key[0], day=key[2], period=key[3], who=key[1], sessions=sorted(set(items))))
    return out


def heal(P, sessions, rules=(), seconds=20, seed=1):
    """Keeps checking and repairing until no real clash is left. Step 1: any session involved in a clash is taken out and
    placed again by complete() (which cannot clash). Step 2 (optimistic): tries to remove every virtual room and
    substitute by re-planning small random groups of sessions around them. Returns (sessions, fixes, extra options, log)."""
    import random
    P = copy.deepcopy(P); t0 = time.time(); rnd = random.Random(seed); log = []
    A = {a["id"]: a for a in P["assignments"]}
    sessions, fixes, used, _ = complete(P, sessions, seconds=5, seed=seed); P["options"].update(used)   # also rebuilds the 'what to add' list
    for rnd_no in range(6):
        bad = verify(P, sessions)
        if not bad: break
        drop = set()
        for b in bad:
            ids = b["sessions"]; ids = sorted(ids, key=lambda i: (bool(sessions[i].get("late")), -i))   # keep the older sessions, re-place the newer
            drop.update(ids[1:] if len(ids) > 1 else ids)
        log.append(f"Self-check round {rnd_no + 1}: found {len(bad)} clash(es), re-placed {len(drop)} session(s)")
        sessions = [x for i, x in enumerate(sessions) if i not in drop]
        sessions, fixes, used, _ = complete(P, sessions, seconds=8, seed=seed + rnd_no); P["options"].update(used)
    def cost(ss): return sum(1 for x in ss if x.get("sub")) * 4 + sum(1 for x in ss if P["options"].get(x["option"], {}).get("virtual") or x.get("virtual"))
    best = sessions; c0 = cost(best)
    while c0 and time.time() - t0 < seconds:
        weak = [i for i, x in enumerate(best) if x.get("sub") or x.get("virtual") or P["options"].get(x["option"], {}).get("virtual")]
        focus = rnd.sample(weak, min(len(weak), 3))
        near = set(focus)
        for i in focus:
            a = A[best[i]["assign"]]
            pool = [j for j, y in enumerate(best) if j not in near and (A[y["assign"]]["cls"] == a["cls"] or set(A[y["assign"]]["faculty"]) & set(a["faculty"]))]
            near.update(rnd.sample(pool, min(len(pool), 6)))
        trial = [x for i, x in enumerate(best) if i not in near]
        for x in trial: x.pop("virtual", None)
        trial, f2, u2, left = complete(P, trial, seconds=4, seed=rnd.randint(1, 10**6))
        P["options"].update(u2)
        if not left and not verify(P, trial) and cost(trial) < cost(best): best, fixes, used = trial, f2, u2; c0 = cost(best)
    if c0:
        cand, f3, u3, left = complete(P, [], seconds=15, seed=seed)       # re-plan everything at once, real rooms and teachers first
        P["options"].update(u3)
        if not left and not verify(P, cand) and cost(cand) < c0: best, fixes, used = cand, f3, u3; c0 = cost(best); log.append("Self-check: re-planned the whole week to use fewer extra rooms/substitutes")
    if best is not sessions: log.append(f"Self-check: extra rooms/substitutes now {c0} (0 means none needed)")
    return best, fixes, used, log


def split_clashes(P, sessions, rules=(), allow_missing=False):
    """Real clashes only (from the independent verifier + the structural checks); preference notes are returned separately."""
    msgs = check(P, sessions, False, rules, allow_missing=allow_missing)
    ver = verify(P, sessions)
    notes = [m for m in msgs if "in parallel" in m or "same subject twice" in m] + [f"{b['who']} twice on {b['day']}" for b in ver if b["kind"] == "repeat"]
    real = [m for m in msgs if "in parallel" not in m and "same subject twice" not in m] + [f"{b['kind']} clash {b['who']} {b['day']} P{b['period']+1}" for b in ver if b["kind"] != "repeat"]
    return list(dict.fromkeys(real)), notes


def solve_any(P, freq_P, seconds, seed, one_per_day, rules):
    """Never gives up. Tries what you asked for, then gives up your own wishes one by one, and finally
    places as many periods as possible. A clash is never allowed at any step. Returns what was relaxed."""
    seconds = max(6.0, seconds * 0.8)          # model building, the independent checks and the repair steps also take time: keep 20% in reserve
    t0 = time.time(); left = lambda: seconds - (time.time() - t0)
    base = fit_activity_blocks(ensure_rooms(freq_P if freq_P is not None else P))
    floor = base.get("min_per_day", MIN_PER_DAY) or 0
    stages = [(base, one_per_day, list(rules), [])]; notes = []; Q = base; one = one_per_day; rl = list(rules)
    if floor:
        Q = copy.deepcopy(Q); Q["min_per_day"] = 0
        notes = notes + [f"'Minimum periods per day' ({floor}) was lowered to 0"]
        stages.append((Q, one, rl, list(notes)))
    if one:
        one = False; notes = notes + ["A lab may appear more than once on the same day (theory subjects still stay once a day)"]
        stages.append((Q, one, rl, list(notes)))
    if (base.get("min_per_day") is not None or True):
        Q = copy.deepcopy(Q); Q["lab_differ"] = False
        notes = notes + ["Two lab batches may have the same lab at the same time (the other options had no clash-free answer)"]
        stages.append((Q, one, rl, list(notes)))
    Q = copy.deepcopy(Q); Q["end_hard"] = False
    notes = notes + ["Skill lab / mini project / activity periods could not all be kept at the end of the day"]
    stages.append((Q, one, rl, list(notes)))
    if any(r["hard"] for r in rules):
        rl = [dict(r, hard=False) for r in rules]; notes = notes + ["Your 'Must' rules were treated as 'Prefer'"]
        stages.append((Q, one, rl, list(notes)))
    hopeless = any(i["severity"] == "warning" and "Not every lab can be placed" in i["message"] for i in capacity_notes(base))
    for i, (SP, so, sr, sn) in enumerate(stages):
        if hopeless or left() < max(8, 0.4 * seconds): break          # the strict tries get up to 60% of the time; the rest is kept for the global solve
        res = solve(SP, left(), seed, so, sr, phase1=max(3, seconds * (0.25 if i == 0 else 0.15))); gc.collect()
        if res.get("sessions"):
            fixes, used = [], {}
            if any(opts_virtual(SP, x) for x in res["sessions"]):
                res["sessions"], fixes, used, _ = complete(SP, res["sessions"], seconds=5, seed=seed)
            log = []
            if verify(SP, res["sessions"]):
                res["sessions"], fixes, used, log = heal(SP, res["sessions"], sr, seconds=10, seed=seed)
            res.update(relaxed=sn, unplaced=[], fixes=fixes, extra_options=used, self_check=log, clashes=split_clashes(dict(SP, options={**SP["options"], **used}), res["sessions"], sr)[0], notes_soft=[],
                       partial_note="Every period is placed and nothing clashes. To remove the items marked below, add the rooms or teachers they name." if fixes else "")
            return res
    def via_global(secs):
        gl = solve_relaxed(base, rl, 0.6 * secs, seed)    # keeps your minimum periods per day as a goal, not a must
        if gl is None: return None
        if True:
            Q2, ss = gl["P"], gl["sessions"]; log = []
            missing = unplaced_report(Q2, ss)
            if missing or any(x.get("sub") or (Q2["options"].get(x["option"]) or {}).get("virtual") for x in ss):
                ss = lns_repair(Q2, rl, ss, 0.4 * secs, seed); missing = unplaced_report(Q2, ss)      # re-plan: whole blocks, real rooms and teachers
            if missing:                                    # the global model left something out: place it with the safety net
                ss, _, _, still = complete(Q2, ss, seconds=5, seed=seed)
                missing = unplaced_report(Q2, ss)
            if missing and left() > 12:                    # a last, wider re-plan for what is still missing (labs are never cut into single periods)
                ss = lns_repair(Q2, rl, ss, min(0.25 * secs, left() - 6), seed + 5); missing = unplaced_report(Q2, ss)
            if verify(Q2, ss):                             # independent check; repair only if it finds anything
                Q3 = copy.deepcopy(Q2); ss, _, used3, log = heal(Q3, ss, rl, seconds=5, seed=seed); Q2["options"].update(used3)
                for a in Q2["assignments"]:
                    typ = "Laboratory" if Q2["components"][a["comp"]]["type"] == "Laboratory" else "Classroom"
                    a["options"] = list(dict.fromkeys(list(a["options"]) + [o for o, v in used3.items() if v["type"] == typ]))
            fixes, used = explain(Q2, ss)
            real, soft_ = split_clashes(dict(Q2, min_per_day=0), ss, rl, bool(missing))
            rn = [n for n in notes if "Must" in n]
            if floor:
                lowdays = sum(1 for c_, b_ in groups_of(Q2["assignments"]) for d_ in Q2["days"]
                              if sum(x["length"] for x in ss if x["day"] == d_ and (lambda a: a["cls"] == c_ and a["batch"] in ("", b_))({a_["id"]: a_ for a_ in Q2["assignments"]}[x["assign"]])) < floor)
                if lowdays: rn.append(f"'Minimum periods per day' ({floor}) could not be kept on {lowdays} class-day(s), because the week is too full")
            return dict(status="COMPLETE" if not missing else "PARTIAL", sessions=ss, end_of_day=gl["end_of_day"], seconds=round(time.time() - t0, 1), relaxed=rn, fixes=fixes,
                        extra_options=used, unplaced=missing, clashes=real, notes_soft=soft_, self_check=log,
                        partial_note="Every period is placed and nothing clashes. To remove the items marked below, add the rooms or teachers they name." if not missing else
                                     "These periods fit nowhere without a clash: the class has no free period left for them.")

    def via_legacy(secs):
        res = solve_partial(Q, rl, max(5, 0.65 * secs), seed)
        placed = res.get("sessions") or []
        allx, fixes, used, still = complete(Q, placed, seconds=max(3, 0.15 * secs), seed=seed)
        Q2 = copy.deepcopy(Q); Q2["options"].update(used)
        for a in Q2["assignments"]:
            typ = "Laboratory" if Q2["components"][a["comp"]]["type"] == "Laboratory" else "Classroom"
            a["options"] = list(a["options"]) + [o for o, v in used.items() if v["type"] == typ]
        log = []
        if not still:
            allx, fixes, used2, log = heal(Q2, allx, rl, seconds=max(3, 0.15 * secs), seed=seed); used = used2 or used
            Q2["options"].update(used)
            for a in Q2["assignments"]:
                typ = "Laboratory" if Q2["components"][a["comp"]]["type"] == "Laboratory" else "Classroom"
                a["options"] = list(dict.fromkeys(list(a["options"]) + [o for o, v in used.items() if v["type"] == typ]))
        res.update(status="COMPLETE" if not still else "PARTIAL", self_check=log, sessions=allx, end_of_day=res.get("end_of_day", []), relaxed=notes, fixes=fixes, extra_options=used,
                   unplaced=unplaced_report(Q, allx) if still else [], clashes=split_clashes(Q2, allx, rl, bool(still))[0], notes_soft=split_clashes(Q2, allx, rl, bool(still))[1],
                   partial_note=("Every period is placed and nothing clashes. To remove the items marked below, add the rooms or teachers they name." if fixes else ""))
        return res

    def score(r):
        """Same price list as the global solver, so the two candidates can be compared fairly. Lower is better."""
        if r is None: return float("inf")
        P2 = dict(base, options={**base["options"], **(r.get("extra_options") or {})}); ss = r["sessions"]; ver = verify(P2, ss)
        virt = [x for x in ss if (P2["options"].get(x["option"]) or {}).get("virtual")]
        return (10 ** 7 * sum(1 for b in ver if b["kind"] != "repeat") + 2000 * sum(1 for b in ver if b["kind"] == "repeat")
                + SKIP_W * sum(u["missing"] for u in (r.get("unplaced") or [])) + SUB_W * sum(x["length"] for x in ss if x.get("sub"))
                + VIRT_W * sum(x["length"] for x in virt) + ROOM_W * len({x["option"] for x in virt}))
    cand = via_global(max(8, 0.75 * left())); gc.collect()
    if cand is not None and (score(cand) < VIRT_W or left() < 12): return cand          # nothing had to be compromised, or no time left for the older route
    other = via_legacy(max(8, left() - 4))                                 # the older patch-up route competes; the cheaper result wins
    return cand if score(cand) <= score(other) else other


def check(P,sessions,one_per_day=True,rules=(),allow_missing=False):
    """Re-derives hard constraints without using the solver model."""
    out=[]; A={a["id"]:a for a in P["assignments"]}; per=P["periods"]; count={}; segments={}; load={}
    JK={a["id"]:joint_key(P,a) for a in P["assignments"]}; joint_seen=set()
    for x in sessions:
        a=A[x["assign"]]; count[a["id"]]=count.get(a["id"],0)+x["length"]
        segments[a["id"]]=segments.get(a["id"],0)+1
        where=f"{a['id']} {x['day']} P{x['start']+1}"
        span=range(x["start"],x["start"]+x["length"])
        if x["day"] not in P["days"] or x["start"]<0 or span[-1]>=len(per): out.append(where+": outside the week"); continue
        if crosses_break(per,x["start"],x["length"]): out.append(where+": crosses a long break")
        if x["length"] != P["components"][a["comp"]]["block"] and not x.get("split"): out.append(where+": wrong session block length")
        if x["option"] not in a["options"]: out.append(where+": wrong room")
        for f in ([] if x.get("sub") else a["faculty"]):
            once=(f,x["day"],x["start"],x["length"],JK[a["id"]])
            if JK[a["id"]] and once in joint_seen: pass          # the same teachers teaching both batches together: counted once
            else: load[(f,x["day"])]=load.get((f,x["day"]),0)+x["length"]
            joint_seen.add(once)
            if not all(allowed(P["faculty"][f],x["day"],per[q]) for q in span): out.append(f"{where}: {f} unavailable")
    for x,y in combinations(sessions,2):
        if x["day"]!=y["day"]: continue
        a,b=A[x["assign"]],A[y["assign"]]; where=f"{a['id']}/{b['id']} on {x['day']}"
        if one_per_day and (a["cls"],a["comp"],a["batch"])==(b["cls"],b["comp"],b["batch"]): out.append(where+": same subject twice")
        if x["start"]+x["length"]<=y["start"] or y["start"]+y["length"]<=x["start"]: continue
        if set(a["faculty"])&set(b["faculty"]) and not x.get("sub") and not y.get("sub") and not (JK[a["id"]] and JK[a["id"]]==JK[b["id"]]): out.append(where+": faculty clash")
        if set(P["options"].get(x["option"],{}).get("rooms",[]))&set(P["options"].get(y["option"],{}).get("rooms",[])): out.append(where+": room clash")
        if a["cls"]==b["cls"] and (not a["batch"] or not b["batch"] or a["batch"]==b["batch"]): out.append(where+": class clash")
    for a in A.values():
        n=count.get(a["id"],0); need=P["components"][a["comp"]]["periods"]
        if n>need or (n<need and not allow_missing): out.append(a["id"]+": wrong number of periods")
        if segments.get(a["id"],0)>need//P["components"][a["comp"]]["block"] and not any(x.get("split") for x in sessions if x["assign"]==a["id"]): out.append(a["id"]+": too many sessions")
    batches={}
    for a in A.values():
        if a["batch"]: batches.setdefault(a["cls"],set()).add(a["batch"])
    labs={}
    for x in sessions:
        a=A[x["assign"]]
        if a["batch"] and P["components"][a["comp"]]["type"]=="Laboratory":
            key=(a["cls"],x["day"],x["start"],x["length"])
            labs.setdefault(key,[]).append((a["batch"],a["comp"]))
    loose={(A[x["assign"]]["cls"],x["day"],x["start"],x["length"]) for x in sessions if x.get("late")}
    for (c,d,p,k),entries in labs.items():
        if len(batches.get(c,()))<2 or (c,d,p,k) in loose: continue
        for b,comp in entries:
            for other in batches[c]-{b}:
                peers=[subject for batch,subject in entries if batch==other]
                if len(peers)!=1:
                    out.append(f"{c} {d} P{p+1}: batches need labs in parallel")
    floor=P.get("min_per_day",MIN_PER_DAY) or 0
    for c,b in groups_of(A.values()):
        for d in P["days"]:
            n=sum(x["length"] for x in sessions if x["day"]==d and A[x["assign"]]["cls"]==c and A[x["assign"]]["batch"] in ("",b))
            if n<floor: out.append(f"{b or c} {d}: only {n} periods, minimum is {floor}")
    for r in rules:
        if not r["hard"]: continue
        if r["type"]=="max_per_day":
            for vs in R.daily_groups(r,[(A[x["assign"]],x["day"],x["length"],x["length"]) for x in sessions],P).values():
                if sum(vs)>r["max"]: out.append("Rule broken: "+r["text"])
        elif r["type"]=="max_consecutive":
            for f in R.teacher_scope(r,P):
                for d in P["days"]:
                    busy=sorted({q for x in sessions if x["day"]==d and f in A[x["assign"]]["faculty"] for q in range(x["start"],x["start"]+x["length"])})
                    run=0
                    for i,q in enumerate(busy):
                        run=run+1 if i and busy[i-1]==q-1 else 1
                        if run>r["max"]: out.append("Rule broken: "+r["text"]); break
        elif r["type"]=="max_days":
            for f in R.teacher_scope(r,P):
                if len({x["day"] for x in sessions if f in A[x["assign"]]["faculty"]})>r["max"]: out.append("Rule broken: "+r["text"])
        else:
            for x in sessions:
                a=A[x["assign"]]
                if R.matches(r,a,P["components"][a["comp"]]) and R.breaks(r,x["day"],range(x["start"],x["start"]+x["length"])): out.append("Rule broken: "+r["text"])
    for (f,d),n in load.items():
        cap=P["faculty"][f]["day"]
        if cap and n>cap: out.append(f"{f} {d}: above daily cap")
    return out
