"""Rules: validation of a rule built in the app, and how a rule matches a session.

A rule is a plain dict (no text parsing, no LLM):
  type: "block" | "only" | "max_per_day" | "max_consecutive" | "max_days" | "lab_frequency"
  max_consecutive: a teacher teaches at most `max` periods in a row   max_days: a teacher comes in at most `max` days a week
  lab_frequency: sessions = how many separate sessions a lab gets per week (1 = all its periods in one continuous block)
  faculty/classes/subjects: lists of ids (empty = everything)   subject_type: "" | "Theory" | "Laboratory"
  days: weekday names   periods: 1-based period numbers   max: number (max_per_day)   hard: true = must, false = prefer
"""


def validate(r,P):
    """Returns a clean rule or raises ValueError."""
    out=dict(type=r.get("type"),hard=r.get("hard") is not False,text=str(r.get("text",""))[:200],subject_type=r.get("subject_type") or "")
    if out["type"] not in ("block","only","max_per_day","max_consecutive","max_days","lab_frequency"): raise ValueError("unknown rule type")
    known=dict(faculty=P["faculty"],classes={a["cls"] for a in P["assignments"]},subjects=P["components"],days=P["days"],periods=range(1,len(P["periods"])+1))
    for key,ok in known.items():
        out[key]=r.get(key) or []
        if any(x not in ok for x in out[key]): raise ValueError(f"unknown value in {key}")
    if out["subject_type"] not in ("","Theory","Laboratory"): raise ValueError("unknown subject type")
    if out["type"]=="lab_frequency":
        out.update(hard=True,subject_type="Laboratory",sessions=int(r.get("sessions",0)))
        if out["sessions"]<1: raise ValueError("sessions a week must be 1 or more")
        if any(P["components"][s]["type"]!="Laboratory" for s in out["subjects"]): raise ValueError("lab frequency can only be set for labs")
    elif out["type"] in ("max_per_day","max_consecutive","max_days"):
        out["max"]=int(r.get("max",-1))
        if out["max"]<0: raise ValueError("missing maximum")
        if out["type"]=="max_consecutive" and out["max"]<1: raise ValueError("periods in a row must be 1 or more")
        if out["type"]=="max_days" and out["max"]>len(P["days"]): raise ValueError("more days than the week has")
    elif not (out["days"] or out["periods"]): raise ValueError("no day or period given")
    return out


def matches(r,a,comp):
    return ((not r["faculty"] or set(r["faculty"])&set(a["faculty"])) and (not r["classes"] or a["cls"] in r["classes"])
        and (not r["subjects"] or a["comp"] in r["subjects"]) and (not r["subject_type"] or comp["type"]==r["subject_type"]))


def breaks(r,day,span):
    """Does a session on this day and these 0-based periods break a block/only rule?"""
    hit=[(not r["days"] or day in r["days"]) and (not r["periods"] or q+1 in r["periods"]) for q in span]
    return any(hit) if r["type"]=="block" else not all(hit)


def daily_groups(r,items,P):
    """items: (assignment, day, length, value). Groups values that a max_per_day rule adds up.
    Teacher rules add up per teacher. Class rules add up per student group (class + batch), so parallel batch labs are not counted twice."""
    out={}
    batches={}
    for a in P["assignments"]:
        if a["batch"]: batches.setdefault(a["cls"],set()).add(a["batch"])
    for a,d,k,v in items:
        if not matches(r,a,P["components"][a["comp"]]): continue
        v=v if v is not None else 1
        if r["faculty"]:
            for f in a["faculty"]:
                if f in r["faculty"]: out.setdefault((f,d),[]).append(v)
        elif a["batch"]: out.setdefault(((a["cls"],a["batch"]),d),[]).append(v)
        else:
            for b in (batches.get(a["cls"]) or [""]): out.setdefault(((a["cls"],b),d),[]).append(v)
    return out


def teacher_scope(r,P):
    return [f for f in P["faculty"] if not r["faculty"] or f in r["faculty"]]


def apply_frequency(P,freq):
    """Lab-frequency rules change the block length of lab components. Returns a changed copy of the problem."""
    if not freq: return P
    import copy
    P=copy.deepcopy(P); per=P["periods"]
    run=best=1
    for i in range(1,len(per)):
        run=run+1 if per[i]["start"]-per[i-1]["end"]<30 else 1
        best=max(best,run)
    for r in freq:
        for k in (r["subjects"] or [k for k,c in P["components"].items() if c["type"]=="Laboratory"]):
            c=P["components"][k]
            if c["type"]!="Laboratory": continue
            if c["periods"]%r["sessions"]:
                raise ValueError(f"{c['display']} has {c['periods']} periods a week, which cannot be split into {r['sessions']} equal sessions")
            b=c["periods"]//r["sessions"]
            if b>best: raise ValueError(f"{c['display']}: {r['sessions']} session(s) a week means {b} periods in a row, but the longest stretch without a break is {best}. Allow more sessions a week for this lab")
            c["block"]=b
    return P


def split(P,raw):
    """Validate rules; returns (problem with lab-frequency applied, the other rules)."""
    use=[validate(x,P) for x in raw]
    freq=[x for x in use if x["type"]=="lab_frequency"]
    default=dict(type="lab_frequency",hard=True,subjects=[],sessions=1)
    return apply_frequency(P,[default]+freq),[x for x in use if x["type"]!="lab_frequency"]
