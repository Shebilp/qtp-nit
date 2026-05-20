from fastapi import FastAPI, File, UploadFile, Request, Response
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, RedirectResponse, JSONResponse
from fastapi.staticfiles import StaticFiles as _StaticFiles
from pydantic import BaseModel
from typing import Optional
import openpyxl
import io
import re
import os
import base64
import json
import threading
from datetime import datetime, date
from pathlib import Path


# ── JSON data store ──────────────────────────────────────────────────────────

_DATA_DIR = Path(os.environ.get("DATA_DIR", "/tmp/qtp_data"))
_DATA_DIR.mkdir(parents=True, exist_ok=True)
_DATA_FILE = _DATA_DIR / "qtp_data.json"
_LOCK = threading.Lock()


def _load() -> dict:
    if _DATA_FILE.exists():
        try:
            return json.loads(_DATA_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"projects": [], "tasks": [], "audit_log": [], "gate_deviations": [], "engineers": []}


def _save(db: dict) -> None:
    _DATA_FILE.write_text(json.dumps(db, indent=2, default=str), encoding="utf-8")


def _read():
    with _LOCK:
        return _load()


def _write(db: dict):
    with _LOCK:
        _save(db)


# ── FastAPI app ───────────────────────────────────────────────────────────────

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

GATE_ORDER = ["PCI", "FeG", "CSG", "CG", "DG", "FDG", "FIG", "RG", "EG"]

# ── Models ────────────────────────────────────────────────────────────────────

class Task(BaseModel):
    project_id: str
    item: str
    quality_task: str
    gate: str
    quality_engineer: str
    responsible_engineer: str
    expected_status: Optional[str] = ""
    actual_status: Optional[str] = ""
    rating: Optional[str] = ""
    followup_week: str
    next_update_week: Optional[str] = ""
    planned_start: Optional[str] = None
    planned_end: Optional[str] = None
    completion_level: str
    comments: Optional[str] = ""
    next_gate: Optional[str] = ""
    deviation: Optional[str] = "No"
    deviation_text: Optional[str] = ""
    impacted_product: Optional[str] = ""
    fg_vms_org: Optional[str] = ""
    risk_description: Optional[str] = ""
    risk_level: Optional[str] = ""


class DeleteTask(BaseModel):
    project_id: str
    item: str
    quality_task: str
    gate: str
    all_gates: Optional[bool] = False
    deleted_by: Optional[str] = "unknown"
    reason: Optional[str] = ""


class EngineerName(BaseModel):
    name: str


class AdvanceGate(BaseModel):
    project_id: str
    new_gate: str


class GateDeviation(BaseModel):
    project_id: str
    gate: str
    deviated: bool
    reason: Optional[str] = ""
    changed_by: Optional[str] = ""


class AuditEntry(BaseModel):
    project_id: str
    gate: Optional[str] = ""
    item: Optional[str] = ""
    quality_task: Optional[str] = ""
    field_changed: str
    old_value: Optional[str] = ""
    new_value: Optional[str] = ""
    changed_by: str
    changed_at: str


class LocalLogin(BaseModel):
    name: str


# ── Helpers ───────────────────────────────────────────────────────────────────

def _compute_deviation(task: Task) -> str:
    exp = (task.expected_status or "").strip()
    a   = (task.actual_status or "").strip()
    r   = (task.rating or "").strip()
    if not exp or exp == "-":
        return "No"
    na_vals = {"n/a", "na"}
    if a.lower() in na_vals or r.lower() in na_vals:
        return "No"
    blank_dash = {"", "-"}
    if a in blank_dash and r in blank_dash:
        return "Yes"
    return "No"


def _ensure_project(db: dict, project_id: str):
    if not any(p["project_id"] == project_id for p in db["projects"]):
        db["projects"].append({"project_id": project_id, "current_gate": "PCI", "updated_at": str(datetime.utcnow())})


def _get_project(db: dict, project_id: str):
    for p in db["projects"]:
        if p["project_id"] == project_id:
            return p
    return None


# ── Auth (simple local login) ─────────────────────────────────────────────────

_COOKIE_NAME = "qtp_session"
_COOKIE_MAX_AGE = 8 * 3600


@app.post("/auth/local-login")
async def local_login(body: LocalLogin, response: Response):
    name = body.name.strip()
    if not name:
        return JSONResponse({"error": "Name required"}, status_code=400)
    db = _read()
    if not any(e["name"] == name for e in db["engineers"]):
        db["engineers"].append({"name": name})
        _write(db)
    user_info = {"vcn_id": name, "name": name, "email": "", "groups": []}
    cookie_val = base64.b64encode(json.dumps(user_info).encode()).decode()
    response.set_cookie(key=_COOKIE_NAME, value=cookie_val, max_age=_COOKIE_MAX_AGE, httponly=True, samesite="lax")
    return {"ok": True, "name": name}


@app.get("/auth/me")
async def auth_me(request: Request):
    cookie_val = request.cookies.get(_COOKIE_NAME, "")
    if not cookie_val:
        return JSONResponse({"authenticated": False})
    try:
        user_info = json.loads(base64.b64decode(cookie_val).decode())
        return JSONResponse({"authenticated": True, **user_info})
    except Exception:
        return JSONResponse({"authenticated": False})


@app.get("/auth/logout")
async def auth_logout():
    resp = RedirectResponse("/")
    resp.delete_cookie(_COOKIE_NAME)
    return resp


@app.get("/auth/login")
async def auth_login():
    return RedirectResponse("/")


# ── Projects ──────────────────────────────────────────────────────────────────

@app.get("/project/{project_id}")
def get_project(project_id: str, gate: Optional[str] = None):
    db = _read()
    tasks = [t for t in db["tasks"] if t["project_id"] == project_id]
    if gate:
        tasks = [t for t in tasks if t.get("gate") == gate]
    proj = _get_project(db, project_id)
    current_gate = proj["current_gate"] if proj else "PCI"
    return {"data": tasks, "current_gate": current_gate}


@app.get("/all-projects")
def get_all_projects():
    db = _read()
    results = []
    NA_VALS = {"n/a", "na"}
    BLANK_VALS = {"-", ""}

    def _is_na(r, a):
        r = (r or "").lower().strip(); a = (a or "").lower().strip()
        return (r in NA_VALS and a in NA_VALS) or (r in NA_VALS and a in BLANK_VALS) or (a in NA_VALS and r in BLANK_VALS)

    def _is_activated(exp, act, rat):
        for v in (exp, act, rat):
            s = (v or "").strip()
            if s and s != "-": return True
        return False

    for proj in db["projects"]:
        pid = proj["project_id"]
        current_gate = proj.get("current_gate", "PCI")
        gate_tasks = [t for t in db["tasks"] if t["project_id"] == pid and t.get("gate") == current_gate]
        activated = [t for t in gate_tasks if _is_activated(t.get("expected_status"), t.get("actual_status"), t.get("rating")) and not _is_na(t.get("rating"), t.get("actual_status"))]
        green  = sum(1 for t in activated if (t.get("rating") or "").lower() == "green")
        yellow = sum(1 for t in activated if (t.get("rating") or "").lower() == "yellow")
        red    = sum(1 for t in activated if (t.get("rating") or "").lower() == "red")
        non_na = len(activated)
        completion_pct = round(green / non_na * 100) if non_na else 0
        deviations = sum(1 for d in db["gate_deviations"] if d["project_id"] == pid and not d.get("reverted_at"))
        results.append({"project_id": pid, "current_gate": current_gate, "total_tasks": len(gate_tasks), "green": green, "yellow": yellow, "red": red, "completion_pct": completion_pct, "deviations": deviations})

    results.sort(key=lambda x: x["project_id"])
    return {"projects": results}


@app.delete("/delete-project/{project_id}")
def delete_project(project_id: str, deleted_by: str = "unknown", reason: str = ""):
    db = _read()
    note = "Project deleted" + (f" — Reason: {reason}" if reason else "")
    db["audit_log"].append({"id": len(db["audit_log"]) + 1, "project_id": project_id, "gate": "", "item": "", "quality_task": "", "field_changed": "project_deleted", "old_value": project_id, "new_value": note, "changed_by": deleted_by, "changed_at": str(datetime.utcnow())})
    db["tasks"] = [t for t in db["tasks"] if t["project_id"] != project_id]
    db["projects"] = [p for p in db["projects"] if p["project_id"] != project_id]
    db["gate_deviations"] = [d for d in db["gate_deviations"] if d["project_id"] != project_id]
    _write(db)
    return {"status": "deleted"}


# ── Tasks ─────────────────────────────────────────────────────────────────────

@app.post("/save-task")
def save_task(task: Task):
    task.deviation = _compute_deviation(task)
    db = _read()
    _ensure_project(db, task.project_id)
    proj = _get_project(db, task.project_id)
    current_gate = proj["current_gate"] if proj else "PCI"

    def existing_key(t):
        return t["project_id"] == task.project_id and t["item"] == task.item and t["quality_task"] == task.quality_task and t["gate"] == task.gate

    exists = any(existing_key(t) for t in db["tasks"])
    task_dict = {**task.dict(), "current_gate": current_gate, "updated_at": str(datetime.utcnow())}

    if not exists:
        db["tasks"].append(task_dict)
        item_exists_other = any(t["project_id"] == task.project_id and t["item"] == task.item and t["quality_task"] == task.quality_task and t["gate"] != task.gate for t in db["tasks"])
        if not item_exists_other:
            for g in GATE_ORDER:
                if g != task.gate:
                    db["tasks"].append({"project_id": task.project_id, "item": task.item, "quality_task": task.quality_task, "gate": g, "quality_engineer": task.quality_engineer, "responsible_engineer": task.responsible_engineer, "expected_status": "", "actual_status": "", "rating": "", "followup_week": "", "next_update_week": "", "planned_start": "", "planned_end": "", "completion_level": "", "comments": "", "next_gate": task.next_gate or "", "deviation": "No", "deviation_text": "", "current_gate": current_gate, "impacted_product": task.impacted_product or "", "fg_vms_org": task.fg_vms_org or "", "risk_description": task.risk_description or "", "risk_level": task.risk_level or "", "updated_at": str(datetime.utcnow())})
    else:
        for t in db["tasks"]:
            if existing_key(t):
                t.update(task_dict)
        for t in db["tasks"]:
            if t["project_id"] == task.project_id and t["item"] == task.item and t["quality_task"] == task.quality_task:
                t["quality_engineer"] = task.quality_engineer
                t["responsible_engineer"] = task.responsible_engineer
                t["next_gate"] = task.next_gate or ""

    _write(db)
    return {"status": "saved"}


@app.post("/delete-task")
def delete_task(req: DeleteTask):
    db = _read()
    if req.all_gates:
        db["tasks"] = [t for t in db["tasks"] if not (t["project_id"] == req.project_id and t["item"] == req.item and t["quality_task"] == req.quality_task)]
    else:
        db["tasks"] = [t for t in db["tasks"] if not (t["project_id"] == req.project_id and t["item"] == req.item and t["quality_task"] == req.quality_task and t["gate"] == req.gate)]
    scope = "all gates" if req.all_gates else req.gate
    note = f"Deleted from {scope}" + (f" — Reason: {req.reason}" if req.reason else "")
    db["audit_log"].append({"id": len(db["audit_log"]) + 1, "project_id": req.project_id, "gate": req.gate, "item": req.item, "quality_task": req.quality_task, "field_changed": "task_deleted", "old_value": req.quality_task, "new_value": note, "changed_by": req.deleted_by, "changed_at": str(datetime.utcnow())})
    _write(db)
    return {"status": "deleted"}


# ── Engineers ─────────────────────────────────────────────────────────────────

@app.get("/engineers")
def get_engineers():
    db = _read()
    return {"engineers": sorted(set(e["name"] for e in db["engineers"]))}


@app.post("/save-engineer")
def save_engineer(eng: EngineerName):
    db = _read()
    if not any(e["name"] == eng.name for e in db["engineers"]):
        db["engineers"].append({"name": eng.name})
        _write(db)
    return {"status": "saved"}


# ── Gate management ───────────────────────────────────────────────────────────

@app.post("/advance-gate")
def advance_gate(req: AdvanceGate):
    db = _read()
    _ensure_project(db, req.project_id)
    proj = _get_project(db, req.project_id)
    proj["current_gate"] = req.new_gate
    proj["updated_at"] = str(datetime.utcnow())
    for t in db["tasks"]:
        if t["project_id"] == req.project_id:
            t["current_gate"] = req.new_gate
    _write(db)
    return {"status": "advanced", "current_gate": req.new_gate}


@app.post("/save-gate-deviation")
def save_gate_deviation(req: GateDeviation):
    db = _read()
    _ensure_project(db, req.project_id)
    if req.deviated:
        existing = next((d for d in db["gate_deviations"] if d["project_id"] == req.project_id and d["gate"] == req.gate and not d.get("reverted_at")), None)
        if existing:
            existing["reason"] = req.reason or ""
            existing["changed_by"] = req.changed_by or ""
        else:
            db["gate_deviations"].append({"project_id": req.project_id, "gate": req.gate, "reason": req.reason or "", "changed_by": req.changed_by or "", "deviated_at": str(datetime.utcnow()), "reverted_at": None})
    else:
        db["gate_deviations"] = [d for d in db["gate_deviations"] if not (d["project_id"] == req.project_id and d["gate"] == req.gate)]
    _write(db)
    return {"status": "saved"}


@app.get("/project-deviations/{project_id}")
def get_project_deviations(project_id: str):
    db = _read()
    deviations = {d["gate"]: {"deviated_at": str(d["deviated_at"]), "reason": d.get("reason", ""), "reverted_at": None, "changed_by": d.get("changed_by", "")} for d in db["gate_deviations"] if d["project_id"] == project_id and not d.get("reverted_at")}
    return {"deviations": deviations}


# ── Audit log ─────────────────────────────────────────────────────────────────

@app.post("/save-audit")
def save_audit_entry(entry: AuditEntry):
    db = _read()
    _ensure_project(db, entry.project_id)
    db["audit_log"].append({"id": len(db["audit_log"]) + 1, "project_id": entry.project_id, "gate": entry.gate or "", "item": entry.item or "", "quality_task": entry.quality_task or "", "field_changed": entry.field_changed, "old_value": entry.old_value or "", "new_value": entry.new_value or "", "changed_by": entry.changed_by, "changed_at": entry.changed_at})
    _write(db)
    return {"status": "saved"}


@app.get("/audit-log/{project_id}")
def get_audit_log(project_id: str):
    db = _read()
    logs = sorted([l for l in db["audit_log"] if l["project_id"] == project_id], key=lambda x: x.get("changed_at", ""), reverse=True)[:100]
    return {"logs": logs}


# ── Overdue tasks ─────────────────────────────────────────────────────────────

def _yyww_to_date(val):
    from datetime import timedelta
    s = (val or "").strip()
    if not s: return None
    if re.match(r'^\d{4}-\d{2}-\d{2}$', s):
        try: return date.fromisoformat(s)
        except Exception: return None
    if re.match(r'^\d{4}$', s):
        yy, ww = int(s[:2]), int(s[2:])
        year = 2000 + yy if yy < 50 else 1900 + yy
    elif re.match(r'^\d{6}$', s):
        year, ww = int(s[:4]), int(s[4:])
    else:
        return None
    try:
        jan4 = date(year, 1, 4)
        from datetime import timedelta as td
        start_w1 = jan4 - td(days=jan4.weekday())
        return start_w1 + td(weeks=ww - 1, days=3)
    except Exception:
        return None


@app.get("/overdue-tasks")
def get_overdue_tasks():
    today = date.today()
    db = _read()
    seen = set()
    overdue = []
    na_vals = {"n/a", "na"}
    for r in db["tasks"]:
        planned_end = r.get("planned_end") or ""
        if not planned_end: continue
        actual = (r.get("actual_status") or "").strip().lower()
        rating = (r.get("rating") or "").strip().lower()
        if actual in na_vals or rating in na_vals: continue
        if rating == "green": continue
        d = _yyww_to_date(planned_end)
        if d is None or d >= today: continue
        key = (r["project_id"], r.get("item"), r.get("quality_task"), r.get("gate"))
        if key not in seen:
            seen.add(key)
            overdue.append({"project_id": r["project_id"], "gate": r.get("gate"), "item": r.get("item"), "task": r.get("quality_task"), "planned_end": planned_end, "actual_status": r.get("actual_status")})
    return {"overdue": overdue}


# ── Impacted products / FG-VMS-ORG ───────────────────────────────────────────

class ImpactedProduct(BaseModel):
    project_id: str
    name: str


class FgVmsOrgEntry(BaseModel):
    name: str


@app.get("/project-impacted-products/{project_id}")
def get_impacted_products(project_id: str):
    db = _read()
    products = sorted(set(t.get("impacted_product", "") for t in db["tasks"] if t["project_id"] == project_id and t.get("impacted_product")))
    return {"impacted_products": products}


@app.post("/save-impacted-product")
def save_impacted_product(req: ImpactedProduct):
    return {"status": "ok"}


@app.get("/fgvmsorg")
def get_fgvmsorg():
    db = _read()
    return {"fgvmsorg": sorted(set(t.get("fg_vms_org", "") for t in db["tasks"] if t.get("fg_vms_org")))}


@app.post("/save-fgvmsorg")
def save_fgvmsorg(req: FgVmsOrgEntry):
    return {"status": "ok"}


# ── Upload QTP Excel ──────────────────────────────────────────────────────────

COL = {"item": 4, "quality_task": 5, "responsible_engineer": 7, "quality_engineer": 8, "expected_status": 9, "completion_level": 10, "actual_status": 11, "rating": 12, "deviation": 13, "followup_week": 14, "planned_start": 15, "planned_end": 16, "comments": 18}
DATA_START = 8


def _clean(val):
    if val is None: return ""
    s = str(val).strip()
    return "" if s.lower() in ("none", "nan") else s


def _norm_week(val):
    if val is None: return ""
    s = str(val).strip()
    if not s or s.lower() in ("none", "nan"): return ""
    m = re.fullmatch(r'[Ww]?(\d{2})[Ww]?(\d{2})', s)
    if m: return m.group(1) + m.group(2)
    return s


def _parse_date(val):
    if val is None: return ""
    if isinstance(val, (datetime, date)): return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if not s or s.lower() in ("none", "nan", "tbd", "n/a", "na", "-"): return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try: return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError: continue
    return ""


def _find_qtp_sheet(wb):
    for name in wb.sheetnames:
        if "qtp" in name.lower(): return wb[name]
    return wb.worksheets[0]


@app.post("/upload-qtp")
async def upload_qtp(file: UploadFile = File(...)):
    try:
        contents = await file.read()
        wb = openpyxl.load_workbook(io.BytesIO(contents), data_only=True)
        ws = _find_qtp_sheet(wb)
        project_id = (_clean(ws.cell(2, 3).value) or "UNKNOWN").replace("/", "-").replace("  ", " ").strip()
        current_gate = _clean(ws.cell(2, 13).value) or "PCI"
        if current_gate not in GATE_ORDER:
            for g in GATE_ORDER:
                if g.lower() == current_gate.lower():
                    current_gate = g; break

        parsed_tasks = []
        last_item = last_resp = last_qe = ""
        for r in range(DATA_START, ws.max_row + 1):
            qt = _clean(ws.cell(r, COL["quality_task"]).value)
            if not qt: continue
            iv = _clean(ws.cell(r, COL["item"]).value)
            if iv: last_item = iv
            rv = _clean(ws.cell(r, COL["responsible_engineer"]).value)
            if rv: last_resp = rv
            qv = _clean(ws.cell(r, COL["quality_engineer"]).value)
            if qv: last_qe = qv
            dev = _clean(ws.cell(r, COL["deviation"]).value)
            parsed_tasks.append({"item": last_item or "Default", "quality_task": qt, "responsible_engineer": last_resp.replace("\n", ", "), "quality_engineer": last_qe.replace("\n", ", "), "expected_status": _clean(ws.cell(r, COL["expected_status"]).value), "actual_status": _clean(ws.cell(r, COL["actual_status"]).value), "rating": _clean(ws.cell(r, COL["rating"]).value), "completion_level": _clean(ws.cell(r, COL["completion_level"]).value), "deviation": "No", "deviation_text": dev if dev.lower() not in ("no", "na", "") else "", "followup_week": _norm_week(ws.cell(r, COL["followup_week"]).value), "planned_start": _parse_date(ws.cell(r, COL["planned_start"]).value), "planned_end": _parse_date(ws.cell(r, COL["planned_end"]).value), "comments": _clean(ws.cell(r, COL["comments"]).value)})

        if not parsed_tasks:
            return {"status": "error", "detail": "No task rows found in the QTP sheet."}

        db = _read()
        _ensure_project(db, project_id)
        proj = _get_project(db, project_id)
        proj["current_gate"] = current_gate
        proj["updated_at"] = str(datetime.utcnow())

        all_engineers = set(e["name"] for e in db["engineers"])
        for t in parsed_tasks:
            for name in re.split(r"[,\n]", t["responsible_engineer"] + "," + t["quality_engineer"]):
                n = name.strip()
                if n and n not in all_engineers:
                    db["engineers"].append({"name": n})
                    all_engineers.add(n)

        existing_keys = set((t["item"], t["quality_task"]) for t in db["tasks"] if t["project_id"] == project_id)
        inserted = updated = 0

        for t in parsed_tasks:
            key = (t["item"], t["quality_task"])
            base = {**t, "project_id": project_id, "current_gate": current_gate, "next_gate": "", "impacted_product": "", "fg_vms_org": "", "risk_description": "", "risk_level": "", "updated_at": str(datetime.utcnow())}
            if key in existing_keys:
                for row in db["tasks"]:
                    if row["project_id"] == project_id and row["item"] == t["item"] and row["quality_task"] == t["quality_task"] and row.get("gate") == current_gate:
                        row.update({**base, "gate": current_gate})
                updated += 1
            else:
                db["tasks"].append({**base, "gate": current_gate})
                for g in GATE_ORDER:
                    if g != current_gate:
                        db["tasks"].append({"project_id": project_id, "item": t["item"], "quality_task": t["quality_task"], "gate": g, "quality_engineer": t["quality_engineer"], "responsible_engineer": t["responsible_engineer"], "expected_status": "", "actual_status": "", "rating": "", "followup_week": "", "next_update_week": "", "planned_start": "", "planned_end": "", "completion_level": "", "comments": "", "next_gate": "", "deviation": "No", "deviation_text": "", "current_gate": current_gate, "impacted_product": "", "fg_vms_org": "", "risk_description": "", "risk_level": "", "updated_at": str(datetime.utcnow())})
                inserted += 1

        _write(db)
        return {"status": "ok", "project_id": project_id, "current_gate": current_gate, "tasks_imported": len(parsed_tasks), "tasks_new": inserted, "tasks_updated": updated, "items": list(set(t["item"] for t in parsed_tasks))}

    except Exception as e:
        return {"status": "error", "detail": str(e)}


# ── Health + static serve ─────────────────────────────────────────────────────

@app.get("/health")
async def health():
    return {"status": "ok", "storage": str(_DATA_FILE)}


_BASE_DIR = os.path.dirname(os.path.abspath(__file__))


@app.get("/")
async def root():
    return FileResponse(os.path.join(_BASE_DIR, "static", "index.html"), headers={"Cache-Control": "no-cache, no-store, must-revalidate", "Pragma": "no-cache"})


app.mount("/static", _StaticFiles(directory=os.path.join(_BASE_DIR, "static")), name="static")
