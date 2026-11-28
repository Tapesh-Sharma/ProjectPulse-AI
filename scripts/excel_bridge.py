"""Local Excel bridge for ProjectPulse AI.

Why Python is used here: n8n restricts file access and cannot append to an .xlsx
without rewriting it. This small REST API reads the tracker and stores logs,
history, drafts and reports. KPI and business rules live in the n8n workflows.
The master workbook is only ever READ; approved action items go to a second
workbook (data/action_items.xlsx) so formatting, charts and pivots stay safe.
"""
import json
import os
import re
import threading
import uuid
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(os.environ.get("PP_ROOT", Path(__file__).resolve().parent.parent))
WORKBOOK = ROOT / "data" / "ProjectPulse_Tracker.xlsx"
ACTIONS = ROOT / "data" / "action_items.xlsx"
STATE = ROOT / "data" / "state.json"
LOGS, REPORTS = ROOT / "logs", ROOT / "reports"
HOST = "127.0.0.1"
LOCK = threading.Lock()
MAX_BODY = 1_000_000

# Only input columns are read. Formula columns are recalculated in n8n.
SHEETS = {
    "projects": ("Projects", ["Project ID", "Project Name", "Project Manager", "Client Name",
                              "Start Date", "Deadline", "Priority", "Project Status"]),
    "tasks": ("Tasks", ["Task ID", "Project ID", "Task Name", "Assigned Employee", "Start Date",
                        "Due Date", "Completion Date", "Priority", "Task Status",
                        "Progress Percentage", "Remarks"]),
    "employees": ("Employees", ["Employee ID", "Employee Name", "Department", "Email"]),
    "risks": ("Risks and Issues", ["Risk ID", "Project ID", "Risk Description", "Severity",
                                   "Responsible Person", "Resolution Status", "Mitigation Plan"]),
}
ACTION_HEADERS = ["Action ID", "Draft ID", "Project ID", "Action Item", "Responsible Person",
                  "Deadline", "Status", "Reviewed By", "Saved At"]


class ApiError(Exception):
    def __init__(self, status, message):
        super().__init__(message)
        self.status = status


def key_of(header):
    return header.lower().replace(" ", "_")


def load_env():
    """Read .env (or .env.example); real environment variables take priority."""
    path = ROOT / ".env"
    if not path.exists():
        path = ROOT / ".env.example"
    values = {}
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        if line.strip() and not line.lstrip().startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            values[key.strip()] = value.strip()
    return {key: os.environ.get(key, value) for key, value in values.items()}


def read_config():
    """Non-secret settings only. API keys and SMTP passwords stay in n8n Credentials."""
    env = load_env()
    as_of = env.get("AS_OF_DATE") or date.today().isoformat()
    try:
        return {
            "as_of_date": as_of,
            # Anything other than the exact word "false" keeps the safe demo mode on.
            "demo_mode": env.get("DEMO_MODE", "true").lower() != "false",
            "sender_email": env.get("SENDER_EMAIL", "projectpulse@example.com"),
            "reminder_window_days": int(env.get("REMINDER_WINDOW_DAYS", 3)),
            "project_window_days": int(env.get("PROJECT_WINDOW_DAYS", 14)),
            "low_completion_threshold": float(env.get("LOW_COMPLETION_THRESHOLD", 75)),
            "ai": {"enabled": env.get("AI_ENABLED", "true").lower() == "true",
                   "url": env.get("AI_URL", ""), "model": env.get("AI_MODEL", "")},
        }
    except ValueError:
        raise ApiError(500, "A numeric setting in .env is not a number")


def read_prompts():
    return {name: (ROOT / "prompts" / f"{name}_system.txt").read_text(encoding="utf-8")
            for name in ("report", "meeting")}


def read_data():
    if not WORKBOOK.exists():
        raise ApiError(500, f"Workbook not found: {WORKBOOK}")
    wb = load_workbook(WORKBOOK, data_only=True, read_only=True)
    try:
        out = {}
        for name, (sheet, wanted) in SHEETS.items():
            rows = wb[sheet].iter_rows(values_only=True)
            header = list(next(rows))
            missing = [h for h in wanted if h not in header]
            if missing:
                raise ApiError(500, f"Sheet '{sheet}' is missing columns: {missing}")
            records = []
            for row in rows:
                record = {}
                for column in wanted:
                    value = row[header.index(column)] if header.index(column) < len(row) else None
                    if isinstance(value, (datetime, date)):
                        value = value.strftime("%Y-%m-%d")
                    record[key_of(column)] = "" if value is None else value
                if record[key_of(wanted[0])] != "":
                    records.append(record)
            out[name] = records
        return out
    finally:
        wb.close()


def load_state():
    if STATE.exists():
        return json.loads(STATE.read_text(encoding="utf-8"))
    return {"sent": {}, "drafts": {}}


def save_state(state):
    temp = STATE.with_suffix(".tmp")
    temp.write_text(json.dumps(state, indent=2), encoding="utf-8")
    temp.replace(STATE)


def append_log(name, entry):
    LOGS.mkdir(exist_ok=True)
    line = {"logged_at": datetime.now().isoformat(timespec="seconds"), **entry}
    with open(LOGS / f"{name}.jsonl", "a", encoding="utf-8") as handle:
        handle.write(json.dumps(line, ensure_ascii=False) + "\n")


def safe_cell(value):
    """Stop meeting text from being executed as an Excel formula."""
    text = str(value or "")
    return "'" + text if text.startswith(("=", "+", "-", "@")) else text


def require(body, field, kind):
    if not isinstance(body.get(field), kind) or not body.get(field):
        raise ApiError(400, f"'{field}' is required")
    return body[field]


def filter_new(body):
    """Return only the notifications whose key has not been recorded yet."""
    sent = load_state()["sent"]
    seen, fresh = set(), []
    for item in require(body, "items", list):
        key = item.get("key")
        if key and key not in sent and key not in seen:
            seen.add(key)
            fresh.append(item)
    return {"items": fresh, "skipped_duplicates": len(body["items"]) - len(fresh)}


def record_notification(body):
    key = require(body, "key", str)
    log = body.get("log", "notifications")
    if log not in ("notifications", "escalations"):
        raise ApiError(400, "Unknown log name")
    state = load_state()
    if key in state["sent"]:
        return {"recorded": False, "reason": "duplicate"}
    append_log(log, body)
    state["sent"][key] = datetime.now().isoformat(timespec="seconds")
    save_state(state)
    return {"recorded": True}


def save_report(body):
    name = require(body, "name", str)
    if not re.fullmatch(r"[A-Za-z0-9_-]{1,80}", name):
        raise ApiError(400, "Report name may use letters, numbers, - and _ only")
    extension = "json" if body.get("format") == "json" else "md"
    content = require(body, "content", (str, dict))
    if not isinstance(content, str):
        content = json.dumps(content, indent=2, ensure_ascii=False)
    REPORTS.mkdir(exist_ok=True)
    path = REPORTS / f"{name}.{extension}"
    path.write_text(content, encoding="utf-8")
    return {"saved": True, "file": f"reports/{path.name}"}


def create_draft(body):
    state = load_state()
    draft_id = "D-" + uuid.uuid4().hex[:8]
    state["drafts"][draft_id] = {**body, "draft_id": draft_id, "status": "pending_review"}
    save_state(state)
    return state["drafts"][draft_id]


def approve_draft(body):
    """Human-reviewed items only. All items are validated before anything is written."""
    state = load_state()
    draft = state["drafts"].get(require(body, "draft_id", str))
    if not draft:
        raise ApiError(404, "Draft not found")
    if draft["status"] != "pending_review":
        raise ApiError(409, "This draft has already been reviewed")
    reviewer = require(body, "reviewer", str)
    items = require(body, "approved_items", list)
    data = read_data()
    people = {e["employee_name"] for e in data["employees"]}
    errors = []
    for number, item in enumerate(items, 1):
        if not isinstance(item, dict) or not str(item.get("action", "")).strip():
            errors.append(f"Item {number}: action is empty")
            continue
        if item.get("owner") not in people:
            errors.append(f"Item {number}: owner must match an Employee Name")
        try:
            datetime.strptime(str(item.get("deadline")), "%Y-%m-%d")
        except ValueError:
            errors.append(f"Item {number}: deadline must be YYYY-MM-DD")
    if errors:
        raise ApiError(400, "; ".join(errors))

    if ACTIONS.exists():
        wb = load_workbook(ACTIONS)
    else:
        wb = Workbook()
        wb.active.title = "Action Items"
        wb.active.append(ACTION_HEADERS)
        for letter, width in zip("ABCDEFGHI", [12, 13, 11, 60, 22, 13, 10, 18, 20]):
            wb.active.column_dimensions[letter].width = width
    ws = wb["Action Items"]
    saved = []
    for item in items:
        action_id = f"A{ws.max_row:03d}"
        ws.append([action_id, draft["draft_id"], draft["project_id"], safe_cell(item["action"]),
                   item["owner"], item["deadline"], "Open", safe_cell(reviewer),
                   datetime.now().isoformat(timespec="seconds")])
        saved.append({"action_id": action_id, **item})
    try:
        wb.save(ACTIONS)
    except PermissionError:
        raise ApiError(423, "Close data/action_items.xlsx in Excel and try again")
    draft.update(status="approved", reviewer=reviewer, saved_items=saved)
    save_state(state)
    return draft


POST_ROUTES = {
    "/notifications/filter": filter_new,
    "/notifications/record": record_notification,
    "/reports": save_report,
    "/drafts": create_draft,
    "/drafts/approve": approve_draft,
    "/logs": lambda body: (append_log("executions", body), {"logged": True})[1],
}


class Handler(BaseHTTPRequestHandler):
    def reply(self, status, payload):
        data = json.dumps(payload, ensure_ascii=False).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_dashboard(self):
        data = (Path(__file__).resolve().parent.parent / "dashboard" / "index.html").read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def handle_safely(self, action):
        try:
            # Reject other Host names (protects against DNS rebinding).
            if self.headers.get("Host", "").split(":")[0] not in ("127.0.0.1", "localhost"):
                raise ApiError(403, "Local access only")
            with LOCK:
                result = action()
            self.reply(200, result)
        except ApiError as error:
            self.reply(error.status, {"error": str(error)})
        except json.JSONDecodeError:
            self.reply(400, {"error": "Invalid JSON"})
        except Exception as error:  # keep the server running
            self.reply(500, {"error": f"{type(error).__name__}: {error}"})

    def do_GET(self):
        if self.path == "/" and self.headers.get("Host", "").split(":")[0] in ("127.0.0.1", "localhost"):
            return self.send_dashboard()

        def action():
            if self.path == "/health":
                return {"status": "ok"}
            if self.path == "/config":
                return {**read_config(), "prompts": read_prompts()}
            if self.path == "/data":
                return read_data()
            if self.path[1:] in SHEETS:
                return {self.path[1:]: read_data()[self.path[1:]]}
            raise ApiError(404, "Unknown route")
        self.handle_safely(action)

    def do_POST(self):
        def action():
            if self.path not in POST_ROUTES:
                raise ApiError(404, "Unknown route")
            # Requiring JSON blocks simple cross-site form posts from a browser.
            if "application/json" not in self.headers.get("Content-Type", ""):
                raise ApiError(415, "Content-Type must be application/json")
            length = int(self.headers.get("Content-Length", 0))
            if not 0 < length <= MAX_BODY:
                raise ApiError(400, "Body is empty or too large")
            body = json.loads(self.rfile.read(length))
            if not isinstance(body, dict):
                raise ApiError(400, "Body must be a JSON object")
            return POST_ROUTES[self.path](body)
        self.handle_safely(action)


if __name__ == "__main__":
    PORT = int(load_env().get("PP_PORT", 8765))
    print(f"ProjectPulse bridge and dashboard: http://{HOST}:{PORT}/  (Ctrl+C to stop)")
    ThreadingHTTPServer((HOST, PORT), Handler).serve_forever()
