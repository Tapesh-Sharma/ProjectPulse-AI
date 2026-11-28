"""Scenario tests for the spec. Run:  python tests/scenario_tests.py   (needs Node and openpyxl)
Each test runs on a temporary COPY of the project with controlled data, using the offline
workflow simulator. It does NOT test n8n itself, a real AI model or real email."""
import json, os, shutil, socket, subprocess, sys, tempfile, threading, time, urllib.request
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from openpyxl import load_workbook

SRC = Path(__file__).resolve().parent.parent
AI = {"reply": None}


class FakeAI(BaseHTTPRequestHandler):
    def do_POST(self):
        self.rfile.read(int(self.headers["Content-Length"]))
        data = json.dumps({"choices": [{"message": {"content": json.dumps(AI["reply"])}}]}).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):
        pass


def free(port):
    with socket.socket() as s:
        return s.connect_ex(("127.0.0.1", port)) != 0


if not free(8765):
    sys.exit("Stop the running Excel bridge (port 8765) before running scenario tests.")
server = HTTPServer(("127.0.0.1", 0), FakeAI)
threading.Thread(target=server.serve_forever, daemon=True).start()
tmp = Path(tempfile.mkdtemp())
for folder in ("data", "prompts", "workflows", "tests"):
    shutil.copytree(SRC / folder, tmp / folder, ignore=shutil.ignore_patterns("state.json", "action_items.xlsx"))
shutil.copy(SRC / ".env.example", tmp / ".env.example")

# Controlled records. As-of date is 2026-11-28.
book = tmp / "data" / "ProjectPulse_Tracker.xlsx"
wb = load_workbook(book)
tasks = wb["Tasks"]


def set_task(row, due, completed, priority, status, progress):
    for column, value in zip("FGHIJ", [due, completed, priority, status, progress]):
        tasks[f"{column}{row}"] = value


set_task(2, datetime(2026, 11, 28), datetime(2026, 11, 27), "Low", "Completed", 100)   # T001 early
set_task(3, datetime(2026, 11, 27), None, "High", "In Progress", 50)                    # T002 overdue
set_task(4, "not-a-date", None, "Low", "In Progress", 50)                               # T003 bad date
set_task(5, datetime(2026, 12, 5), None, "Low", "In Progress", 150)                     # T004 bad progress
tasks["D3"] = wb["Employees"]["B2"].value                                               # T002 owner...
wb["Employees"]["D2"] = ""                                                             # ...has no email
wb["Projects"]["F6"] = datetime(2026, 12, 5)                                            # P005 near deadline
wb.save(book)

env = {**os.environ, "PP_ROOT": str(tmp), "AS_OF_DATE": "2026-11-28", "DEMO_MODE": "true", "AI_ENABLED": "true",
       "AI_URL": f"http://127.0.0.1:{server.server_port}/v1/chat/completions"}
bridge = None


def start(**extra):
    global bridge
    if bridge:
        bridge.terminate()
        bridge.wait()
    bridge = subprocess.Popen([sys.executable, str(SRC / "scripts" / "excel_bridge.py")], env={**env, **extra},
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for _ in range(50):
        try:
            urllib.request.urlopen("http://127.0.0.1:8765/health")
            return
        except OSError:
            time.sleep(0.1)
    raise RuntimeError("Bridge did not start")


def run(workflow, trigger="Manual Test"):
    script = ("require(process.argv[1]).run(process.argv[2],process.argv[3])"
              ".then(r=>console.log(JSON.stringify(r))).catch(e=>{console.error(e);process.exit(1)})")
    out = subprocess.run(["node", "-e", script, str(tmp / "tests" / "simulate_workflows.js"), workflow, trigger],
                         capture_output=True, text=True, check=True)
    return json.loads(out.stdout)


results = []


def check(name, condition):
    results.append(bool(condition))
    print(("PASS  " if condition else "FAIL  ") + name)


try:
    start()
    status = run("01_daily_project_monitoring.json")["outputs"]["Calculate Status"][0]["json"]["content"]
    overdue = {t["task_id"] for t in status["overdue_tasks"]}
    bad = {i["task_id"] for i in status["data_quality_issues"]}
    check("S01 task completed before deadline is not overdue", "T001" not in overdue and "T001" not in bad)
    check("S02 open task one day past due is overdue", "T002" in overdue)
    esc = run("04_risk_escalation.json")["outputs"]["Find Escalations"][0]["json"]["items"]
    found = {(i.get("rule"), i.get("reference")) for i in esc}
    check("S03 project near deadline with low completion is escalated", ("deadline_low_completion", "P005") in found)
    check("S04 delayed high-priority task is escalated", ("overdue_task", "T002") in found)
    check("S05 unresolved critical risk escalated, resolved risk ignored",
          ("critical_risk", "R001") in found and ("critical_risk", "R008") not in found)

    good = {"executive_summary": "Test narrative about P001.", "risk_summary": "R001 is open.",
            "recommended_actions": ["Review P001."], "next_steps": ["Follow up on R001."], "stakeholder_update": "Update on P001."}
    AI["reply"] = good
    report = run("03_ai_project_report.json")["outputs"]["Format Report"][0]["json"]
    check("S06a AI success path (STAND-IN model)", report["used_ai"])
    AI["reply"] = {**good, "executive_summary": "P999 improved by 4321 percent."}
    report = run("03_ai_project_report.json")["outputs"]["Format Report"][0]["json"]
    check("S06b invented ID and number are rejected", not report["used_ai"] and "AI output rejected" in report["content"])
    start(AI_URL="http://127.0.0.1:1/v1/chat/completions")
    report = run("03_ai_project_report.json")["outputs"]["Format Report"][0]["json"]
    check("S07 AI unavailable gives labelled fallback", not report["used_ai"] and "NON-AI FALLBACK" in report["content"])
    check("S08 invalid date and progress are reported and excluded", {"T003", "T004"} <= bad)
    reminders = run("02_deadline_reminders.json")["outputs"]["Build Reminders"][0]["json"]
    check("S08b missing email is reported, not mailed", "T002" in reminders["invalid_email_tasks"] and all(i.get("to") for i in reminders["items"] if i.get("key")))
    again = run("02_deadline_reminders.json")["trace"]
    check("S10a second reminder run sends nothing new", "Record Demo Message" not in again)
    again = run("04_risk_escalation.json")["trace"]
    check("S10b second escalation run records nothing new", "Record Demo Escalation" not in again)
    start(DEMO_MODE="false")
    first = run("02_deadline_reminders.json")["trace"]
    check("S09a missing email credentials take the failure path (simulated)", first.get("Log Send Failure", 0) > 0 and "Record Sent" not in first)
    second = run("02_deadline_reminders.json")["trace"]
    check("S09b failed email is retried on the next run", second.get("Log Send Failure") == first.get("Log Send Failure"))
    start()
    k = run("01_daily_project_monitoring.json")["outputs"]["Calculate Status"][0]["json"]["content"]["kpis"]
    data = json.load(urllib.request.urlopen("http://127.0.0.1:8765/data"))
    valid = [t for t in data["tasks"] if t["task_id"] not in bad]
    done = sum(t["task_status"] == "Completed" for t in valid)
    late = sum(t["task_status"] != "Completed" and t["due_date"] < "2026-11-28" for t in valid)
    check("S11 workflow KPIs match an independent Python count",
          (k["total_tasks"], k["completed_tasks"], k["overdue_tasks"]) == (len(valid), done, late))
finally:
    if bridge:
        bridge.terminate()
    server.shutdown()
    shutil.rmtree(tmp, ignore_errors=True)
print(f"\n{sum(results)}/{len(results)} passed")
sys.exit(0 if all(results) else 1)
