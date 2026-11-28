# Setup (Windows + VS Code)

## 1. Install
- VS Code
- Python 3.10 or newer (tick "Add to PATH")
- Node.js: n8n's documentation lists versions 20.19 to 24.x ([n8n npm install](https://docs.n8n.io/hosting/installation/npm/)); check that page for the current requirement
- Microsoft Excel, Power BI Desktop
- Optional: [Ollama](https://ollama.com)

## 2. Project (VS Code PowerShell terminal)
Extract the zip, then File > Open Folder > `ProjectPulse-AI`.
```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item .env.example .env
.\.venv\Scripts\python.exe scripts\excel_bridge.py
```
Keep this terminal open. **Web dashboard:** open http://127.0.0.1:8765/ in your browser (do not double-click the HTML file). In a second terminal:
```powershell
Invoke-RestMethod http://127.0.0.1:8765/health
node tests\simulate_workflows.js
```
The simulator writes to your reports, logs and `data\state.json`. **Afterwards** reset the demo with the commands in section 8.

Scenario tests (stop the bridge first):
```powershell
.\.venv\Scripts\python.exe tests\scenario_tests.py
```

## 3. Excel
Open `data\ProjectPulse_Tracker.xlsx`, let it calculate, and **save once**. Check the Dashboard Summary, project lookup (including XLOOKUP), charts, and Pivot Analysis (right-click > Refresh). If Excel shows any repair warning, note it and do not claim that feature as verified.
XLOOKUP needs Microsoft 365 or Excel 2021+. VLOOKUP covers older versions.
`About!B3` (Excel and Power BI) and `AS_OF_DATE` in `.env` (n8n) should match. For live use enter `=TODAY()` in B3 and leave `AS_OF_DATE=` empty.

## 4. n8n
```powershell
npm install -g n8n
$env:GENERIC_TIMEZONE="Asia/Kolkata"
n8n start
```
Open http://localhost:5678. n8n must run on the same computer as the bridge. Check your version with `n8n --version`.
1. Create a new workflow > top-right menu > **Import from File**. Import `00_error_handler.json` first, then 01 to 05, one workflow each.
2. Open every node and confirm there is no unknown-node or parameter warning.
3. In 01-05: Workflow settings > **Error Workflow** > PP 00. Check the timezone setting.
4. Save. Test 01-04 with the **Manual Test** trigger.
5. For schedules, the error workflow and production webhooks, **Publish / Activate** the workflow (the name depends on the version).

Menu names vary between versions. These files use common core node versions, but compatibility with your installation is **not verified**. If a node shows a warning, delete it, add the same node again and copy its settings.
If n8n refuses to publish 02 or 04 because Send Email has no credential, add an SMTP credential (demo mode still sends nothing).

## 5. AI provider
**Ollama (local, data stays on your PC):**
```powershell
ollama pull llama3.2:3b
```
The default `.env` already points to it.

**Gemini:** in `.env` use
```
AI_URL=https://generativelanguage.googleapis.com/v1beta/openai/chat/completions
AI_MODEL=gemini-3.8-flash
```
(Model name from Google's [OpenAI compatibility page](https://ai.google.dev/gemini-api/docs/openai); check availability and free-tier limits and data terms for your account.)
In workflows 03 and 05 open the AI node > Authentication: Generic Credential Type > Header Auth. Create a credential with Name `Authorization`, Value `Bearer YOUR_KEY`. Never put the key in `.env`, code or JSON.

`AI_ENABLED=false` forces the labelled non-AI fallback. Restarting the bridge is not required after editing `.env`.

## 6. Meeting workflow
Publish workflow 05, then:
```powershell
$draft = Invoke-RestMethod -Method Post -Uri http://localhost:5678/webhook/pp-meeting-notes -ContentType "application/json" -Body (Get-Content tests\sample_requests\meeting_notes.json -Raw)
$draft | ConvertTo-Json -Depth 5
```
Read every item and flag. Then edit `tests\sample_requests\meeting_review.json` (keep only items you approve; fill correct owner and date), and run:
```powershell
$review = Get-Content tests\sample_requests\meeting_review.json -Raw | ConvertFrom-Json
$review.draft_id = $draft.draft_id
Invoke-RestMethod -Method Post -Uri http://localhost:5678/webhook/pp-meeting-review -ContentType "application/json" -Body ($review | ConvertTo-Json -Depth 5)
```
While using the editor's test mode, the URL starts with `/webhook-test/` and you must start listening first.

## 7. Email (optional)
Keep `DEMO_MODE=true` for demonstrations. Sample addresses use `example.com` and cannot receive your reminders.
For a live test: work on a **copy** of the project data, replace **every** employee email with your own test address, create an SMTP credential in n8n (for Gmail use an app password), select it on the email nodes, set `SENDER_EMAIL`, then set `DEMO_MODE=false`. Many tasks and escalations can be sent at once, so check the count in a demo run first. Set it back to true afterwards.

## 8. Reset the demo
Stop workflows, close Excel, then (this deletes runtime history and approved demo actions):
```powershell
Remove-Item data\state.json, data\action_items.xlsx, logs\*.jsonl, reports\*.md, reports\*.json -ErrorAction SilentlyContinue
```

## Troubleshooting
| Problem | Fix |
|---|---|
| Connection refused | Start the bridge; keep `127.0.0.1` in node URLs |
| Port in use | Close the other bridge. If you change `PP_PORT`, update the node URLs too |
| Second run sends nothing | Expected duplicate prevention; reset to repeat the demo |
| Always fallback | Check Ollama is running, model name, credential; the report states the reason |
| Locked action file | Close `action_items.xlsx` |
