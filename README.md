# ProjectPulse AI – Intelligent Project Tracking & Reporting Automation

A local, beginner-friendly project monitoring system built with **Excel, n8n, Generative AI (Ollama or Gemini), REST APIs/webhooks, JSON and Power BI**.
All data is **synthetic demonstration data**.

## Status
| Part | State |
|---|---|
| Excel tracker | Formulas checked in LibreOffice; Microsoft Excel not verified |
| Excel bridge and web dashboard | Running locally |
| n8n 00 Error handler | Imported and published; error path not verified |
| n8n 01 Monitoring | Manual run passed |
| n8n 02 Reminders | Demo mode and duplicate prevention passed |
| n8n 03 Report | Daily manual run completed; weekly run and real AI not verified |
| n8n 04 Escalation | Manual run done; results to be documented |
| n8n 05 Meetings | Draft and approval passed using the non-AI fallback |
| AI integration | Tested with a stand-in model only; Ollama  |
| Email | Demo mode only; no real email sent |
| Power BI | Build kit only; no .pbix |

## Business problem
Project updates are often collected by hand. Late tasks are noticed late, reminders are forgotten, reports take repeated effort and meeting actions get lost.

## Proposed solution
One Excel tracker is the data source. n8n calculates status, sends or logs reminders, escalates risks, drafts reports and turns meeting notes into **human-reviewed** action items. Power BI is the dashboard.

## Key features
- Overdue task and delayed project detection
- Reminders and escalations with duplicate prevention and a safe demo mode
- Daily and weekly Markdown reports, with a labelled non-AI fallback
- AI guardrail: output containing unknown record IDs or numbers is rejected
- Meeting action items with evidence quotes, review flags and manual approval
- Input validation, retries, execution logs and an error workflow

## Web dashboard
With the bridge running, open **http://127.0.0.1:8765/**. It is one HTML file (no framework or internet needed) with four views: Overview, Tasks & Team, Deadlines & Risks, and Performance, plus project and manager filters. It is read-only and reloads Excel data on **Refresh**. It uses a copy of the n8n KPI rules; if you change a rule, update both. It complements Power BI and does not replace it.

![Overview](screenshots/web-dashboard-overview.png)

## Technology stack
Excel · n8n · Power BI Desktop · Ollama or Gemini (OpenAI-compatible API) · REST and webhooks · JSON · Python (`openpyxl`, only for the local Excel bridge) · Node.js (n8n and tests).

**Why Python?** The bridge safely reads the workbook and appends approved items, without depending on n8n file-access settings and without rewriting the formatted master workbook.

## Architecture
```mermaid
flowchart LR
  X[Excel Project Tracker] --> B[Python Excel Bridge<br/>REST on 127.0.0.1:8765]
  B --> N[n8n Workflows]
  N --> K[KPI Calculation]
  K --> A[Ollama or Gemini]
  A --> R[Markdown Reports]
  K --> E[Reminders and Escalations<br/>demo log or SMTP]
  M[Meeting Notes Webhook] --> N
  N --> H{Human Review}
  H --> AI[action_items.xlsx]
  X -. manual refresh .-> P[Power BI Dashboard]
```
Power BI reads the tracker directly. It is **not real-time**: save Excel, then click Refresh.
This differs slightly from a straight pipeline: the dashboard reads source data and calculates its own measures.

## Workflow diagrams
```mermaid
flowchart TD
  subgraph W1[01 Daily monitoring]
    a1[Schedule / Manual] --> a2[Get config, projects, tasks] --> a3[Merge] --> a4[Calculate status] --> a5[Save JSON]
  end
  subgraph W2[02 Reminders]
    b1[Build reminders] --> b2[Remove duplicates] --> b3[Loop] --> b4{Demo mode?}
    b4 -->|yes| b5[Log only]
    b4 -->|no| b6[Send email, then record]
  end
```
```mermaid
flowchart TD
  subgraph W3[03 AI report]
    c1[Daily or weekly] --> c2[KPIs] --> c3[AI model] --> c4{Valid and grounded?}
    c4 -->|yes| c5[AI narrative]
    c4 -->|no| c6[Non-AI fallback]
    c5 --> c7[Save report]
    c6 --> c7
  end
```
```mermaid
flowchart TD
  subgraph W4[04 Escalation]
    d1[Apply 3 risk rules] --> d2[Remove duplicates] --> d3[Log or email manager] --> d4[Escalation history]
  end
  subgraph W5[05 Meetings]
    e1[Notes webhook] --> e2[Validate] --> e3[AI or fallback] --> e4[Flag uncertain items] --> e5[Draft]
    e6[Review webhook] --> e7[Validate approval] --> e8[Save actions and follow-up]
  end
```

## Business rules
| Term | Rule |
|---|---|
| Overdue task | Not Completed and Due Date before the as-of date |
| Pending task | Any task not Completed |
| Project completion | Simple average of its task progress |
| Delayed project | Not completed, and deadline passed, or at most 14 days away with completion below 75% |
| At Risk | Not Delayed but has overdue tasks |
| Escalation | High/Critical overdue task; deadline-with-low-completion rule; unresolved Critical risk |

The Excel **Overdue Days** column shows days late for completed tasks too. **Is Overdue** and overdue KPIs count only open tasks.
The Excel Health and Power BI measures use fixed 14-day / 75% values; changing `.env` affects only n8n.

## Folder structure
```
data/        Excel tracker (action_items.xlsx and state.json are created at runtime)
workflows/   importable n8n JSON
scripts/     excel_bridge.py
dashboard/   web dashboard (index.html)
prompts/     AI system prompts
powerbi/     Power Query, DAX, theme, build guide
reports/     generated reports; samples/ holds simulator output
logs/        execution, notification and escalation logs
tests/       simulator, scenario tests, results, sample requests
docs/        setup, testing, interview, resume, checklist
screenshots/ your own verification screenshots
.env.example
```

## Installation, import, Excel, Power BI and AI setup
See [docs/SETUP.md](docs/SETUP.md) (Windows and VS Code commands, n8n import, AI provider, email)
and [powerbi/BUILD_GUIDE.md](powerbi/BUILD_GUIDE.md).



## Testing results
Offline simulator: all end-to-end checks passed. Scenario tests: 15/15 passed (including stand-in AI).
These do not replace testing in n8n, Excel, Power BI or with a real model. See [docs/TESTING.md](docs/TESTING.md).

## Limitations
- Single user, local only. The bridge and webhooks have **no authentication**; never expose them to a network or tunnel. Reviewer names are not verified.
- The AI check catches unknown IDs and numbers. It cannot catch a real number attached to the wrong item, invented causes, names or number words. **Review every AI text.**
- Small local models may fail the format or grounding check often, giving the fallback.
- The meeting fallback does not summarise; it reads `Action: ... | Owner: ... | Due: YYYY-MM-DD` lines.
- One reminder per task, type, date and mode. Overdue tasks are reminded again on a new date (today's date must be in use). A crash between sending and recording could cause a repeat.
- Approved action items go to `data/action_items.xlsx`, not the Tasks sheet, so they do not change task KPIs or the dashboard.
- Save Excel before running workflows. No PDF export.

## Future enhancements
Webhook authentication, a database, moving approved actions into Tasks, project status history for trends, PDF export, Teams/Slack alerts.

## Publishing to GitHub
`.gitignore` excludes `.env`, runtime logs, reports and state. Keys belong in n8n Credentials. If you re-export workflows from n8n, check them for personal emails or IDs before committing.
