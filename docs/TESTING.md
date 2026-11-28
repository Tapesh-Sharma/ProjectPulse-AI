# Testing

## A. Executed (cloud Linux workspace)
- Excel: recalculated in LibreOffice, no error values. Dashboard counts match the workflow KPIs (120 tasks, 86 completed, 7 overdue). Both pivot tables rendered.
- `tests/simulate_workflows.js` (results_simulator.txt): runs the real Code-node JavaScript and calls the real bridge.
- `tests/scenario_tests.py` (results_scenarios.txt): controlled data on a temporary copy.

| # | Scenario | Test | Result and scope |
|---|---|---|---|
|1| Completed before deadline | S01 | Pass (simulator) |
|2| Task becomes overdue | S02 | Pass (simulator) |
|3| Project near deadline | S03 | Pass (simulator) |
|4| High-priority delayed | S04 | Pass (simulator) |
|5| Unresolved risks | S05 | Pass (simulator) |
|6| AI succeeds | S06a, S06b | Pass with **stand-in** model only |
|7| AI unavailable | S07 | Pass (simulator) |
|8| Missing/invalid values | S08, S08b | Pass for bad date, bad progress, missing email |
|9| Email credentials unavailable | S09a, S09b | Pass, failure **simulated** |
|10| No duplicate notifications | S10a, S10b | Pass (simulator) |
|11| Dashboard metrics match source | S11 | Workflow KPIs pass. **Power BI not tested** |

Also exercised once by hand: bridge rejects non-JSON posts, a foreign Host header and an unsafe report name; a stand-in meeting response with an invented deadline and owner had both removed and flagged.

**The simulator is not n8n.** It implements only the node behaviour these workflows use.

## B. Manual verification (record your result)
| Check | Expected | Date / result |
|---|---|---|
| All 6 files import into your n8n version | No unknown nodes or warnings | |
| Run 01-04 manually | Green runs; files in reports/ and logs/ | |
| Run 02 twice | No new messages on second run | |
| Stop the bridge, run a published workflow on schedule | Retries, then error handler runs (its logging also needs the bridge, so check the n8n execution list) | |
| Weekly and daily schedules | Correct report type and timezone | |
| Ollama or Gemini report | `_ai.md`, or fallback stating why; compare facts | |
| Meeting webhooks | Draft, review, action_items.xlsx, follow-up | |
| Live email to your own address | Arrives once | |
| Missing SMTP credential in n8n | Failure logged or n8n shows a configuration error | |
| Excel: XLOOKUP, charts, pivots, dropdowns, filters | Work without repair warnings | |
| Power BI values | Match table in BUILD_GUIDE.md | |
