# Power BI Build Guide

**No .pbix file is included.** It must be created in Power BI Desktop (free, Windows).
The M, DAX and theme files here have **not been run in Power BI**. Check every value against the table at the end.

## 1. Load data
1. In Excel, open `data/ProjectPulse_Tracker.xlsx`, then save and close it.
2. Power BI Desktop > Blank report > Transform data.
3. Create the queries in `PowerQuery.m` in order. Edit `WorkbookPath` first.
4. If asked about privacy levels, set the local file to **Organizational**. Choose Close & Apply.
5. File > Options > Current file > Data Load: turn off **Auto date/time**.
6. View > Themes > Browse for themes > `ProjectPulse_Theme.json`.

## 2. Model
Create the DateTable and measures from `DAX_Measures.dax`. Right-click DateTable > Mark as date table (column Date).
Format the rate and completion measures as Percentage, and turnaround as a decimal number.

| From (many) | To (one) | Active | Filter direction |
|---|---|---|---|
| Tasks[Project ID] | Projects[Project ID] | Yes | Single |
| Risks[Project ID] | Projects[Project ID] | Yes | Single |
| Tasks[Assigned Employee] | Employees[Employee Name] | Yes | Single |
| Tasks[Due Date] | DateTable[Date] | Yes | Single |
| Tasks[Completion Date] | DateTable[Date] | **No (inactive)** | Single |

Delete any other auto-detected relationship. `Settings` stays unconnected. Employee names must be unique.

## 3. Layout for all pages
Canvas 16:9 (1280 x 720). 20 px margins, 12 px gaps. Title top-left (20, 12), slicers top-right,
KPI cards in a row at y=80 (height 100), charts below in two rows. Use the same positions on every page.
Add a footer text box: "Synthetic demonstration data".

## Page 1: Executive Overview
| Visual | Fields |
|---|---|
| 5 cards | Total Projects; Active Projects; Completed Projects; Task Completion Rate; Overdue Tasks |
| Donut: project status | Legend Projects[Project Status]; Values Total Projects |
| Clustered bar: tasks by status | Y Tasks[Task Status]; X Total Tasks |
| Table: project snapshot | Project Name, Project Manager, Deadline, Project Completion %, Project Health |
| Slicers | Projects[Priority], Projects[Project Manager] |

The card "Task Completion Rate" is the overall completion rate by task count.

## Page 2: Task and Employee Performance
| Visual | Fields |
|---|---|
| 4 cards | Total Tasks; Completed Tasks; Pending Tasks; Task Completion Rate |
| Bar: tasks per employee | Y Employees[Employee Name]; X Total Tasks |
| Stacked bar: completed vs pending | Y Employee Name; X Completed Tasks, Pending Tasks |
| Matrix: workload | Rows Employee Name; Columns Tasks[Priority]; Values Pending Tasks |
| Donut: priority distribution | Legend Tasks[Priority]; Values Total Tasks |
| Slicers | Employees[Department], Projects[Project Name] |

Workload here means the number of pending tasks. It does not measure effort or hours.

## Page 3: Deadline and Risk Analysis
| Visual | Fields / filter |
|---|---|
| 4 cards | Overdue Tasks; Upcoming Deadlines (14 Days); Delayed Projects; High-Risk Projects |
| Table: overdue | Task ID, Task Name, Assigned Employee, Due Date, Priority, Overdue Tasks; visual filter Overdue Tasks is 1 |
| Table: upcoming | Task ID, Task Name, Due Date, Upcoming Deadlines (14 Days); visual filter the measure is 1 |
| Table: delayed projects | Project Name, Deadline, Project Completion %, Project Health; visual filter Project Health is Delayed |
| Table: high-risk projects | Project Name, Open High or Critical Risks; visual filter greater than 0 |
| Donut: risk severity (open) | Legend Risks[Severity]; Values Open Risks |
| Slicers | Projects[Project Name], Risks[Severity] (filters risk visuals only) |

## Page 4: Project Performance Analytics
| Visual | Fields |
|---|---|
| 2 cards | On-Time Completion Rate; Average Turnaround Time |
| Bar: completion by project | Y Projects[Project Name]; X Project Completion % |
| Line: monthly completions | X DateTable[Year Month]; Y Tasks Completed By Month |
| Matrix: department performance | Rows Employees[Department]; Values Total Tasks, Completed Tasks, Task Completion Rate, On-Time Completion Rate, Average Turnaround Time |
| Slicers | Projects[Project Name], Employees[Department] |

On the line chart, add a visual filter: Tasks Completed By Month is greater than 0.
Department figures reflect task mix as well as performance; do not use them to rank people.

## 4. Conditional formatting
- Project Health column > Cell elements > Font colour > Format style **Field value** > `Health Colour`.
- Project Completion %: data bars. Overdue Tasks in matrices: light red background when greater than 0.
- Priority/severity: rules, Critical = red, High = amber.

## 5. Refresh (not real-time)
1. Edit and **save** the Excel file. 2. In Power BI Desktop choose **Home > Refresh**.
n8n does not change the master tracker. Scheduled refresh in the Power BI Service needs publishing,
a supported account and, for a local file, an on-premises data gateway. It is not set up here.

## 6. Validate (calculated from the shipped sample data, as of 28-Nov-2026)
| Measure (no slicer selected) | Expected |
|---|---|
| Total / Active / Completed Projects | 8 / 5 / 2 |
| Total / Completed / Pending Tasks | 120 / 86 / 34 |
| Overdue Tasks | 7 |
| Task Completion Rate | 71.7% |
| On-Time Completion Rate | 82.6% (71 of 86) |
| Average Turnaround Time | 13.8 days |
| Upcoming Deadlines (14 Days) | 8 |
| Delayed Projects | 1 |
| Open Risks | 8 |
| High-Risk Projects | 4 |

Take your own screenshots into `screenshots/` once the values match.
