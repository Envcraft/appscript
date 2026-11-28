# GEMINI.md — Google Apps Script Repository Manual & Architecture Reference

> **Role & Scope:** This document is the authoritative engineering manual and operational specification for AI agents (Gemini / Antigravity) and human developers maintaining the `appscript` repository. It provides complete, verified context on the repository structure, Google Apps Script architecture, spreadsheet schemas, UI dialogs, operational workflows, and development guidelines.

---

## 1. Project Overview

- **Repository Name:** `appscript`
- **Remote Repository:** `https://github.com/Envcraft/appscript.git`
- **Local Root:** `/home/rvkt/Documents/appscript`
- **Host Platform:** Google Sheets / Google Workspace
- **Runtime Environment:** Google Apps Script (V8 Runtime)
- **Primary Subproject:** **Tasks Ledger** (`Tasks Ledger/`)
- **Core Purpose:** An automated, high-efficiency personal and project task tracking system built into Google Sheets. Provides automated tasks ledger sheet generation, pre-populated daily rows, status validation backed by a dynamic reference sheet, interactive task creation dialogs with project auto-complete, and clean typographic styling using `Roboto Mono`.

---

## 2. Directory Structure & File Mapping

```
/home/rvkt/Documents/appscript/
└── Tasks Ledger/                          # Tasks Ledger Apps Script subproject
    ├── GEMINI.md                          # Authoritative AI & developer guide (this file)
    ├── 01_AddTask.html                    # HTML5 modal dialog for adding tasks with autocomplete
    ├── 02_Config.gs                       # Global constants, colors, headers, widths, and statuses
    ├── 03_Dashboard.gs                    # Modern SaaS Command Center & Executive Analytics
    ├── 04_DSR.gs                          # Daily Status Report (DSR) generator, date picker & logging
    ├── 05_DSRDialog.html                  # HTML5 interactive DSR modal with date picker & export
    ├── 06_Menu.gs                         # Google Sheets custom toolbar menus
    ├── 07_Setup.gs                        # Sheet scaffolding, grid formatting, trimming, and generation
    ├── 08_Sidebar.gs                      # Right-hand persistent sidebar controller & inline fallback
    ├── 09_Sidebar.html                    # Right-hand persistent sidebar UI (Add Task & DSR switcher)
    ├── 10_Tasks.gs                        # Task creation backend, blank row reuse, and rollover
    └── 11_Utils.gs                        # Timezone resolution, status & project dropdowns, and date helpers
```

### File Mapping & Responsibilities

| File | Primary Role | Key Functions / Constants | Description |
| :--- | :--- | :--- | :--- |
| [`01_AddTask.html`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/01_AddTask.html) | Modal Presentation Layer | Client-side form controller, date picker (Today / Yesterday / custom date), datalist bindings, async Google Script runners | Modal dialog UI (460x530) styled with `Roboto Mono`; supports date selection for past/current days, project name auto-complete, and batch entry via "Save & Add Another". |
| [`02_Config.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/02_Config.gs) | Configuration & Constants | `HEADERS`, `COLUMN_WIDTHS`, `STATUS_OPTIONS`, `DEFAULT_PROJECTS`, `COLORS`, `FONT_FAMILY`, `FONT_SIZE`, `LISTS_SHEET_NAME`, `TASKS_SHEET_NAME` | Central registry for system colors, column widths, font configurations, default status & project definitions, and fallback tasks sheet name (`Tasks Ledger`). |
| [`03_Dashboard.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/03_Dashboard.gs) | Executive Analytics | `showDashboard`, `createOrUpdateDashboard`, `collectDashboardMetrics`, `trimDashboardRows`, `makeUnicodeProgressBar` | Modern SaaS Command Center rendering 6 KPI cards, status distribution, and project performance tables; auto-trims extra rows and columns for a clean canvas; launches DSR sidebar. |
| [`04_DSR.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/04_DSR.gs) | Daily Status Reporting | `showDSRDialog`, `getDSRInitData`, `generateDSRText`, `saveDSRToSheet`, `getDSRHtmlOutput`, `getInlineDSRHtml` | Generates project-grouped DSRs by date (Completed, WIP, Blockers, Plan), calendar picker controller, and sheet logging. |
| [`05_DSRDialog.html`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/05_DSRDialog.html) | DSR Presentation Layer | Client-side date picker, live DSR preview, copy to clipboard, and .txt export | Interactive modal dialog (600x640) with visual date selector and one-click export actions. |
| [`06_Menu.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/06_Menu.gs) | User Interface Navigation | `onOpen`, `installSidebarTrigger`, `onSpreadsheetOpen`, `createDailyTasksMenu`, `createDSRMenu`, `createDashboardMenu`, `createSetupMenu` | Injects four modular top-level menus (`Daily Tasks`, `DSR`, `Dashboard`, `Setup & Maintenance`) into toolbar; prioritizes auto-launching sidebar immediately on open and provides installable auto-open trigger. |
| [`07_Setup.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/07_Setup.gs) | Scaffolding & Formatting | `buildMonthlyTodoTracker`, `createCurrentMonthSheet`, `createNextMonthSheet`, `createMonthSheet`, `ensureListsSheet`, `syncTrackerFormatting`, `setupListsSheet`, `getOrCreateSheet`, `setupMonthSheet`, `styleDateAndDay`, `trimExtraGrid`, `applyColumnWidths`, `formatSheetColumns` | Creates, formats, and resets current month (`11-26`) and lists sheets; populates Status (Col A) and Projects (Col B); trims extra blank grid rows and columns; enforces frozen panes and typography. |
| [`08_Sidebar.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/08_Sidebar.gs) | Persistent Sidebar Engine | `showSidebar`, `showAddTaskSidebar`, `showDSRSidebar`, `getSidebarInitData`, `getSidebarHtmlOutput`, `getInlineSidebarHtml` | Manages right-hand 300px sidebar; auto-detects active sheet to show Add Task (on month sheets) or Generate DSR (on Dashboard). |
| [`09_Sidebar.html`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/09_Sidebar.html) | Right Sidebar UI | Live sheet syncing, tab switcher (`Add Task` / `DSR`), rapid task logging, project datalist, instant DSR preview | Docked right-side form interface eliminating modal interruptions; supports continuous entry and DSR export. |
| [`10_Tasks.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/10_Tasks.gs) | Task Operations | `showAddTaskDialog`, `getAddTaskHtmlOutput`, `getInlineAddTaskHtml`, `getAddTaskInitData`, `addTaskForToday`, `saveTaskEntry`, `rolloverYesterdayTasks` | Displays modal dialog via multi-path probe & inline fallback, manages task insertion for today or any past/selected date into active month sheet (`11-26`), and handles uncompleted task rollover. |
| [`11_Utils.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/11_Utils.gs) | Helpers & Data Validation | `getTasksSheet`, `getMonthSheetName`, `getTodayContext`, `getYesterdayContext`, `jumpToToday`, `getStatusEntries`, `getStatusList`, `getProjectList`, `applyStatusFormatting`, `applyProjectFormatting`, `findDateRows` | Resolves monthly tasks sheet (`11-26`), spreadsheet timezones and dates (today and yesterday), applies status & project data validation (linked to `Lists!B2:B`), and locates date rows. |

---

## 3. Data Schema & Spreadsheet Architecture

### 3.1 Monthly Sheet Schema (`MM-YY`, e.g. `11-26`)

The system organizes daily tasks in dedicated monthly sheets named using the `MM-YY` format (e.g. **`11-26`** for November 2026, **`12-26`** for December 2026). All daily task entry, jump navigation, and rollover routines automatically resolve to the active month sheet.

| Column # | Column Letter | Header Name | Width (px) | Alignment | Data Type / Format | Description |
| :---: | :---: | :--- | :---: | :---: | :--- | :--- |
| **1** | **A** | `Date` | 120 | Center | Date (`yyyy-mm-dd`) | ISO formatted calendar date; styled in bold navy (`#243B53`). |
| **2** | **B** | `Day` | 60 | Center | Text (`Sun`..`Sat`) | Three-letter abbreviation of the day of the week; styled in muted gray (`#52606D`). |
| **3** | **C** | `Task Name` | 360 | Center | Text | Primary task title/description. Required field. |
| **4** | **D** | `Project Name` | 120 | Center | Text | Associated project or initiative. Auto-suggested in UI dialog. |
| **5** | **E** | `Notes` | 120 | Center | Text | Optional notes, sub-tasks, or execution details. |
| **6** | **F** | `Status` | 120 | Center | Dropdown / Validation | Validated against `Lists` sheet; formatted with dynamic conditional colors. |

#### Sheet Grid & View Settings:
- **Frozen Rows:** Row 1 (Header).
- **Frozen Columns:** Columns 1 & 2 (`Date` and `Day`).
- **Header Row Height:** 28 px (`#243B53` background, `#FFFFFF` bold text).
- **Data Row Heights:** 24 px.
- **Font:** `Roboto Mono`, size `10pt`.
- **Borders:** Thin solid border `#D9E2EC` on all cells.
- **Grid Trimming:** Extra rows beyond total days in month (or total tasks) and extra columns beyond column F (column 6) are pruned via `trimExtraGrid()`.

---

### 3.2 Lists Sheet Schema (`Lists`)

The `Lists` sheet acts as the single source of truth for dropdown validations and color maps.

| Column # | Column Letter | Header Name | Width (px) | Alignment | Description |
| :---: | :---: | :--- | :---: | :---: | :--- |
| **1** | **A** | `Status` | 160 | Center | Master list of task statuses and their associated background colors. |

#### Default Status Configurations:

| Status Label | Hex Background | Visual Preview / Color Tone | Semantic Intent |
| :--- | :---: | :--- | :--- |
| `Not Started` | `#E5E7EB` | Gray | Newly added task awaiting work |
| `Pending` | `#FEF3C7` | Amber / Soft Yellow | Task scheduled or waiting on prerequisite |
| `In Progress` | `#DBEAFE` | Soft Blue | Actively being executed |
| `On Hold` | `#FCE7F3` | Soft Pink | Paused / blocked by external factors |
| `Completed` | `#DCFCE7` | Soft Green | Finished and verified |
| `Cancelled` | `#FEE2E2` | Soft Red | Abandoned or no longer required |

> [!NOTE]
> When `applyStatusFormatting()` runs, it checks whether the `Lists` sheet exists. If present, it binds the dropdown validation rule to `Lists!A2:A` (`setAllowInvalid(false)`). Conditional formatting rules apply custom formulas (`=$F2="<Status>"`) reflecting the background color from `Lists` or fallback defaults.

---

### 3.3 Dashboard Sheet Schema (`Dashboard`)

The `Dashboard` sheet is a dedicated visual Command Center styled like a modern SaaS web application. It features zero grid clutter, soft card containers, bold metrics, and side-by-side analytical tables.

- **Layout Structure (14 Columns)**:
  - **Rows 2-3**: Executive Title Banner (`#243B53` Navy) and Subtitle timestamp bar (`#F0F4F8`).
  - **Rows 5-7**: 6 KPI Cards:
    1. `TOTAL TASKS`: Total tasks logged across all active monthly sheets.
    2. `COMPLETED`: Finished tasks count and % share (`#10B981` Green).
    3. `IN PROGRESS`: Actively executing tasks (`#3B82F6` Blue).
    4. `PENDING / QUEUED`: Backlog tasks awaiting execution (`#D97706` Amber).
    5. `ON HOLD / BLOCKED`: Paused items and blockers requiring intervention (`#DB2777` Pink).
    6. `COMPLETION RATE`: Velocity percentage gauge (`#6366F1` Indigo).
  - **Rows 9-16**: Side-by-side analytical tables:
    - **Status Distribution (Cols B-F)**: Status name, item count, percentage share, and Unicode visual progress bar (`██████░░░░`).
    - **Project Performance (Cols H-M)**: Project name, total tasks, completed, in progress, and % complete.

---

### 3.4 DSR Sheet Schema (`DSR`)

The `DSR` sheet serves as an automated historical log of daily status reports exported from the DSR generator.

| Column # | Column Letter | Header Name | Width (px) | Alignment | Description |
| :---: | :---: | :--- | :---: | :---: | :--- |
| **1** | **A** | `Saved At` | 160 | Center | ISO timestamp (`yyyy-MM-dd HH:mm:ss`) when the DSR was archived. |
| **2** | **B** | `Report Date` | 120 | Center | Date of the report in `DD/MM/YYYY` format. |
| **3** | **C** | `DSR Content` | 600 | Left | Complete structured DSR text categorized by Project. |

---

## 4. Operational Workflows & Core Mechanics

### 4.1 Custom Toolbar Menus (`Menu.gs`)

The spreadsheet UI mounts four dedicated top-level toolbar menus:

```
1. Daily Tasks
├── ⚡ Command Center Sidebar      --> showAddTaskSidebar()
├── Add Task (Modal Dialog)       --> showAddTaskDialog()
├── Roll Over Yesterday's Tasks   --> rolloverYesterdayTasks()
└── Jump to Today                 --> jumpToToday()

2. DSR
├── ⚡ Command Center Sidebar      --> showDSRSidebar()
└── Generate DSR (Modal Dialog)   --> showDSRDialog()

3. Dashboard
├── Open / Refresh Dashboard      --> showDashboard()
├── ⚡ Command Center Sidebar      --> showDSRSidebar()
└── Remove Extra Rows from Dashboard --> trimDashboardRows()

4. Setup & Maintenance
├── ⚡ Command Center Sidebar      --> showSidebar()
├── Sync Lists, Projects & Formatting --> syncTrackerFormatting()
├── Build / Reset Current Month   --> buildMonthlyTodoTracker()
├── Create Current Month Sheet    --> createCurrentMonthSheet()
├── Create Next Month Sheet       --> createNextMonthSheet()
└── Install Always-Visible Sidebar Trigger --> installSidebarTrigger()
```

### 4.2 Sheet Creation & Scaffolding Lifecycle

1. **`buildMonthlyTodoTracker()`**:
   - Master setup entry point for fresh installations or resets.
   - Creates or resets the `Lists` sheet at index 0.
   - Generates and formats the current month's sheet (e.g. `11-26`), populating every day of the month with initial daily rows.
   - Activates the month sheet.

2. **`createCurrentMonthSheet()` & `createNextMonthSheet()`**:
   - Safe, non-destructive initializers for monthly sub-sheets.
   - Verifies if the target month sheet already exists before creating.
   - Inserts the new sheet directly to the left of the `Lists` sheet.
   - Pre-populates all calendar dates for that month, establishes frozen panes, formats columns, and applies data validations.

3. **`syncTrackerFormatting()`**:
   - Syncs formatting across `Tasks Ledger` and all sheets matching `^(0[1-9]|1[0-2])-\d{2}$`.
   - Re-applies font family (`Roboto Mono`), font size (`10`), center alignment, column widths, status validation, and conditional formatting rules.
   - Trims surplus blank rows and columns without touching or deleting existing task data.

### 4.3 Task Insertion Engine (`Tasks.gs` & `AddTask.html`)

1. **User Opens Modal (`showAddTaskDialog`)**:
   - Evaluates `getAddTaskInitData()` to fetch:
     - Today's date string and day name according to spreadsheet timezone (`getTodayContext`).
     - Available status options from `Lists`.
     - Unique project names already present in column D of the current month sheet to populate autocomplete suggestions.
2. **Task Submission (`addTaskForToday`)**:
   - Validates that `Task Name` is not empty.
   - Calls `findDateRows(sheet, todayStr, tz)` to find all rows matching today's date in column A.
   - **Blank Row Reuse:** If an existing row for today has an empty `Task Name` (column C), that row is reused.
   - **New Row Insertion:** If all existing rows for today already contain tasks, a new row is inserted immediately after the last entry for today (`sheet.insertRowAfter(...)`).
   - Copies styling, applies `Roboto Mono`, sets cell borders, styles date and day, and attaches status validation.
   - Automatically shifts active selection to the newly saved task cell.

### 4.4 Task Rollover Engine (`rolloverYesterdayTasks`)

1. **Automatic Execution on `onOpen`**:
   - Runs silently upon spreadsheet load (`rolloverYesterdayTasks(true)`).
   - Can also be manually triggered via `Todo Tracker > Roll Over Yesterday's Tasks`.
2. **Eligibility Filtering**:
   - Identifies tasks on yesterday's date (`getYesterdayContext`) with non-empty task names and uncompleted statuses (`Pending`, `In Progress`, `Not Started`, or blank).
   - Ignores tasks with status `Completed` or `Cancelled`.
3. **Move Strategy & Grid Cleanliness**:
   - Extracts eligible tasks and sorts them in descending row order.
   - Cleans up yesterday's rows: if extra rows exist for yesterday, deletes surplus rows; if only a single row exists, clears columns C–F (`Task Name`, `Project Name`, `Notes`, `Status`) to preserve calendar integrity.
   - Automatically provisions today's month sheet if missing.
   - Re-inserts each task into today's date with status set to `'Pending'`, reusing empty daily rows or appending cleanly.
4. **Cross-Month Boundary Support**:
   - Works seamlessly across month and year transitions (e.g. November 30 to December 1, or December 31 to January 1).

### 4.5 Quick Navigation (`jumpToToday`)

- Calculates current date in the spreadsheet timezone.
- Switches active sheet to current month (`MM-YY`).
- Selects column C of the first row matching today's date.

### 4.6 Daily Status Report (DSR) Engine (`DSR.gs` & `DSRDialog.html`)

1. **Interactive Date Selection & Calendar Picker**:
   - `showDSRDialog()` opens an HTML5 modal dialog (600x640) equipped with an interactive date picker (`<input type="date">`) and quick shortcuts (`Today`, `Yesterday`).
   - Selecting any date immediately refreshes the DSR content dynamically without reloading the spreadsheet.
2. **Project-Grouped Structuring**:
   - Resolves the month sheet corresponding to the chosen date.
   - Collects all tasks recorded on that date and groups them by Project Name.
   - Categorizes tasks strictly into the four standard DSR quadrants:
     ```text
     Project Name: [Project Name]
     Date: [DD/MM/YYYY]

     Tasks Completed:
     - Tasks with completed status

     Work in Progress:
     - Tasks with in-progress status

     Blockers / Issues:
     - Tasks with blocked / on-hold status

     Plan for Next Working Day:
     - Tasks with hold, pending, and not started status
     ```
3. **One-Click Export Options**:
   - `Copy to Clipboard`: Instant copying of formatted text with visual confirmation.
   - `Save to Sheet`: Appends the full report and metadata into the permanent `DSR` sheet.
   - `Download .txt`: Saves a timestamped plain text file locally.
4. **Resilient Loading**:
   - `getDSRHtmlOutput()` probes file paths and falls back automatically to `getInlineDSRHtml()` to ensure the dialog never crashes even without separate HTML file provisioning.

### 4.7 Modern SaaS Command Center Dashboard (`Dashboard.gs`)

1. **Architecture & Visual Design**:
   - Invoked via `Dashboard > Open / Refresh Dashboard` (`showDashboard()`).
   - Builds/refreshes the `Dashboard` sheet at index 0.
   - Hides background gridlines for a clean canvas aesthetic.
   - Employs `Roboto Mono` across all digits, metrics, and labels.
2. **Live Metric Aggregation**:
   - Computes `Total Tasks`, `Completed`, `In Progress`, `Pending`, `Not Started`, `On Hold / Blocked`, and `Completion Rate %`.
   - Aggregates metrics on a per-project basis with individual completion percentages.
3. **14-Column Layout**:
   - **Header Banner**: Navy `#243B53` title bar with dynamic `Last Refreshed` timestamp.
   - **6 Executive KPI Cards**: Total, Completed, In Progress, Pending/Queued, Blocked/Hold, and Completion Velocity.
   - **Dual Analytical Tables**:
     - *Status Distribution*: Status badges, counts, percentage shares, and Unicode progress bars (`██████░░░░`).
     - *Project Performance*: Projects sorted by volume with task counts and completion rates.

---

### 4.8 Always-Visible Command Center Sidebar Engine (`Sidebar.gs` & `Sidebar.html`)

1. **Immediate Auto-Launch on Open**:
   - Prioritized at the very top of `onOpen(e)`: opens the sidebar before running background maintenance or task rollover so the UI is visible immediately without delay.
   - Defensive checks guard against `null` active sheet references on initial document loading.
2. **Installable Trigger Resilience (`installSidebarTrigger`)**:
   - Simple triggers run in restricted authorization modes (`AuthMode.LIMITED`).
   - Running `Setup & Maintenance > Install Always-Visible Sidebar Trigger` installs an installable `onSpreadsheetOpen` trigger bound to the document. This guarantees the sidebar auto-opens with full authorization.
3. **Zero-Lag Instant Client-Side Rendering**:
   - Default tab (`tabBtnTask`) and panel (`panelTask`) are marked `active` in the markup, eliminating the blank grey screen while waiting for server round-trips.
   - Pre-populates local ISO date inputs immediately on load so the form is interactable in 0 ms, with server timezone adjustments and project autocomplete applied seamlessly when `getSidebarInitData` returns.
4. **Active Workflow Persistence**:
   - Key navigation and maintenance routines (`jumpToToday`, `showDashboard`, `rolloverYesterdayTasks`, `buildMonthlyTodoTracker`, `syncTrackerFormatting`, `createCurrentMonthSheet`, `createNextMonthSheet`, and `trimDashboardRows`) automatically ensure the sidebar remains visible.
   - Quick access items (`⚡ Command Center Sidebar`) are mounted on all four top-level menus.
5. **Window Focus Auto-Sync**:
   - Listens to window focus events (`window.addEventListener('focus', ...)`) to silently refresh the active sheet context whenever the user switches back to the sidebar.

---

## 5. Development & Coding Conventions

- **Timezone Safety:** Never use standard `new Date().toISOString()` or native date parsing alone without accounting for Google Sheets timezone. Always call `getTodayContext(ss)` which uses `ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC'`.
- **Batch Spreadsheets API Calls:** Minimize round trips to Google Sheets. Use `range.setValues()`, `range.setBackgrounds()`, and `range.setBorder()` over single-cell operations.
- **Defensive Input Handling:** When trimming or reading cell values, always cast with `String(val || '').trim()`.
- **Sheet Grid Boundaries:** After generating or modifying sheet rows and columns, execute `trimExtraGrid()` to eliminate unnecessary grid cells, maintaining spreadsheet speed and preventing visual clutter.
- **Consistent Typography:** The designated font across all sheets and HTML dialogs is **`Roboto Mono`** (`10pt` in sheets, `13px` / `12px` in HTML).

---

## 6. Clasp & Deployment Guide

For local development and syncing with Google Apps Script:

### 6.1 Prerequisites
```bash
npm install -g @google/clasp
```

### 6.2 Clasp Configuration (`.clasp.json`)
When setting up clasp in the repository or subfolder:
```json
{
  "scriptId": "<YOUR_SCRIPT_ID>",
  "rootDir": "Tasks Ledger"
}
```

### 6.3 Useful Clasp Commands
- `clasp login` — Authenticate clasp with Google account.
- `clasp pull` — Fetch latest scripts from Apps Script project.
- `clasp push` — Upload local files (`.gs` and `.html`) to Google Apps Script.
- `clasp open` — Open the project in the Apps Script browser editor.
