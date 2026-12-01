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
    ├── 01_Config.gs                       # Global constants, colors, headers, widths, off days, and named ranges
    ├── 02_Dashboard.gs                    # Modern SaaS Command Center & Executive Analytics
    ├── 03_DSR.gs                          # Daily Status Report (DSR) text generator & date helpers
    ├── 04_Menu.gs                         # Single top-level 'Tasks Ledger' menu with modular submenus
    ├── 05_Setup.gs                        # Sheet scaffolding, named lists, grid formatting, and trimming
    ├── 06_Sidebar.gs                      # Right-hand persistent sidebar controller & inline fallback
    ├── 07_Sidebar.html                    # Right-hand persistent sidebar UI (Stacked Add Task & DSR switcher)
    ├── 08_Tasks.gs                        # Batch/single task creation backend, blank row reuse, and rollover
    └── 09_Utils.gs                        # Timezone/off-day resolution, status & project dropdowns, and date helpers
```

### File Mapping & Responsibilities

| File | Primary Role | Key Functions / Constants | Description |
| :--- | :--- | :--- | :--- |
| [`01_Config.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/01_Config.gs) | Configuration & Constants | `DAY_NAMES`, `OFF_DAY_INDICES`, `HEADERS`, `COLUMN_WIDTHS`, `STATUS_OPTIONS`, `DEFAULT_PROJECTS`, `COLORS`, `FONT_FAMILY`, `FONT_SIZE`, `LISTS_SHEET_NAME`, `TASKS_SHEET_NAME`, `NAMED_RANGES` | Central registry for system colors (including `weekendBg`), column widths, font configurations, off-day indices (`[0, 6]`), named range names (`StatusList`, `ProjectList`), default status & project definitions, and fallback tasks sheet name (`Tasks Ledger`). |
| [`02_Dashboard.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/02_Dashboard.gs) | Executive Analytics | `showDashboard`, `createOrUpdateDashboard`, `collectDashboardMetrics`, `trimDashboardRows`, `makeUnicodeProgressBar` | Modern SaaS Command Center rendering 6 KPI cards, status distribution, and project performance tables; auto-trims extra rows and columns for a clean canvas; launches DSR sidebar. |
| [`03_DSR.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/03_DSR.gs) | Daily Status Reporting | `getDSRInitData`, `generateDSRText`, `formatToDDMMYYYY`, `getMonthSheetForDate`, `saveDSRToSheet` | Generates project-grouped DSRs by date (Completed, WIP, Blockers, Plan) with `(Off Day)` weekend annotations for the Command Center sidebar. |
| [`04_Menu.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/04_Menu.gs) | User Interface Navigation | `onOpen`, `createDailyTasksMenu`, `createDashboardMenu`, `createSetupMenu`, `installSidebarTrigger`, `onSpreadsheetOpen` | Mounts a single top-level `Tasks Ledger` menu with three submenus (`Daily Tasks`, `Dashboard`, `Setup & Maintenance`); prioritizes auto-launching the sidebar on open and provides an installable auto-open trigger. |
| [`05_Setup.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/05_Setup.gs) | Scaffolding & Formatting | `buildMonthlyTodoTracker`, `createCurrentMonthSheet`, `createNextMonthSheet`, `createMonthSheet`, `ensureListsSheet`, `createNamedLists`, `syncNamedRanges`, `upsertNamedRange`, `syncTrackerFormatting`, `setupListsSheet`, `getOrCreateSheet`, `setupMonthSheet`, `styleDateAndDay`, `trimExtraGrid`, `applyColumnWidths`, `formatSheetColumns` | Creates, formats, and resets current month (`MM-YY`) and `Lists` sheets; populates Status (Col A) and Projects (Col B); registers `StatusList` and `ProjectList` named ranges; trims extra blank grid rows and columns; enforces frozen panes and typography. |
| [`06_Sidebar.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/06_Sidebar.gs) | Persistent Sidebar Engine | `showSidebar`, `showAddTaskSidebar`, `showDSRSidebar`, `getSidebarHtmlOutput`, `getSidebarInitData`, `getInlineSidebarHtml` | Manages right-hand 300px sidebar; loads `07_Sidebar.html` with inline fallback; auto-detects active sheet to show Add Task (on month sheets) or Generate DSR (on Dashboard). |
| [`07_Sidebar.html`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/07_Sidebar.html) | Right Sidebar UI | Tab switcher (`Add Task` / `DSR`), Project & Status dropdowns, stacked task cards (`+ Add Another Task`), off-day badge, instant DSR preview & single `Copy` button | Docked right-side command center supporting batch task creation under shared Date/Project/Status, background focus sync without clearing queued rows, and one-click DSR clipboard export. |
| [`08_Tasks.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/08_Tasks.gs) | Task Operations | `parseTaskDateContext`, `findChronologicalInsertRow`, `addMultipleTasksForProject`, `addTaskForToday`, `saveTaskEntry`, `rolloverYesterdayTasks` | Handles batch/single task insertion into the target `MM-YY` sheet without shifting sheet focus, blank row reuse, chronological insertion, and weekend-aware pending task rollover. |
| [`09_Utils.gs`](file:///home/rvkt/Documents/appscript/Tasks%20Ledger/09_Utils.gs) | Helpers & Data Validation | `getMonthSheetName`, `isOffDayIndex`, `isOffDayDateStr`, `buildDateContext`, `getTodayContext`, `getYesterdayContext`, `getRolloverSourceContexts`, `getTasksSheet`, `jumpToToday`, `getListSourceRange`, `getStatusEntries`, `getStatusList`, `getProjectList`, `applyColumnListValidation`, `applyStatusFormatting`, `applyProjectFormatting`, `findDateRows` | Resolves monthly sheet names, spreadsheet timezones, and weekend off-day checks; binds Status and Project dropdown validations to named ranges (`StatusList`, `ProjectList`); applies Status colors and weekend row shading (`#F1F5F9`). |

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
- **Weekend Off-Day Shading:** Saturday and Sunday rows (`Sat` / `Sun` in Column B) receive `#F1F5F9` background shading via conditional formatting while preserving active Status colors and allowing tasks to be recorded on weekends.

---

### 3.2 Lists Sheet Schema (`Lists`)

The `Lists` sheet acts as the single source of truth for dropdown validations, named ranges (`StatusList`, `ProjectList`), and color maps.

| Column # | Column Letter | Header Name | Width (px) | Alignment | Named Range | Description |
| :---: | :---: | :--- | :---: | :---: | :--- | :--- |
| **1** | **A** | `Status` | 160 | Center | `StatusList` (`Lists!A2:A`) | Master list of task statuses and their associated background colors. |
| **2** | **B** | `Projects` | 200 | Left | `ProjectList` (`Lists!B2:B`) | Master list of projects for sheet dropdowns and sidebar `<select>`. |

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
> `applyStatusFormatting()` and `applyProjectFormatting()` bind Column F (`setAllowInvalid(false)`) to `StatusList` (`Lists!A2:A`) and Column D (`setAllowInvalid(true)`) to `ProjectList` (`Lists!B2:B`) via `getListSourceRange()`. Conditional formatting rules apply Status background colors (`=$F2="<Status>"`) first, followed by weekend shading (`=OR($B2="Sat",$B2="Sun")`).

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

### 4.1 Custom Toolbar Menu (`04_Menu.gs`)

The spreadsheet UI mounts a single top-level **`Tasks Ledger`** menu with three submenus:

```
Tasks Ledger
├── Daily Tasks
│   ├── Roll Over Pending Tasks         --> rolloverYesterdayTasks()
│   └── Jump to Today                   --> jumpToToday()
├── Dashboard
│   ├── Open / Refresh Dashboard        --> showDashboard()
│   └── Remove Extra Rows from Dashboard --> trimDashboardRows()
└── Setup & Maintenance
    ├── Sync Lists, Projects & Formatting --> syncTrackerFormatting()
    ├── Create / Sync Named Lists         --> createNamedLists()
    ├── Build / Reset Current Month       --> buildMonthlyTodoTracker()
    ├── Create Current Month Sheet        --> createCurrentMonthSheet()
    ├── Create Next Month Sheet           --> createNextMonthSheet()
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

### 4.3 Task Insertion Engine (`08_Tasks.gs` & `07_Sidebar.html`)

1. **Stacked Task Entry in Command Center Sidebar**:
   - Evaluates `getSidebarInitData()` to fetch today/yesterday dates, `StatusList` options, and `ProjectList` options.
   - Shares **Date** (with `Today` / `Yest` shortcuts and `(Off Day)` weekend indicator), **Project** (`<select>`), and **Status** (`<select>`) across a stack of `.task-row-card` items (`Task Name` + `Notes`), expandable via **`+ Add Another Task`**.
2. **Batch & Single Submission (`addMultipleTasksForProject` / `addTaskForToday`)**:
   - Validates that at least one `Task Name` is non-empty.
   - Calls `findDateRows(sheet, targetDateStr, tz)` to locate rows matching the selected date in column A (creating missing month sheets silently with `keepFocus = true`).
   - **Blank Row Reuse:** Reuses any empty `Task Name` rows for that date first.
   - **Batch Row Insertion:** Inserts remaining tasks together (`sheet.insertRowsAfter(...)`) chronologically, applies `Roboto Mono`, borders, Date/Day styling, and Status/Project validations once.
   - **Focus Preservation:** Leaves the user's active sheet and cell selection untouched.

### 4.4 Task Rollover Engine (`rolloverYesterdayTasks`)

1. **Automatic Execution on `onOpen` (Weekend-Aware)**:
   - Runs silently upon spreadsheet load (`rolloverYesterdayTasks(true)`), **skipping auto-rollover on Saturday and Sunday** (`todayCtx.isOffDay`).
   - Can be manually triggered anytime via `Tasks Ledger > Daily Tasks > Roll Over Pending Tasks`.
2. **Source Scanning & Eligibility (`getRolloverSourceContexts`)**:
   - On working days following a weekend (e.g. Monday), scans **Friday, Saturday, and Sunday** so both unfinished weekday work and any unfinished weekend tasks roll into the current working day.
   - Identifies non-empty tasks with uncompleted statuses (`Pending`, `In Progress`, `Not Started`, or blank), ignoring `Completed` and `Cancelled`.
3. **Move Strategy & Grid Cleanliness**:
   - Cleans up source rows in descending row order (deletes surplus rows or clears columns C–F on single calendar rows).
   - Batch-saves rolled-over tasks into today as `'Pending'` via `addMultipleTasksForProject()` without shifting focus.
4. **Cross-Month Boundary Support**:
   - Works seamlessly across month and year transitions (e.g. November 30 to December 1, or December 31 to January 1).

### 4.5 Quick Navigation (`jumpToToday`)

- Calculates current date in the spreadsheet timezone.
- Switches active sheet to current month (`MM-YY`).
- Selects column C of the first row matching today's date.

### 4.6 Daily Status Report (DSR) Engine (`03_DSR.gs` & `07_Sidebar.html`)

1. **Sidebar DSR Tab & Date Selection**:
   - Built into the `📄 DSR` tab of the Command Center sidebar with an HTML5 date picker and quick shortcuts (`Today`, `Yest`).
   - Selecting `Today`, `Yest`, or clicking `Generate DSR Report` invokes `getDSRInitData(dateVal)`.
2. **Project-Grouped Structuring**:
   - Resolves the month sheet corresponding to the chosen date via `getMonthSheetForDate()`.
   - Collects all tasks recorded on that date and groups them by Project Name (annotating weekend dates as `(Off Day)`).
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
3. **One-Click Copy**:
   - Single full-width `📋 Copy` button copies the formatted report to the clipboard.

### 4.7 Modern SaaS Command Center Dashboard (`02_Dashboard.gs`)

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

### 4.8 Always-Visible Command Center Sidebar Engine (`06_Sidebar.gs` & `07_Sidebar.html`)

1. **Immediate Auto-Launch on Open**:
   - Prioritized at the very top of `onOpen(e)`: opens the sidebar before running background maintenance or task rollover so the UI is visible immediately without delay.
   - Defensive checks guard against `null` active sheet references on initial document loading.
2. **Installable Trigger Resilience (`installSidebarTrigger`)**:
   - Simple triggers run in restricted authorization modes (`AuthMode.LIMITED`).
   - Running `Tasks Ledger > Setup & Maintenance > Install Always-Visible Sidebar Trigger` installs an installable `onSpreadsheetOpen` trigger bound to the document. This guarantees the sidebar auto-opens with full authorization.
3. **Zero-Lag Instant Client-Side Rendering**:
   - Default tab (`tabBtnTask`) and panel (`panelTask`) are marked `active` in the markup, eliminating the blank grey screen while waiting for server round-trips.
   - Pre-populates local ISO date inputs and the first stacked task card immediately on load so the form is interactable in 0 ms, with server timezone adjustments and Project/Status dropdowns applied seamlessly when `getSidebarInitData` returns.
4. **Active Workflow Persistence**:
   - Key navigation and maintenance routines (`jumpToToday`, `showDashboard`, `rolloverYesterdayTasks`, `buildMonthlyTodoTracker`, `syncTrackerFormatting`, `createCurrentMonthSheet`, `createNextMonthSheet`, and `trimDashboardRows`) automatically ensure the sidebar remains visible without cluttering menus.
5. **Window Focus Auto-Sync**:
   - Listens to window focus events (`window.addEventListener('focus', ...)`) to silently refresh Project and Status lists without clearing queued task rows, selected dates, or active tab state.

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
