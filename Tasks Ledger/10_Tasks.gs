/**
 * Opens the modal dialog for adding a task to today or any past/selected date.
 */
function showAddTaskDialog() {
  const html = getAddTaskHtmlOutput()
    .setWidth(480)
    .setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Task (Today / Past Date)');
}

/**
 * Loads the AddTask HTML output safely, checking standard file paths and falling back to inline HTML.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function getAddTaskHtmlOutput() {
  const possiblePaths = ['01_AddTask', 'AddTask', 'Tasks Ledger/01_AddTask', 'Tasks Ledger/AddTask'];
  for (let i = 0; i < possiblePaths.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(possiblePaths[i]);
    } catch (e) {
      // Continue to next candidate path
    }
  }
  // Resilient fallback: render inline HTML if AddTask.html is missing in the Apps Script project
  return HtmlService.createHtmlOutput(getInlineAddTaskHtml());
}

/**
 * Returns today and yesterday date metadata, status options, and existing project suggestions for the dialog.
 * @return {{todayStr: string, todayDisplay: string, yesterdayStr: string, yesterdayDisplay: string, monthName: string, statuses: string[], defaultStatus: string, projects: string[]}}
 */
function getAddTaskInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { todayStr, dayName, monthName } = getTodayContext(ss);
  const yesterdayCtx = getYesterdayContext(ss);
  const sheet = ss.getSheetByName(monthName) || getTasksSheet(ss);
  const targetSheetName = sheet ? sheet.getName() : monthName;

  // Collect projects from Lists sheet plus active month sheets for autocomplete
  const projectsSet = {};
  getProjectList(ss).forEach(p => { projectsSet[p] = true; });

  const monthPattern = /^(0[1-9]|1[0-2])-\d{2}$/;
  ss.getSheets().forEach(s => {
    const sName = s.getName();
    if (monthPattern.test(sName) || sName === 'Tasks Ledger') {
      const lr = s.getLastRow();
      if (lr > 1) {
        const projectValues = s.getRange(2, 4, lr - 1, 1).getValues();
        projectValues.forEach(([val]) => {
          const trimmed = String(val || '').trim();
          if (trimmed) projectsSet[trimmed] = true;
        });
      }
    }
  });

  const statuses = getStatusList(ss);
  return {
    todayStr: todayStr,
    todayDisplay: `${todayStr} (${dayName})`,
    yesterdayStr: yesterdayCtx.dateStr,
    yesterdayDisplay: `${yesterdayCtx.dateStr} (${yesterdayCtx.dayName})`,
    monthName: targetSheetName,
    statuses: statuses,
    defaultStatus: statuses.includes('Not Started') ? 'Not Started' : (statuses[0] || 'Not Started'),
    projects: Object.keys(projectsSet).sort()
  };
}

/**
 * Parses and validates a task date string (defaulting to today) into sheet/date metadata.
 * @param {string=} rawDateStr
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{targetDateStr: string, year: number, monthIndex: number, dayName: string, targetMonthName: string}}
 */
function parseTaskDateContext(rawDateStr, ss) {
  const todayCtx = getTodayContext(ss);
  const targetDateStr = String(rawDateStr || '').trim() || todayCtx.todayStr;
  const parts = targetDateStr.split('-');
  if (parts.length !== 3) {
    throw new Error(`Invalid date format "${targetDateStr}". Expected YYYY-MM-DD.`);
  }

  const year = Number(parts[0]);
  const monthIndex = Number(parts[1]) - 1;
  const dayNum = Number(parts[2]);
  const parsedDate = new Date(year, monthIndex, dayNum);
  if (
    isNaN(parsedDate.getTime()) ||
    parsedDate.getFullYear() !== year ||
    parsedDate.getMonth() !== monthIndex ||
    parsedDate.getDate() !== dayNum
  ) {
    throw new Error(`Invalid date "${targetDateStr}".`);
  }

  return {
    targetDateStr: targetDateStr,
    year: year,
    monthIndex: monthIndex,
    dayName: DAY_NAMES[parsedDate.getDay()],
    targetMonthName: getMonthSheetName(year, monthIndex)
  };
}

/**
 * Finds the 1-based row after which a new entry for targetDateStr should be inserted chronologically.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} targetDateStr
 * @param {string} tz
 * @return {number}
 */
function findChronologicalInsertRow(sheet, targetDateStr, tz) {
  const lastRow = Math.max(sheet.getLastRow(), 1);
  if (lastRow <= 1) return lastRow;

  const dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i][0];
    const dStr = (d instanceof Date) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || '').trim();
    if (dStr && dStr > targetDateStr) {
      return i + 1;
    }
  }
  return lastRow;
}

/**
 * Saves multiple tasks for the same date, project, and shared status in a single sheet update without shifting focus.
 * @param {{taskDate?: string, date?: string, projectName?: string, status?: string, tasks?: Array<{taskName?: string, status?: string, notes?: string}>}} payload
 * @return {{count: number, row: number, firstRow: number, monthName: string, date: string}}
 */
function addMultipleTasksForProject(payload) {
  const sharedStatus = String((payload && payload.status) || '').trim() || 'Not Started';
  const rawTasks = (payload && Array.isArray(payload.tasks)) ? payload.tasks : [];
  const cleanTasks = rawTasks
    .map(item => ({
      taskName: String((item && item.taskName) || '').trim(),
      status: String((item && item.status) || '').trim() || sharedStatus,
      notes: String((item && item.notes) || '').trim()
    }))
    .filter(item => item.taskName.length > 0);

  if (cleanTasks.length === 0) {
    throw new Error('At least one Task Name is required.');
  }

  const projectName = String((payload && payload.projectName) || '').trim();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const { targetDateStr, year, monthIndex, dayName, targetMonthName } =
    parseTaskDateContext(payload && (payload.taskDate || payload.date), ss);

  // Locate or create the target month sheet without shifting user focus
  let sheet = ss.getSheetByName(targetMonthName);
  if (!sheet) {
    sheet = ss.getSheetByName('Tasks Ledger') || createMonthSheet(ss, year, monthIndex, true);
  }

  const matchingRows = findDateRows(sheet, targetDateStr, tz);
  const blankRows = [];
  for (let i = 0; i < matchingRows.length; i++) {
    const r = matchingRows[i];
    const existingTask = String(sheet.getRange(r, 3).getValue() || '').trim();
    if (!existingTask) {
      blankRows.push(r);
    }
  }

  let firstWrittenRow = null;
  let lastWrittenRow = null;
  let taskIdx = 0;

  // 1. Reuse any existing blank rows for this date
  while (taskIdx < cleanTasks.length && taskIdx < blankRows.length) {
    const rowNum = blankRows[taskIdx];
    const t = cleanTasks[taskIdx];
    sheet.getRange(rowNum, 3, 1, 4).setValues([[t.taskName, projectName, t.notes, t.status]]);
    if (firstWrittenRow === null) firstWrittenRow = rowNum;
    lastWrittenRow = rowNum;
    taskIdx++;
  }

  // 2. Insert remaining tasks in one batch and format once
  const remaining = cleanTasks.slice(taskIdx);
  if (remaining.length > 0) {
    const insertAfterRow = matchingRows.length > 0
      ? matchingRows[matchingRows.length - 1]
      : findChronologicalInsertRow(sheet, targetDateStr, tz);

    sheet.insertRowsAfter(insertAfterRow, remaining.length);
    const startInsertRow = insertAfterRow + 1;
    const rowValues = remaining.map(t => [targetDateStr, dayName, t.taskName, projectName, t.notes, t.status]);

    sheet.setRowHeights(startInsertRow, remaining.length, 24);
    sheet.getRange(startInsertRow, 1, remaining.length, HEADERS.length)
      .setValues(rowValues)
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

    formatSheetColumns(sheet, remaining.length, startInsertRow);
    styleDateAndDay(sheet, startInsertRow, remaining.length);
    applyStatusFormatting(sheet);
    applyProjectFormatting(sheet);

    if (firstWrittenRow === null) firstWrittenRow = startInsertRow;
    lastWrittenRow = startInsertRow + remaining.length - 1;
  }

  const label = cleanTasks.length === 1 ? `"${cleanTasks[0].taskName}"` : `${cleanTasks.length} tasks`;
  ss.toast(`Saved ${label} to ${sheet.getName()} (${targetDateStr})`, 'Tasks Saved', 3);

  return {
    count: cleanTasks.length,
    row: lastWrittenRow,
    firstRow: firstWrittenRow,
    monthName: sheet.getName(),
    date: targetDateStr
  };
}

/**
 * Saves a single task entry for today or any past/selected date in the appropriate monthly sheet.
 * @param {{taskDate?: string, date?: string, taskName?: string, projectName?: string, notes?: string, status?: string}} formData
 * @return {{count: number, row: number, firstRow: number, monthName: string, date: string}}
 */
function addTaskForToday(formData) {
  const taskName = String((formData && formData.taskName) || '').trim();
  if (!taskName) {
    throw new Error('Task Name is required.');
  }

  return addMultipleTasksForProject({
    taskDate: formData && (formData.taskDate || formData.date),
    projectName: formData && formData.projectName,
    tasks: [{
      taskName: taskName,
      status: formData && formData.status,
      notes: formData && formData.notes
    }]
  });
}

/**
 * Explicit alias for any-date task saving.
 */
function saveTaskEntry(formData) {
  return addTaskForToday(formData);
}

/**
 * Automatically or manually moves uncompleted tasks from yesterday into today with 'Pending' status.
 * Replaces/removes the uncompleted task from yesterday so it only lives in today's section.
 *
 * @param {boolean=} isSilent If true, suppresses toast notification when 0 tasks are moved (for onOpen).
 * @return {{movedCount: number}}
 */
function rolloverYesterdayTasks(isSilent) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const todayCtx = getTodayContext(ss);
  const yesterdayCtx = getYesterdayContext(ss);

  const yesterdaySheet = ss.getSheetByName(yesterdayCtx.monthName);
  if (!yesterdaySheet) {
    if (!isSilent) {
      ss.toast(`No sheet found for yesterday (${yesterdayCtx.monthName}).`, 'Todo Tracker', 3);
    }
    return { movedCount: 0 };
  }

  const yesterdayRows = findDateRows(yesterdaySheet, yesterdayCtx.dateStr, todayCtx.tz);
  if (!yesterdayRows || yesterdayRows.length === 0) {
    if (!isSilent) {
      ss.toast(`No rows found for yesterday (${yesterdayCtx.dateStr}).`, 'Todo Tracker', 3);
    }
    return { movedCount: 0 };
  }

  // Identify uncompleted tasks from yesterday (Pending, In Progress, Not Started, or blank status)
  const uncompletedStatuses = ['Pending', 'In Progress', 'Not Started', ''];
  const tasksToMove = [];

  for (let i = 0; i < yesterdayRows.length; i++) {
    const r = yesterdayRows[i];
    const taskName = String(yesterdaySheet.getRange(r, 3).getValue() || '').trim();
    if (!taskName) continue; // Skip blank base rows

    const status = String(yesterdaySheet.getRange(r, 6).getValue() || '').trim();
    if (status === 'Completed' || status === 'Cancelled') continue;

    if (uncompletedStatuses.includes(status)) {
      tasksToMove.push({
        row: r,
        taskName: taskName,
        projectName: String(yesterdaySheet.getRange(r, 4).getValue() || '').trim(),
        notes: String(yesterdaySheet.getRange(r, 5).getValue() || '').trim()
      });
    }
  }

  if (tasksToMove.length === 0) {
    if (!isSilent) {
      ss.toast('No pending tasks found from yesterday.', 'Todo Tracker', 3);
    }
    return { movedCount: 0 };
  }

  // 1. Clean up yesterday's rows (descending order to prevent index shifting)
  tasksToMove.sort((a, b) => b.row - a.row);

  tasksToMove.forEach(item => {
    const currentRowsForYesterday = findDateRows(yesterdaySheet, yesterdayCtx.dateStr, todayCtx.tz);
    if (currentRowsForYesterday.length > 1) {
      yesterdaySheet.deleteRow(item.row);
    } else {
      // Keep single base row to preserve calendar sequence, but clear task content
      yesterdaySheet.getRange(item.row, 3, 1, 4).clearContent();
    }
  });

  // 2. Ensure today's sheet exists
  let todaySheet = ss.getSheetByName(todayCtx.monthName);
  if (!todaySheet) {
    todaySheet = createCurrentMonthSheet();
  }

  // 3. Add each task to today as 'Pending' (in original order)
  tasksToMove.reverse().forEach(task => {
    addTaskForToday({
      taskName: task.taskName,
      projectName: task.projectName,
      notes: task.notes,
      status: 'Pending'
    });
  });

  ss.toast(`Rolled over ${tasksToMove.length} task(s) from yesterday (${yesterdayCtx.dateStr}) to today.`, 'Todo Tracker', 4);
  if (!isSilent) {
    try {
      showSidebar('task');
    } catch (e) {
      // Continue if running headless
    }
  }
  return { movedCount: tasksToMove.length };
}

/**
 * Returns inline HTML for AddTask modal dialog as a resilient fallback.
 * Guarantees that the task creation modal works even if AddTask.html is not separately added to Apps Script.
 * @return {string}
 */
function getInlineAddTaskHtml() {
  return '<!DOCTYPE html>\n' +
    '<html>\n' +
    '  <head>\n' +
    '    <base target="_top" />\n' +
    '    <link rel="preconnect" href="https://fonts.googleapis.com" />\n' +
    '    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />\n' +
    '    <link href="https://fonts.googleapis.com/css2?family=Roboto+Mono:wght@400;500;600;700&display=swap" rel="stylesheet" />\n' +
    '    <style>\n' +
    '      * { box-sizing: border-box; }\n' +
    '      body { margin: 0; padding: 16px; font-family: "Roboto Mono", monospace; font-size: 13px; color: #1f2933; background: #ffffff; }\n' +
    '      .date-badge { display: inline-flex; align-items: center; gap: 6px; background: #f0f4f8; color: #243b53; border: 1px solid #d9e2ec; border-radius: 6px; padding: 6px 10px; font-weight: 600; font-size: 11px; margin-bottom: 12px; width: 100%; }\n' +
    '      .field { margin-bottom: 11px; }\n' +
    '      label { display: block; font-weight: 600; color: #334e68; margin-bottom: 4px; font-size: 11px; }\n' +
    '      .required { color: #d64545; }\n' +
    '      .date-row { display: flex; gap: 8px; align-items: center; }\n' +
    '      .date-row input[type="date"] { flex: 1; }\n' +
    '      .quick-btn { background: #f0f4f8; color: #243b53; border: 1px solid #cbd2d9; border-radius: 6px; padding: 8px 10px; font-family: inherit; font-size: 11px; font-weight: 600; cursor: pointer; white-space: nowrap; transition: background 0.15s ease; }\n' +
    '      .quick-btn:hover { background: #e2e8f0; }\n' +
    '      input[type="text"], input[type="date"], select, textarea { width: 100%; padding: 8px 10px; border: 1px solid #cbd2d9; border-radius: 6px; font-size: 12px; font-family: inherit; color: #102a43; background: #ffffff; transition: border-color 0.15s ease; }\n' +
    '      input[type="text"]:focus, input[type="date"]:focus, select:focus, textarea:focus { outline: none; border-color: #243b53; }\n' +
    '      textarea { resize: vertical; min-height: 60px; }\n' +
    '      .message { min-height: 18px; font-size: 11px; margin-bottom: 8px; }\n' +
    '      .message.error { color: #c53030; }\n' +
    '      .message.success { color: #2f855a; }\n' +
    '      .actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 6px; }\n' +
    '      button { border: none; border-radius: 6px; padding: 8px 14px; font-family: inherit; font-size: 12px; font-weight: 600; cursor: pointer; }\n' +
    '      button:disabled { opacity: 0.6; cursor: not-allowed; }\n' +
    '      .btn-secondary { background: #e4e7eb; color: #334e68; }\n' +
    '      .btn-outline { background: #ffffff; color: #243b53; border: 1px solid #243b53; }\n' +
    '      .btn-primary { background: #243b53; color: #ffffff; }\n' +
    '      .task-rows-container { max-height: 250px; overflow-y: auto; padding-right: 2px; }\n' +
    '      .task-row-card { background: #f8fafc; border: 1px solid #cbd2d9; border-radius: 6px; padding: 9px; margin-bottom: 8px; }\n' +
    '      .task-row-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }\n' +
    '      .task-row-title { font-size: 10px; font-weight: 700; color: #52606d; text-transform: uppercase; }\n' +
    '      .remove-row-btn { background: none; border: none; color: #c53030; font-size: 15px; font-weight: 700; line-height: 1; padding: 0 4px; cursor: pointer; }\n' +
    '      .shared-grid { display: grid; grid-template-columns: 1fr 160px; gap: 8px; margin-bottom: 11px; }\n' +
    '      .shared-grid .field { margin-bottom: 0; }\n' +
    '      .task-row-card .row-task-name { margin-bottom: 7px; }\n' +
    '      .task-row-card textarea { min-height: 38px; }\n' +
    '      .btn-dashed { width: 100%; background: #f0f4f8; color: #243b53; border: 1px dashed #9fb3c8; margin-top: 2px; }\n' +
    '    </style>\n' +
    '  </head>\n' +
    '  <body>\n' +
    '    <div class="date-badge" id="dateBadge">Target Sheet: Loading...</div>\n' +
    '    <form id="taskForm">\n' +
    '      <div class="field">\n' +
    '        <label for="taskDate">Task Date <span class="required">*</span></label>\n' +
    '        <div class="date-row">\n' +
    '          <input id="taskDate" name="taskDate" type="date" required />\n' +
    '          <button type="button" class="quick-btn" id="btnToday">Today</button>\n' +
    '          <button type="button" class="quick-btn" id="btnYesterday">Yesterday</button>\n' +
    '        </div>\n' +
    '      </div>\n' +
    '      <div class="shared-grid">\n' +
    '        <div class="field">\n' +
    '          <label for="projectName">Project Name</label>\n' +
    '          <select id="projectName" name="projectName"><option value="">Select project...</option></select>\n' +
    '        </div>\n' +
    '        <div class="field">\n' +
    '          <label for="status">Status</label>\n' +
    '          <select id="status" name="status"><option value="Not Started" selected>Not Started</option></select>\n' +
    '        </div>\n' +
    '      </div>\n' +
    '      <div class="field">\n' +
    '        <label>Tasks <span class="required">*</span></label>\n' +
    '        <div class="task-rows-container" id="taskRows"></div>\n' +
    '        <button type="button" class="btn-dashed" id="addRowBtn">+ Add Another Task</button>\n' +
    '      </div>\n' +
    '      <div class="message" id="msg"></div>\n' +
    '      <div class="actions">\n' +
    '        <button type="button" class="btn-secondary" onclick="google.script.host.close()">Cancel</button>\n' +
    '        <button type="button" class="btn-outline" id="saveAnotherBtn" onclick="submitTask(false)">Save &amp; Add Another</button>\n' +
    '        <button type="submit" class="btn-primary" id="saveBtn">Save Task</button>\n' +
    '      </div>\n' +
    '    </form>\n' +
    '    <script>\n' +
    '      let initContext = { todayStr: "", yesterdayStr: "", monthName: "", statuses: ["Not Started", "Pending", "In Progress", "On Hold", "Completed", "Cancelled"], defaultStatus: "Not Started" };\n' +
    '      const form = document.getElementById("taskForm");\n' +
    '      const taskDateEl = document.getElementById("taskDate");\n' +
    '      const btnToday = document.getElementById("btnToday");\n' +
    '      const btnYesterday = document.getElementById("btnYesterday");\n' +
    '      const projectNameEl = document.getElementById("projectName");\n' +
    '      const statusEl = document.getElementById("status");\n' +
    '      const taskRowsEl = document.getElementById("taskRows");\n' +
    '      const addRowBtn = document.getElementById("addRowBtn");\n' +
    '      const dateBadgeEl = document.getElementById("dateBadge");\n' +
    '      const msgEl = document.getElementById("msg");\n' +
    '      const saveBtn = document.getElementById("saveBtn");\n' +
    '      const saveAnotherBtn = document.getElementById("saveAnotherBtn");\n' +
    '      function buildStatusOptions(selectEl, selectedVal) {\n' +
    '        const statuses = (Array.isArray(initContext.statuses) && initContext.statuses.length > 0) ? initContext.statuses : ["Not Started", "Pending", "In Progress", "On Hold", "Completed", "Cancelled"];\n' +
    '        const targetVal = selectedVal || initContext.defaultStatus || "Not Started";\n' +
    '        selectEl.innerHTML = "";\n' +
    '        statuses.forEach(status => { const opt = document.createElement("option"); opt.value = status; opt.textContent = status; if (status === targetVal) opt.selected = true; selectEl.appendChild(opt); });\n' +
    '      }\n' +
    '      function createTaskRowCard() {\n' +
    '        const card = document.createElement("div");\n' +
    '        card.className = "task-row-card";\n' +
    '        card.innerHTML = "<div class=\\"task-row-top\\"><span class=\\"task-row-title\\">Task</span><button type=\\"button\\" class=\\"remove-row-btn\\" title=\\"Remove task\\">&times;</button></div><input type=\\"text\\" class=\\"row-task-name\\" placeholder=\\"Enter task name\\" /><textarea class=\\"row-notes\\" placeholder=\\"Optional notes...\\"></textarea>";\n' +
    '        card.querySelector(".remove-row-btn").onclick = () => { card.remove(); refreshTaskRowsUI(); };\n' +
    '        return card;\n' +
    '      }\n' +
    '      function addTaskRow(focusNew) { const card = createTaskRowCard(); taskRowsEl.appendChild(card); refreshTaskRowsUI(); taskRowsEl.scrollTop = taskRowsEl.scrollHeight; if (focusNew) card.querySelector(".row-task-name").focus(); }\n' +
    '      function resetTaskRows(focusFirst) { taskRowsEl.innerHTML = ""; addTaskRow(focusFirst); }\n' +
    '      function refreshTaskRowsUI() {\n' +
    '        const cards = taskRowsEl.querySelectorAll(".task-row-card");\n' +
    '        cards.forEach((card, idx) => { card.querySelector(".task-row-title").textContent = "Task #" + (idx + 1); card.querySelector(".remove-row-btn").style.display = cards.length > 1 ? "inline-block" : "none"; });\n' +
    '        saveBtn.textContent = cards.length > 1 ? "Save Tasks (" + cards.length + ")" : "Save Task";\n' +
    '      }\n' +
    '      addRowBtn.addEventListener("click", function() { addTaskRow(true); });\n' +
    '      buildStatusOptions(statusEl);\n' +
    '      resetTaskRows(false);\n' +
    '      google.script.run\n' +
    '        .withSuccessHandler(initForm)\n' +
    '        .withFailureHandler(err => setMessage(err.message, "error"))\n' +
    '        .getAddTaskInitData();\n' +
    '      function updateDateBadge(dateVal) {\n' +
    '        if (!dateVal) return;\n' +
    '        const parts = dateVal.split("-");\n' +
    '        if (parts.length === 3) {\n' +
    '          const y = Number(parts[0]);\n' +
    '          const m = Number(parts[1]);\n' +
    '          const d = Number(parts[2]);\n' +
    '          const dayNames = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];\n' +
    '          const dt = new Date(y, m - 1, d);\n' +
    '          const dayName = dayNames[dt.getDay()];\n' +
    '          const sheetName = String(m).padStart(2, "0") + "-" + String(y).slice(-2);\n' +
    '          dateBadgeEl.textContent = "Saving to: " + dateVal + " (" + dayName + ") — Sheet: " + sheetName;\n' +
    '        }\n' +
    '      }\n' +
    '      function initForm(data) {\n' +
    '        initContext = Object.assign({}, initContext, data);\n' +
    '        taskDateEl.value = data.todayStr;\n' +
    '        updateDateBadge(data.todayStr);\n' +
    '        btnToday.addEventListener("click", function() {\n' +
    '          taskDateEl.value = initContext.todayStr;\n' +
    '          updateDateBadge(initContext.todayStr);\n' +
    '        });\n' +
    '        btnYesterday.addEventListener("click", function() {\n' +
    '          taskDateEl.value = initContext.yesterdayStr;\n' +
    '          updateDateBadge(initContext.yesterdayStr);\n' +
    '        });\n' +
    '        taskDateEl.addEventListener("change", function() {\n' +
    '          updateDateBadge(taskDateEl.value);\n' +
    '        });\n' +
    '        buildStatusOptions(statusEl, statusEl.value);\n' +
    '        projectNameEl.innerHTML = "<option value=\\"\\">Select project...</option>";\n' +
    '        data.projects.forEach(project => {\n' +
    '          const opt = document.createElement("option");\n' +
    '          opt.value = project;\n' +
    '          opt.textContent = project;\n' +
    '          projectNameEl.appendChild(opt);\n' +
    '        });\n' +
    '        const firstInput = taskRowsEl.querySelector(".row-task-name"); if (firstInput) firstInput.focus();\n' +
    '      }\n' +
    '      form.addEventListener("submit", function(e) {\n' +
    '        e.preventDefault();\n' +
    '        submitTask(true);\n' +
    '      });\n' +
    '      function submitTask(closeAfterSave) {\n' +
    '        const cards = Array.from(taskRowsEl.querySelectorAll(".task-row-card"));\n' +
    '        const tasks = cards.map(card => ({\n' +
    '          taskName: card.querySelector(".row-task-name").value.trim(),\n' +
    '          notes: card.querySelector(".row-notes").value.trim()\n' +
    '        })).filter(t => t.taskName.length > 0);\n' +
    '        if (tasks.length === 0) {\n' +
    '          setMessage("Please enter at least one Task Name.", "error");\n' +
    '          const firstInput = taskRowsEl.querySelector(".row-task-name"); if (firstInput) firstInput.focus();\n' +
    '          return;\n' +
    '        }\n' +
    '        const selectedDate = taskDateEl.value || initContext.todayStr;\n' +
    '        setBusy(true);\n' +
    '        setMessage("", "");\n' +
    '        const payload = {\n' +
    '          taskDate: selectedDate,\n' +
    '          projectName: projectNameEl.value.trim(),\n' +
    '          status: statusEl.value || initContext.defaultStatus || "Not Started",\n' +
    '          tasks: tasks\n' +
    '        };\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(res => {\n' +
    '            setBusy(false);\n' +
    '            if (closeAfterSave) {\n' +
    '              google.script.host.close();\n' +
    '            } else {\n' +
    '              resetTaskRows(true);\n' +
    '              const noun = res.count === 1 ? "task" : "tasks";\n' +
    '              setMessage("Saved " + res.count + " " + noun + " to " + res.monthName + " (" + res.date + ", Row " + res.row + ").", "success");\n' +
    '            }\n' +
    '          })\n' +
    '          .withFailureHandler(err => {\n' +
    '            setBusy(false);\n' +
    '            setMessage(err.message || "Failed to save tasks.", "error");\n' +
    '          })\n' +
    '          .addMultipleTasksForProject(payload);\n' +
    '      }\n' +
    '      function setBusy(isBusy) {\n' +
    '        saveBtn.disabled = isBusy;\n' +
    '        saveAnotherBtn.disabled = isBusy;\n' +
    '        addRowBtn.disabled = isBusy;\n' +
    '        if (isBusy) saveBtn.textContent = "Saving..."; else refreshTaskRowsUI();\n' +
    '      }\n' +
    '      function setMessage(text, type) {\n' +
    '        msgEl.textContent = text;\n' +
    '        msgEl.className = "message" + (type ? " " + type : "");\n' +
    '      }\n' +
    '    </script>\n' +
    '  </body>\n' +
    '</html>';
}
