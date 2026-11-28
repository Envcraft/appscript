/**
 * Opens the modal dialog for adding a task to today or any past/selected date.
 */
function showAddTaskDialog() {
  const html = getAddTaskHtmlOutput()
    .setWidth(460)
    .setHeight(530);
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
 * Saves a new task entry for today or any past/selected date in the appropriate monthly sheet.
 * @param {{taskDate?: string, date?: string, taskName?: string, projectName?: string, notes?: string, status?: string}} formData
 * @return {{row: number, monthName: string, date: string}}
 */
function addTaskForToday(formData) {
  const taskName = String((formData && formData.taskName) || '').trim();
  const projectName = String((formData && formData.projectName) || '').trim();
  const notes = String((formData && formData.notes) || '').trim();
  const status = String((formData && formData.status) || '').trim() || 'Not Started';

  if (!taskName) {
    throw new Error('Task Name is required.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const todayCtx = getTodayContext(ss);

  // Extract target date: supports past date, today, or future date (YYYY-MM-DD)
  let targetDateStr = String((formData && (formData.taskDate || formData.date)) || '').trim();
  if (!targetDateStr) {
    targetDateStr = todayCtx.todayStr;
  }

  // Parse date components
  const parts = targetDateStr.split('-');
  if (parts.length !== 3) {
    throw new Error(`Invalid date format "${targetDateStr}". Expected YYYY-MM-DD.`);
  }
  const year = Number(parts[0]);
  const monthNum = Number(parts[1]);
  const dayNum = Number(parts[2]);
  const monthIndex = monthNum - 1;

  const testDate = new Date(year, monthIndex, dayNum);
  const dayName = DAY_NAMES[testDate.getDay()];
  const targetMonthName = getMonthSheetName(year, monthIndex);

  // 1. Locate or create the target month sheet
  let sheet = ss.getSheetByName(targetMonthName);
  if (!sheet) {
    sheet = ss.getSheetByName('Tasks Ledger') || createMonthSheet(ss, year, monthIndex);
  }

  const matchingRows = findDateRows(sheet, targetDateStr, tz);
  let targetRow = null;

  // 2. Reuse the first blank Task Name row for this date if one exists
  for (let i = 0; i < matchingRows.length; i++) {
    const r = matchingRows[i];
    const existingTask = String(sheet.getRange(r, 3).getValue() || '').trim();
    if (!existingTask) {
      targetRow = r;
      break;
    }
  }

  if (targetRow !== null) {
    sheet.getRange(targetRow, 3, 1, 4).setValues([[taskName, projectName, notes, status]]);
  } else {
    // 3. Insert a new row after the last row for this date (or chronologically / at bottom)
    let insertAfterRow;
    if (matchingRows.length > 0) {
      insertAfterRow = matchingRows[matchingRows.length - 1];
    } else {
      const lastRow = Math.max(sheet.getLastRow(), 1);
      insertAfterRow = lastRow;
      if (lastRow > 1) {
        const dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < dates.length; i++) {
          const d = dates[i][0];
          const dStr = (d instanceof Date) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || '').trim();
          if (dStr && dStr > targetDateStr) {
            insertAfterRow = i + 1;
            break;
          }
        }
      }
    }

    sheet.insertRowAfter(insertAfterRow);
    targetRow = insertAfterRow + 1;

    sheet.setRowHeight(targetRow, 24);
    sheet.getRange(targetRow, 1, 1, HEADERS.length)
      .setValues([[targetDateStr, dayName, taskName, projectName, notes, status]])
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

    formatSheetColumns(sheet, 1, targetRow);
    styleDateAndDay(sheet, targetRow, 1);
    applyStatusFormatting(sheet);
    applyProjectFormatting(sheet);
  }

  ss.setActiveSheet(sheet);
  sheet.setActiveSelection(sheet.getRange(targetRow, 3));
  ss.toast(`Saved "${taskName}" to ${sheet.getName()} (${targetDateStr})`, 'Task Saved', 3);

  return { row: targetRow, monthName: sheet.getName(), date: targetDateStr };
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
    '      <div class="field">\n' +
    '        <label for="taskName">Task Name <span class="required">*</span></label>\n' +
    '        <input id="taskName" name="taskName" type="text" placeholder="Enter task name" required autofocus />\n' +
    '      </div>\n' +
    '      <div class="field">\n' +
    '        <label for="projectName">Project Name</label>\n' +
    '        <input id="projectName" name="projectName" type="text" list="projectList" placeholder="Enter project name" />\n' +
    '        <datalist id="projectList"></datalist>\n' +
    '      </div>\n' +
    '      <div class="field">\n' +
    '        <label for="status">Status</label>\n' +
    '        <select id="status" name="status">\n' +
    '          <option value="Not Started" selected>Not Started</option>\n' +
    '        </select>\n' +
    '      </div>\n' +
    '      <div class="field">\n' +
    '        <label for="notes">Notes</label>\n' +
    '        <textarea id="notes" name="notes" placeholder="Optional notes..."></textarea>\n' +
    '      </div>\n' +
    '      <div class="message" id="msg"></div>\n' +
    '      <div class="actions">\n' +
    '        <button type="button" class="btn-secondary" onclick="google.script.host.close()">Cancel</button>\n' +
    '        <button type="button" class="btn-outline" id="saveAnotherBtn" onclick="submitTask(false)">Save &amp; Add Another</button>\n' +
    '        <button type="submit" class="btn-primary" id="saveBtn">Save Task</button>\n' +
    '      </div>\n' +
    '    </form>\n' +
    '    <script>\n' +
    '      let initContext = { todayStr: "", yesterdayStr: "", monthName: "" };\n' +
    '      const form = document.getElementById("taskForm");\n' +
    '      const taskDateEl = document.getElementById("taskDate");\n' +
    '      const btnToday = document.getElementById("btnToday");\n' +
    '      const btnYesterday = document.getElementById("btnYesterday");\n' +
    '      const taskNameEl = document.getElementById("taskName");\n' +
    '      const projectNameEl = document.getElementById("projectName");\n' +
    '      const statusEl = document.getElementById("status");\n' +
    '      const notesEl = document.getElementById("notes");\n' +
    '      const dateBadgeEl = document.getElementById("dateBadge");\n' +
    '      const projectListEl = document.getElementById("projectList");\n' +
    '      const msgEl = document.getElementById("msg");\n' +
    '      const saveBtn = document.getElementById("saveBtn");\n' +
    '      const saveAnotherBtn = document.getElementById("saveAnotherBtn");\n' +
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
    '        initContext = data;\n' +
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
    '        statusEl.innerHTML = "";\n' +
    '        data.statuses.forEach(status => {\n' +
    '          const opt = document.createElement("option");\n' +
    '          opt.value = status;\n' +
    '          opt.textContent = status;\n' +
    '          if (status === data.defaultStatus) opt.selected = true;\n' +
    '          statusEl.appendChild(opt);\n' +
    '        });\n' +
    '        projectListEl.innerHTML = "";\n' +
    '        data.projects.forEach(project => {\n' +
    '          const opt = document.createElement("option");\n' +
    '          opt.value = project;\n' +
    '          projectListEl.appendChild(opt);\n' +
    '        });\n' +
    '      }\n' +
    '      form.addEventListener("submit", function(e) {\n' +
    '        e.preventDefault();\n' +
    '        submitTask(true);\n' +
    '      });\n' +
    '      function submitTask(closeAfterSave) {\n' +
    '        const taskName = taskNameEl.value.trim();\n' +
    '        if (!taskName) {\n' +
    '          setMessage("Please enter a Task Name.", "error");\n' +
    '          taskNameEl.focus();\n' +
    '          return;\n' +
    '        }\n' +
    '        const selectedDate = taskDateEl.value || initContext.todayStr;\n' +
    '        setBusy(true);\n' +
    '        setMessage("", "");\n' +
    '        const payload = {\n' +
    '          taskDate: selectedDate,\n' +
    '          taskName: taskName,\n' +
    '          projectName: projectNameEl.value.trim(),\n' +
    '          status: statusEl.value || "Not Started",\n' +
    '          notes: notesEl.value.trim()\n' +
    '        };\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(res => {\n' +
    '            setBusy(false);\n' +
    '            if (closeAfterSave) {\n' +
    '              google.script.host.close();\n' +
    '            } else {\n' +
    '              taskNameEl.value = "";\n' +
    '              projectNameEl.value = "";\n' +
    '              notesEl.value = "";\n' +
    '              statusEl.value = "Not Started";\n' +
    '              setMessage("Saved to " + res.monthName + " (" + res.date + ", Row " + res.row + ").", "success");\n' +
    '              taskNameEl.focus();\n' +
    '            }\n' +
    '          })\n' +
    '          .withFailureHandler(err => {\n' +
    '            setBusy(false);\n' +
    '            setMessage(err.message || "Failed to save task.", "error");\n' +
    '          })\n' +
    '          .addTaskForToday(payload);\n' +
    '      }\n' +
    '      function setBusy(isBusy) {\n' +
    '        saveBtn.disabled = isBusy;\n' +
    '        saveAnotherBtn.disabled = isBusy;\n' +
    '        saveBtn.textContent = isBusy ? "Saving..." : "Save Task";\n' +
    '      }\n' +
    '      function setMessage(text, type) {\n' +
    '        msgEl.textContent = text;\n' +
    '        msgEl.className = "message" + (type ? " " + type : "");\n' +
    '      }\n' +
    '    </script>\n' +
    '  </body>\n' +
    '</html>';
}
