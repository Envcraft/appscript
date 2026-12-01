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
  const sharedProject = String((payload && payload.projectName) || '').trim();
  const sharedStatus = String((payload && payload.status) || '').trim() || 'Not Started';
  const rawTasks = (payload && Array.isArray(payload.tasks)) ? payload.tasks : [];
  const cleanTasks = rawTasks
    .map(item => ({
      taskName: String((item && item.taskName) || '').trim(),
      projectName: String((item && item.projectName) || '').trim() || sharedProject,
      status: String((item && item.status) || '').trim() || sharedStatus,
      notes: String((item && item.notes) || '').trim()
    }))
    .filter(item => item.taskName.length > 0);

  if (cleanTasks.length === 0) {
    throw new Error('At least one Task Name is required.');
  }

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
    sheet.getRange(rowNum, 3, 1, 4).setValues([[t.taskName, t.projectName, t.notes, t.status]]);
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
    const rowValues = remaining.map(t => [targetDateStr, dayName, t.taskName, t.projectName, t.notes, t.status]);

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
 * Automatically or manually moves uncompleted tasks from previous day(s) into today with 'Pending' status.
 * Skips automatic rollover on Saturday and Sunday (off days). On working days after a weekend
 * (e.g. Monday), scans Friday, Saturday, and Sunday so both weekday and weekend tasks roll over.
 *
 * @param {boolean=} isSilent If true, suppresses toast notifications and skips off-day auto-rollover (for onOpen).
 * @return {{movedCount: number, skippedOffDay?: boolean}}
 */
function rolloverYesterdayTasks(isSilent) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const todayCtx = getTodayContext(ss);

  if (isSilent && todayCtx.isOffDay) {
    return { movedCount: 0, skippedOffDay: true };
  }

  const sourceContexts = getRolloverSourceContexts(ss);
  const uncompletedStatuses = ['Pending', 'In Progress', 'Not Started', ''];
  const tasksToMove = [];

  sourceContexts.forEach(srcCtx => {
    const srcSheet = ss.getSheetByName(srcCtx.monthName);
    if (!srcSheet) return;

    const srcRows = findDateRows(srcSheet, srcCtx.dateStr, todayCtx.tz);
    if (!srcRows || srcRows.length === 0) return;

    for (let i = 0; i < srcRows.length; i++) {
      const r = srcRows[i];
      const taskName = String(srcSheet.getRange(r, 3).getValue() || '').trim();
      if (!taskName) continue;

      const status = String(srcSheet.getRange(r, 6).getValue() || '').trim();
      if (status === 'Completed' || status === 'Cancelled') continue;

      if (uncompletedStatuses.includes(status)) {
        tasksToMove.push({
          sheet: srcSheet,
          dateStr: srcCtx.dateStr,
          row: r,
          taskName: taskName,
          projectName: String(srcSheet.getRange(r, 4).getValue() || '').trim(),
          notes: String(srcSheet.getRange(r, 5).getValue() || '').trim()
        });
      }
    }
  });

  if (tasksToMove.length === 0) {
    if (!isSilent) {
      ss.toast('No pending tasks found to roll over.', 'Todo Tracker', 3);
    }
    return { movedCount: 0 };
  }

  // 1. Clean up source rows in descending row order to prevent index shifting
  const deleteOrder = tasksToMove.slice().sort((a, b) => b.row - a.row);
  deleteOrder.forEach(item => {
    const currentRowsForDate = findDateRows(item.sheet, item.dateStr, todayCtx.tz);
    if (currentRowsForDate.length > 1) {
      item.sheet.deleteRow(item.row);
    } else {
      item.sheet.getRange(item.row, 3, 1, 4).clearContent();
    }
  });

  // 2. Batch-save rolled-over tasks into today as 'Pending' without shifting focus
  addMultipleTasksForProject({
    taskDate: todayCtx.todayStr,
    status: 'Pending',
    tasks: tasksToMove
  });

  ss.toast(`Rolled over ${tasksToMove.length} task(s) into today (${todayCtx.todayStr}).`, 'Todo Tracker', 4);
  if (!isSilent) {
    try {
      showSidebar('task');
    } catch (e) {
      // Continue if running headless
    }
  }
  return { movedCount: tasksToMove.length };
}
