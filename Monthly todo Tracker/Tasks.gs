/**
 * Opens the modal dialog for adding a task to today's date.
 */
function showAddTaskDialog() {
  const html = HtmlService.createHtmlOutputFromFile('AddTask')
    .setWidth(440)
    .setHeight(470);
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Task for Today');
}

/**
 * Returns today's date metadata, status options, and existing project suggestions for the dialog.
 * @return {{todayDisplay: string, monthName: string, statuses: string[], defaultStatus: string, projects: string[]}}
 */
function getAddTaskInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { todayStr, dayName, monthName } = getTodayContext(ss);

  // Collect existing project names for autocomplete suggestions
  const projectsSet = {};
  const sheet = ss.getSheetByName(monthName);
  if (sheet && sheet.getLastRow() > 1) {
    const projectValues = sheet.getRange(2, 4, sheet.getLastRow() - 1, 1).getValues();
    projectValues.forEach(([val]) => {
      const trimmed = String(val || '').trim();
      if (trimmed) projectsSet[trimmed] = true;
    });
  }

  const statuses = getStatusList(ss);
  return {
    todayDisplay: `${todayStr} (${dayName})`,
    monthName: monthName,
    statuses: statuses,
    defaultStatus: statuses.includes('Not Started') ? 'Not Started' : (statuses[0] || 'Not Started'),
    projects: Object.keys(projectsSet).sort()
  };
}

/**
 * Saves a new task entry for today in the active month's sheet.
 * @param {{taskName?: string, projectName?: string, notes?: string, status?: string}} formData
 * @return {{row: number, monthName: string, date: string}}
 */
function addTaskForToday(formData) {
  const taskName = String((formData && formData.taskName) || '').trim();
  const projectName = String((formData && formData.projectName) || '').trim();
  const notes = String((formData && formData.notes) || '').trim();
  const status = String((formData && formData.status) || 'Not Started').trim() || 'Not Started';

  if (!taskName) {
    throw new Error('Task Name is required.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { tz, todayStr, dayName, monthName } = getTodayContext(ss);

  const sheet = ss.getSheetByName(monthName);
  if (!sheet) {
    throw new Error(`Sheet "${monthName}" not found. Run "Build / Reset 2026 Tracker" first.`);
  }

  const matchingRows = findDateRows(sheet, todayStr, tz);
  let targetRow = null;

  // Reuse the first blank Task Name row for today's date if one exists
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
    // Insert a new row after the last row for today (or at the bottom if date not found)
    const insertAfterRow = matchingRows.length > 0 ? matchingRows[matchingRows.length - 1] : Math.max(sheet.getLastRow(), 1);
    sheet.insertRowAfter(insertAfterRow);
    targetRow = insertAfterRow + 1;

    sheet.setRowHeight(targetRow, 24);
    sheet.getRange(targetRow, 1, 1, 6)
      .setValues([[todayStr, dayName, taskName, projectName, notes, status]])
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

    formatSheetColumns(sheet, 1, targetRow);

    sheet.getRange(targetRow, 1)
      .setNumberFormat('yyyy-mm-dd')
      .setFontColor(COLORS.navy)
      .setFontWeight('bold');
    sheet.getRange(targetRow, 2).setFontColor(COLORS.mutedText);

    applyStatusFormatting(sheet);
  }

  ss.setActiveSheet(sheet);
  sheet.setActiveSelection(sheet.getRange(targetRow, 3));
  ss.toast(`Saved "${taskName}" to ${monthName} (${todayStr})`, 'Task Added', 3);

  return { row: targetRow, monthName: monthName, date: todayStr };
}
