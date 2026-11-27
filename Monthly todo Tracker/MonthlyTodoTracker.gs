const YEAR = 2026;
const MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];
const DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

const STATUS_OPTIONS = [
  { label: 'Not Started', bg: '#E5E7EB' },
  { label: 'Pending',     bg: '#FEF3C7' },
  { label: 'In Progress', bg: '#DBEAFE' },
  { label: 'On Hold',     bg: '#FCE7F3' },
  { label: 'Completed',   bg: '#DCFCE7' },
  { label: 'Cancelled',   bg: '#FEE2E2' }
];

const COLORS = {
  navy: '#243B53',
  white: '#FFFFFF',
  mutedText: '#52606D',
  border: '#D9E2EC'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Todo Tracker')
    .addItem('Add Task (Today)', 'showAddTaskDialog')
    .addSeparator()
    .addItem('Build / Reset 2026 Tracker', 'buildMonthlyTodoTracker')
    .addItem('Jump to Today', 'jumpToToday')
    .addToUi();
}

function buildMonthlyTodoTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  MONTHS.forEach((monthName, idx) => {
    const sheet = getOrCreateSheet(ss, monthName, idx);
    setupMonthSheet(sheet, YEAR, idx);
  });

  const oldDashboard = ss.getSheetByName('Dashboard');
  if (oldDashboard) {
    ss.deleteSheet(oldDashboard);
  }

  ss.setActiveSheet(ss.getSheetByName(MONTHS[0]));
}

function getOrCreateSheet(ss, name, index) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name, index);
  } else {
    sheet.clear();
    sheet.clearConditionalFormatRules();
    sheet.getCharts().forEach(c => sheet.removeChart(c));
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(index + 1);
  }
  return sheet;
}

function setupMonthSheet(sheet, year, monthIndex) {
  const daysInMonth = new Date(year, monthIndex + 1, 0).getDate();
  const headers = ['Date', 'Day', 'Task Name', 'Project Name', 'Notes', 'Status'];

  // Header row
  sheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);

  // Build date rows using ISO strings so Google Sheets parses them in its own timezone
  const monthStr = String(monthIndex + 1).padStart(2, '0');
  const rows = [];
  for (let d = 1; d <= daysInMonth; d++) {
    const dayStr = String(d).padStart(2, '0');
    const dateStr = `${year}-${monthStr}-${dayStr}`;
    const dayName = DAY_NAMES[new Date(Date.UTC(year, monthIndex, d)).getUTCDay()];
    rows.push([dateStr, dayName, '', '', '', '']);
  }

  sheet.getRange(2, 1, daysInMonth, headers.length)
    .setValues(rows)
    .setVerticalAlignment('middle');
  sheet.setRowHeights(2, daysInMonth, 24);

  // Date & Day formatting
  sheet.getRange(2, 1, daysInMonth, 1)
    .setNumberFormat('yyyy-mm-dd')
    .setFontColor(COLORS.navy)
    .setFontWeight('bold');
  sheet.getRange(2, 2, daysInMonth, 1)
    .setFontColor(COLORS.mutedText);

  // Borders
  sheet.getRange(1, 1, daysInMonth + 1, headers.length)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  applyStatusFormatting(sheet);

  // Column widths & freeze panes
  const widths = [110, 100, 240, 180, 300, 140];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

function jumpToToday() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const now = new Date();
  const monthIndex = Number(Utilities.formatDate(now, tz, 'M')) - 1;
  const targetDateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const monthName = MONTHS[monthIndex];
  const sheet = ss.getSheetByName(monthName);
  if (!sheet) return;

  const row = findDateRows(sheet, targetDateStr, tz)[0] || 2;
  ss.setActiveSheet(sheet);
  sheet.setActiveSelection(sheet.getRange(row, 3));
}

function showAddTaskDialog() {
  const html = HtmlService.createHtmlOutputFromFile('AddTask')
    .setWidth(440)
    .setHeight(470);
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Task for Today');
}

function getAddTaskInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const dayName = DAY_NAMES[Number(Utilities.formatDate(now, tz, 'u')) % 7];
  const monthName = MONTHS[Number(Utilities.formatDate(now, tz, 'M')) - 1];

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

  return {
    todayDisplay: `${todayStr} (${dayName})`,
    monthName: monthName,
    statuses: STATUS_OPTIONS.map(s => s.label),
    defaultStatus: 'Not Started',
    projects: Object.keys(projectsSet).sort()
  };
}

function addTaskForToday(formData) {
  const taskName = String((formData && formData.taskName) || '').trim();
  const projectName = String((formData && formData.projectName) || '').trim();
  const notes = String((formData && formData.notes) || '').trim();
  const status = String((formData && formData.status) || 'Not Started').trim() || 'Not Started';

  if (!taskName) {
    throw new Error('Task Name is required.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const now = new Date();
  const monthIndex = Number(Utilities.formatDate(now, tz, 'M')) - 1;
  const monthName = MONTHS[monthIndex];
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const dayName = DAY_NAMES[Number(Utilities.formatDate(now, tz, 'u')) % 7];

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

function applyStatusFormatting(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const statusRange = sheet.getRange(2, 6, lastRow - 1, 1);
  const validation = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUS_OPTIONS.map(s => s.label), true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(validation);

  const cfRules = STATUS_OPTIONS.map(opt =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$F2="${opt.label}"`)
      .setBackground(opt.bg)
      .setRanges([statusRange])
      .build()
  );
  sheet.setConditionalFormatRules(cfRules);
}

function findDateRows(sheet, targetDateStr, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const val = values[i][0];
    let cellDateStr = '';
    if (val instanceof Date) {
      cellDateStr = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
    } else if (val) {
      cellDateStr = String(val).trim();
    }
    if (cellDateStr === targetDateStr) {
      rows.push(i + 2);
    }
  }
  return rows;
}
