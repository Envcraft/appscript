/**
 * Creates or resets the Lists sheet and all 12 monthly sheets for the configured year.
 */
function buildMonthlyTodoTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const listsSheet = getOrCreateSheet(ss, LISTS_SHEET_NAME, 0);
  setupListsSheet(listsSheet);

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

/**
 * Ensures the Lists sheet exists and syncs font, alignments, and Status dropdowns
 * across existing month sheets without clearing existing tasks.
 */
function syncTrackerFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let listsSheet = ss.getSheetByName(LISTS_SHEET_NAME);
  if (!listsSheet) {
    listsSheet = ss.insertSheet(LISTS_SHEET_NAME, ss.getNumSheets());
    setupListsSheet(listsSheet);
  } else if (listsSheet.getLastRow() < 2) {
    setupListsSheet(listsSheet);
  }

  MONTHS.forEach(monthName => {
    const sheet = ss.getSheetByName(monthName);
    if (!sheet) return;
    const rowCount = Math.max(sheet.getLastRow(), 1);
    formatSheetColumns(sheet, rowCount);
    applyStatusFormatting(sheet);
  });

  ss.toast('Synced Lists, fonts, and center alignments.', 'Todo Tracker', 3);
}

/**
 * Populates the Lists sheet with the Status options used by monthly dropdowns.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function setupListsSheet(sheet) {
  sheet.getRange(1, 1)
    .setValue('Status')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);

  if (STATUS_OPTIONS.length > 0) {
    const values = STATUS_OPTIONS.map(opt => [opt.label]);
    const backgrounds = STATUS_OPTIONS.map(opt => [opt.bg]);
    sheet.getRange(2, 1, STATUS_OPTIONS.length, 1)
      .setValues(values)
      .setBackgrounds(backgrounds)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setRowHeights(2, STATUS_OPTIONS.length, 24);
  }

  sheet.getRange(1, 1, STATUS_OPTIONS.length + 1, 1)
    .setFontFamily(FONT_FAMILY)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  sheet.setColumnWidth(1, 160);
  sheet.setFrozenRows(1);
}

/**
 * Returns an existing sheet cleared and positioned at index, or inserts a new one.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @param {number} index
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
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

/**
 * Populates headers, daily date rows, borders, validation, and freeze panes for a month sheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} year
 * @param {number} monthIndex Zero-based month index (0 = January).
 */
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

  // Borders, font family & column alignments
  sheet.getRange(1, 1, daysInMonth + 1, headers.length)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  formatSheetColumns(sheet, daysInMonth + 1);
  applyStatusFormatting(sheet);

  // Column widths & freeze panes
  const widths = [110, 100, 240, 180, 300, 140];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

/**
 * Applies shared font family and column alignments (Date, Day, Status centered; text columns left).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowCount Number of rows to format.
 * @param {number=} startRow Starting 1-based row (defaults to 1).
 */
function formatSheetColumns(sheet, rowCount, startRow) {
  const firstRow = startRow || 1;
  sheet.getRange(firstRow, 1, rowCount, 6).setFontFamily(FONT_FAMILY);
  sheet.getRange(firstRow, 1, rowCount, 2).setHorizontalAlignment('center');
  sheet.getRange(firstRow, 3, rowCount, 3).setHorizontalAlignment('left');
  sheet.getRange(firstRow, 6, rowCount, 1).setHorizontalAlignment('center');
}
