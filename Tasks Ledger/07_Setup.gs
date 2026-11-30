/**
 * Creates or resets the Lists sheet and the current month's sheet (e.g. '11-26').
 */
function buildMonthlyTodoTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { year, monthIndex, monthName } = getTodayContext(ss);

  const listsSheet = getOrCreateSheet(ss, LISTS_SHEET_NAME, 0);
  setupListsSheet(listsSheet);

  const sheet = getOrCreateSheet(ss, monthName, 0);
  setupMonthSheet(sheet, year, monthIndex);

  ss.setActiveSheet(sheet);
  try {
    showSidebar('task');
  } catch (e) {
    // Continue if running headless
  }
}

/**
 * Creates the current month's sheet if it does not already exist.
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function createCurrentMonthSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { year, monthIndex } = getTodayContext(ss);
  return createMonthSheet(ss, year, monthIndex);
}

/**
 * Creates the next month's sheet relative to today if it does not already exist.
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function createNextMonthSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { year, monthIndex } = getTodayContext(ss);
  const nextMonthIndex = (monthIndex + 1) % 12;
  const nextYear = monthIndex === 11 ? year + 1 : year;
  return createMonthSheet(ss, nextYear, nextMonthIndex);
}

/**
 * Creates and formats a single month sheet before the Lists tab if missing.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {number} year
 * @param {number} monthIndex Zero-based month index (0 = January).
 * @param {boolean=} keepFocus If true, restores the previously active sheet instead of focusing the new sheet.
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function createMonthSheet(ss, year, monthIndex, keepFocus) {
  const previousSheet = keepFocus ? ss.getActiveSheet() : null;
  const listsSheet = ensureListsSheet(ss);
  const monthName = getMonthSheetName(year, monthIndex);

  let sheet = ss.getSheetByName(monthName);
  if (sheet) {
    if (!keepFocus) {
      ss.setActiveSheet(sheet);
      ss.toast(`Sheet "${monthName}" already exists.`, 'Todo Tracker', 3);
    }
    return sheet;
  }

  const insertIndex = Math.max(listsSheet.getIndex() - 1, 0);
  sheet = ss.insertSheet(monthName, insertIndex);
  setupMonthSheet(sheet, year, monthIndex);
  if (keepFocus) {
    if (previousSheet) {
      ss.setActiveSheet(previousSheet);
    }
  } else {
    ss.setActiveSheet(sheet);
    ss.toast(`Created "${monthName}".`, 'Todo Tracker', 3);
    try {
      showSidebar('task');
    } catch (e) {
      // Continue if running headless
    }
  }
  return sheet;
}

/**
 * Ensures the Lists sheet exists and has Status options populated.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensureListsSheet(ss) {
  let listsSheet = ss.getSheetByName(LISTS_SHEET_NAME);
  if (!listsSheet) {
    listsSheet = ss.insertSheet(LISTS_SHEET_NAME, ss.getNumSheets());
  }
  const lastRow = listsSheet.getLastRow();
  const colBHeader = listsSheet.getLastColumn() >= 2 ? String(listsSheet.getRange(1, 2).getValue() || '').trim() : '';
  if (lastRow < 2 || !colBHeader) {
    setupListsSheet(listsSheet);
  }
  return listsSheet;
}

/**
 * Creates or updates Google Sheets named ranges (StatusList, ProjectList) from the Lists sheet.
 */
function createNamedLists() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listsSheet = ensureListsSheet(ss);
  syncNamedRanges(ss, listsSheet);
  ss.toast(`Named lists synced: ${NAMED_RANGES.statuses}, ${NAMED_RANGES.projects}`, 'Todo Tracker', 3);
}

/**
 * Syncs StatusList (Lists!A2:A) and ProjectList (Lists!B2:B) named ranges on the spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GoogleAppsScript.Spreadsheet.Sheet} listsSheet
 */
function syncNamedRanges(ss, listsSheet) {
  if (!ss || !listsSheet) return;
  upsertNamedRange(ss, NAMED_RANGES.statuses, listsSheet.getRange('A2:A'));
  upsertNamedRange(ss, NAMED_RANGES.projects, listsSheet.getRange('B2:B'));
}

/**
 * Creates or updates a single named range by name.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @param {GoogleAppsScript.Range} range
 */
function upsertNamedRange(ss, name, range) {
  const existing = ss.getNamedRanges().find(nr => nr.getName() === name);
  if (existing) {
    existing.setRange(range);
  } else {
    ss.setNamedRange(name, range);
  }
}

/**
 * Ensures the Lists sheet exists and syncs font, alignments, widths, Status dropdowns,
 * and Project dropdowns across existing month sheets without clearing existing tasks.
 */
function syncTrackerFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listsSheet = ensureListsSheet(ss);
  syncNamedRanges(ss, listsSheet);

  const monthSheetPattern = /^(0[1-9]|1[0-2])-\d{2}$/;
  const fallbackSheetName = (typeof TASKS_SHEET_NAME !== 'undefined') ? TASKS_SHEET_NAME : 'Tasks Ledger';
  ss.getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (name !== fallbackSheetName && !monthSheetPattern.test(name)) return;
    const rowCount = Math.max(sheet.getLastRow(), 1);
    formatSheetColumns(sheet, rowCount);
    applyColumnWidths(sheet);
    applyStatusFormatting(sheet);
    applyProjectFormatting(sheet);
    trimExtraGrid(sheet, rowCount, HEADERS.length);
  });

  ss.toast('Synced Lists, Project dropdowns, widths, alignments, and trimmed grid.', 'Todo Tracker', 3);
  try {
    showSidebar();
  } catch (e) {
    // Continue if running headless
  }
}

/**
 * Populates the Lists sheet with Status options (Col A) and Projects (Col B).
 * Preserves user-added projects if already populated.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function setupListsSheet(sheet) {
  // Column A: Status
  sheet.getRange(1, 1)
    .setValue('Status')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);

  sheet.getRange(2, 1, STATUS_OPTIONS.length, 1)
    .setValues(STATUS_OPTIONS.map(opt => [opt.label]))
    .setBackgrounds(STATUS_OPTIONS.map(opt => [opt.bg]))
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeights(2, STATUS_OPTIONS.length, 24);

  sheet.getRange(1, 1, STATUS_OPTIONS.length + 1, 1)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(FONT_SIZE)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setColumnWidth(1, 160);

  // Column B: Projects
  sheet.getRange(1, 2)
    .setValue('Projects')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  const lastRow = sheet.getLastRow();
  let existingProjects = [];
  if (lastRow > 1) {
    existingProjects = sheet.getRange(2, 2, lastRow - 1, 1).getValues()
      .map(r => String(r[0] || '').trim())
      .filter(p => p.length > 0);
  }

  const projectsToSeed = existingProjects.length > 0 ? existingProjects : (typeof DEFAULT_PROJECTS !== 'undefined' ? DEFAULT_PROJECTS : ['Automatted Dispatch', 'Clinikio', 'XI Members', 'Flexscan']);
  sheet.getRange(2, 2, projectsToSeed.length, 1)
    .setValues(projectsToSeed.map(p => [p]))
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeights(2, Math.max(STATUS_OPTIONS.length, projectsToSeed.length), 24);

  const maxRows = Math.max(STATUS_OPTIONS.length, projectsToSeed.length) + 1;
  sheet.getRange(1, 2, maxRows, 1)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(FONT_SIZE)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setColumnWidth(2, 200);

  sheet.setFrozenRows(1);
  syncNamedRanges(sheet.getParent(), sheet);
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

  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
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

  sheet.getRange(2, 1, daysInMonth, HEADERS.length)
    .setValues(rows)
    .setVerticalAlignment('middle');
  sheet.setRowHeights(2, daysInMonth, 24);

  styleDateAndDay(sheet, 2, daysInMonth);
  sheet.getRange(1, 1, daysInMonth + 1, HEADERS.length)
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  formatSheetColumns(sheet, daysInMonth + 1);
  applyColumnWidths(sheet);
  applyStatusFormatting(sheet);
  applyProjectFormatting(sheet);
  trimExtraGrid(sheet, daysInMonth + 1, HEADERS.length);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

/**
 * Formats Date (column A) and Day (column B) cells for the given row range.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow Starting 1-based row.
 * @param {number} rowCount Number of rows to format.
 */
function styleDateAndDay(sheet, startRow, rowCount) {
  sheet.getRange(startRow, 1, rowCount, 1)
    .setNumberFormat('yyyy-mm-dd')
    .setFontColor(COLORS.navy)
    .setFontWeight('bold');
  sheet.getRange(startRow, 2, rowCount, 1)
    .setFontColor(COLORS.mutedText);
}

/**
 * Deletes any unused rows and columns beyond the active tracker grid.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} keepRows Number of rows to keep (at least 1).
 * @param {number} keepCols Number of columns to keep (at least 1).
 */
function trimExtraGrid(sheet, keepRows, keepCols) {
  const maxRows = sheet.getMaxRows();
  if (maxRows > keepRows) {
    sheet.deleteRows(keepRows + 1, maxRows - keepRows);
  }

  const maxCols = sheet.getMaxColumns();
  if (maxCols > keepCols) {
    sheet.deleteColumns(keepCols + 1, maxCols - keepCols);
  }
}

/**
 * Applies configured column widths across the tracker columns.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyColumnWidths(sheet) {
  COLUMN_WIDTHS.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

/**
 * Applies shared font family, font size, and center alignment across all tracker columns.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowCount Number of rows to format.
 * @param {number=} startRow Starting 1-based row (defaults to 1).
 */
function formatSheetColumns(sheet, rowCount, startRow) {
  const firstRow = startRow || 1;
  sheet.getRange(firstRow, 1, rowCount, HEADERS.length)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(FONT_SIZE)
    .setHorizontalAlignment('center');
}
