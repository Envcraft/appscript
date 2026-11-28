/**
 * Builds the MM-YY sheet name (e.g. '01-26', '11-26', '01-27') for a year and 0-based month index.
 * @param {number} year
 * @param {number} monthIndex Zero-based month index (0 = January).
 * @return {string}
 */
function getMonthSheetName(year, monthIndex) {
  return `${String(monthIndex + 1).padStart(2, '0')}-${String(year).slice(-2)}`;
}

/**
 * Returns timezone and formatted date context for today in the active spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, year: number, monthIndex: number, todayStr: string, dayName: string, monthName: string}}
 */
/**
 * Returns the primary tasks sheet in the active spreadsheet.
 * Prioritizes TASKS_SHEET_NAME ('Tasks Ledger'), then current month sheet, then active sheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getTasksSheet(ss) {
  return ss.getSheetByName(TASKS_SHEET_NAME) ||
         ss.getSheetByName(getMonthSheetName(getTodayContext(ss).year, getTodayContext(ss).monthIndex)) ||
         ss.getActiveSheet();
}

/**
 * Returns timezone and formatted date context for today in the active spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, year: number, monthIndex: number, todayStr: string, dayName: string, monthName: string, sheetName: string}}
 */
function getTodayContext(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const now = new Date();
  const year = Number(Utilities.formatDate(now, tz, 'yyyy'));
  const monthIndex = Number(Utilities.formatDate(now, tz, 'M')) - 1;
  const ledgerSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  const activeName = ledgerSheet ? TASKS_SHEET_NAME : getMonthSheetName(year, monthIndex);
  return {
    tz: tz,
    year: year,
    monthIndex: monthIndex,
    todayStr: Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
    dayName: DAY_NAMES[Number(Utilities.formatDate(now, tz, 'u')) % 7],
    monthName: activeName,
    sheetName: activeName
  };
}

/**
 * Returns timezone and formatted date context for yesterday in the active spreadsheet.
 * Handles month and year rollover automatically.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, year: number, monthIndex: number, dateStr: string, dayName: string, monthName: string, sheetName: string}}
 */
function getYesterdayContext(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const year = Number(Utilities.formatDate(yesterday, tz, 'yyyy'));
  const monthIndex = Number(Utilities.formatDate(yesterday, tz, 'M')) - 1;
  const ledgerSheet = ss.getSheetByName(TASKS_SHEET_NAME);
  const activeName = ledgerSheet ? TASKS_SHEET_NAME : getMonthSheetName(year, monthIndex);
  return {
    tz: tz,
    year: year,
    monthIndex: monthIndex,
    dateStr: Utilities.formatDate(yesterday, tz, 'yyyy-MM-dd'),
    dayName: DAY_NAMES[Number(Utilities.formatDate(yesterday, tz, 'u')) % 7],
    monthName: activeName,
    sheetName: activeName
  };
}

/**
 * Navigates to today's date in Tasks Ledger (or month sheet) and selects the first matching task row.
 */
function jumpToToday() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { tz, todayStr } = getTodayContext(ss);
  const sheet = getTasksSheet(ss);
  if (!sheet) return;

  const row = findDateRows(sheet, todayStr, tz)[0] || 2;
  ss.setActiveSheet(sheet);
  sheet.setActiveSelection(sheet.getRange(row, 3));
}

/**
 * Returns status entries ({label, bg}) from the Lists sheet, or defaults from Config.gs.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Array<{label: string, bg: string}>}
 */
function getStatusEntries(ss) {
  const listsSheet = ss.getSheetByName(LISTS_SHEET_NAME);
  if (!listsSheet || listsSheet.getLastRow() < 2) {
    return STATUS_OPTIONS;
  }

  const range = listsSheet.getRange(2, 1, listsSheet.getLastRow() - 1, 1);
  const values = range.getValues();
  const backgrounds = range.getBackgrounds();
  const entries = [];

  for (let i = 0; i < values.length; i++) {
    const label = String(values[i][0] || '').trim();
    if (!label) continue;
    const defaultMatch = STATUS_OPTIONS.find(opt => opt.label === label);
    const bg = backgrounds[i][0] && backgrounds[i][0].toLowerCase() !== '#ffffff'
      ? backgrounds[i][0]
      : (defaultMatch ? defaultMatch.bg : '#FFFFFF');
    entries.push({ label: label, bg: bg });
  }

  return entries.length > 0 ? entries : STATUS_OPTIONS;
}

/**
 * Returns status labels from the Lists sheet, or defaults from Config.gs.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string[]}
 */
function getStatusList(ss) {
  return getStatusEntries(ss).map(opt => opt.label);
}

/**
 * Applies status dropdown validation (linked to the Lists sheet when present)
 * and conditional formatting rules across column F.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyStatusFormatting(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const ss = sheet.getParent();
  const listsSheet = ss.getSheetByName(LISTS_SHEET_NAME);
  const statusRange = sheet.getRange(2, 6, lastRow - 1, 1);

  const validationBuilder = SpreadsheetApp.newDataValidation().setAllowInvalid(false);
  if (listsSheet) {
    validationBuilder.requireValueInRange(listsSheet.getRange('A2:A'), true);
  } else {
    validationBuilder.requireValueInList(getStatusList(ss), true);
  }
  statusRange.setDataValidation(validationBuilder.build());

  const statusEntries = getStatusEntries(ss);
  const cfRules = statusEntries.map(opt => {
    const escapedLabel = opt.label.replace(/"/g, '""');
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$F2="${escapedLabel}"`)
      .setBackground(opt.bg)
      .setRanges([statusRange])
      .build();
  });
  sheet.setConditionalFormatRules(cfRules);
}

/**
 * Finds all 1-based row numbers in a sheet matching the given yyyy-MM-dd date string.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} targetDateStr
 * @param {string} tz
 * @return {number[]}
 */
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
