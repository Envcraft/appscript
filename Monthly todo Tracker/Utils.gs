/**
 * Returns timezone and formatted date context for today in the active spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, todayStr: string, dayName: string, monthName: string}}
 */
function getTodayContext(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const now = new Date();
  const monthIndex = Number(Utilities.formatDate(now, tz, 'M')) - 1;
  return {
    tz: tz,
    todayStr: Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
    dayName: DAY_NAMES[Number(Utilities.formatDate(now, tz, 'u')) % 7],
    monthName: MONTHS[monthIndex]
  };
}

/**
 * Navigates to today's month sheet and selects the first matching date row.
 */
function jumpToToday() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { tz, todayStr, monthName } = getTodayContext(ss);
  const sheet = ss.getSheetByName(monthName);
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
    validationBuilder.requireValueInList(STATUS_OPTIONS.map(s => s.label), true);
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
