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
 * Returns true if the given 0-based weekday index (0 = Sun, 6 = Sat) is configured as an off day.
 * @param {number} dayIndex
 * @return {boolean}
 */
function isOffDayIndex(dayIndex) {
  return OFF_DAY_INDICES.indexOf(dayIndex) !== -1;
}

/**
 * Returns true if the given ISO date string ('yyyy-MM-dd') falls on Saturday or Sunday.
 * @param {string} dateStr
 * @return {boolean}
 */
function isOffDayDateStr(dateStr) {
  const parts = String(dateStr || '').trim().split('-');
  if (parts.length !== 3) return false;
  const dt = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  return !isNaN(dt.getTime()) && isOffDayIndex(dt.getDay());
}

/**
 * Builds date metadata for a Date object in the given timezone.
 * @param {Date} dateObj
 * @param {string} tz
 * @return {{tz: string, year: number, monthIndex: number, dateStr: string, todayStr: string, dayIndex: number, dayName: string, monthName: string, isOffDay: boolean}}
 */
function buildDateContext(dateObj, tz) {
  const year = Number(Utilities.formatDate(dateObj, tz, 'yyyy'));
  const monthIndex = Number(Utilities.formatDate(dateObj, tz, 'M')) - 1;
  const dateStr = Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd');
  const dayIndex = Number(Utilities.formatDate(dateObj, tz, 'u')) % 7;
  return {
    tz: tz,
    year: year,
    monthIndex: monthIndex,
    dateStr: dateStr,
    todayStr: dateStr,
    dayIndex: dayIndex,
    dayName: DAY_NAMES[dayIndex],
    monthName: getMonthSheetName(year, monthIndex),
    isOffDay: isOffDayIndex(dayIndex)
  };
}

/**
 * Returns timezone and formatted date context for today in the active spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, year: number, monthIndex: number, dateStr: string, todayStr: string, dayIndex: number, dayName: string, monthName: string, isOffDay: boolean}}
 */
function getTodayContext(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  return buildDateContext(new Date(), tz);
}

/**
 * Returns timezone and formatted date context for yesterday in the active spreadsheet.
 * Handles month and year rollover automatically.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{tz: string, year: number, monthIndex: number, dateStr: string, todayStr: string, dayIndex: number, dayName: string, monthName: string, isOffDay: boolean}}
 */
function getYesterdayContext(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  return buildDateContext(yesterday, tz);
}

/**
 * Returns source date contexts (in chronological order) to scan for pending task rollover.
 * On working days following off days (e.g. Monday), includes Friday, Saturday, and Sunday
 * so unfinished weekday tasks and any weekend tasks roll into the current working day.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Array<Object>}
 */
function getRolloverSourceContexts(ss) {
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const contexts = [];
  const cursor = new Date();

  // Always check yesterday, and keep stepping back through off days until reaching a working day
  for (let i = 1; i <= 7; i++) {
    cursor.setDate(cursor.getDate() - 1);
    const ctx = buildDateContext(new Date(cursor.getTime()), tz);
    contexts.unshift(ctx);
    if (!ctx.isOffDay) {
      break;
    }
  }
  return contexts;
}

/**
 * Returns the active month sheet (e.g. '11-26') or fallback tasks sheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string=} targetMonthName
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getTasksSheet(ss, targetMonthName) {
  const name = targetMonthName || getTodayContext(ss).monthName;
  const fallback = (typeof TASKS_SHEET_NAME !== 'undefined') ? TASKS_SHEET_NAME : 'Tasks Ledger';
  return ss.getSheetByName(name) ||
         ss.getSheetByName(fallback) ||
         ss.getActiveSheet();
}

/**
 * Navigates to today's date in current month sheet (e.g. '11-26') and selects the first matching task row.
 */
function jumpToToday() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { tz, todayStr, monthName } = getTodayContext(ss);
  const sheet = ss.getSheetByName(monthName) || getTasksSheet(ss);
  if (!sheet) return;

  const row = findDateRows(sheet, todayStr, tz)[0] || 2;
  ss.setActiveSheet(sheet);
  sheet.setActiveSelection(sheet.getRange(row, 3));
  try {
    showSidebar('task');
  } catch (e) {
    // Continue if running headless
  }
}

/**
 * Returns the Range backing a Lists column via its Named Range first, falling back to Lists A1 notation.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} namedRangeName
 * @param {string} fallbackA1Range
 * @return {GoogleAppsScript.Range|null}
 */
function getListSourceRange(ss, namedRangeName, fallbackA1Range) {
  const namedRange = ss.getRangeByName(namedRangeName);
  if (namedRange) return namedRange;
  const listsSheet = ss.getSheetByName(LISTS_SHEET_NAME);
  return listsSheet ? listsSheet.getRange(fallbackA1Range) : null;
}

/**
 * Returns status entries ({label, bg}) from the StatusList named range / Lists sheet, or defaults from Config.gs.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Array<{label: string, bg: string}>}
 */
function getStatusEntries(ss) {
  const sourceRange = getListSourceRange(ss, NAMED_RANGES.statuses, 'A2:A');
  if (!sourceRange) {
    return STATUS_OPTIONS;
  }

  const sheet = sourceRange.getSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return STATUS_OPTIONS;
  }

  const startRow = sourceRange.getRow();
  const rowCount = Math.max(lastRow - startRow + 1, 1);
  const range = sheet.getRange(startRow, sourceRange.getColumn(), rowCount, 1);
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
 * Returns project names from the ProjectList named range / Lists sheet, falling back to DEFAULT_PROJECTS.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string[]}
 */
function getProjectList(ss) {
  const fallbackProjects = (typeof DEFAULT_PROJECTS !== 'undefined' ? DEFAULT_PROJECTS : []).slice();
  const sourceRange = getListSourceRange(ss, NAMED_RANGES.projects, 'B2:B');
  if (!sourceRange) {
    return fallbackProjects;
  }

  const sheet = sourceRange.getSheet();
  const lastRow = sheet.getLastRow();
  const startRow = sourceRange.getRow();
  if (lastRow < startRow) {
    return fallbackProjects;
  }

  const values = sheet.getRange(startRow, sourceRange.getColumn(), lastRow - startRow + 1, 1).getValues();
  const projects = [];
  for (let i = 0; i < values.length; i++) {
    const p = String(values[i][0] || '').trim();
    if (p && !projects.includes(p)) {
      projects.push(p);
    }
  }
  return projects.length > 0 ? projects : fallbackProjects;
}

/**
 * Applies dropdown validation on a sheet column backed by a Named Range (with fallback to Lists or literal values).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} colIndex 1-based column index.
 * @param {string} namedRangeName
 * @param {string} fallbackA1Range
 * @param {string[]} fallbackValues
 * @param {boolean} allowInvalid
 * @return {GoogleAppsScript.Range}
 */
function applyColumnListValidation(sheet, colIndex, namedRangeName, fallbackA1Range, fallbackValues, allowInvalid) {
  const lastRow = sheet.getLastRow();
  const targetRange = sheet.getRange(2, colIndex, lastRow - 1, 1);
  const ss = sheet.getParent();
  const sourceRange = getListSourceRange(ss, namedRangeName, fallbackA1Range);

  const validationBuilder = SpreadsheetApp.newDataValidation().setAllowInvalid(allowInvalid);
  if (sourceRange) {
    validationBuilder.requireValueInRange(sourceRange, true);
  } else {
    validationBuilder.requireValueInList(fallbackValues, true);
  }
  targetRange.setDataValidation(validationBuilder.build());
  return targetRange;
}

/**
 * Applies status dropdown validation (linked to the StatusList named range / Lists sheet)
 * and conditional formatting rules across column F.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyStatusFormatting(sheet) {
  if (sheet.getLastRow() < 2) return;

  const ss = sheet.getParent();
  const statusRange = applyColumnListValidation(
    sheet,
    6,
    NAMED_RANGES.statuses,
    'A2:A',
    getStatusList(ss),
    false
  );

  const statusEntries = getStatusEntries(ss);
  const cfRules = statusEntries.map(opt => {
    const escapedLabel = opt.label.replace(/"/g, '""');
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$F2="${escapedLabel}"`)
      .setBackground(opt.bg)
      .setRanges([statusRange])
      .build();
  });

  // Shade Saturday & Sunday off-day rows subtly while keeping active Status colors intact
  const lastRow = sheet.getLastRow();
  const weekendBg = COLORS.weekendBg || '#F1F5F9';
  cfRules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=OR($B2="Sat",$B2="Sun")')
      .setBackground(weekendBg)
      .setRanges([sheet.getRange(2, 1, lastRow - 1, 5)])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(OR($B2="Sat",$B2="Sun"),$F2="")')
      .setBackground(weekendBg)
      .setRanges([statusRange])
      .build()
  );

  sheet.setConditionalFormatRules(cfRules);
}

/**
 * Applies project dropdown validation (linked to the ProjectList named range / Lists!B2:B) across Column D.
 * setAllowInvalid(true) enables choosing from the dropdown while also supporting typing custom project names.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyProjectFormatting(sheet) {
  if (sheet.getLastRow() < 2) return;

  const ss = sheet.getParent();
  applyColumnListValidation(
    sheet,
    4,
    NAMED_RANGES.projects,
    'B2:B',
    getProjectList(ss),
    true
  );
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
