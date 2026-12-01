/**
 * DSR (Daily Status Report) Module for Tasks Ledger.
 * Provides DSR generation categorized by project and date selection for the Command Center sidebar.
 */

/**
 * Returns initialization data and generated DSR text for the selected date.
 * Called from client-side JavaScript in the Command Center sidebar.
 * @param {string=} selectedDateStr 'yyyy-MM-dd' or undefined (defaults to today).
 * @return {{dateStr: string, formattedDate: string, dsrText: string}}
 */
function getDSRInitData(selectedDateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const targetDate = selectedDateStr || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dsrText = generateDSRText(targetDate, ss);
  return {
    dateStr: targetDate,
    formattedDate: formatToDDMMYYYY(targetDate),
    dsrText: dsrText
  };
}

/**
 * Generates structured DSR text for a specific date across all tasks in the active month sheet.
 * @param {string} dateStr 'yyyy-MM-dd'
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {string}
 */
function generateDSRText(dateStr, ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const targetDateStr = dateStr || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const displayDate = formatToDDMMYYYY(targetDateStr);
  const isWeekend = isOffDayDateStr(targetDateStr);
  const dateLabel = isWeekend ? `${displayDate} (Off Day)` : displayDate;

  const sheet = getMonthSheetForDate(targetDateStr, ss);
  if (!sheet) {
    return `Project Name: General\nDate: ${dateLabel}\n\nTasks Completed:\n- No monthly sheet found for this date.\n\nWork in Progress:\n- None\n\nBlockers / Issues:\n- None\n\nPlan for Next Working Day:\n- None`;
  }

  const rows = findDateRows(sheet, targetDateStr, tz);
  if (!rows || rows.length === 0) {
    const emptyMsg = isWeekend
      ? `Off Day (Weekend) — No tasks recorded for ${displayDate}.`
      : `No tasks recorded for ${displayDate} in sheet ${sheet.getName()}.`;
    return `Project Name: General\nDate: ${dateLabel}\n\nTasks Completed:\n- ${emptyMsg}\n\nWork in Progress:\n- None\n\nBlockers / Issues:\n- None\n\nPlan for Next Working Day:\n- None`;
  }

  // Group tasks by Project Name
  const projectsMap = {};
  rows.forEach(r => {
    const taskName = String(sheet.getRange(r, 3).getValue() || '').trim();
    if (!taskName) return; // Skip blank base rows

    const projectName = String(sheet.getRange(r, 4).getValue() || '').trim() || 'General';
    const notes = String(sheet.getRange(r, 5).getValue() || '').trim();
    const status = String(sheet.getRange(r, 6).getValue() || '').trim();

    if (!projectsMap[projectName]) {
      projectsMap[projectName] = {
        completed: [],
        inProgress: [],
        blockers: [],
        nextDayPlan: []
      };
    }

    const taskDisplay = notes ? `${taskName} (${notes})` : taskName;

    // 1. Tasks Completed: Tasks with completed status
    if (status === 'Completed') {
      projectsMap[projectName].completed.push(taskDisplay);
    }
    // 2. Work in Progress: Tasks with in-progress status
    else if (status === 'In Progress') {
      projectsMap[projectName].inProgress.push(taskDisplay);
    }
    // 3. Blockers / Issues: Tasks with blocked status (or On Hold / Cancelled)
    else if (status === 'On Hold' || status === 'Cancelled' || /block|issue|delay/i.test(status + ' ' + notes)) {
      projectsMap[projectName].blockers.push(taskDisplay);
      // Hold tasks also roll into Plan for Next Working Day as specified
      if (status === 'On Hold') {
        projectsMap[projectName].nextDayPlan.push(taskDisplay);
      }
    }

    // 4. Plan for Next Working Day: Tasks with hold and not started status (and Pending)
    if (status === 'Not Started' || status === 'Pending') {
      projectsMap[projectName].nextDayPlan.push(taskDisplay);
    }
  });

  const projectNames = Object.keys(projectsMap).sort();
  if (projectNames.length === 0) {
    const emptyMsg = isWeekend
      ? `Off Day (Weekend) — No tasks recorded for ${displayDate}.`
      : `No active tasks recorded for ${displayDate}.`;
    return `Project Name: General\nDate: ${dateLabel}\n\nTasks Completed:\n- ${emptyMsg}\n\nWork in Progress:\n- None\n\nBlockers / Issues:\n- None\n\nPlan for Next Working Day:\n- None`;
  }

  const projectBlocks = projectNames.map(pName => {
    const grp = projectsMap[pName];
    const comp = grp.completed.length > 0 ? grp.completed.map(t => `- ${t}`).join('\n') : '- None';
    const wip = grp.inProgress.length > 0 ? grp.inProgress.map(t => `- ${t}`).join('\n') : '- None';
    const blk = grp.blockers.length > 0 ? grp.blockers.map(t => `- ${t}`).join('\n') : '- None';
    const plan = grp.nextDayPlan.length > 0 ? grp.nextDayPlan.map(t => `- ${t}`).join('\n') : '- None';

    return `Project Name: ${pName}\n` +
           `Date: ${dateLabel}\n\n` +
           `Tasks Completed:\n${comp}\n\n` +
           `Work in Progress:\n${wip}\n\n` +
           `Blockers / Issues:\n${blk}\n\n` +
           `Plan for Next Working Day:\n${plan}`;
  });

  return projectBlocks.join('\n\n========================================\n\n');
}

/**
 * Converts ISO 'yyyy-MM-dd' to 'DD/MM/YYYY'.
 * @param {string} dateStr
 * @return {string}
 */
function formatToDDMMYYYY(dateStr) {
  const parts = String(dateStr || '').trim().split('-');
  if (parts.length === 3) {
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }
  return dateStr;
}

/**
 * Locates the sheet corresponding to the given ISO date string.
 * @param {string} dateStr 'yyyy-MM-dd'
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function getMonthSheetForDate(dateStr, ss) {
  const parts = String(dateStr || '').trim().split('-');
  if (parts.length === 3) {
    const year = parseInt(parts[0], 10);
    const monthIndex = parseInt(parts[1], 10) - 1;
    const monthName = getMonthSheetName(year, monthIndex);
    return ss.getSheetByName(monthName) || ss.getSheetByName('Tasks Ledger');
  }
  return null;
}

/**
 * Saves generated DSR text to a dedicated 'DSR' history sheet.
 * @param {{dateStr: string, dsrText: string}} payload
 * @return {{success: boolean, sheetName: string, row: number}}
 */
function saveDSRToSheet(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dateStr = (payload && payload.dateStr) || Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd');
  const dsrText = (payload && payload.dsrText) || '';

  if (!dsrText) {
    throw new Error('DSR content is empty.');
  }

  const dsrSheetName = 'DSR';
  let sheet = ss.getSheetByName(dsrSheetName);
  if (!sheet) {
    sheet = ss.insertSheet(dsrSheetName, ss.getNumSheets());
    const headers = ['Saved At', 'Report Date', 'DSR Content'];
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setBackground(COLORS.navy)
      .setFontColor(COLORS.white)
      .setFontWeight('bold')
      .setFontFamily(FONT_FAMILY)
      .setFontSize(FONT_SIZE);
    sheet.setRowHeight(1, 28);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 120);
    sheet.setColumnWidth(3, 600);
    sheet.setFrozenRows(1);
  }

  const timestamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone() || 'UTC', 'yyyy-MM-dd HH:mm:ss');
  sheet.appendRow([timestamp, formatToDDMMYYYY(dateStr), dsrText]);
  const newRow = sheet.getLastRow();
  sheet.getRange(newRow, 1, 1, 3)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(FONT_SIZE)
    .setVerticalAlignment('top');
  sheet.setRowHeight(newRow, 80);

  return { success: true, sheetName: dsrSheetName, row: newRow };
}
