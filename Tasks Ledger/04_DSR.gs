/**
 * DSR (Daily Status Report) Module for Tasks Ledger.
 * Provides DSR generation categorized by project, date selection, clipboard export, and sheet logging.
 */

/**
 * Opens the interactive DSR Generator modal dialog with visual calendar date picker.
 */
function showDSRDialog() {
  const html = getDSRHtmlOutput()
    .setWidth(600)
    .setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, 'Daily Status Report (DSR)');
}

/**
 * Loads the DSRDialog HTML output safely, trying standard file paths and falling back to inline HTML.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function getDSRHtmlOutput() {
  const possiblePaths = ['05_DSRDialog', 'DSRDialog', 'Tasks Ledger/05_DSRDialog', 'Tasks Ledger/DSRDialog'];
  for (let i = 0; i < possiblePaths.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(possiblePaths[i]);
    } catch (e) {
      // Continue to next candidate path
    }
  }
  // Resilient fallback: render inline HTML if DSRDialog.html is missing in the Apps Script project
  return HtmlService.createHtmlOutput(getInlineDSRHtml());
}

/**
 * Returns initialization data and generated DSR text for the selected date.
 * Called from client-side JavaScript in DSRDialog.html.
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

/**
 * Returns inline HTML for DSR modal dialog as a resilient fallback.
 * Guarantees that the DSR dialog functions even if DSRDialog.html is not separately created in Apps Script.
 * @return {string}
 */
function getInlineDSRHtml() {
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
    '      .header-card { background: #f0f4f8; border: 1px solid #d9e2ec; border-radius: 8px; padding: 12px 14px; margin-bottom: 14px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; }\n' +
    '      .title-box { display: flex; align-items: center; gap: 8px; }\n' +
    '      .title-box h3 { margin: 0; font-size: 14px; color: #243b53; font-weight: 700; }\n' +
    '      .date-picker-row { display: flex; align-items: center; gap: 6px; }\n' +
    '      input[type="date"] { padding: 6px 10px; border: 1px solid #cbd2d9; border-radius: 6px; font-family: inherit; font-size: 13px; color: #102a43; outline: none; transition: border-color 0.15s ease; }\n' +
    '      input[type="date"]:focus { border-color: #243b53; }\n' +
    '      .quick-btn { background: #ffffff; border: 1px solid #cbd2d9; border-radius: 6px; padding: 6px 10px; font-family: inherit; font-size: 11px; font-weight: 600; color: #334e68; cursor: pointer; transition: all 0.15s ease; }\n' +
    '      .quick-btn:hover { background: #e4e7eb; border-color: #9fb3c8; }\n' +
    '      .preview-area { margin-bottom: 12px; }\n' +
    '      textarea { width: 100%; height: 380px; padding: 12px; border: 1px solid #cbd2d9; border-radius: 6px; font-family: inherit; font-size: 12px; line-height: 1.5; color: #102a43; background: #f8fafc; resize: vertical; outline: none; }\n' +
    '      textarea:focus { border-color: #243b53; }\n' +
    '      .message { min-height: 20px; font-size: 12px; margin-bottom: 8px; font-weight: 600; }\n' +
    '      .message.error { color: #c53030; }\n' +
    '      .message.success { color: #2f855a; }\n' +
    '      .footer-actions { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }\n' +
    '      .action-group { display: flex; gap: 8px; }\n' +
    '      button.btn { border: none; border-radius: 6px; padding: 8px 14px; font-family: inherit; font-size: 12px; font-weight: 600; cursor: pointer; transition: all 0.15s ease; }\n' +
    '      button.btn:disabled { opacity: 0.6; cursor: not-allowed; }\n' +
    '      .btn-secondary { background: #e4e7eb; color: #334e68; }\n' +
    '      .btn-outline { background: #ffffff; color: #243b53; border: 1px solid #243b53; }\n' +
    '      .btn-primary { background: #243b53; color: #ffffff; }\n' +
    '    </style>\n' +
    '  </head>\n' +
    '  <body>\n' +
    '    <div class="header-card">\n' +
    '      <div class="title-box">\n' +
    '        <h3>Daily Status Report</h3>\n' +
    '      </div>\n' +
    '      <div class="date-picker-row">\n' +
    '        <input type="date" id="dateInput" onchange="fetchDSRForSelectedDate()" />\n' +
    '        <button type="button" class="quick-btn" onclick="setQuickDate(0)">Today</button>\n' +
    '        <button type="button" class="quick-btn" onclick="setQuickDate(-1)">Yesterday</button>\n' +
    '      </div>\n' +
    '    </div>\n' +
    '    <div class="preview-area">\n' +
    '      <textarea id="dsrTextarea" spellcheck="false" placeholder="Loading DSR report..."></textarea>\n' +
    '    </div>\n' +
    '    <div class="message" id="msg"></div>\n' +
    '    <div class="footer-actions">\n' +
    '      <button type="button" class="btn btn-secondary" onclick="google.script.host.close()">Close</button>\n' +
    '      <div class="action-group">\n' +
    '        <button type="button" class="btn btn-outline" id="saveSheetBtn" onclick="saveToSheet()">Save to Sheet</button>\n' +
    '        <button type="button" class="btn btn-outline" id="downloadBtn" onclick="downloadTxt()">Download .txt</button>\n' +
    '        <button type="button" class="btn btn-primary" id="copyBtn" onclick="copyDSR()">Copy to Clipboard</button>\n' +
    '      </div>\n' +
    '    </div>\n' +
    '    <script>\n' +
    '      const dateInput = document.getElementById("dateInput");\n' +
    '      const dsrTextarea = document.getElementById("dsrTextarea");\n' +
    '      const msgEl = document.getElementById("msg");\n' +
    '      const copyBtn = document.getElementById("copyBtn");\n' +
    '      const saveSheetBtn = document.getElementById("saveSheetBtn");\n' +
    '      let currentFormattedDate = "";\n' +
    '      google.script.run\n' +
    '        .withSuccessHandler(onInitDataLoaded)\n' +
    '        .withFailureHandler(err => setMessage(err.message, "error"))\n' +
    '        .getDSRInitData();\n' +
    '      function onInitDataLoaded(data) {\n' +
    '        dateInput.value = data.dateStr;\n' +
    '        currentFormattedDate = data.formattedDate;\n' +
    '        dsrTextarea.value = data.dsrText;\n' +
    '        setMessage("Loaded DSR for " + data.formattedDate, "success");\n' +
    '      }\n' +
    '      function fetchDSRForSelectedDate() {\n' +
    '        const dateVal = dateInput.value;\n' +
    '        if (!dateVal) return;\n' +
    '        setMessage("Loading DSR for " + dateVal + "...", "");\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(data => {\n' +
    '            currentFormattedDate = data.formattedDate;\n' +
    '            dsrTextarea.value = data.dsrText;\n' +
    '            setMessage("Loaded DSR for " + data.formattedDate, "success");\n' +
    '          })\n' +
    '          .withFailureHandler(err => setMessage(err.message, "error"))\n' +
    '          .getDSRInitData(dateVal);\n' +
    '      }\n' +
    '      function setQuickDate(offsetDays) {\n' +
    '        const d = new Date();\n' +
    '        d.setDate(d.getDate() + offsetDays);\n' +
    '        const yyyy = d.getFullYear();\n' +
    '        const mm = String(d.getMonth() + 1).padStart(2, "0");\n' +
    '        const dd = String(d.getDate()).padStart(2, "0");\n' +
    '        dateInput.value = yyyy + "-" + mm + "-" + dd;\n' +
    '        fetchDSRForSelectedDate();\n' +
    '      }\n' +
    '      function copyDSR() {\n' +
    '        dsrTextarea.select();\n' +
    '        document.execCommand("copy");\n' +
    '        copyBtn.textContent = "Copied!";\n' +
    '        setMessage("DSR copied to clipboard!", "success");\n' +
    '        setTimeout(() => { copyBtn.textContent = "Copy to Clipboard"; }, 2000);\n' +
    '      }\n' +
    '      function saveToSheet() {\n' +
    '        saveSheetBtn.disabled = true;\n' +
    '        saveSheetBtn.textContent = "Saving...";\n' +
    '        setMessage("Saving DSR to sheet...", "");\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(res => {\n' +
    '            saveSheetBtn.disabled = false;\n' +
    '            saveSheetBtn.textContent = "Save to Sheet";\n' +
    '            setMessage("Saved to sheet \'" + res.sheetName + "\' (Row " + res.row + ").", "success");\n' +
    '          })\n' +
    '          .withFailureHandler(err => {\n' +
    '            saveSheetBtn.disabled = false;\n' +
    '            saveSheetBtn.textContent = "Save to Sheet";\n' +
    '            setMessage(err.message || "Failed to save DSR to sheet.", "error");\n' +
    '          })\n' +
    '          .saveDSRToSheet({ dateStr: dateInput.value, dsrText: dsrTextarea.value });\n' +
    '      }\n' +
    '      function downloadTxt() {\n' +
    '        const text = dsrTextarea.value;\n' +
    '        const filename = "DSR_" + (currentFormattedDate ? currentFormattedDate.replace(/\\//g, "-") : "report") + ".txt";\n' +
    '        const blob = new Blob([text], { type: "text/plain;charset=utf-8" });\n' +
    '        const link = document.createElement("a");\n' +
    '        link.href = URL.createObjectURL(blob);\n' +
    '        link.download = filename;\n' +
    '        link.click();\n' +
    '      }\n' +
    '      function setMessage(text, type) {\n' +
    '        msgEl.textContent = text;\n' +
    '        msgEl.className = "message" + (type ? " " + type : "");\n' +
    '      }\n' +
    '    </script>\n' +
    '  </body>\n' +
    '</html>';
}
