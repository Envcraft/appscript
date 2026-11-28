/**
 * Modern SaaS Command Center & Executive Dashboard for Tasks Ledger.
 * Provides real-time metrics, KPI cards, status distributions, and project performance tracking.
 */

/**
 * Opens or refreshes the modern SaaS Dashboard sheet and launches the DSR generator sidebar.
 */
function showDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  createOrUpdateDashboard(ss);
  try {
    showDSRSidebar();
  } catch (e) {
    // Continue if running headless
  }
}

/**
 * Re-computes metrics across all task sheets and renders the Modern SaaS Dashboard.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function createOrUpdateDashboard(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'UTC';
  const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  // 1. Ensure or reset Dashboard sheet at index 0
  let sheet = ss.getSheetByName('Dashboard');
  if (!sheet) {
    sheet = ss.insertSheet('Dashboard', 0);
  } else {
    sheet.clear();
    sheet.clearConditionalFormatRules();
    sheet.getCharts().forEach(c => sheet.removeChart(c));
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(1);
  }

  // Hide gridlines for a clean SaaS canvas
  try {
    sheet.setHideGridlines(true);
  } catch (e) {
    // Graceful fallback if unsupported
  }

  // 2. Aggregate metrics across active month sheets
  const metrics = collectDashboardMetrics(ss);

  // 3. Configure column widths (14-column layout)
  const colWidths = [24, 130, 75, 75, 80, 80, 24, 130, 90, 65, 65, 65, 85, 24];
  colWidths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));

  // 4. Header Banner (Rows 2-3)
  sheet.setRowHeight(1, 14);
  sheet.setRowHeight(2, 34);
  sheet.setRowHeight(3, 22);

  // Title row B2:M2
  sheet.getRange('B2:M2').merge()
    .setValue('TASKS LEDGER — COMMAND CENTER & DASHBOARD')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontWeight('bold')
    .setFontFamily(FONT_FAMILY)
    .setFontSize(12)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  // Subtitle row B3:M3
  sheet.getRange('B3:M3').merge()
    .setValue(`Real-time analytics & KPIs • Last Refreshed: ${nowStr} • [Generate DSR in Right Sidebar]`)
    .setBackground('#F0F4F8')
    .setFontColor('#334E68')
    .setFontFamily(FONT_FAMILY)
    .setFontSize(9)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(false, true, true, true, false, false, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  // 5. KPI Cards (Rows 5-7)
  sheet.setRowHeight(4, 14);
  sheet.setRowHeight(5, 20);
  sheet.setRowHeight(6, 36);
  sheet.setRowHeight(7, 18);

  const kpis = [
    { rangeTitle: 'B5:C5', rangeVal: 'B6:C6', rangeSub: 'B7:C7', borderRange: 'B5:C7', title: 'TOTAL TASKS', val: metrics.total, sub: `${metrics.total} recorded`, color: '#243B53', bg: '#F8FAFC' },
    { rangeTitle: 'D5:E5', rangeVal: 'D6:E6', rangeSub: 'D7:E7', borderRange: 'D5:E7', title: 'COMPLETED', val: metrics.completed, sub: `${metrics.completionRate}% complete`, color: '#10B981', bg: '#F0FDF4' },
    { rangeTitle: 'F5:G5', rangeVal: 'F6:G6', rangeSub: 'F7:G7', borderRange: 'F5:G7', title: 'IN PROGRESS', val: metrics.inProgress, sub: `${metrics.inProgress} active`, color: '#3B82F6', bg: '#EFF6FF' },
    { rangeTitle: 'H5:I5', rangeVal: 'H6:I6', rangeSub: 'H7:I7', borderRange: 'H5:I7', title: 'PENDING / QUEUED', val: metrics.pending + metrics.notStarted, sub: `${metrics.pending} pending`, color: '#D97706', bg: '#FFFBEB' },
    { rangeTitle: 'J5:K5', rangeVal: 'J6:K6', rangeSub: 'J7:K7', borderRange: 'J5:K7', title: 'ON HOLD / BLOCKED', val: metrics.onHold, sub: `${metrics.onHold} issues/paused`, color: '#DB2777', bg: '#FDF2F8' },
    { rangeTitle: 'L5:M5', rangeVal: 'L6:M6', rangeSub: 'L7:M7', borderRange: 'L5:M7', title: 'COMPLETION RATE', val: `${metrics.completionRate}%`, sub: 'Overall velocity', color: '#6366F1', bg: '#EEF2FF' }
  ];

  kpis.forEach(card => {
    sheet.getRange(card.rangeTitle).merge()
      .setValue(card.title)
      .setBackground(card.bg)
      .setFontColor('#52606D')
      .setFontFamily(FONT_FAMILY)
      .setFontSize(8)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    sheet.getRange(card.rangeVal).merge()
      .setValue(card.val)
      .setBackground(card.bg)
      .setFontColor(card.color)
      .setFontFamily(FONT_FAMILY)
      .setFontSize(16)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    sheet.getRange(card.rangeSub).merge()
      .setValue(card.sub)
      .setBackground(card.bg)
      .setFontColor('#7B8794')
      .setFontFamily(FONT_FAMILY)
      .setFontSize(8)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    sheet.getRange(card.borderRange)
      .setBorder(true, true, true, true, false, false, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);
  });

  // 6. Tables Section Headers (Row 9)
  sheet.setRowHeight(8, 14);
  sheet.setRowHeight(9, 26);
  sheet.setRowHeight(10, 22);

  // Status header B9:F9
  sheet.getRange('B9:F9').merge()
    .setValue('STATUS DISTRIBUTION')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(9)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  // Status column headers (Row 10)
  sheet.getRange('B10').setValue('Status');
  sheet.getRange('C10').setValue('Count');
  sheet.getRange('D10').setValue('Share');
  sheet.getRange('E10:F10').merge().setValue('Visual Progress');
  sheet.getRange('B10:F10')
    .setBackground('#E2E8F0')
    .setFontColor('#334E68')
    .setFontFamily(FONT_FAMILY)
    .setFontSize(8)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  // Project header H9:M9
  sheet.getRange('H9:M9').merge()
    .setValue('PROJECT PERFORMANCE')
    .setBackground(COLORS.navy)
    .setFontColor(COLORS.white)
    .setFontFamily(FONT_FAMILY)
    .setFontSize(9)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  // Project column headers (Row 10)
  sheet.getRange('H10:I10').merge().setValue('Project Name');
  sheet.getRange('J10').setValue('Total');
  sheet.getRange('K10').setValue('Done');
  sheet.getRange('L10').setValue('WIP');
  sheet.getRange('M10').setValue('% Complete');
  sheet.getRange('H10:M10')
    .setBackground('#E2E8F0')
    .setFontColor('#334E68')
    .setFontFamily(FONT_FAMILY)
    .setFontSize(8)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

  // 7. Render Status Table Rows (Row 11-16)
  const statusItems = [
    { label: 'Completed', count: metrics.completed, bg: '#DCFCE7', color: '#166534' },
    { label: 'In Progress', count: metrics.inProgress, bg: '#DBEAFE', color: '#1E40AF' },
    { label: 'Pending', count: metrics.pending, bg: '#FEF3C7', color: '#92400E' },
    { label: 'Not Started', count: metrics.notStarted, bg: '#E5E7EB', color: '#374151' },
    { label: 'On Hold', count: metrics.onHold, bg: '#FCE7F3', color: '#9D174D' },
    { label: 'Cancelled', count: metrics.cancelled, bg: '#FEE2E2', color: '#991B1B' }
  ];

  let curRow = 11;
  statusItems.forEach(item => {
    sheet.setRowHeight(curRow, 22);
    const pct = metrics.total > 0 ? Math.round((item.count / metrics.total) * 100) : 0;
    const bar = makeUnicodeProgressBar(pct);

    sheet.getRange(curRow, 2).setValue(item.label)
      .setBackground(item.bg)
      .setFontColor(item.color)
      .setFontWeight('bold');
    sheet.getRange(curRow, 3).setValue(item.count);
    sheet.getRange(curRow, 4).setValue(`${pct}%`);
    sheet.getRange(curRow, 5, 1, 2).merge().setValue(bar);

    sheet.getRange(curRow, 2, 1, 5)
      .setFontFamily(FONT_FAMILY)
      .setFontSize(8)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

    curRow++;
  });

  // 8. Render Project Performance Table Rows (Row 11+)
  const projectEntries = Object.keys(metrics.projects).map(p => ({
    name: p,
    ...metrics.projects[p]
  })).sort((a, b) => b.total - a.total);

  let projRow = 11;
  if (projectEntries.length === 0) {
    sheet.setRowHeight(projRow, 24);
    sheet.getRange(projRow, 8, 1, 6).merge()
      .setValue('No project tasks recorded yet.')
      .setFontColor('#7B8794')
      .setFontFamily(FONT_FAMILY)
      .setFontSize(8)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);
    projRow++;
  } else {
    projectEntries.forEach(proj => {
      sheet.setRowHeight(projRow, 22);
      const pct = proj.total > 0 ? Math.round((proj.completed / proj.total) * 100) : 0;

      sheet.getRange(projRow, 8, 1, 2).merge().setValue(proj.name)
        .setFontWeight('bold')
        .setHorizontalAlignment('left');
      sheet.getRange(projRow, 10).setValue(proj.total);
      sheet.getRange(projRow, 11).setValue(proj.completed).setFontColor('#10B981').setFontWeight('bold');
      sheet.getRange(projRow, 12).setValue(proj.inProgress).setFontColor('#3B82F6');
      sheet.getRange(projRow, 13).setValue(`${pct}%`).setFontWeight('bold');

      sheet.getRange(projRow, 8, 1, 6)
        .setFontFamily(FONT_FAMILY)
        .setFontSize(8)
        .setVerticalAlignment('middle')
        .setBorder(true, true, true, true, true, true, COLORS.border, SpreadsheetApp.BorderStyle.SOLID);

      sheet.getRange(projRow, 10, 1, 4).setHorizontalAlignment('center');
      projRow++;
    });
  }

  // 9. Trim excess grid to keep canvas sleek, fast, and eliminate all extra rows
  const contentEndRow = Math.max(curRow - 1, projRow - 1, 16);
  const keepRows = contentEndRow + 1; // 1 clean bottom margin row
  sheet.setRowHeight(keepRows, 16);

  const maxRows = sheet.getMaxRows();
  if (maxRows > keepRows) {
    sheet.deleteRows(keepRows + 1, maxRows - keepRows);
  }

  const maxCols = sheet.getMaxColumns();
  if (maxCols > 14) {
    sheet.deleteColumns(15, maxCols - 14);
  }

  ss.setActiveSheet(sheet);
  ss.toast('Modern SaaS Dashboard refreshed.', 'Tasks Ledger', 3);
}

/**
 * Trims extra rows and columns from the Dashboard sheet down to the exact content boundary.
 * Can be run standalone or from the Dashboard toolbar menu.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 */
function trimDashboardRows(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Dashboard');
  if (!sheet) {
    ss.toast('Dashboard sheet not found.', 'Dashboard', 3);
    return;
  }

  const lastContentRow = Math.max(sheet.getLastRow(), 16);
  const keepRows = lastContentRow + 1; // 1 clean bottom margin row

  const maxRows = sheet.getMaxRows();
  if (maxRows > keepRows) {
    sheet.deleteRows(keepRows + 1, maxRows - keepRows);
  }

  const maxCols = sheet.getMaxColumns();
  if (maxCols > 14) {
    sheet.deleteColumns(15, maxCols - 14);
  }

  sheet.setRowHeight(keepRows, 16);
  ss.setActiveSheet(sheet);
  ss.toast(`Cleaned Dashboard: trimmed to ${keepRows} rows and 14 columns.`, 'Dashboard', 3);
  try {
    showDSRSidebar();
  } catch (e) {
    // Continue if running headless
  }
}

/**
 * Scans task rows across active month sheets and computes aggregate metrics.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{total: number, completed: number, inProgress: number, pending: number, notStarted: number, onHold: number, cancelled: number, completionRate: number, projects: Object}}
 */
function collectDashboardMetrics(ss) {
  const monthPattern = /^(0[1-9]|1[0-2])-\d{2}$/;
  const sheets = ss.getSheets().filter(s => monthPattern.test(s.getName()) || s.getName() === 'Tasks Ledger');

  let total = 0;
  let completed = 0;
  let inProgress = 0;
  let pending = 0;
  let notStarted = 0;
  let onHold = 0;
  let cancelled = 0;
  const projects = {};

  sheets.forEach(sheet => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    // Read columns C to F (Task Name, Project Name, Notes, Status)
    const values = sheet.getRange(2, 3, lastRow - 1, 4).getValues();
    values.forEach(([taskName, projectName, notes, status]) => {
      const task = String(taskName || '').trim();
      if (!task) return; // Ignore blank base rows

      total++;
      const st = String(status || '').trim();
      const proj = String(projectName || '').trim() || 'General';

      if (!projects[proj]) {
        projects[proj] = { total: 0, completed: 0, inProgress: 0, pending: 0, onHold: 0 };
      }
      projects[proj].total++;

      if (st === 'Completed') {
        completed++;
        projects[proj].completed++;
      } else if (st === 'In Progress') {
        inProgress++;
        projects[proj].inProgress++;
      } else if (st === 'Pending') {
        pending++;
        projects[proj].pending++;
      } else if (st === 'On Hold') {
        onHold++;
        projects[proj].onHold++;
      } else if (st === 'Cancelled') {
        cancelled++;
      } else {
        notStarted++;
      }
    });
  });

  const completionRate = total > 0 ? Math.round((completed / total) * 100) : 0;

  return {
    total: total,
    completed: completed,
    inProgress: inProgress,
    pending: pending,
    notStarted: notStarted,
    onHold: onHold,
    cancelled: cancelled,
    completionRate: completionRate,
    projects: projects
  };
}

/**
 * Returns a compact visual progress bar string.
 * @param {number} pct 0 to 100
 * @return {string}
 */
function makeUnicodeProgressBar(pct) {
  const blocks = 10;
  const filled = Math.min(Math.max(Math.round((pct / 100) * blocks), 0), blocks);
  return '█'.repeat(filled) + '░'.repeat(blocks - filled);
}
