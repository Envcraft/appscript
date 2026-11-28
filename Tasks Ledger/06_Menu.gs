/**
 * Adds modular top-level menus when the spreadsheet opens:
 * 1. Daily Tasks
 * 2. DSR (Daily Status Report)
 * 3. Dashboard
 * 4. Setup & Maintenance
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  createDailyTasksMenu(ui);
  createDSRMenu(ui);
  createDashboardMenu(ui);
  createSetupMenu(ui);

  // Automatically roll over any uncompleted tasks from yesterday to today (silent if none found)
  try {
    rolloverYesterdayTasks(true);
  } catch (err) {
    console.error('Auto rollover failed on open:', err);
  }

  // Auto-launch right sidebar matching current active sheet
  try {
    showSidebar();
  } catch (err) {
    // Graceful fallback if restricted on certain view modes
  }
}

/**
 * Creates the Daily Tasks top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createDailyTasksMenu(ui) {
  ui.createMenu('Daily Tasks')
    .addItem('Open Add Task Sidebar', 'showAddTaskSidebar')
    .addItem('Add Task (Modal Dialog)', 'showAddTaskDialog')
    .addSeparator()
    .addItem('Roll Over Yesterday\'s Tasks', 'rolloverYesterdayTasks')
    .addItem('Jump to Today', 'jumpToToday')
    .addToUi();
}

/**
 * Creates the DSR (Daily Status Report) top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createDSRMenu(ui) {
  ui.createMenu('DSR')
    .addItem('Open DSR Sidebar', 'showDSRSidebar')
    .addItem('Generate DSR (Modal Dialog)', 'showDSRDialog')
    .addToUi();
}

/**
 * Creates the Dashboard top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createDashboardMenu(ui) {
  ui.createMenu('Dashboard')
    .addItem('Open / Refresh Dashboard', 'showDashboard')
    .addItem('Open DSR Sidebar', 'showDSRSidebar')
    .addSeparator()
    .addItem('Remove Extra Rows from Dashboard', 'trimDashboardRows')
    .addToUi();
}

/**
 * Creates the Setup & Maintenance top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createSetupMenu(ui) {
  ui.createMenu('Setup & Maintenance')
    .addItem('Sync Lists, Projects & Formatting', 'syncTrackerFormatting')
    .addItem('Build / Reset Current Month', 'buildMonthlyTodoTracker')
    .addSeparator()
    .addItem('Create Current Month Sheet', 'createCurrentMonthSheet')
    .addItem('Create Next Month Sheet', 'createNextMonthSheet')
    .addToUi();
}
