/**
 * Adds three modular top-level menus when the spreadsheet opens:
 * 1. Daily Tasks
 * 2. Setup & Maintenance
 * 3. Monthly Sheets
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  createDailyTasksMenu(ui);
  createSetupMenu(ui);
  createMonthlySheetsMenu(ui);

  // Automatically roll over any uncompleted tasks from yesterday to today (silent if none found)
  try {
    rolloverYesterdayTasks(true);
  } catch (err) {
    console.error('Auto rollover failed on open:', err);
  }
}

/**
 * Creates the Daily Tasks top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createDailyTasksMenu(ui) {
  ui.createMenu('Daily Tasks')
    .addItem('Add Task (Today)', 'showAddTaskDialog')
    .addItem('Roll Over Yesterday\'s Tasks', 'rolloverYesterdayTasks')
    .addSeparator()
    .addItem('Jump to Today', 'jumpToToday')
    .addToUi();
}

/**
 * Creates the Setup & Maintenance top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createSetupMenu(ui) {
  ui.createMenu('Setup & Maintenance')
    .addItem('Build / Reset Current Month', 'buildMonthlyTodoTracker')
    .addItem('Sync Lists & Formatting', 'syncTrackerFormatting')
    .addToUi();
}

/**
 * Creates the Monthly Sheets top-level toolbar menu.
 * @param {GoogleAppsScript.Base.Ui} ui
 */
function createMonthlySheetsMenu(ui) {
  ui.createMenu('Monthly Sheets')
    .addItem('Create Current Month Sheet', 'createCurrentMonthSheet')
    .addItem('Create Next Month Sheet', 'createNextMonthSheet')
    .addToUi();
}
