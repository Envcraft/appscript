/**
 * Adds modular top-level menus when the spreadsheet opens:
 * 1. Daily Tasks
 * 2. DSR (Daily Status Report)
 * 3. Dashboard
 * 4. Setup & Maintenance
 *
 * Prioritizes opening the persistent Command Center sidebar immediately upon open.
 */
function onOpen(e) {
  // If opening in AuthMode.NONE (unauthenticated or restricted view), skip UI calls
  if (e && e.authMode === ScriptApp.AuthMode.NONE) {
    console.warn('onOpen running in AuthMode.NONE; skipping UI interactions.');
    return;
  }

  let ui;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (err) {
    console.error('Failed to get UI context:', err);
    return;
  }

  createDailyTasksMenu(ui);
  createDSRMenu(ui);
  createDashboardMenu(ui);
  createSetupMenu(ui);

  // 1. Immediately launch the Command Center sidebar so it is always visible on sheet open
  try {
    showSidebar();
  } catch (err) {
    console.error('Auto sidebar launch failed on open:', err);
  }

  // 2. Automatically roll over uncompleted tasks from yesterday to today (silent if none found)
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
    .addItem('⚡ Command Center Sidebar', 'showAddTaskSidebar')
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
    .addItem('⚡ Command Center Sidebar', 'showDSRSidebar')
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
    .addItem('⚡ Command Center Sidebar', 'showDSRSidebar')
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
    .addItem('⚡ Command Center Sidebar', 'showSidebar')
    .addSeparator()
    .addItem('Sync Lists, Projects & Formatting', 'syncTrackerFormatting')
    .addItem('Create / Sync Named Lists', 'createNamedLists')
    .addItem('Build / Reset Current Month', 'buildMonthlyTodoTracker')
    .addSeparator()
    .addItem('Create Current Month Sheet', 'createCurrentMonthSheet')
    .addItem('Create Next Month Sheet', 'createNextMonthSheet')
    .addSeparator()
    .addItem('Install Always-Visible Sidebar Trigger', 'installSidebarTrigger')
    .addToUi();
}

/**
 * Installs or verifies an installable onOpen trigger for the active spreadsheet.
 * Guarantees that the Command Center sidebar opens reliably even under restricted simple-trigger execution.
 */
function installSidebarTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const functionName = 'onSpreadsheetOpen';

  try {
    const triggers = ScriptApp.getUserTriggers(ss);
    const exists = triggers.some(t => t.getHandlerFunction() === functionName);
    if (!exists) {
      ScriptApp.newTrigger(functionName)
        .forSpreadsheet(ss)
        .onOpen()
        .create();
      ss.toast('Persistent sidebar auto-open trigger installed successfully.', 'Setup', 4);
    } else {
      ss.toast('Persistent sidebar trigger is already active.', 'Setup', 3);
    }
    // Ensure sidebar is open right now
    showSidebar();
  } catch (err) {
    console.error('Failed to install sidebar trigger:', err);
    ss.toast('Could not install trigger: ' + err.message, 'Trigger Setup', 4);
  }
}

/**
 * Handler for installable onOpen trigger.
 * Executes with full authorization of the installing user.
 * @param {Object} e Trigger event
 */
function onSpreadsheetOpen(e) {
  try {
    showSidebar();
  } catch (err) {
    console.error('Installable trigger showSidebar failed:', err);
  }
}
