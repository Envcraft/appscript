/**
 * Adds the Todo Tracker custom menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Todo Tracker')
    .addItem('Add Task (Today)', 'showAddTaskDialog')
    .addSeparator()
    .addItem('Sync Lists & Formatting', 'syncTrackerFormatting')
    .addItem('Build / Reset 2026 Tracker', 'buildMonthlyTodoTracker')
    .addItem('Jump to Today', 'jumpToToday')
    .addToUi();
}
