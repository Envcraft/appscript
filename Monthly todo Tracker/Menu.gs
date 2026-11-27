/**
 * Adds the Todo Tracker custom menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Todo Tracker')
    .addItem('Add Task (Today)', 'showAddTaskDialog')
    .addSeparator()
    .addItem('Create Current Month Sheet', 'createCurrentMonthSheet')
    .addItem('Create Next Month Sheet', 'createNextMonthSheet')
    .addItem('Sync Lists & Formatting', 'syncTrackerFormatting')
    .addItem('Build / Reset Current Month', 'buildMonthlyTodoTracker')
    .addItem('Jump to Today', 'jumpToToday')
    .addToUi();
}
