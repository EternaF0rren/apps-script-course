/**
 * Module 3, lesson 1. A custom menu.
 *
 * onOpen is a special name. The spreadsheet runs this function by itself every time
 * someone opens it. We use this to add the "Course" menu.
 *
 * This is the final version of the menu with all the module's items. In lesson 3.1 the menu is shorter:
 * the items Open orders per assignee, Add order form and Add Close checkboxes
 * are added in lessons 3.4–3.5.
 *
 * Menu items call functions from other project files:
 * formatOrdersSheet and tidyExport (module 2), refreshSandboxDates (module 1).
 * If some function isn't in the project, its item will show an error when clicked.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛠 Course')
    .addItem('Format the Orders sheet', 'formatOrdersSheet')
    .addItem('Tidy up the export', 'tidyExport')
    .addSeparator()
    .addItem('Open orders per assignee', 'askOpenOrdersByWorker')
    .addItem('Add order form', 'showAddOrderSidebar')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Sandbox')
      .addItem('Refresh dates', 'refreshSandboxDates')
      .addItem('Add Close checkboxes', 'addCloseCheckboxes'))
    .addItem('What this menu does', 'showMenuHelp')
    .addToUi();
}

function showMenuHelp() {
  SpreadsheetApp.getUi().alert(
    'Course menu',
    'Format the Orders sheet — header, number formats, overdue highlighting.\n' +
    'Tidy up the export — spaces, case, duplicates, dates.\n' +
    'Open orders — asks for an assignee ID and counts.\n' +
    'Form — add an order without typing into the sheet.\n' +
    'Sandbox → Refresh dates — move sandbox dates to today.\n' +
    'Sandbox → Add Close checkboxes — a Close checkbox in every row.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}
