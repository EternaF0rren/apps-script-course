/**
 * Module 3, lesson 5. Dialogs and a sidebar.
 *
 * Dialogs work only when the function is run from the spreadsheet (menu, button).
 * When run from the editor, you get the error "Cannot call SpreadsheetApp.getUi()
 * from this context". That's normal.
 */

/** Ask for an assignee ID and count their open orders. */
function askOpenOrdersByWorker() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt('Open orders', 'Enter an assignee ID, for example D-004', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return; // "Cancel" was clicked

  const workerId = answer.getResponseText().trim().toUpperCase();
  const values = SpreadsheetApp.getActive().getSheetByName('Orders').getDataRange().getValues();

  // Column F (index 5) is the assignee ID, E (index 4) is the status
  const open = values.slice(1).filter(function (row) {
    return row[5] === workerId && row[4] !== 'Done';
  });

  if (open.length === 0) {
    ui.alert(workerId + ' has no open orders (or there is no such ID).');
    return;
  }
  const ids = open.map(function (row) { return row[0] + ' — ' + row[4]; }).join('\n');
  ui.alert('Open orders for ' + workerId + ': ' + open.length, ids, ui.ButtonSet.OK);
}

/** Confirmation before a dangerous action: clearing the archive. */
function clearArchiveWithConfirm() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Archive');
  const rows = sheet.getLastRow() - 1;

  if (rows < 1) {
    ui.alert('The archive is already empty.');
    return;
  }
  const ok = ui.alert('Clear the archive?', 'Rows to delete: ' + rows + '. You can only undo this through version history.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  sheet.getRange(2, 1, rows, sheet.getLastColumn()).clearContent();
  SpreadsheetApp.getActive().toast('Archive cleared', 'Done', 3);
}

/* ---------- Extra: a sidebar with a form ---------- */

/** The "Add order form" menu item: open the sidebar. The markup is in AddOrder.html. */
function showAddOrderSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('AddOrder').setTitle('Add order');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * The form in the sidebar calls it through google.script.run.
 * Takes the form fields, appends an order to the end of "Orders", and returns its number.
 */
function addOrderFromForm(form) {
  const ss = SpreadsheetApp.getActive();
  const orders = ss.getSheetByName('Orders');

  // The name and supervisor come from the directory instead of being typed by hand
  const workerId = form.workerId.trim().toUpperCase();
  const employee = ss.getSheetByName('Employees').getDataRange().getValues()
    .filter(function (row) { return row[0] === workerId; })[0];
  if (!employee) throw new Error('No assignee with ID ' + workerId); // the sidebar shows this text

  // The new number is 1 more than the largest one on "Orders" and in "Archive"
  let maxNumber = 10000;
  ['Orders', 'Archive'].forEach(function (name) {
    ss.getSheetByName(name).getRange('A2:A').getValues().forEach(function (row) {
      const n = Number(String(row[0]).replace(/\D/g, ''));
      if (n > maxNumber) maxNumber = n;
    });
  });
  const id = 'ORD-' + (maxNumber + 1);

  const DEADLINE_HOURS = { FP: 24, ESX: 48, FF: 72 }; // deadline by order type
  const created = new Date();
  const deadline = new Date(created.getTime() + DEADLINE_HOURS[form.type] * 60 * 60 * 1000);

  orders.appendRow([id, created, deadline, form.type, 'New', workerId,
    employee[1], employee[5], '', '', '', form.comment]);

  // If the sheet already has a "Close" checkbox column (lesson 3.4), the new row needs a checkbox too
  if (orders.getRange(1, CLOSE_COL).getValue() === 'Close') {
    orders.getRange(orders.getLastRow(), CLOSE_COL).insertCheckboxes();
  }
  return id; // the sidebar receives this value
}
