/**
 * Module 5, lesson 2. Timestamp and author of an edit.
 *
 * When someone changes an order's status (by hand or with the "Close" checkbox), the script records next to it
 * when it happened and who did it: columns N "Status Changed" and O "Changed By".
 *
 * This is another handler for the onEdit dispatcher from module 3. The dispatcher in the file
 * "Checkbox" already calls handleStatusChange_ as soon as it appears in the project,
 * so you don't need to change it.
 */

const STATUS_COL = 5;        // E — Status
const STATUS_TIME_COL = 14;  // N — Status Changed
const STATUS_WHO_COL = 15;   // O — Changed By

function handleStatusChange_(e, closedRows) {
  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== 'Orders') return;

  // Collect the rows where the status changed. The "Close" checkbox changes the status by script,
  // and onEdit doesn't see such edits, so we take the rows the checkbox handler returned.
  const rows = (closedRows || []).slice();
  // Plus manual edits in column E: one cell or several at once (dragged, pasted)
  if (range.getColumn() <= STATUS_COL && range.getLastColumn() >= STATUS_COL) {
    for (let row = Math.max(range.getRow(), 2); row <= range.getLastRow(); row++) {
      rows.push(row);
    }
  }
  if (rows.length === 0) return;

  // The email is visible if the edit was made by someone in the same Google Workspace.
  // Google doesn't show it for external users, so then we write "—".
  const who = Session.getActiveUser().getEmail() || '—';
  const now = new Date();
  rows.forEach(function (row) {
    sheet.getRange(row, STATUS_TIME_COL, 1, 2).setValues([[now, who]]);
    // Auto-date: if the status is "Done" and the delivery date is empty, fill it in
    if (sheet.getRange(row, STATUS_COL).getValue() === 'Done' && sheet.getRange(row, 11).isBlank()) {
      sheet.getRange(row, 11).setValue(now);
    }
  });
}

/** Once: label the new columns N and O. */
function addStatusLogHeaders() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  sheet.getRange(1, STATUS_TIME_COL, 1, 2).setValues([['Status Changed', 'Changed By']]);
  sheet.getRange(2, STATUS_TIME_COL, sheet.getMaxRows() - 1, 1).setNumberFormat('dd.MM.yyyy HH:mm');
}
