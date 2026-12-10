/**
 * Module 3, lesson 4. A checkbox as a button.
 *
 * Drawing buttons don't work in the Sheets mobile app, but checkboxes do.
 * We put a "Close" checkbox in every row: tick it, and the order closes by itself.
 */

const CLOSE_COL = 13; // M is the checkbox column

/** Once: add a "Close" column with checkboxes to the "Orders" sheet. */
function addCloseCheckboxes() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  sheet.getRange(1, CLOSE_COL).setValue('Close');
  sheet.getRange(2, CLOSE_COL, lastRow - 1, 1).insertCheckboxes();
  SpreadsheetApp.getActive().toast('Checkboxes added to column M', 'Done', 3);
}

/**
 * onEdit is another special name. The spreadsheet runs it on EVERY manual edit
 * and passes the e object: what was changed, where, and to what.
 *
 * Important: a project can have only one onEdit function. That's why it
 * does nothing itself and only passes the event on to handlers.
 * The status log from module 5 is already wired in: while the handleStatusChange_ function
 * isn't in the project, the typeof check skips it. You won't need to change onEdit later.
 */
function onEdit(e) {
  const closedRows = handleCloseCheckbox_(e);              // module 3: the "Close" checkbox
  if (typeof handleStatusChange_ === 'function') {         // appears in module 5
    handleStatusChange_(e, closedRows);
  }
}

function handleCloseCheckbox_(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const closedRows = []; // which rows we closed: we return them, useful in module 5

  // React only to checkboxes in column M of the "Orders" sheet. Boxes may have been ticked
  // in several rows at once (dragged or pasted), so we look at the whole range
  if (sheet.getName() !== 'Orders') return closedRows;
  if (range.getColumn() > CLOSE_COL || range.getLastColumn() < CLOSE_COL) return closedRows;
  const firstRow = Math.max(range.getRow(), 2); // skip the header
  const count = range.getLastRow() - firstRow + 1;
  if (count < 1) return closedRows;

  const flags = sheet.getRange(firstRow, CLOSE_COL, count, 1).getValues();
  const statuses = sheet.getRange(firstRow, 5, count, 1).getValues();
  flags.forEach(function (flag, i) {
    // Close it if the box is ticked and the order isn't closed yet
    if (flag[0] !== true || statuses[i][0] === 'Done') return;
    const row = firstRow + i;
    sheet.getRange(row, 5).setValue('Done');      // E — Status
    sheet.getRange(row, 11).setValue(new Date());  // K — Delivered
    closedRows.push(row);
  });
  return closedRows;
}
