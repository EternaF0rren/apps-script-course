/**
 * Module 3, lessons 2–3. A button and a keyboard shortcut.
 *
 * The function closes the order in the row where the cursor is now:
 * status → "Done", and "Delivered" gets the current date and time.
 *
 * To assign it to a button: Insert → Drawing (or an image over cells),
 * then the three dots on the drawing → "Assign script" → markActiveOrderDone.
 *
 * To assign it to keys: Extensions → Macros → Import macro →
 * markActiveOrderDone, then Extensions → Macros → Manage macros →
 * set a Ctrl+Alt+Shift+digit shortcut.
 */
function markActiveOrderDone() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== 'Orders') {
    SpreadsheetApp.getActive().toast('Open the Orders sheet and select an order row', 'Wrong sheet', 5);
    return;
  }

  const row = sheet.getActiveRange().getRow();
  if (row < 2) {
    SpreadsheetApp.getActive().toast('Select an order row, not the header', 'Nothing to close', 5);
    return;
  }

  const STATUS_COL = 5; // E — Status
  const DONE_COL = 11;  // K — Delivered
  const id = sheet.getRange(row, 1).getValue();

  sheet.getRange(row, STATUS_COL).setValue('Done');
  sheet.getRange(row, DONE_COL).setValue(new Date());
  SpreadsheetApp.getActive().toast('Order ' + id + ' closed', 'Done', 3);
}
