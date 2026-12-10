/**
 * Module 3, starred task. Find an order by ID: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * findOrderById asks for an order number, jumps to its row
 * and shows a short card. Searches the "Orders" sheet, then "Archive".
 * Run it from the "Course" menu or with a keyboard shortcut (lesson 3.3):
 * dialogs work only when run from the spreadsheet.
 */
const FIND_SHEETS = ['Orders', 'Archive']; // where to search and in what order

function findOrderById() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt('Find order', 'Order ID, for example ORD-10145 or just 10145', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return; // "Cancel" was clicked or the window was closed

  // "ord-10145", " 10145 ", "ORD 10145" → "ORD-10145"
  const digits = answer.getResponseText().replace(/\D/g, '');
  if (!digits) {
    ui.alert('Enter an order number, for example ORD-10145.');
    return;
  }
  const id = 'ORD-' + digits;

  const ss = SpreadsheetApp.getActive();
  for (let s = 0; s < FIND_SHEETS.length; s++) {
    const sheet = ss.getSheetByName(FIND_SHEETS[s]);
    if (!sheet) continue; // no such sheet: keep searching instead of failing

    const values = sheet.getDataRange().getValues();
    const index = values.findIndex(function (row) {
      return String(row[0]).trim().toUpperCase() === id;
    });
    if (index < 1) continue; // -1 means not found; 0 is the header

    // Jump to the row: open the sheet and select the whole order row
    sheet.activate();
    sheet.getRange(index + 1, 1, 1, sheet.getLastColumn()).activate();

    ui.alert(id, orderCard_(values[index], sheet.getName(), ss.getSpreadsheetTimeZone()), ui.ButtonSet.OK);
    return;
  }

  ui.alert(id + ' not found on sheets: ' + FIND_SHEETS.join(', ') + '.');
}

/** The card text: status, assignee, deadline, and an overdue mark. */
function orderCard_(row, sheetName, tz) {
  const status = row[4];
  const deadline = row[2];
  const lines = [
    'Status: ' + status,
    'Assignee: ' + row[6] + ' (' + row[5] + ')',
    'Deadline: ' + (deadline instanceof Date ? Utilities.formatDate(deadline, tz, 'dd.MM.yyyy HH:mm') : deadline),
  ];
  if (deadline instanceof Date && deadline < new Date() && status !== 'Done') {
    lines.push('⚠ Overdue');
  }
  if (sheetName !== 'Orders') {
    lines.push('Found on the ' + sheetName + ' sheet');
  }
  return lines.join('\n');
}
