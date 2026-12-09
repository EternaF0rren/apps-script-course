/**
 * Sandbox utility script.
 *
 * The sandbox data is "frozen" at the export date. To make deadlines and overdue
 * orders look live, we shift all dates so that the latest order
 * was created an hour ago. Run it once after copying the spreadsheet.
 */
function refreshSandboxDates() {
  const ss = SpreadsheetApp.getActive();

  // Cells show time in the SPREADSHEET time zone (File → Settings),
  // which is a separate setting from the script project time zone.
  // A spreadsheet created from xlsx defaults to GMT, so the time in cells
  // would be off by a few hours. That's why we compare the two zones first.
  const sheetZone = ss.getSpreadsheetTimeZone();
  const scriptZone = Session.getScriptTimeZone();
  if (sheetZone !== scriptZone) {
    throw new Error('Time zones differ: spreadsheet — ' + sheetZone + ', script project — ' + scriptZone +
      '. Set the same time zone in File → Settings and in Project Settings, then run again.');
  }
  const orders = ss.getSheetByName('Orders');
  const hours = ss.getSheetByName('Hours');

  const data = orders.getRange(2, 1, orders.getLastRow() - 1, orders.getLastColumn()).getValues();

  // The latest order creation date (column B, index 1 in the array)
  let latest = 0;
  data.forEach(function (row) {
    if (row[1] instanceof Date && row[1].getTime() > latest) latest = row[1].getTime();
  });
  if (!latest) throw new Error('No dates in the Created column');

  const shiftMs = (Date.now() - 60 * 60 * 1000) - latest;
  const shift = function (value) {
    return value instanceof Date ? new Date(value.getTime() + shiftMs) : value;
  };

  // Columns B (Created), C (Deadline), K (Delivered) → indexes 1, 2, 10
  const shifted = data.map(function (row) {
    return [shift(row[1]), shift(row[2])];
  });
  const shiftedDone = data.map(function (row) {
    return [shift(row[10])];
  });
  orders.getRange(2, 2, shifted.length, 2).setValues(shifted);
  orders.getRange(2, 11, shiftedDone.length, 1).setValues(shiftedDone);

  // "Hours" sheet: shift weeks by a whole number of weeks so that Mondays stay Mondays
  const weekMs = 7 * 24 * 60 * 60 * 1000;
  const weekShift = Math.round(shiftMs / weekMs) * weekMs;
  const weeks = hours.getRange(2, 1, hours.getLastRow() - 1, 1).getValues().map(function (row) {
    return [row[0] instanceof Date ? new Date(row[0].getTime() + weekShift) : row[0]];
  });
  hours.getRange(2, 1, weeks.length, 1).setValues(weeks);

  ss.toast('Dates shifted by ' + Math.round(shiftMs / 86400000) + ' days', 'Sandbox', 5);
}
