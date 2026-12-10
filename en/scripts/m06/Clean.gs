/**
 * Module 6, lesson 2. Cleaning data.
 *
 * In module 2 we removed completely identical rows. In real life it's usually different:
 * the same order was exported twice, but with a different status. We need to keep
 * one row per ID, the most recent one (the one lower in the export).
 * The toNameCase, parseDate, parseNumber functions are from module 2.
 */
function dedupeExportById() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Export');
  const values = sheet.getDataRange().getValues();
  const header = values[0];

  // A dictionary object: the key is the order ID, the value is the last row seen
  const latest = {};
  values.slice(1).forEach(function (row) {
    const id = String(row[0]).trim().toUpperCase();
    if (!id) return; // skip empty rows
    latest[id] = [id, toNameCase(row[1]), toNameCase(row[2]), parseDate(row[3]), parseNumber(row[4])];
  });

  const rows = Object.keys(latest).sort().map(function (id) { return latest[id]; });

  sheet.getRange(2, 1, sheet.getMaxRows() - 1, header.length).clearContent();
  sheet.getRange(2, 1, rows.length, header.length).setValues(rows);
  SpreadsheetApp.getActive().toast('Rows before: ' + (values.length - 1) + ', orders left: ' + rows.length, 'Done', 5);
}
