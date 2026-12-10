/**
 * Module 6, lesson 1. A range as an array.
 *
 * Two functions do the same thing: count orders longer than 6 hours.
 * Run both and compare the time in the execution log.
 */

/** Slow: one call to the spreadsheet per row. */
function countLongOrdersSlow() {
  const start = Date.now();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  let count = 0;
  for (let row = 2; row <= sheet.getLastRow(); row++) {
    if (sheet.getRange(row, 9).getValue() > 6) count++;
  }
  console.log('Slow: ' + count + ' orders, ' + (Date.now() - start) + ' ms');
}

/** Fast: one call to the spreadsheet, then work with the array in memory. */
function countLongOrdersFast() {
  const start = Date.now();
  const values = SpreadsheetApp.getActive().getSheetByName('Orders').getDataRange().getValues();
  const count = values.slice(1).filter(function (row) { return row[8] > 6; }).length;
  console.log('Fast: ' + count + ' orders, ' + (Date.now() - start) + ' ms');
}

/**
 * The pattern for any data processing: read → process → write.
 * Here: we write "2 h 15 min" into column P "Hours as Text" for each order.
 */
function writeHoursAsText() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const n = sheet.getLastRow() - 1;

  // 1. Read: one call
  const hours = sheet.getRange(2, 9, n, 1).getValues();

  // 2. Process: in memory, without calls to the spreadsheet
  const texts = hours.map(function (row) {
    if (typeof row[0] !== 'number') return ['']; // new orders don't have hours yet
    const h = Math.floor(row[0]);
    const m = Math.round((row[0] - h) * 60);
    return [h + ' h ' + m + ' min'];
  });

  // 3. Write: one call
  sheet.getRange(1, 16).setValue('Hours as Text');
  sheet.getRange(2, 16, n, 1).setValues(texts);
}
