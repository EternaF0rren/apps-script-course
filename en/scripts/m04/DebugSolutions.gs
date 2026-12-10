/**
 * Module 4, lesson 3. Answers to the debugging practice.
 */

/**
 * Task 1. Error: TypeError: Cannot read properties of null (reading 'getDataRange').
 * Cause: an extra space in the sheet name, 'Orders ' instead of 'Orders'.
 * getSheetByName didn't find the sheet and returned null.
 */
function fix1_countProblems() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const values = sheet.getDataRange().getValues();
  const problems = values.filter(function (row) { return row[4] === 'Problem'; });
  console.log('Problem orders: ' + problems.length);
}

/**
 * Task 2. Error: The number of rows in the data does not match
 * the number of rows in the range. The data has 4 but the range has 3.
 * Cause: the array has 4 rows (including the header), but the range has 3.
 * Fix: take the size from the array itself instead of typing numbers by hand.
 */
function fix2_writeSummary() {
  const rows = [
    ['Type', 'Orders'],
    ['FP', 95],
    ['ESX', 82],
    ['FF', 23],
  ];
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

/**
 * Task 3. There's no error, but each getValue and setBackground is a separate
 * request to the spreadsheet. 200 rows = up to 400 requests.
 * Fix: read the column with one getValues, work out the colors in the array
 * and write them with one setBackgrounds.
 */
function fix3_fastHighlight() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const range = sheet.getRange(2, 9, sheet.getLastRow() - 1, 1);
  const colors = range.getValues().map(function (row) {
    return [row[0] > 8 ? '#fff59d' : null]; // null means no fill
  });
  range.setBackgrounds(colors);
}

/**
 * Task 4. There's no error, but it prints the supervisor instead of the assignee.
 * Cause: array columns count from 0. G is the seventh letter, so the index is 6.
 */
function fix4_firstWorker() {
  const values = SpreadsheetApp.getActive().getSheetByName('Orders').getDataRange().getValues();
  console.log('First assignee: ' + values[1][6]);
}
