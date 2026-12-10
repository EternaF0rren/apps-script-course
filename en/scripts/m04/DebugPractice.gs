/**
 * Module 4, lesson 3. Debugging practice.
 *
 * Each function below has one typical error. Run the function,
 * read the error text in the execution log, find the cause, and fix it.
 * The correct versions are in DebugSolutions.gs. Don't peek right away!
 */

/** Task 1. Count orders with the "Problem" status. */
function bug1_countProblems() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders ');
  const values = sheet.getDataRange().getValues();
  const problems = values.filter(function (row) { return row[4] === 'Problem'; });
  console.log('Problem orders: ' + problems.length);
}

/** Task 2. Write a "Type — order count" table to the "Summary" sheet. */
function bug2_writeSummary() {
  const rows = [
    ['Type', 'Orders'],
    ['FP', 95],
    ['ESX', 82],
    ['FF', 23],
  ];
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  sheet.getRange(1, 1, 3, 2).setValues(rows);
}

/**
 * Task 3. Color hours greater than 8 yellow.
 * There's no error, but on a large sheet the function runs very slowly. Why?
 */
function bug3_slowHighlight() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  for (let row = 2; row <= sheet.getLastRow(); row++) {
    const hours = sheet.getRange(row, 9).getValue();
    if (hours > 8) {
      sheet.getRange(row, 9).setBackground('#fff59d');
    }
  }
}

/** Task 4. Print the assignee of the first order. */
function bug4_firstWorker() {
  const values = SpreadsheetApp.getActive().getSheetByName('Orders').getDataRange().getValues();
  // We want column G "Assignee" of the first data row
  console.log('First assignee: ' + values[1][7]);
}
