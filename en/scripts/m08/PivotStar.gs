/**
 * Module 8, an idea for lesson 2. A pivot table with a script.
 * Works with the "Orders" sheet: orders from the archive aren't included.
 *
 * Creates a "Pivot" sheet: rows are order types, columns are statuses,
 * the cells hold the number of orders and the total hours. It's a regular pivot table:
 * after it's created, you can adjust it with the mouse in the pivot table editor.
 */
function createOrdersPivot() {
  const ss = SpreadsheetApp.getActive();
  const orders = ss.getSheetByName('Orders');
  const source = orders.getRange(1, 1, orders.getLastRow(), 12); // A1:L with the header

  const old = ss.getSheetByName('Pivot');
  if (old) ss.deleteSheet(old); // the pivot is recreated on every run
  const sheet = ss.insertSheet('Pivot');

  const pivot = sheet.getRange('A1').createPivotTable(source);
  // Column numbers are within the source range, from 1: D is 4th, E is 5th, A is 1st, I is 9th
  pivot.addRowGroup(4);    // rows: type
  pivot.addColumnGroup(5); // columns: status
  pivot.addPivotValue(1, SpreadsheetApp.PivotTableSummarizeFunction.COUNTA).setDisplayName('Orders');
  pivot.addPivotValue(9, SpreadsheetApp.PivotTableSummarizeFunction.SUM).setDisplayName('Hours');
}
