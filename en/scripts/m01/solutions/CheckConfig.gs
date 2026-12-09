/**
 * Module 1, starred task 2. A guard for Config.gs: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * Needs Config.gs from lesson 1.4: the SHEETS and ORDER_COLS objects.
 * We keep the expected headers next to the column numbers, under the same keys.
 * When a column is added to Config.gs, its header is added here.
 */
const ORDER_HEADERS = {
  ID: 'Order ID',
  CREATED: 'Created',
  DEADLINE: 'Deadline',
  TYPE: 'Type',
  STATUS: 'Status',
  EMPLOYEE_ID: 'Assignee ID',
  EMPLOYEE: 'Assignee',
  SUPERVISOR: 'Supervisor',
  HOURS: 'Hours',
  QC: 'QC Score',
  DONE: 'Delivered',
  COMMENT: 'Comment',
};

/**
 * Checks that the spreadsheet is still the way the code expects it:
 * every sheet from SHEETS is there, and the "Orders" columns are where ORDER_COLS says.
 * Doesn't stop at the first error: collects them all and prints a list.
 */
function checkConfig() {
  const ss = SpreadsheetApp.getActive();
  const problems = [];

  // 1. Sheets. getSheet_ from the lesson would stop the script at the first error,
  //    so here we use getSheetByName and check for null
  Object.keys(SHEETS).forEach(function (key) {
    if (!ss.getSheetByName(SHEETS[key])) {
      problems.push('Sheet "' + SHEETS[key] + '" (SHEETS.' + key + ') not found');
    }
  });

  // 2. Columns of the "Orders" sheet
  const orders = ss.getSheetByName(SHEETS.ORDERS);
  if (orders) {
    const lastColumn = orders.getLastColumn();
    const headers = lastColumn > 0
      ? orders.getRange(1, 1, 1, lastColumn).getValues()[0]
      : [];

    Object.keys(ORDER_COLS).forEach(function (key) {
      const column = ORDER_COLS[key];
      const expected = ORDER_HEADERS[key];
      if (expected === undefined) {
        problems.push('ORDER_COLS.' + key + ': no expected header in ORDER_HEADERS');
        return;
      }
      const actual = column <= headers.length ? String(headers[column - 1]).trim() : '';
      if (actual !== expected) {
        problems.push('Orders, column ' + column + ' (ORDER_COLS.' + key + '): expected "' +
          expected + '", found "' + (actual || 'empty') + '"');
      }
    });
  }

  if (problems.length === 0) {
    console.log('Config OK');
  } else {
    console.log('Config problems: ' + problems.length + '\n- ' + problems.join('\n- '));
  }
  return problems; // useful in module 3 to show the result in a pop-up
}
