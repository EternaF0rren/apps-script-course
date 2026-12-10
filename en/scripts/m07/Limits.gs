/**
 * Module 7, lesson 3. Custom function limitations, with live examples.
 * Try each function in a cell and see what happens.
 */

/**
 * ✗ This doesn't work: a custom function can't change other cells.
 * The cell shows the error "You do not have permission to call…".
 * If something needs to be written, that's a job for a menu item or a button (module 3).
 *
 * @customfunction
 */
function BROKEN_WRITE() {
  SpreadsheetApp.getActive().getSheetByName('Summary').getRange('Z1').setValue('hello');
  return 'written';
}

/**
 * ✗ Works, but doesn't update: the function reads the "Employees" sheet itself.
 * If you change the supervisor on the "Employees" sheet, the formula cell
 * keeps the old value: Sheets doesn't know the formula depends on that sheet.
 *
 * Example: =SUPERVISOR_OF_STALE(F2)
 * @param {string} employeeId An assignee ID, for example D-004.
 * @customfunction
 */
function SUPERVISOR_OF_STALE(employeeId) {
  const rows = SpreadsheetApp.getActive().getSheetByName('Employees').getDataRange().getValues();
  const found = rows.filter(function (row) { return row[0] === employeeId; })[0];
  return found ? found[5] : 'no such ID';
}

/**
 * ✓ Right: the directory is passed as an argument.
 * Now any edit on the "Employees" sheet recalculates the formula.
 *
 * Example: =SUPERVISOR_OF(F2, Employees!A2:F)
 * @param {string} employeeId An assignee ID or a range of IDs, for example F2:F201.
 * @param {Array} employees A range of the "Employees" sheet: ID in the first column, supervisor in the sixth.
 * @return The supervisor's name.
 * @customfunction
 */
function SUPERVISOR_OF(employeeId, employees) {
  // We build the directory once, even if there are 200 IDs coming in
  const supervisorById = {};
  employees.forEach(function (row) { supervisorById[row[0]] = row[5]; });

  if (Array.isArray(employeeId)) {
    return employeeId.map(function (row) { return [supervisorById[row[0]] || '']; });
  }
  return supervisorById[employeeId] || 'no such ID';
}

/**
 * A workaround for formulas that depend on the current time (like ORDER_STATUS).
 * The formula itself recalculates only when its arguments change, and NOW() and RAND()
 * can't be passed as arguments. So once an hour the script writes the time to a cell,
 * and the formula gets this cell as its fifth argument.
 *
 * 1. Run stampNow once: a NOW row appears on the "Settings" sheet.
 * 2. Set a "Time-driven → Hour timer" trigger on stampNow (module 5).
 * 3. Write the formula like this: =ORDER_STATUS(C2, K2, E2, 4, Settings!B6)
 *    (in the sandbox, NOW is the sixth row; in your own spreadsheet, check the row number).
 *    The function doesn't use the extra argument: it's only a "recalculate me" signal.
 */
function stampNow() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Settings');
  const rows = sheet.getDataRange().getValues();
  let rowNumber = rows.findIndex(function (row) { return row[0] === 'NOW'; }) + 1;
  if (rowNumber === 0) {
    rowNumber = rows.length + 1;
    sheet.getRange(rowNumber, 1, 1, 3).setValues([['NOW', '', 'Last update time (module 7)']]);
  }
  sheet.getRange(rowNumber, 2).setValue(new Date()).setNumberFormat('dd.mm.yyyy hh:mm');
}
