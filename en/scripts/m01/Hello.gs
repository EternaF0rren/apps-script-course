/**
 * Module 1, lesson 3. First run.
 *
 * Select the helloSheet function in the list above the code and click Run.
 * The result appears in the execution log at the bottom of the screen.
 * On the first run, Google will ask for permission to access the spreadsheet.
 */
function helloSheet() {
  const ss = SpreadsheetApp.getActive();
  console.log('Spreadsheet: ' + ss.getName());

  ss.getSheets().forEach(function (sheet) {
    // getLastRow() is the number of the last row with data
    console.log('Sheet "' + sheet.getName() + '": rows with data — ' + sheet.getLastRow());
  });
}

/**
 * Same thing, but the answer shows up right in the spreadsheet, in a pop-up.
 * The message appears in the spreadsheet tab: keep it open,
 * even if you run the function from the editor.
 */
function helloToast() {
  const orders = SpreadsheetApp.getActive().getSheetByName('Orders');
  const count = orders.getLastRow() - 1; // minus the header row
  SpreadsheetApp.getActive().toast('The spreadsheet has ' + count + ' orders', 'Hello from the script', 5);
}
