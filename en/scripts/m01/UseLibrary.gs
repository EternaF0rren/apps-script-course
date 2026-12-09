/**
 * Module 1, lesson 5. Using a library from your own spreadsheet.
 *
 * Before running, add the library: Editor → Libraries → "+" →
 * Script ID → Look up → version → identifier CourseLib → Add.
 * The library code is in the en/scripts/m01/library folder (CourseLib.gs).
 *
 * The function changes nothing in the spreadsheet: it only prints to the log
 * how the library would tidy up the first rows of the "Export" sheet.
 */
function tryCourseLib() {
  console.log('CourseLib library connected, version ' + CourseLib.version());

  const rows = SpreadsheetApp.getActive().getSheetByName('Export')
    .getRange('A2:E6').getValues();

  rows.forEach(function (row) {
    console.log(
      CourseLib.cleanName(row[1]) + ' | ' +
      CourseLib.parseDate(row[3]) + ' | ' +
      CourseLib.parseNumber(row[4]) + ' h'
    );
  });
}
