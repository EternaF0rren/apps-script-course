/**
 * Module 2, lesson 3. Formatting with a script.
 *
 * One function gives the "Orders" sheet a consistent look:
 * header, frozen row, alternating rows, date and number formats,
 * highlighting of overdue and problem orders.
 * You can run it as many times as you like: the result will be the same.
 */

const STYLE = {
  FONT: 'Arial',
  HEADER_BG: '#1f2a44',
  HEADER_FONT: '#ffffff',
  OVERDUE_BG: '#fde2e1',   // overdue: light red
  PROBLEM_FONT: '#c62828', // "Problem" status: red text
  DONE_FONT: '#9e9e9e',    // done orders in grey so they don't distract
};

function formatOrdersSheet() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const body = sheet.getRange(2, 1, lastRow - 1, lastCol);
  // Highlighting goes to the end of the sheet: rows that the form adds later
  // or the archive deletes won't fall out of the rules
  const allRows = sheet.getRange(2, 1, sheet.getMaxRows() - 1, sheet.getMaxColumns());

  // 1. Font for the whole sheet
  sheet.getDataRange().setFontFamily(STYLE.FONT).setFontSize(10);

  // 2. Header
  sheet.getRange(1, 1, 1, lastCol)
    .setBackground(STYLE.HEADER_BG)
    .setFontColor(STYLE.HEADER_FONT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);

  // 3. Alternating rows. Remove the old banding first:
  //    it can't be applied to the same range twice, that would be an error.
  sheet.getBandings().forEach(function (b) { b.remove(); });
  body.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);

  // 4. Formats: dates (B, C, K), hours (I) with one decimal place
  ['B', 'C', 'K'].forEach(function (col) {
    sheet.getRange(col + '2:' + col + lastRow).setNumberFormat('dd.MM.yyyy HH:mm');
  });
  sheet.getRange('I2:I' + lastRow).setNumberFormat('0.0');

  // 5. Conditional formatting. Formulas use English function names
  //    and commas: that's how Apps Script understands them in any spreadsheet language.
  //    $A2<>"" means empty rows at the end of the sheet aren't highlighted.
  const overdue = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A2<>"", $C2<NOW(), $E2<>"Done")')
    .setBackground(STYLE.OVERDUE_BG)
    .setRanges([allRows])
    .build();

  const problem = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Problem')
    .setFontColor(STYLE.PROBLEM_FONT)
    .setBold(true)
    .setRanges([sheet.getRange(2, 5, sheet.getMaxRows() - 1, 1)])
    .build();

  const done = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$E2="Done"')
    .setFontColor(STYLE.DONE_FONT)
    .setRanges([allRows])
    .build();

  // Order matters: the first matching rule wins
  sheet.setConditionalFormatRules([problem, overdue, done]);

  // 6. Column widths to fit the content
  sheet.autoResizeColumns(1, lastCol);

  SpreadsheetApp.getActive().toast('Orders sheet formatted', 'Done', 3);
}
