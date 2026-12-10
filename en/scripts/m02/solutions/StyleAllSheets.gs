/**
 * Module 2, starred task 1. One style for the whole workbook: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * Needs the FormatOrders file from lesson 2.3: we take the STYLE object from there,
 * so that colors and the font are set in one place for the whole project.
 */

// Utility sheets we don't style. The list is in one place so it's easy to change.
const SKIP_SHEETS = ['Help', 'Settings'];

function applyStyleToAllSheets() {
  let styled = 0;
  let skipped = 0;

  SpreadsheetApp.getActive().getSheets().forEach(function (sheet) {
    const lastCol = sheet.getLastColumn();

    // Skip a utility or empty sheet.
    // An empty sheet has lastCol = 0, and getRange with zero columns would fail with an error.
    if (SKIP_SHEETS.indexOf(sheet.getName()) !== -1 || lastCol === 0) {
      skipped++;
      return;
    }

    sheet.getDataRange().setFontFamily(STYLE.FONT).setFontSize(10);
    sheet.getRange(1, 1, 1, lastCol)
      .setBackground(STYLE.HEADER_BG)
      .setFontColor(STYLE.HEADER_FONT)
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, lastCol);
    styled++;
  });

  SpreadsheetApp.getActive().toast(
    'Sheets styled: ' + styled + ', skipped: ' + skipped, 'Workbook style', 5);
}
