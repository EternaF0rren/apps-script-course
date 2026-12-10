/**
 * Module 2, lesson 2. Reading a macro's code.
 *
 * This is what a macro recorded by Google Sheets looks like:
 * we selected the header, filled it with blue, changed the font to IBM Plex Sans,
 * made it italic, centered the text, and froze the first row.
 */
function FormatHeader() {
  var spreadsheet = SpreadsheetApp.getActive();
  spreadsheet.getRange('A1:L1').activate();
  spreadsheet.getActiveRangeList().setBackground('#1155cc')
  .setFontFamily('IBM Plex Sans')
  .setFontStyle('italic')
  .setHorizontalAlignment('center');
  spreadsheet.getActiveSheet().setFrozenRows(1);
};

/**
 * The same macro, rewritten by hand.
 * What we changed and why:
 *  1. No activate(): a script doesn't need to "select" cells like a person does. It's faster.
 *  2. The header range is based on the number of columns, not hard-coded A1:L1.
 *     Add a column, and the macro still formats the whole header.
 *  3. The color and font are constants, so you can change the style in one place.
 */
function formatHeader() {
  const HEADER_COLOR = '#1155cc';
  const HEADER_FONT = 'IBM Plex Sans';
  const sheet = SpreadsheetApp.getActiveSheet();
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn());

  header
    .setBackground(HEADER_COLOR)
    .setFontFamily(HEADER_FONT)
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1); // freeze the header
}
