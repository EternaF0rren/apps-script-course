/**
 * Module 2, lesson 4. "Clean up" with one button.
 *
 * The "Export" sheet is a typical export from another system:
 * extra spaces, MiXeD case, duplicates, empty rows, dates as text
 * in three formats, hours with a decimal comma. The tidyExport function fixes everything at once.
 *
 * Important: the function changes data. Try it on a copy of the sheet first
 * (right-click the tab → "Duplicate").
 */
function tidyExport() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Export');

  // 1. Built-in whitespace cleanup: removes spaces at the ends and double spaces inside
  sheet.getDataRange().trimWhitespace();

  // 2. Read all data in one call: it's a 2D array [row][column]
  const values = sheet.getDataRange().getValues();
  const header = values[0];

  // 3. Fix each row and drop the empty ones
  const rows = values.slice(1)
    .filter(function (row) { return row.join('') !== ''; })
    .map(function (row) {
      return [
        row[0],                  // id: unchanged
        toNameCase(row[1]),      // assignee: "OLGA L." → "Olga L."
        toNameCase(row[2]),      // status: "IN REVIEW" → "In Review"
        parseDate(row[3]),       // date: text → a real date
        parseNumber(row[4]),     // hours: "3,5" → 3.5
      ];
    });

  // 4. Write back in one call and clear the "tail" of old rows
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, header.length).clearContent();
  sheet.getRange(2, 1, rows.length, header.length).setValues(rows);

  // 5. Remove duplicates (completely identical rows)
  sheet.getRange(1, 1, rows.length + 1, header.length).removeDuplicates();

  // 6. Consistent look
  sheet.getRange('D2:D').setNumberFormat('dd.MM.yyyy');
  sheet.getRange('E2:E').setNumberFormat('0.0');

  const left = sheet.getLastRow() - 1;
  SpreadsheetApp.getActive().toast(
    'Rows before: ' + (values.length - 1) + ', after: ' + left, 'Export tidied', 5);
}

/** "  OLGA l. " → "Olga L.", "in review" → "In Review": the first letter of each word is capitalized. */
function toNameCase(value) {
  return String(value)
    .trim()
    .toLowerCase()
    .split(' ')
    .map(function (word) { return word.charAt(0).toUpperCase() + word.slice(1); })
    .join(' ');
}

/**
 * Turns text into a date. Understands 24.08.2026, 2026-08-24 and 24/08/2026.
 * If the cell already holds a date, returns it as is.
 */
function parseDate(value) {
  if (value instanceof Date) return value;
  const text = String(value).trim();
  let m = text.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return value; // format not recognized: leave it as it was so nothing is lost
}

/** "3,5" → 3.5. If it doesn't turn into a number, we keep the original value. */
function parseNumber(value) {
  if (typeof value === 'number') return value;
  const n = Number(String(value).replace(',', '.').trim());
  return isNaN(n) ? value : n;
}
