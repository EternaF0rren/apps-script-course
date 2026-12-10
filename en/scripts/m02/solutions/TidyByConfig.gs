/**
 * Module 2, starred task 2. Cleaning up any export by configuration: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * Needs the TidyExport file from lesson 2.4: the toNameCase, parseDate and parseNumber helpers
 * are taken from there, not copied.
 *
 * For a new export, only the TIDY object changes; we don't touch the function's code.
 */
const TIDY = {
  SHEET: 'Export',
  // What to do with each column. Columns not listed here stay as they are.
  //   text   — only remove extra spaces
  //   name   — "  OLGA l. " → "Olga L.", "in review" → "In Review"
  //   date   — text "24.08.2026", "2026-08-24", "24/08/2026" → a real date
  //   number — "3,5" → 3.5
  COLUMNS: { A: 'text', B: 'name', C: 'name', D: 'date', E: 'number' },
  WARN_BG: '#fff2cc', // highlight in yellow what couldn't be recognized
};

// Cell format for each column type
const TIDY_FORMATS = { date: 'dd.MM.yyyy', number: '0.0' };

function tidyByConfig() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(TIDY.SHEET);
  if (!sheet) throw new Error('Sheet "' + TIDY.SHEET + '" not found. Check TIDY.SHEET');

  // 1. Spaces with the built-in cleanup, then read the whole sheet
  sheet.getDataRange().trimWhitespace();
  const values = sheet.getDataRange().getValues();
  const width = values[0].length;
  const columns = readColumns_(width);

  // 2. Drop empty rows, fix each remaining one according to the configuration
  const rows = values.slice(1)
    .filter(function (row) { return row.join('') !== ''; })
    .map(function (row) {
      const fixed = row.slice(); // a copy of the row: we don't change the original array
      columns.forEach(function (col) {
        fixed[col.index] = cleanValue_(fixed[col.index], col.type);
      });
      return fixed;
    });

  // 3. Clear the old data together with the old highlighting and write the new data
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, width).clearContent().setBackground(null);
  if (rows.length > 0) sheet.getRange(2, 1, rows.length, width).setValues(rows);
  sheet.getRange(1, 1, rows.length + 1, width).removeDuplicates();

  // 4. Consistent dates and numbers
  columns.forEach(function (col) {
    const format = TIDY_FORMATS[col.type];
    if (format) sheet.getRange(2, col.index + 1, sheet.getMaxRows() - 1, 1).setNumberFormat(format);
  });

  // 5. Highlight what wasn't recognized. We do it after removing duplicates:
  //    otherwise the highlighting would "shift" along with the rows
  const unrecognized = findUnrecognized_(sheet, columns);
  if (unrecognized.length > 0) {
    sheet.getRangeList(unrecognized).setBackground(TIDY.WARN_BG);
  }

  ss.toast('Rows: ' + (sheet.getLastRow() - 1) + '. Not recognized: ' + unrecognized.length +
    (unrecognized.length ? ' (highlighted in yellow)' : ''), 'Tidy: ' + TIDY.SHEET, 8);
}

/** Turns the setting { D: 'date' } into a list { index: 3, letter: 'D', type: 'date' }. */
function readColumns_(width) {
  return Object.keys(TIDY.COLUMNS).map(function (letter) {
    const index = letter.toUpperCase().charCodeAt(0) - 65; // A → 0, B → 1, …
    const type = TIDY.COLUMNS[letter];
    if (index < 0 || index >= width) {
      throw new Error('Column ' + letter + ' from TIDY.COLUMNS is outside the data (A–' +
        String.fromCharCode(64 + width) + ')');
    }
    if (['text', 'name', 'date', 'number'].indexOf(type) === -1) {
      throw new Error('Unknown type "' + type + '" for column ' + letter);
    }
    return { index: index, letter: letter.toUpperCase(), type: type };
  });
}

/** Fixes one value according to the column type. An empty cell stays empty instead of becoming 0. */
function cleanValue_(value, type) {
  if (value === '') return '';
  if (type === 'name') return toNameCase(value);
  if (type === 'date') return parseDate(value);
  if (type === 'number') return parseNumber(value);
  return value; // text: spaces are already removed
}

/**
 * Reads the sheet again and returns the addresses of cells that couldn't be recognized:
 * not a date in a date column, not a number in a number column. For example ['D5', 'E12'].
 */
function findUnrecognized_(sheet, columns) {
  const values = sheet.getDataRange().getValues();
  const result = [];
  values.slice(1).forEach(function (row, i) {
    columns.forEach(function (col) {
      const value = row[col.index];
      if (value === '') return;
      const bad = (col.type === 'date' && !(value instanceof Date)) ||
                  (col.type === 'number' && typeof value !== 'number');
      if (bad) result.push(col.letter + (i + 2)); // +2: the header row and counting from 1
    });
  });
  return result;
}
