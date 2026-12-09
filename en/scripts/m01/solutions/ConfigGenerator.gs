/**
 * Module 1, starred task 1. A Config.gs generator: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * generateConfig goes through every sheet of the spreadsheet and prints to the log
 * ready-made text for Config.gs: the SHEETS object and objects with column numbers.
 * The function doesn't change the spreadsheet: it only reads the first row of each sheet.
 */
function generateConfig() {
  const sheets = SpreadsheetApp.getActive().getSheets();

  // 1. The SHEETS object: the key is the sheet name in capitals, the value is the name as is
  let text = '// Sheet names\nconst SHEETS = {\n';
  sheets.forEach(function (sheet) {
    const name = sheet.getName();
    const key = toConstName_(name);
    if (key) {
      text += '  ' + key + ": '" + escapeQuotes_(name) + "',\n";
    } else {
      // The name has non-Latin characters: use the sheet number, you'll rename the key by hand
      text += '  SHEET_' + sheet.getIndex() + ": '" + escapeQuotes_(name) + "', // rename this key\n";
    }
  });
  text += '};\n';

  // 2. Column numbers for every sheet that has a header row
  sheets.forEach(function (sheet) {
    const name = sheet.getName();
    const lastColumn = sheet.getLastColumn();

    // getRange with zero columns fails, so we check for an empty sheet first
    const headers = lastColumn > 0
      ? sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
      : [];

    const filled = headers.filter(function (value) {
      return String(value).trim() !== '';
    });

    text += '\n';
    if (filled.length < 2) {
      text += '// Sheet "' + name + '": no header row, columns not listed\n';
      return;
    }

    const objectName = (toConstName_(name) || 'SHEET_' + sheet.getIndex()) + '_COLS';
    text += '// Columns of the "' + name + '" sheet (counting from 1, as in the spreadsheet)\n';
    text += 'const ' + objectName + ' = {\n';
    headers.forEach(function (header, index) {
      const title = String(header).trim();
      if (!title) return; // skip an empty column
      const column = index + 1;
      const key = toConstName_(title);
      if (key) {
        text += '  ' + key + ': ' + column + ',\n';
      } else {
        // The header has non-Latin characters: we can't make a key, so we leave a hint
        text += '  COL_' + column + ': ' + column + ', // "' + title + '": rename this key\n';
      }
    });
    text += '};\n';
  });

  console.log(text);
}

/**
 * "QC Score" → "QC_SCORE", "Report Template" → "REPORT_TEMPLATE".
 * If the text has non-Latin characters ("Größe", "Número de pedido"), returns an empty string:
 * otherwise "Número de pedido" would turn into a confusing key like "N_MERO_DE_PEDIDO".
 * A key can't start with a digit, so "90th" → "_90TH".
 */
function toConstName_(text) {
  if (/[^\u0000-\u007F]/.test(String(text))) return '';
  let key = String(text).trim().toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')   // everything except Latin letters and digits becomes an underscore
    .replace(/^_+|_+$/g, '');      // trim underscores at the ends
  if (/^[0-9]/.test(key)) key = '_' + key;
  return key;
}

/** An apostrophe in a sheet name would break a single-quoted string. */
function escapeQuotes_(text) {
  return String(text).replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}
