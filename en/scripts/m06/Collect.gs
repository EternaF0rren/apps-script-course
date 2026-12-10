/**
 * Module 6, lesson 3. Collecting from several spreadsheets and reconciling lists.
 */

/**
 * Collect data from the teams' spreadsheets onto one "Collected" sheet.
 * The list of sources is on the "Sources" sheet: A — name, B — spreadsheet link,
 * C — the sheet name in it. If there's no "Sources" sheet, the function creates a sample.
 * Whoever runs it needs view access to all spreadsheets in the list.
 */
function collectFromSources() {
  const ss = SpreadsheetApp.getActive();
  let sources = ss.getSheetByName('Sources');
  if (!sources) {
    sources = ss.insertSheet('Sources');
    sources.getRange('A1:C2').setValues([
      ['Name', 'Spreadsheet URL', 'Sheet'],
      ['My sandbox', ss.getUrl(), 'Orders'],
    ]);
    ss.toast('Sources sheet created. Add links and run again', 'Sources needed', 8);
    return;
  }

  const list = sources.getDataRange().getValues().slice(1).filter(function (r) { return r[1]; });
  let header = null;
  const all = [];
  const errors = [];

  list.forEach(function (src) {
    try {
      const sheet = SpreadsheetApp.openByUrl(src[1]).getSheetByName(src[2]);
      if (!sheet) throw new Error('no sheet "' + src[2] + '"');
      const values = sheet.getDataRange().getValues();
      if (!header) header = ['Source'].concat(values[0]);
      values.slice(1).forEach(function (row) { all.push([src[0]].concat(row)); });
    } catch (err) {
      errors.push(src[0] + ': ' + err.message); // one broken link doesn't bring down the whole collection
    }
  });

  if (!header) {
    ss.toast('No source could be read', 'Error', 8);
    return;
  }

  // Rows of different lengths (spreadsheets have different numbers of columns) are aligned to the header
  const width = header.length;
  const rows = all.map(function (r) { return r.concat(new Array(width).fill('')).slice(0, width); });

  const out = ss.getSheetByName('Collected') || ss.insertSheet('Collected');
  out.clearContents();
  out.getRange(1, 1, rows.length + 1, width).setValues([header].concat(rows));

  const msg = 'Rows collected: ' + rows.length + (errors.length ? '. Errors: ' + errors.join('; ') : '');
  ss.toast(msg, 'Data collection', 10);
}

/**
 * Reconciling two lists: who is in "Employees" but didn't log hours
 * in the last week, and the other way round: whose IDs aren't in the directory.
 */
function compareEmployeesAndHours() {
  const ss = SpreadsheetApp.getActive();
  const employees = ss.getSheetByName('Employees').getDataRange().getValues().slice(1);
  const hours = ss.getSheetByName('Hours').getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] instanceof Date; }); // skip cleaned rows without a date

  // The last week on the "Hours" sheet
  const lastWeek = Math.max.apply(null, hours.map(function (r) { return r[0].getTime(); }));
  const loggedIds = new Set(hours.filter(function (r) { return r[0].getTime() === lastWeek; })
    .map(function (r) { return r[1]; }));
  const knownIds = new Set(employees.map(function (r) { return r[0]; }));

  const result = [['ID', 'Name', 'Issue']];
  employees.forEach(function (r) {
    if (!loggedIds.has(r[0])) result.push([r[0], r[1], 'No hours logged last week']);
  });
  loggedIds.forEach(function (id) {
    if (!knownIds.has(id)) result.push([id, '', 'Not in the employee list']);
  });

  const out = ss.getSheetByName('Reconciliation') || ss.insertSheet('Reconciliation');
  out.clearContents();
  out.getRange(1, 1, result.length, 3).setValues(result);
  ss.toast('Mismatches found: ' + (result.length - 1), 'Reconciliation', 5);
}
