/**
 * Module 6, starred task 2. What changed since the last copy: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * showChangesSinceBackup compares the "Orders" sheet with the latest safety copy
 * "Orders · copy …" (backupSheet_ from module 4) and writes to the "Changes" sheet:
 * which orders appeared, which disappeared, and what changed in the tracked columns.
 */
const CHANGES_SHEET = 'Changes';
const WATCH_COLUMNS = ['Status', 'Assignee', 'Deadline', 'Hours']; // which columns to compare, by header

function showChangesSinceBackup() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();

  // backupSheet_ keeps one copy per sheet, but just in case we take the rightmost one
  const copies = ss.getSheets().filter(function (s) {
    return s.getName().indexOf('Orders · copy ') === 0;
  });
  if (copies.length === 0) {
    ss.toast('No backup copy found. Run backupSheet_(\'Orders\') first.', 'Changes', 8);
    return;
  }
  const base = copies[copies.length - 1];

  const before = byId_(base.getDataRange().getValues());
  const after = byId_(ss.getSheetByName('Orders').getDataRange().getValues());

  const changes = [];
  // New orders and changes in existing ones
  Object.keys(after.rows).forEach(function (id) {
    const now = after.rows[id];
    const was = before.rows[id];
    if (!was) {
      changes.push([id, 'New order', '', '']);
      return;
    }
    WATCH_COLUMNS.forEach(function (col) {
      const a = was[before.col[col]], b = now[after.col[col]];
      if (!sameValue_(a, b)) changes.push([id, col, show_(a, tz), show_(b, tz)]);
    });
  });
  // Orders that are no longer on the sheet: deleted or moved to the archive
  Object.keys(before.rows).forEach(function (id) {
    if (!after.rows[id]) changes.push([id, 'Removed', '', '']);
  });
  changes.sort(function (x, y) { return x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : 0; });

  const out = ss.getSheetByName(CHANGES_SHEET) || ss.insertSheet(CHANGES_SHEET);
  out.clear();
  out.getRange(1, 1).setValue('Compared with: ' + base.getName()).setFontStyle('italic');
  out.getRange(2, 1, 1, 4).setValues([['Order ID', 'Change', 'Was', 'Now']]).setFontWeight('bold');
  if (changes.length > 0) {
    out.getRange(3, 1, changes.length, 4).setValues(changes);
  } else {
    out.getRange(3, 1).setValue('No changes');
  }
  out.autoResizeColumns(1, 4);
  ss.toast('Changes: ' + changes.length + ' (compared with ' + base.getName() + ')', 'Changes', 5);
}

/**
 * Turns the sheet data into a dictionary by order ID and remembers
 * which header is in which column. We look up columns by name, not by number:
 * if the copy has fewer columns or a different order, the comparison won't break.
 */
function byId_(values) {
  const header = values[0];
  const col = {};
  WATCH_COLUMNS.forEach(function (name) {
    const i = header.indexOf(name);
    if (i === -1) throw new Error('Column "' + name + '" not found');
    col[name] = i;
  });
  const rows = {};
  values.slice(1).forEach(function (row) {
    const id = String(row[0]).trim();
    if (id) rows[id] = row;
  });
  return { col: col, rows: rows };
}

/** Dates are compared by time, everything else as text: 4 and "4" count as the same. */
function sameValue_(a, b) {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
  return String(a) === String(b);
}

/** How to show a value in the report. */
function show_(value, tz) {
  return value instanceof Date ? Utilities.formatDate(value, tz, 'dd.MM.yyyy HH:mm') : value;
}
