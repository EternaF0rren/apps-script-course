/**
 * Module 6, starred task 1. Who's overloaded right now: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * buildWorkload puts the workload per assignee on the "Workload" sheet:
 * how many open orders each one has, how many of them are in the "Problem" status,
 * and when the nearest deadline is. The busiest are at the top.
 */
const WORKLOAD_SHEET = 'Workload';
const WORKLOAD_LIMIT = 3;          // this many open orders or more get highlighted
const WORKLOAD_HIGHLIGHT = '#fde2e1';

function buildWorkload() {
  const ss = SpreadsheetApp.getActive();
  const values = ss.getSheetByName('Orders').getDataRange().getValues().slice(1);

  // A dictionary by assignee ID: { 'D-004': { name, supervisor, open, problem, nearest }, ... }
  const byWorker = {};
  values.forEach(function (row) {
    const id = row[5], status = row[4], deadline = row[2];
    if (!id || status === 'Done') return; // don't count empty rows and closed orders

    if (!byWorker[id]) {
      byWorker[id] = { name: row[6], supervisor: row[7], open: 0, problem: 0, nearest: null };
    }
    const w = byWorker[id];
    w.open++;
    if (status === 'Problem') w.problem++;
    if (deadline instanceof Date && (!w.nearest || deadline < w.nearest)) w.nearest = deadline;
  });

  // The busiest at the top; on a tie, whoever has the earlier deadline
  const ids = Object.keys(byWorker).sort(function (a, b) {
    const x = byWorker[a], y = byWorker[b];
    if (y.open !== x.open) return y.open - x.open;
    return (x.nearest || Infinity) - (y.nearest || Infinity);
  });
  const rows = ids.map(function (id) {
    const w = byWorker[id];
    return [id, w.name, w.supervisor, w.open, w.problem, w.nearest || ''];
  });

  // Create the sheet if it doesn't exist; clear the old content and highlighting
  const out = ss.getSheetByName(WORKLOAD_SHEET) || ss.insertSheet(WORKLOAD_SHEET);
  out.clear();
  out.getRange(1, 1, 1, 6)
    .setValues([['Assignee ID', 'Assignee', 'Supervisor', 'Open Orders', 'Problems', 'Nearest Deadline']])
    .setFontWeight('bold');
  out.setFrozenRows(1);

  if (rows.length === 0) {
    out.getRange(2, 1).setValue('No open orders');
    return;
  }
  out.getRange(2, 1, rows.length, 6).setValues(rows);
  out.getRange(2, 6, rows.length, 1).setNumberFormat('dd.MM HH:mm');

  let overloaded = 0;
  rows.forEach(function (row, i) {
    if (row[3] >= WORKLOAD_LIMIT) {
      out.getRange(i + 2, 1, 1, 6).setBackground(WORKLOAD_HIGHLIGHT);
      overloaded++;
    }
  });
  out.autoResizeColumns(1, 6);

  const totalOpen = rows.reduce(function (sum, row) { return sum + row[3]; }, 0);
  ss.toast('Open orders: ' + totalOpen + ', assignees with ' + WORKLOAD_LIMIT + '+ open: ' + overloaded,
    'Workload', 5);
}
