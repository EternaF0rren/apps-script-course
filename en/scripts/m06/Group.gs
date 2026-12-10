/**
 * Module 6, lesson 5. Grouping: an object as a dictionary.
 *
 * For each assignee we count: how many orders, how many hours, how many
 * overdue orders. It's what a pivot table does, only with any rules you like.
 * The result goes to the "Summary" sheet. In module 8, charts are added to it.
 */
function summarizeByWorker() {
  const ss = SpreadsheetApp.getActive();
  const values = readAllOrderRows_(); // "Orders" and "Archive" together: the function is below
  const now = new Date();

  // A dictionary: { 'Olga L.': { orders: 7, hours: 31.5, late: 1 }, ... }
  const byWorker = {};
  values.forEach(function (row) {
    const name = row[6];
    if (!byWorker[name]) byWorker[name] = { orders: 0, hours: 0, late: 0 };

    const stat = byWorker[name];
    stat.orders++;
    if (typeof row[8] === 'number') stat.hours += row[8]; // new orders don't have hours yet

    const deadline = row[2], done = row[10];
    const isLate = done instanceof Date ? done > deadline : deadline < now;
    if (isLate) stat.late++;
  });

  const rows = Object.keys(byWorker).sort().map(function (name) {
    const s = byWorker[name];
    return [name, s.orders, Math.round(s.hours * 10) / 10, s.late, s.late / s.orders];
  });

  const out = ss.getSheetByName('Summary');
  out.clearContents();
  out.getRange(1, 1, 1, 5).setValues([['Assignee', 'Orders', 'Hours', 'Overdue', 'Overdue Share']])
    .setFontWeight('bold');
  out.getRange(2, 1, rows.length, 5).setValues(rows);
  out.getRange(2, 5, rows.length, 1).setNumberFormat('0%');
}

/**
 * All orders: the rows of the "Orders" sheet and the "Archive" sheet together, without headers.
 * After the archive from module 5, closed orders live on "Archive", but summaries need all of them.
 * From the archive we take only columns A–L: the last column "Archived At" isn't needed here.
 */
function readAllOrderRows_() {
  const ss = SpreadsheetApp.getActive();
  const rows = ss.getSheetByName('Orders').getDataRange().getValues().slice(1);
  const archive = ss.getSheetByName('Archive');
  if (archive && archive.getLastRow() > 1) {
    archive.getRange(2, 1, archive.getLastRow() - 1, 12).getValues()
      .forEach(function (row) { rows.push(row); });
  }
  return rows.filter(function (row) { return row[0] !== ''; }); // skip empty rows
}

/** Shorter: how many orders are in each status. */
function countByStatus() {
  const values = readAllOrderRows_();
  const counts = {};
  values.forEach(function (row) { counts[row[4]] = (counts[row[4]] || 0) + 1; });
  console.log(counts); // { 'Done': 178, 'Problem': 10, 'In Progress': 8, 'In Review': 4 }
}
