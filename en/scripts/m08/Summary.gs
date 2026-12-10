/**
 * Module 8, lesson 2. Metrics by week and by order type, on the "Summary" sheet.
 *
 * The "Summary" sheet after the run:
 *   A–E — by week (full weeks only),
 *   F–G — trends, added by addTrendColumns from lesson 3,
 *   J–P — by order type.
 * The function overwrites the whole sheet, including the summary from module 6.
 */
function buildSummary() {
  const orders = readOrders_();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  sheet.clearContents();

  writeWeeks_(sheet, orders);
  writeTypes_(sheet, orders);
  SpreadsheetApp.getActive().toast('Summary updated', 'Module 8');
}

/** The Monday of the week the date falls in. */
function weekStart_(date) {
  const daysFromMonday = (date.getDay() + 6) % 7; // Mon → 0, Sun → 6
  return new Date(date.getFullYear(), date.getMonth(), date.getDate() - daysFromMonday);
}

/** The "by week" block in A1:E. */
function writeWeeks_(sheet, orders) {
  const now = new Date();
  const byWeek = {};
  orders.forEach(function (order) {
    if (!(order.created instanceof Date)) return;
    const start = weekStart_(order.created);
    const key = start.getTime();
    if (!byWeek[key]) byWeek[key] = { start: start, count: 0, hours: [], late: 0 };
    byWeek[key].count++;
    if (typeof order.hours === 'number') byWeek[key].hours.push(order.hours); // empty hours aren't counted
    if (order.late) byWeek[key].late++;
  });

  const weekMs = 7 * 24 * 60 * 60 * 1000;
  const rows = Object.keys(byWeek)
    .map(Number)
    .sort(function (a, b) { return a - b; })
    // The first week is incomplete too: the data starts in the middle of it
    .slice(1)
    // We skip the incomplete current week: on Monday it always looks like a collapse
    .filter(function (key) { return key + weekMs <= now.getTime(); })
    .map(function (key) {
      const w = byWeek[key];
      return [w.start, w.count, round1_(mean_(w.hours)), round1_(median_(w.hours)), w.late / w.count];
    });

  sheet.getRange(1, 1, 1, 5)
    .setValues([['Week Of', 'Orders', 'Avg Hours', 'Median Hours', 'Overdue Share']])
    .setFontWeight('bold');
  if (rows.length === 0) return;
  sheet.getRange(2, 1, rows.length, 5).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('dd.mm');
  sheet.getRange(2, 5, rows.length, 1).setNumberFormat('0%');
}

/** The "by order type" block in J1:P. */
function writeTypes_(sheet, orders) {
  const byType = {};
  orders.forEach(function (order) {
    if (!byType[order.type]) byType[order.type] = { count: 0, hours: [], qc: [], late: 0 };
    const t = byType[order.type];
    t.count++;
    if (typeof order.hours === 'number') t.hours.push(order.hours); // new orders don't have hours yet
    if (typeof order.qc === 'number') t.qc.push(order.qc);
    if (order.late) t.late++;
  });

  const rows = Object.keys(byType).sort().map(function (type) {
    const t = byType[type];
    return [
      type,
      t.count,
      round1_(mean_(t.hours)),
      round1_(median_(t.hours)),
      round1_(percentile_(t.hours, 0.9)),
      round1_(mean_(t.qc)),
      t.late / t.count,
    ];
  });

  sheet.getRange(1, 10, 1, 7)
    .setValues([['Type', 'Orders', 'Avg Hours', 'Median Hours', '90th Percentile', 'Avg QC Score', 'Overdue Share']])
    .setFontWeight('bold');
  sheet.getRange(2, 10, rows.length, 7).setValues(rows);
  sheet.getRange(2, 16, rows.length, 1).setNumberFormat('0%');
}
