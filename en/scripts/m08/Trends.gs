/**
 * Module 8, lesson 3. Trends and outliers.
 */

/**
 * Adds two columns to the by-week block on "Summary":
 *   F — change in the number of orders versus the previous week, in percent;
 *   G — a 3-week moving average of orders (smooths out random spikes).
 * Run it after buildSummary.
 */
function addTrendColumns() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  const lastRow = sheet.getRange('A1:A').getValues().filter(function (row) { return row[0] !== ''; }).length;
  if (lastRow < 3) return; // we need at least two weeks

  const counts = sheet.getRange(2, 2, lastRow - 1, 1).getValues().map(function (row) { return row[0]; });

  const rows = counts.map(function (count, i) {
    const change = i === 0 ? '' : (count - counts[i - 1]) / counts[i - 1];
    const window = counts.slice(Math.max(0, i - 2), i + 1);
    const moving = window.length < 3 ? '' : round1_(mean_(window));
    return [change, moving];
  });

  sheet.getRange(1, 6, 1, 2).setValues([['Change vs Last Week', 'Moving Avg (3 wk)']])
    .setFontWeight('bold');
  sheet.getRange(2, 6, rows.length, 2).setValues(rows);
  sheet.getRange(2, 6, rows.length, 1).setNumberFormat('+0%;-0%;0%');
}

/**
 * Highlights orders with an unusual number of hours on the "Orders" sheet.
 * The interquartile range (IQR) rule: anything further than 1.5 × IQR
 * from the "middle half" of the data counts as an outlier.
 */
function highlightHourOutliers() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  const range = sheet.getRange(2, 9, lastRow - 1, 1); // column I — hours
  const hours = range.getValues().map(function (row) { return row[0]; });

  // The normal range is calculated over all orders, including the archive, and cells are highlighted on "Orders"
  const numbers = readOrders_()
    .map(function (order) { return order.hours; })
    .filter(function (h) { return typeof h === 'number'; });
  const q1 = percentile_(numbers, 0.25);
  const q3 = percentile_(numbers, 0.75);
  const iqr = q3 - q1;
  const low = q1 - 1.5 * iqr;
  const high = q3 + 1.5 * iqr;

  const marks = hours.map(function (h) {
    return typeof h === 'number' && (h < low || h > high);
  });
  const found = marks.filter(Boolean).length;

  // An outlier: a yellow fill, bold font, and a note with the normal range.
  // In overdue rows, the fill is covered by the highlighting from module 2,
  // but the bold font and the note are always visible
  range.setBackgrounds(marks.map(function (m) { return [m ? '#ffe599' : null]; })); // null removes the fill
  range.setFontWeights(marks.map(function (m) { return [m ? 'bold' : 'normal']; }));
  range.setNotes(marks.map(function (m, i) {
    return [m ? 'Outlier: ' + hours[i] + ' h. Normal range: up to ' + round1_(high) + ' h' : ''];
  }));

  SpreadsheetApp.getActive().toast(
    'Normal range: ' + round1_(Math.max(low, 0)) + '–' + round1_(high) + ' h. Outliers: ' + found,
    'Hour outliers');
}
