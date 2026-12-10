/**
 * Module 7, starred task 2. An assignee ranking with one formula: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 *   =TOP_DRAFTERS(Orders!A2:L)          → the top ten among those with at least 5 closed orders
 *   =TOP_DRAFTERS(Orders!A2:L, 5, 10)   → the top five among those with 10 or more orders
 *
 * The formula returns a table with a header: it takes up the needed number of rows and columns by itself.
 * The range of orders is passed as an argument, so the ranking recalculates
 * on any edit on the "Orders" sheet (lesson 7.3).
 */

// Column numbers of the "Orders" sheet, counting from 0: A — 0, C — 2, …
const TOP_COL = { DEADLINE: 2, STATUS: 4, ASSIGNEE: 6, QC: 9, DELIVERED: 10 };

/**
 * An assignee ranking by closed orders: the average QC score and the share delivered on time.
 *
 * @param {Array} orders A range of the "Orders" sheet, for example Orders!A2:L.
 * @param {number} top Optional: how many rows to show. Defaults to 10.
 * @param {number} minOrders Optional: how many closed orders are needed to get into the ranking. Defaults to 5.
 * @return A table: Assignee, Done orders, Avg QC, On time.
 * @customfunction
 */
function TOP_DRAFTERS(orders, top, minOrders) {
  if (!Array.isArray(orders) || orders[0].length <= TOP_COL.DELIVERED) {
    throw new Error('TOP_DRAFTERS: pass the Orders range with columns A to K or wider, for example Orders!A2:L');
  }
  const limit = typeof top === 'number' && top > 0 ? top : 10;
  const minCount = typeof minOrders === 'number' ? minOrders : 5;

  // 1. A dictionary by assignee: we count only closed orders
  const stats = {};
  orders.forEach(function (row) {
    const name = row[TOP_COL.ASSIGNEE];
    const deadline = row[TOP_COL.DEADLINE];
    const delivered = row[TOP_COL.DELIVERED];
    if (!name || row[TOP_COL.STATUS] !== 'Done') return; // empty rows, the header, and open orders

    const s = stats[name] || (stats[name] = { done: 0, onTime: 0, qcSum: 0, qcCount: 0 });
    s.done++;
    if (deadline instanceof Date && delivered instanceof Date && delivered <= deadline) s.onTime++;
    const qc = row[TOP_COL.QC];
    if (typeof qc === 'number') { // an empty score doesn't count as zero
      s.qcSum += qc;
      s.qcCount++;
    }
  });

  // 2. Ranking rows: only those with enough orders and at least one score
  const rows = Object.keys(stats)
    .filter(function (name) { return stats[name].done >= minCount && stats[name].qcCount > 0; })
    .map(function (name) {
      const s = stats[name];
      return [name, s.done, Math.round(s.qcSum / s.qcCount * 100) / 100, Math.round(s.onTime / s.done * 100) / 100];
    });

  // 3. The best average score at the top; on a tie, more orders
  rows.sort(function (a, b) { return b[2] - a[2] || b[1] - a[1]; });

  if (rows.length === 0) return [['No one has ' + minCount + ' or more done orders']];
  return [['Assignee', 'Done orders', 'Avg QC', 'On time']].concat(rows.slice(0, limit));
}
