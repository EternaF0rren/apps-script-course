/**
 * Module 8, lessons 1–2. Metrics: mean, median, percentiles, spread.
 *
 * Helpers ending with "_" are shared by the whole module: they're used by
 * the summary, trends, dashboard, and report.
 */

/** The arithmetic mean. Like AVERAGE. */
function mean_(numbers) {
  if (numbers.length === 0) return '';
  return numbers.reduce(function (sum, x) { return sum + x; }, 0) / numbers.length;
}

/**
 * Percentile: p = 0.5 is the median, p = 0.9 is the value below which 90% of the data lies.
 * Calculates the same way as PERCENTILE in Sheets.
 */
function percentile_(numbers, p) {
  if (numbers.length === 0) return '';
  const sorted = numbers.slice().sort(function (a, b) { return a - b; });
  const position = (sorted.length - 1) * p;
  const lower = Math.floor(position);
  const upper = Math.ceil(position);
  return sorted[lower] + (sorted[upper] - sorted[lower]) * (position - lower);
}

/** Median: the middle of the series. Like MEDIAN. */
function median_(numbers) {
  return percentile_(numbers, 0.5);
}

/** The sample standard deviation: how spread out the values are. Like STDEV. */
function stdev_(numbers) {
  if (numbers.length < 2) return '';
  const m = mean_(numbers);
  const squares = numbers.reduce(function (sum, x) { return sum + (x - m) * (x - m); }, 0);
  return Math.sqrt(squares / (numbers.length - 1));
}

/** Round to one decimal place; an empty value stays empty. */
function round1_(x) {
  return x === '' ? '' : Math.round(x * 10) / 10;
}

/**
 * Reads orders from the "Orders" and "Archive" sheets and returns a list of order objects.
 * With field names, the code reads more easily than with row[8] and row[10].
 */
function readOrders_() {
  const values = readAllOrderRows_(); // "Orders" and "Archive" together (module 6, the Group file)
  const now = new Date();
  return values
    .filter(function (row) { return row[0] !== ''; })
    .map(function (row) {
      const deadline = row[2], done = row[10];
      return {
        id: row[0],
        created: row[1],
        deadline: deadline,
        type: row[3],
        status: row[4],
        worker: row[6],
        hours: row[8],
        qc: row[9],
        done: done,
        // Overdue: delivered after the deadline, or not delivered and the deadline has passed (as in module 6)
        late: done instanceof Date ? done > deadline : deadline < now,
      };
    });
}

/**
 * Lesson 1. Describing hours per order: run it and look at the log.
 * Compare the result with formulas in any empty cell:
 *   =AVERAGE(Orders!I2:I)  =MEDIAN(Orders!I2:I)
 *   =PERCENTILE(Orders!I2:I, 0.9)  =STDEV(Orders!I2:I)
 */
function describeHours() {
  const hours = readOrders_()
    .map(function (order) { return order.hours; })
    .filter(function (h) { return typeof h === 'number'; });

  console.log('Orders:          ' + hours.length);
  console.log('Mean:            ' + round1_(mean_(hours)) + ' h');
  console.log('Median:          ' + round1_(median_(hours)) + ' h');
  console.log('90th percentile: ' + round1_(percentile_(hours, 0.9)) + ' h');
  console.log('Spread (σ):      ' + round1_(stdev_(hours)) + ' h');
  console.log('Min / max:       ' + Math.min.apply(null, hours) + ' / ' + Math.max.apply(null, hours) + ' h');
}
