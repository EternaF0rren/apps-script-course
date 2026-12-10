/**
 * Module 7, starred task 1. Time left until the deadline: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 *   =TIME_LEFT(C2, E2)                       → "1 d 5 h"
 *   =TIME_LEFT(C2:C201, E2:E201, Settings!B6) → the whole column, updated every hour
 *
 * The third argument is the time from the NOW row of the "Settings" sheet (lesson 7.3, the stampNow function).
 * A custom function doesn't recalculate on its own, but with this argument it recalculates
 * every time the trigger updates the time.
 */

/**
 * Time left until the deadline, as text: "1 d 5 h", "3 h 20 min", "Overdue: 2 h".
 *
 * @param {Date} deadline The deadline (column C) or a range of deadlines.
 * @param {string} status The status (column E) or a range of the same size.
 * @param {Date} now Optional: the time to count from, for example Settings!B6. Defaults to the current time.
 * @return Text with the time left, "Done" for closed orders.
 * @customfunction
 */
function TIME_LEFT(deadline, status, now) {
  // Two ranges of the same size: we go through the rows, the i-th row from each
  if (Array.isArray(deadline)) {
    return deadline.map(function (row, i) {
      return [TIME_LEFT(row[0], status[i][0], now)];
    });
  }
  if (status === 'Done') return 'Done';
  if (!(deadline instanceof Date)) return '';

  const from = now instanceof Date ? now : new Date();
  const ms = deadline - from;
  if (ms < 0) return 'Overdue: ' + durationText_(-ms);
  return durationText_(ms);
}

/** Milliseconds → "2 d 5 h", "3 h 20 min" or "40 min". Minutes are shown only for less than a day. */
function durationText_(ms) {
  const totalMinutes = Math.floor(ms / 60000);
  const days = Math.floor(totalMinutes / (24 * 60));
  const hours = Math.floor(totalMinutes / 60) % 24;
  const minutes = totalMinutes % 60;

  if (days > 0) return hours > 0 ? days + ' d ' + hours + ' h' : days + ' d';
  if (hours > 0) return minutes > 0 ? hours + ' h ' + minutes + ' min' : hours + ' h';
  return minutes + ' min';
}
