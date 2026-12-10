/**
 * Module 7, lessons 1–2. Custom functions.
 *
 * You can write a function from this file right in a cell, like SUM:
 *   =HOURS_TEXT(I2)            → "6 h 24 min"
 *   =HOURS_TEXT(I2:I201)       → the whole column with one formula
 *   =ORDER_STATUS(C2, K2, E2)  → "On time"
 *
 * Names are in Latin capitals: that way they're easy to tell apart from built-in formulas,
 * and they work the same in any spreadsheet language.
 * A comment with @customfunction turns on the hint when typing the formula.
 */

/**
 * Turns hours from a number into text: 2.25 → "2 h 15 min".
 *
 * @param {number} hours Hours as a number or a range with hours, for example I2:I201.
 * @return Text like "2 h 15 min".
 * @customfunction
 */
function HOURS_TEXT(hours) {
  // A range comes in as a 2D array: we process each cell
  if (Array.isArray(hours)) {
    return hours.map(function (row) {
      return row.map(function (cell) { return HOURS_TEXT(cell); });
    });
  }
  if (hours === '' || hours === null) return '';
  if (typeof hours !== 'number') throw new Error('HOURS_TEXT: expected a number of hours, got "' + hours + '"');

  const totalMinutes = Math.round(hours * 60);
  const h = Math.floor(totalMinutes / 60);
  const m = totalMinutes % 60;
  if (h === 0) return m + ' min';
  if (m === 0) return h + ' h';
  return h + ' h ' + m + ' min';
}

/**
 * Extracts an order ID like ORD-12345 from a link, an email, or a comment.
 *
 * @param {string} text Text or a link, for example "https://crm.example/order/ORD-10083?tab=1".
 * @return The order ID in capitals, or an empty string if there's no ID.
 * @customfunction
 */
function EXTRACT_ORDER_ID(text) {
  if (Array.isArray(text)) {
    return text.map(function (row) {
      return row.map(function (cell) { return EXTRACT_ORDER_ID(cell); });
    });
  }
  const found = String(text).match(/ORD-\d+/i);
  return found ? found[0].toUpperCase() : '';
}

/**
 * An order's status by deadline and delivery date, instead of several nested IFs.
 *
 * @param {Date} deadline The deadline (column C) or a range of deadlines.
 * @param {Date} done The delivery date (column K) or a range of the same size.
 * @param {string} status The status (column E) or a range of the same size.
 * @param {number} hotHours Optional: how many hours before the deadline an order becomes "Urgent". Defaults to 4.
 * @return "On time", "Late", "Overdue", "Urgent" or "On track".
 * @customfunction
 */
function ORDER_STATUS(deadline, done, status, hotHours) {
  // Three ranges of the same size: we go through the rows and take the i-th row from each
  if (Array.isArray(deadline)) {
    return deadline.map(function (row, i) {
      return [ORDER_STATUS(row[0], done[i][0], status[i][0], hotHours)];
    });
  }
  if (!(deadline instanceof Date)) return '';
  const limit = (typeof hotHours === 'number' ? hotHours : 4) * 60 * 60 * 1000;
  const now = new Date();

  if (done instanceof Date) return done <= deadline ? 'On time' : 'Late';
  if (status === 'Done') return 'On time';
  if (deadline < now) return 'Overdue';
  if (deadline - now <= limit) return 'Urgent';
  return 'On track';
}

/**
 * Working days between two dates, taking into account weekends and a country's holidays.
 * Holidays come from a range: the first column is the country, the second is the date.
 *
 * @param {Date} start The start date (inclusive).
 * @param {Date} end The end date (inclusive).
 * @param {string} country The country as written in the holiday list, for example "Georgia".
 * @param {Array} holidays A range with holidays, for example Holidays!A2:B.
 * @return The number of working days.
 * @customfunction
 */
function WORKDAYS_BY_COUNTRY(start, end, country, holidays) {
  if (!(start instanceof Date) || !(end instanceof Date)) return '';

  // The holidays of the right country go into a set, for a quick "is it there or not" check
  const daysOff = new Set();
  (Array.isArray(holidays) ? holidays : []).forEach(function (row) {
    if (String(row[0]).trim() === String(country).trim() && row[1] instanceof Date) {
      daysOff.add(dayKey_(row[1]));
    }
  });

  let count = 0;
  const day = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const last = new Date(end.getFullYear(), end.getMonth(), end.getDate());
  while (day <= last) {
    const weekDay = day.getDay(); // 0 is Sunday, 6 is Saturday
    if (weekDay !== 0 && weekDay !== 6 && !daysOff.has(dayKey_(day))) count++;
    day.setDate(day.getDate() + 1);
  }
  return count;
}

/** A date → "2026-10-14", to compare days without the time. */
function dayKey_(date) {
  return date.getFullYear() + '-' + (date.getMonth() + 1) + '-' + date.getDate();
}

/**
 * Run it once: creates a "Holidays" sheet with a sample.
 * The dates are for practice only. For real work, fill in the sheet from the official
 * calendar of your country: moved weekends and floating holidays
 * (for example, Easter) have to be added yourself.
 */
function createHolidaysSheet() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Holidays') || ss.insertSheet('Holidays');
  const rows = [
    ['Country', 'Date', 'Holiday'],
    ['Georgia', new Date(2026, 9, 14), 'Svetitskhovloba'],
    ['Georgia', new Date(2026, 10, 23), 'Giorgoba'],
    ['Georgia', new Date(2027, 0, 1), 'New Year'],
    ['Georgia', new Date(2027, 0, 2), 'New Year'],
    ['Georgia', new Date(2027, 0, 7), 'Christmas'],
    ['Poland', new Date(2026, 10, 11), 'Independence Day'],
    ['Poland', new Date(2026, 11, 24), 'Christmas Eve'],
    ['Poland', new Date(2026, 11, 25), 'Christmas'],
    ['Poland', new Date(2027, 0, 1), 'New Year'],
    ['Poland', new Date(2027, 0, 6), 'Epiphany'],
    ['Serbia', new Date(2026, 10, 11), 'Armistice Day'],
    ['Serbia', new Date(2027, 0, 1), 'New Year'],
    ['Serbia', new Date(2027, 0, 2), 'New Year'],
    ['Serbia', new Date(2027, 0, 7), 'Christmas'],
  ];
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  sheet.getRange(2, 2, rows.length - 1, 1).setNumberFormat('dd.mm.yyyy');
  ss.toast('Holidays sheet is ready. This is a sample — check the dates against the official calendar.');
}
