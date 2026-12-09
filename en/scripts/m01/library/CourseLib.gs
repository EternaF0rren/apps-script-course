/**
 * Module 1, lesson 5. A sample library.
 *
 * This file is not for your sandbox copy but for a SEPARATE project on script.google.com
 * (for example, "Team Shared Functions"). Other spreadsheets add it as a library
 * with the identifier CourseLib and call its functions like this: CourseLib.cleanName('  OLGA l. ').
 *
 * Rules of a good library:
 *  - only shared helpers that many spreadsheets need;
 *  - no sheet or column names of a specific spreadsheet: everything it needs is passed as arguments;
 *  - helper functions end with "_", so spreadsheets that add the library don't see them.
 */

/** Library version. Change it on every new deployment so it's easy to check which one is connected. */
function version() {
  return '1.0';
}

/**
 * "  OLGA l. " → "Olga L.": no extra spaces, every word capitalized.
 * @param {*} value A name in any form.
 * @return {string} A tidy name.
 */
function cleanName(value) {
  return squeezeSpaces_(value)
    .toLowerCase()
    .split(' ')
    .map(function (word) { return word.charAt(0).toUpperCase() + word.slice(1); })
    .join(' ');
}

/**
 * Text → date. Understands 24.08.2026, 24/08/2026 and 2026-08-24.
 * If the cell already holds a date, returns it; if the format isn't recognized, returns the original value.
 * @param {*} value A date or text with a date.
 * @return {Date|*} A date or the original value.
 */
function parseDate(value) {
  if (value instanceof Date) return value;
  const text = squeezeSpaces_(value);
  let m = text.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return value;
}

/**
 * "3,5" → 3.5. If it doesn't turn into a number, returns the original value.
 * @param {*} value A number or text with a number.
 * @return {number|*} A number or the original value.
 */
function parseNumber(value) {
  if (typeof value === 'number') return value;
  const n = Number(squeezeSpaces_(value).replace(',', '.'));
  return isNaN(n) || squeezeSpaces_(value) === '' ? value : n;
}

/** Helper: trim spaces at the ends and collapse double spaces inside. Ends with "_", so it's hidden from users of the library. */
function squeezeSpaces_(value) {
  return String(value).trim().replace(/\s+/g, ' ');
}
