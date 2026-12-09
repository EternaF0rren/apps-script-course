/**
 * Module 1, lesson 4. Keeping the project tidy.
 *
 * All sheet names and settings live in one place.
 * If a sheet gets renamed, we fix it only here, not in ten functions.
 */

// Sandbox sheet names
const SHEETS = {
  ORDERS: 'Orders',
  EMPLOYEES: 'Employees',
  HOURS: 'Hours',
  EXPORT: 'Export',
  ARCHIVE: 'Archive',
  SUMMARY: 'Summary',
  SETTINGS: 'Settings',
};

// Column numbers of the "Orders" sheet (counting from 1, as in the spreadsheet)
const ORDER_COLS = {
  ID: 1,
  CREATED: 2,
  DEADLINE: 3,
  TYPE: 4,
  STATUS: 5,
  EMPLOYEE_ID: 6,
  EMPLOYEE: 7,
  SUPERVISOR: 8,
  HOURS: 9,
  QC: 10,
  DONE: 11,
  COMMENT: 12,
};

/**
 * Returns a sheet by name and gives a clear error right away
 * if there is no such sheet (instead of a cryptic "Cannot read properties of null").
 */
function getSheet_(name) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" not found. Check the name in Config.gs');
  }
  return sheet;
}

/**
 * Starred task: read settings from the "Settings" sheet.
 * Returns an object like { ORDERS_SHEET: 'Orders', HOT_HOURS: 4, ... }.
 * Example: const settings = getSettings(); settings.HOT_HOURS
 */
function getSettings() {
  const rows = getSheet_(SHEETS.SETTINGS).getDataRange().getValues();
  const settings = {};
  rows.slice(1).forEach(function (row) {
    const key = String(row[0]).trim();
    if (key) settings[key] = row[1];
  });
  return settings;
}

function testSettings() {
  console.log(getSettings());
}
