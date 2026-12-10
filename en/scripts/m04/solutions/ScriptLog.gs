/**
 * Module 4, starred task. A script run log: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * runLogged_ runs any function and writes to the "Script log" sheet:
 * when, who, which function, how it ended, and how long it took.
 * An error also goes into the log but isn't "swallowed": the user sees it.
 *
 * Needs course files: TidyExport (module 2), Backup and DebugPractice (module 4).
 */
const LOG_SHEET = 'Script log';
const LOG_HEADER = ['Time', 'User', 'Function', 'Result', 'Details'];

/** Example: a safe export cleanup with a log entry. Run it from the menu or the editor. */
function loggedTidyExport() {
  runLogged_('tidyExportSafely', tidyExportSafely);
}

/** An example with an error: a function from the debugging practice looks for the sheet "Orders " with an extra space. */
function loggedBugDemo() {
  runLogged_('bug1_countProblems', bug1_countProblems);
}

/**
 * Runs fn and writes the result to the log.
 * @param {string} name   The name for the log, usually the function's own name.
 * @param {Function} fn   The function to run. Pass it without parentheses: tidyExport, not tidyExport().
 */
function runLogged_(name, fn) {
  const start = Date.now();
  try {
    fn();
    writeLog_(name, 'OK', 'Done in ' + ((Date.now() - start) / 1000).toFixed(1) + ' s');
  } catch (e) {
    writeLog_(name, 'ERROR', e.message);
    throw e; // pass it on: the error shows up in the execution log and in "Executions"
  }
}

/** Appends a row to the log. If the sheet doesn't exist, creates it with a header. */
function writeLog_(name, result, details) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
    sheet.appendRow(LOG_HEADER);
    sheet.getRange(1, 1, 1, LOG_HEADER.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  // Inside the company domain, getEmail() returns the address of whoever ran it.
  // If the address isn't available (for example, a personal account), we write "unknown".
  const user = Session.getActiveUser().getEmail() || 'unknown';
  sheet.appendRow([new Date(), user, name, result, details]);
}
