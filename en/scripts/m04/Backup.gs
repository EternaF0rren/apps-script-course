/**
 * Module 4, lesson 4. A safety net before risky changes.
 *
 * backupSheet_ makes a copy of a sheet next to the original, for example
 * "Orders · copy 19.10 21:05". Call it on the first line of a function
 * that deletes or overwrites data in bulk. If something goes wrong, the data is safe.
 *
 * There's one copy per sheet: a new one replaces the previous one, so tabs don't pile up.
 * Need to keep a copy? Remove "· copy" from its name, and the script won't touch it.
 * Don't call backupSheet_ from onEdit: a copy would be made on every edit.
 */
function backupSheet_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet "' + sheetName + '" not found');

  // First make a new copy, and only then delete the old one:
  // that way the data is never left without a safety net, even for a second
  const copy = sheet.copyTo(ss);
  const prefix = sheetName + ' · copy ';
  ss.getSheets().forEach(function (s) {
    if (s.getName().indexOf(prefix) === 0) ss.deleteSheet(s);
  });

  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd.MM HH:mm');
  copy.setName(prefix + stamp);
  copy.setTabColor('#9e9e9e'); // a grey tab: you can see right away that it's a copy
  return copy;
}

/** Example: before cleaning up an export, we make a copy of the sheet first. */
function tidyExportSafely() {
  backupSheet_('Export');
  tidyExport(); // a function from module 2
}
