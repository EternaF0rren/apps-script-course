/**
 * Module 5, lesson 4. Sheets and files from a template.
 *
 * Creates a report sheet for the current month, for example "Report 10.2026",
 * from the "Report Template". If there's no template, creates it first.
 * Put the function on a trigger for the 1st of the month (onMonthDay(1)), and a new month
 * will start by itself.
 */
function createMonthReportSheet() {
  const ss = SpreadsheetApp.getActive();
  const name = 'Report ' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'MM.yyyy');

  if (ss.getSheetByName(name)) {
    ss.toast('Sheet "' + name + '" already exists', 'Nothing to do', 5);
    return;
  }

  const template = ss.getSheetByName('Report Template') || createReportTemplate_();
  const sheet = ss.insertSheet(name, { template: template });
  sheet.getRange('B1').setValue(name);
  ss.setActiveSheet(sheet);
}

/** A simple template: a title, a table header, formatting. */
function createReportTemplate_() {
  const sheet = SpreadsheetApp.getActive().insertSheet('Report Template');
  sheet.getRange('A1:B1').setValues([['Report for', '']]).setFontWeight('bold').setFontSize(14);
  sheet.getRange('A3:E3')
    .setValues([['Assignee', 'Orders', 'Hours', 'Avg QC Score', 'Overdue']])
    .setBackground('#1f2a44').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(3);
  sheet.setColumnWidths(1, 5, 150);
  sheet.setTabColor('#e8e13a');
  return sheet;
}

/**
 * Starred task: a copy of the whole spreadsheet file, for example a personal spreadsheet
 * for a new employee. It needs Drive access: the script will ask for permission.
 * The copy goes into the same folder as the original.
 */
function copySpreadsheetForEmployee() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt('Copy for an employee', 'Employee name:', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;

  const ss = SpreadsheetApp.getActive();
  const file = DriveApp.getFileById(ss.getId());
  const folder = file.getParents().hasNext() ? file.getParents().next() : DriveApp.getRootFolder();
  const copy = file.makeCopy(ss.getName() + ' — ' + answer.getResponseText().trim(), folder);
  ui.alert('Copy created', copy.getUrl(), ui.ButtonSet.OK);
}
