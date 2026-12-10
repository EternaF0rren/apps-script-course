/**
 * Module 8, lesson 6. A scheduled report: the dashboard as a PDF, by email.
 *
 * Needs: Dashboard.gs (lesson 5), getNotifyEmail_ from module 5 (the "Notify" file)
 * and removeTriggersFor_ from module 5 (the "Triggers" file).
 */
function sendWeeklyReport() {
  const ss = SpreadsheetApp.getActive();
  buildDashboard();

  // All changes go to the spreadsheet, plus a couple of seconds for the charts to redraw
  SpreadsheetApp.flush();
  Utilities.sleep(3000);

  const tz = ss.getSpreadsheetTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy');
  const pdf = exportSheetToPdf_('Dashboard').setName('Orders report ' + today + '.pdf');

  // A short summary right in the email text: orders and the overdue share for the week
  const kpi = ss.getSheetByName('Dashboard').getRange('A5:D8').getDisplayValues();
  const lines = kpi.map(function (row) {
    return '<li>' + row[0] + ': <b>' + row[1] + '</b> (week before: ' + row[2] + ')</li>';
  }).join('');

  MailApp.sendEmail({
    to: getNotifyEmail_(),
    subject: 'Orders report · ' + today,
    htmlBody: '<p>Last full week results:</p><ul>' + lines + '</ul>' +
      '<p>The dashboard is attached. <a href="' + ss.getUrl() + '">Open the spreadsheet</a></p>',
    attachments: [pdf],
  });
}

/**
 * One spreadsheet sheet → a PDF file (blob) you can attach to an email
 * or save to Drive: DriveApp.createFile(blob).
 */
function exportSheetToPdf_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(sheetName);

  // The export goes through Drive. This line is needed so that on the first run
  // Google asks for access to Drive files; otherwise the export address may return an access error.
  DriveApp.getFileById(ss.getId());

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export' +
    '?format=pdf' +
    '&gid=' + sheet.getSheetId() + // only this sheet
    '&size=A4&portrait=false' +    // A4, landscape orientation
    '&fitw=true' +                 // fit to page width
    '&gridlines=false&sheetnames=false&printtitle=false&pagenumbers=false';

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
  });
  return response.getBlob();
}

/** A report every Monday at 8 a.m., an hour after the dashboard update. */
function createWeeklyReportTrigger() {
  removeTriggersFor_('sendWeeklyReport');
  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8)
    .create();
  SpreadsheetApp.getActive().toast('The report will arrive on Mondays at 8:00');
}
