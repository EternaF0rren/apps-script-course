/**
 * Module 5, lesson 5. Email notifications.
 *
 * We don't set up Slack messages in the course: lesson 5.5 only explains
 * how it works, so we don't multiply bots in the workspace.
 */

/**
 * An overdue summary by email. The address comes from the "Settings" sheet (NOTIFY_EMAIL),
 * and if it's empty or not from your domain, the email goes to you. No overdue orders, no email.
 */
function sendOverdueDigest() {
  const ss = SpreadsheetApp.getActive();
  const values = ss.getSheetByName('Orders').getDataRange().getValues();
  const now = new Date();

  const overdue = values.slice(1).filter(function (row) {
    return row[2] instanceof Date && row[2] < now && row[4] !== 'Done';
  });
  if (overdue.length === 0) return;

  const tz = ss.getSpreadsheetTimeZone();
  const rowsHtml = overdue.map(function (row) {
    return '<tr><td>' + row[0] + '</td><td>' + row[6] + '</td><td>' + row[4] + '</td><td>' +
      Utilities.formatDate(row[2], tz, 'dd.MM HH:mm') + '</td></tr>';
  }).join('');

  const html = '<p>Overdue orders: <b>' + overdue.length + '</b></p>' +
    '<table border="1" cellpadding="4" style="border-collapse:collapse">' +
    '<tr><th>ID</th><th>Assignee</th><th>Status</th><th>Deadline</th></tr>' + rowsHtml + '</table>' +
    '<p><a href="' + ss.getUrl() + '">Open the spreadsheet</a></p>';

  MailApp.sendEmail({
    to: getNotifyEmail_(),
    subject: 'Overdue: ' + overdue.length + ' orders',
    htmlBody: html,
  });
}

/** The notification address: from the "Settings" sheet or your own. */
function getNotifyEmail_() {
  const rows = SpreadsheetApp.getActive().getSheetByName('Settings').getDataRange().getValues();
  const found = rows.filter(function (row) { return row[0] === 'NOTIFY_EMAIL'; })[0];
  const email = found ? String(found[1]).trim() : '';
  const me = Session.getEffectiveUser().getEmail();
  // Take the address from the sheet only if it's from the same domain as yours:
  // any editor of the spreadsheet could change the cell and redirect the summary to someone else's address
  if (email && email.split('@')[1] === me.split('@')[1]) return email;
  return me;
}

/** How many more emails can be sent today. */
function checkMailQuota() {
  console.log('Emails left today: ' + MailApp.getRemainingDailyQuota());
}
