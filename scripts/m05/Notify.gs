/**
 * Модуль 5, урок 5. Уведомления на почту.
 *
 * Сообщения в Slack в курсе не настраиваем: в уроке 5.5 только разбираем,
 * как это устроено, чтобы не плодить ботов в рабочем пространстве.
 */

/**
 * Сводка просрочек на почту. Адрес берётся с листа «Settings» (NOTIFY_EMAIL),
 * а если там пусто или адрес не из вашего домена — письмо уходит вам. Нет просрочек — письма нет.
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

/** Адрес для уведомлений: с листа «Settings» или ваш собственный. */
function getNotifyEmail_() {
  const rows = SpreadsheetApp.getActive().getSheetByName('Settings').getDataRange().getValues();
  const found = rows.filter(function (row) { return row[0] === 'NOTIFY_EMAIL'; })[0];
  const email = found ? String(found[1]).trim() : '';
  const me = Session.getEffectiveUser().getEmail();
  // Адрес с листа берём, только если он из того же домена, что и ваш:
  // любой редактор таблицы может поменять ячейку и увести сводку на чужой адрес
  if (email && email.split('@')[1] === me.split('@')[1]) return email;
  return me;
}

/** Сколько писем ещё можно отправить сегодня. */
function checkMailQuota() {
  console.log('Emails left today: ' + MailApp.getRemainingDailyQuota());
}
