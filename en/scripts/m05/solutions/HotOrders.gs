/**
 * Module 5, starred task. A warning about urgent orders: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * Once an hour, warnHotOrders looks for open orders with
 * less than HOT_HOURS hours left before the deadline (the "Settings" sheet), and sends one email with a list.
 * Warns about each order once.
 *
 * Needs functions from the lesson 5.5 and 5.1 files: getNotifyEmail_ (Notify), removeTriggersFor_ (Triggers).
 */
const HOT_WARNED_KEY = 'HOT_WARNED_IDS'; // where in script properties we store who was already warned
const HOT_QUIET_FROM = 21;               // bonus: no messages from 21:00 to 9:00
const HOT_QUIET_TO = 9;

function warnHotOrders() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();

  // Bonus: "don't disturb at night". We don't mark anything: we'll warn in the morning.
  const hour = Number(Utilities.formatDate(now, tz, 'H'));
  if (hour >= HOT_QUIET_FROM || hour < HOT_QUIET_TO) return;

  const limitMs = hotHours_() * 60 * 60 * 1000;
  const values = ss.getSheetByName('Orders').getDataRange().getValues().slice(1);

  // Urgent: not Done, the deadline hasn't passed yet, but it's less than limitMs away
  const hot = values.filter(function (row) {
    const deadline = row[2];
    return deadline instanceof Date && row[4] !== 'Done' &&
      deadline > now && deadline - now <= limitMs;
  });

  // Who was already warned. We keep only the ones that are still urgent:
  // that way the list doesn't grow forever.
  const props = PropertiesService.getScriptProperties();
  const warned = JSON.parse(props.getProperty(HOT_WARNED_KEY) || '[]');
  const hotIds = hot.map(function (row) { return row[0]; });
  const fresh = hot.filter(function (row) { return warned.indexOf(row[0]) === -1; });

  props.setProperty(HOT_WARNED_KEY, JSON.stringify(
    warned.filter(function (id) { return hotIds.indexOf(id) !== -1; })
      .concat(fresh.map(function (row) { return row[0]; }))));

  if (fresh.length === 0) return; // no news, no message

  const lines = fresh.map(function (row) {
    const hoursLeft = Math.round((row[2] - now) / 36e5 * 10) / 10;
    return row[0] + ' — ' + row[6] + ', ' + row[4] + ', ' + hoursLeft + ' h left (' +
      Utilities.formatDate(row[2], tz, 'dd.MM HH:mm') + ')';
  });
  const text = '🔥 Deadline soon: ' + fresh.length + ' order(s)\n' + lines.join('\n');

  MailApp.sendEmail(getNotifyEmail_(), 'Deadline soon: ' + fresh.length + ' order(s)',
    text + '\n\n' + ss.getUrl());
}

/** The threshold from the HOT_HOURS row of the "Settings" sheet. Empty or not a number means 4 hours. */
function hotHours_() {
  const rows = SpreadsheetApp.getActive().getSheetByName('Settings').getDataRange().getValues();
  const found = rows.filter(function (row) { return row[0] === 'HOT_HOURS'; })[0];
  const value = found ? Number(found[1]) : NaN;
  return value > 0 ? value : 4;
}

/** Run warnHotOrders every hour. Running it again doesn't create duplicates. */
function createHotOrdersTrigger() {
  removeTriggersFor_('warnHotOrders');
  ScriptApp.newTrigger('warnHotOrders').timeBased().everyHours(1).create();
  SpreadsheetApp.getActive().toast('Hot orders are checked every hour', 'Trigger created', 5);
}

/** For testing: forget who was already warned, so the next run sends everyone again. */
function resetHotWarnings() {
  PropertiesService.getScriptProperties().deleteProperty(HOT_WARNED_KEY);
}
