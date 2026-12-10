/**
 * Module 8, starred task. An alert about an unusual week: reference solution.
 *
 * Try writing it yourself first, then compare.
 *
 * checkWeekAlerts compares the last full week with the previous ones
 * and sends an email only if some metric went outside its usual range.
 * The usual range is the mean over past weeks ± 2 standard deviations (σ).
 *
 * Needs the files from lessons 8.1–8.2 (Stats, Summary) and module 5:
 * getNotifyEmail_ (Notify), removeTriggersFor_ (Triggers).
 */
const ALERT = {
  HISTORY_WEEKS: 6, // which weeks to compare with: the six previous ones
  MIN_HISTORY: 4,   // less than four weeks of history is too early to compare
  SIGMA: 2,         // how far from the mean counts as "unusual"
};

function checkWeekAlerts() {
  buildSummary(); // fresh metrics on the "Summary" sheet (lesson 8.2)

  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  // The by-week block is columns A–E. Columns are taken by header: add a metric, and it gets checked too
  const values = ss.getSheetByName('Summary').getRange('A1:E').getValues()
    .filter(function (row) { return row[0] !== ''; });
  const header = values[0];
  const weeks = values.slice(1);

  if (weeks.length < ALERT.MIN_HISTORY + 1) {
    console.log('Not enough history: ' + weeks.length + ' full week(s), need ' + (ALERT.MIN_HISTORY + 1));
    return;
  }

  const last = weeks[weeks.length - 1];
  const history = weeks.slice(-1 - ALERT.HISTORY_WEEKS, -1); // up to 6 weeks before the last one

  const alerts = [];
  for (let col = 1; col < header.length; col++) {
    const value = last[col];
    const past = history
      .map(function (row) { return row[col]; })
      .filter(function (x) { return typeof x === 'number'; });
    if (typeof value !== 'number' || past.length < ALERT.MIN_HISTORY) continue;

    const m = mean_(past);
    const s = stdev_(past);
    const low = m - ALERT.SIGMA * s;
    const high = m + ALERT.SIGMA * s;
    if (value >= low && value <= high) continue; // a usual week for this metric

    alerts.push(header[col] + ': ' + formatMetric_(header[col], value) + (value > high ? ' ↑' : ' ↓') +
      ' (usual: ' + formatMetric_(header[col], Math.max(low, 0)) + '–' + formatMetric_(header[col], high) + ')');
  }

  const week = Utilities.formatDate(last[0], tz, 'dd.MM');
  if (alerts.length === 0) {
    console.log('Week of ' + week + ': all metrics are within the usual range');
    return; // nothing unusual, so we don't bother anyone
  }

  const text = '📈 Unusual week of ' + week + '\n' + alerts.join('\n') + '\n' + ss.getUrl();
  MailApp.sendEmail(getNotifyEmail_(), 'Unusual week of ' + week, text);
}

/** Shares in percent, everything else with one decimal place. */
function formatMetric_(name, value) {
  return name.indexOf('Share') !== -1 ? Math.round(value * 100) + '%' : String(round1_(value));
}

/** A check every Monday at 9 a.m., after the dashboard and the report. */
function createWeekAlertsTrigger() {
  removeTriggersFor_('checkWeekAlerts');
  ScriptApp.newTrigger('checkWeekAlerts')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(9)
    .create();
  SpreadsheetApp.getActive().toast('Unusual weeks are checked on Mondays at 9:00');
}
