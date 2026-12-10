/**
 * Module 5, lesson 1. Triggers.
 *
 * Simple triggers are functions with the special names onOpen and onEdit (module 3).
 * Installable triggers are created separately: in the editor's "Triggers" section
 * or with the code below. They can do more: run on a schedule, send emails,
 * call external services. They run with the permissions of whoever created them.
 */

/** Every morning at 9:00–10:00, send an overdue summary (a function from Notify.gs). */
function createMorningDigestTrigger() {
  removeTriggersFor_('sendOverdueDigest'); // don't create duplicates when run again
  ScriptApp.newTrigger('sendOverdueDigest')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
  SpreadsheetApp.getActive().toast('The digest will arrive every day around 9:00', 'Trigger created', 5);
}

/** Once a week, on Monday morning, move closed orders to the archive (Archive.gs). */
function createWeeklyArchiveTrigger() {
  removeTriggersFor_('archiveDoneOrders');
  ScriptApp.newTrigger('archiveDoneOrders')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();
  SpreadsheetApp.getActive().toast('The archive will update on Mondays around 7:00', 'Trigger created', 5);
}

/** Show all project triggers in the log: which function and on which event. */
function listTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    console.log(t.getHandlerFunction() + ' — ' + t.getEventType());
  });
}

/**
 * Delete all triggers in this project that you created.
 * Useful before a vacation and at the end of the course: practice emails stop coming.
 */
function deleteAllMyTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  SpreadsheetApp.getActive().toast('All triggers deleted', 'Done', 3);
}

/** Helper: delete triggers that run the function with this name. */
function removeTriggersFor_(functionName) {
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === functionName; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
}
