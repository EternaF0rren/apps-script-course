/**
 * Модуль 5, урок 2. Метка времени и автор правки.
 *
 * Когда кто-то меняет статус заказа (вручную или флажком «Close»), скрипт записывает рядом,
 * когда это случилось и кто это сделал: колонки N «Status Changed» и O «Changed By».
 *
 * Это ещё один обработчик для диспетчера onEdit из модуля 3.
 * В файле «Checkbox» добавьте в функцию onEdit вторую строку — как в примере ниже.
 */

const STATUS_COL = 5;        // E — Статус
const STATUS_TIME_COL = 14;  // N — Статус изменён
const STATUS_WHO_COL = 15;   // O — Кто изменил

/* Обновлённый диспетчер: по строке на каждый обработчик.
function onEdit(e) {
  handleCloseCheckbox_(e);   // модуль 3: флажок «Close»
  handleStatusChange_(e);    // модуль 5: метка времени и автор
}
*/

function handleStatusChange_(e) {
  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== 'Orders') return;
  if (range.getRow() < 2 || range.getNumRows() > 1) return; // шапка или сразу много строк — не наш случай

  // Статус меняется двумя способами: вручную в колонке E или флажком «Close» из модуля 3.
  // Флажок меняет статус скриптом, а такие правки onEdit не видит, поэтому ловим сам флажок
  const statusEdited = range.getColumn() === STATUS_COL;
  const closedByCheckbox = range.getColumn() === CLOSE_COL && e.value === 'TRUE';
  if (!statusEdited && !closedByCheckbox) return;

  const row = range.getRow();
  // Email виден, если правку сделал сотрудник того же Google Workspace.
  // Для внешних пользователей Google его не показывает — тогда пишем «—».
  const who = Session.getActiveUser().getEmail() || '—';
  sheet.getRange(row, STATUS_TIME_COL, 1, 2).setValues([[new Date(), who]]);

  // Автостатус: если поставили «Done», а дата сдачи пустая — ставим её
  if (statusEdited && e.value === 'Done' && sheet.getRange(row, 11).isBlank()) {
    sheet.getRange(row, 11).setValue(new Date());
  }
}

/** Один раз: подписать новые колонки N и O. */
function addStatusLogHeaders() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  sheet.getRange(1, STATUS_TIME_COL, 1, 2).setValues([['Status Changed', 'Changed By']]);
  sheet.getRange(2, STATUS_TIME_COL, sheet.getMaxRows() - 1, 1).setNumberFormat('dd.MM.yyyy HH:mm');
}
