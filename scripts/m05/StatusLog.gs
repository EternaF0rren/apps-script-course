/**
 * Модуль 5, урок 2. Метка времени и автор правки.
 *
 * Когда кто-то меняет статус заказа (вручную или флажком «Close»), скрипт записывает рядом,
 * когда это случилось и кто это сделал: колонки N «Status Changed» и O «Changed By».
 *
 * Это ещё один обработчик для диспетчера onEdit из модуля 3.
 * В файле «Checkbox» замените функцию onEdit на версию ниже.
 */

const STATUS_COL = 5;        // E — Статус
const STATUS_TIME_COL = 14;  // N — Статус изменён
const STATUS_WHO_COL = 15;   // O — Кто изменил

/* Обновлённый диспетчер: по строке на каждый обработчик.
function onEdit(e) {
  const closedRows = handleCloseCheckbox_(e); // модуль 3: флажок «Close»
  handleStatusChange_(e, closedRows);         // модуль 5: метка времени и автор
}
*/

function handleStatusChange_(e, closedRows) {
  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== 'Orders') return;

  // Собираем строки, где поменялся статус. Флажок «Close» меняет статус скриптом,
  // а такие правки onEdit не видит, поэтому берём строки, которые вернул обработчик флажка.
  const rows = (closedRows || []).slice();
  // Плюс ручные правки колонки E: одна ячейка или сразу несколько (протянули, вставили)
  if (range.getColumn() <= STATUS_COL && range.getLastColumn() >= STATUS_COL) {
    for (let row = Math.max(range.getRow(), 2); row <= range.getLastRow(); row++) {
      rows.push(row);
    }
  }
  if (rows.length === 0) return;

  // Email виден, если правку сделал сотрудник того же Google Workspace.
  // Для внешних пользователей Google его не показывает — тогда пишем «—».
  const who = Session.getActiveUser().getEmail() || '—';
  const now = new Date();
  rows.forEach(function (row) {
    sheet.getRange(row, STATUS_TIME_COL, 1, 2).setValues([[now, who]]);
    // Автодата: если статус «Done», а дата сдачи пустая — ставим её
    if (sheet.getRange(row, STATUS_COL).getValue() === 'Done' && sheet.getRange(row, 11).isBlank()) {
      sheet.getRange(row, 11).setValue(now);
    }
  });
}

/** Один раз: подписать новые колонки N и O. */
function addStatusLogHeaders() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  sheet.getRange(1, STATUS_TIME_COL, 1, 2).setValues([['Status Changed', 'Changed By']]);
  sheet.getRange(2, STATUS_TIME_COL, sheet.getMaxRows() - 1, 1).setNumberFormat('dd.MM.yyyy HH:mm');
}
