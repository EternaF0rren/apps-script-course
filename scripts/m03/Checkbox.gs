/**
 * Модуль 3, урок 4. Флажок-кнопка.
 *
 * Кнопки-рисунки не работают в мобильном приложении Таблиц, а флажки работают.
 * Ставим в каждой строке флажок «Close»: отметили — заказ закрылся сам.
 */

const CLOSE_COL = 13; // M — колонка с флажками

/** Один раз: добавить колонку «Close» с флажками на лист «Orders». */
function addCloseCheckboxes() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  sheet.getRange(1, CLOSE_COL).setValue('Close');
  sheet.getRange(2, CLOSE_COL, lastRow - 1, 1).insertCheckboxes();
  SpreadsheetApp.getActive().toast('Checkboxes added to column M', 'Done', 3);
}

/**
 * onEdit — ещё одно особое имя. Таблица запускает её при КАЖДОЙ ручной правке
 * и передаёт объект e: что, где и на что поменяли.
 *
 * Важно: функция onEdit в проекте может быть только одна. Поэтому сама она
 * ничего не делает, а только раздаёт событие обработчикам.
 * Журнал статусов из модуля 5 уже подключён: пока функции handleStatusChange_
 * в проекте нет, проверка typeof её пропускает. Менять onEdit потом не нужно.
 */
function onEdit(e) {
  const closedRows = handleCloseCheckbox_(e);              // модуль 3: флажок «Close»
  if (typeof handleStatusChange_ === 'function') {         // появится в модуле 5
    handleStatusChange_(e, closedRows);
  }
}

function handleCloseCheckbox_(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const closedRows = []; // какие строки закрыли — вернём их, пригодится в модуле 5

  // Реагируем только на флажки в колонке M листа «Orders». Флажки могли отметить
  // сразу в нескольких строках (протянули или вставили), поэтому смотрим весь диапазон
  if (sheet.getName() !== 'Orders') return closedRows;
  if (range.getColumn() > CLOSE_COL || range.getLastColumn() < CLOSE_COL) return closedRows;
  const firstRow = Math.max(range.getRow(), 2); // шапку пропускаем
  const count = range.getLastRow() - firstRow + 1;
  if (count < 1) return closedRows;

  const flags = sheet.getRange(firstRow, CLOSE_COL, count, 1).getValues();
  const statuses = sheet.getRange(firstRow, 5, count, 1).getValues();
  flags.forEach(function (flag, i) {
    // Закрываем, если флажок стоит, а заказ ещё не закрыт
    if (flag[0] !== true || statuses[i][0] === 'Done') return;
    const row = firstRow + i;
    sheet.getRange(row, 5).setValue('Done');      // E — Status
    sheet.getRange(row, 11).setValue(new Date());  // K — Delivered
    closedRows.push(row);
  });
  return closedRows;
}
