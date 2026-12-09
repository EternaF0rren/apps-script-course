/**
 * Модуль 4, урок 4. Страховка перед опасными изменениями.
 *
 * backupSheet_ делает копию листа рядом с оригиналом, например
 * «Orders · copy 19.10 21:05». Вызывайте её первой строкой в функции,
 * которая массово удаляет или переписывает данные. Что-то пошло не так — данные целы.
 *
 * Копия хранится одна на лист: новая заменяет предыдущую, и вкладки не копятся.
 * Нужна копия надолго — уберите из её названия «· copy», и скрипт её не тронет.
 * Не вызывайте backupSheet_ из onEdit: копия будет делаться на каждую правку.
 */
function backupSheet_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet "' + sheetName + '" not found');

  // Сначала делаем новую копию и только потом удаляем старую:
  // так данные ни на секунду не остаются без страховки
  const copy = sheet.copyTo(ss);
  const prefix = sheetName + ' · copy ';
  ss.getSheets().forEach(function (s) {
    if (s.getName().indexOf(prefix) === 0) ss.deleteSheet(s);
  });

  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd.MM HH:mm');
  copy.setName(prefix + stamp);
  copy.setTabColor('#9e9e9e'); // серая вкладка — сразу видно, что это копия
  return copy;
}

/** Пример: перед чисткой выгрузки сначала делаем копию листа. */
function tidyExportSafely() {
  backupSheet_('Export');
  tidyExport(); // функция из модуля 2
}
