/**
 * Модуль 8, урок 3. Тренды и выбросы.
 */

/**
 * Добавляет на «Summary» две колонки к блоку по неделям:
 *   F — изменение числа заказов к прошлой неделе, в процентах;
 *   G — скользящее среднее заказов за 3 недели (сглаживает случайные скачки).
 * Запускайте после buildSummary.
 */
function addTrendColumns() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  const lastRow = sheet.getRange('A1:A').getValues().filter(function (row) { return row[0] !== ''; }).length;
  if (lastRow < 3) return; // нужно хотя бы две недели

  const counts = sheet.getRange(2, 2, lastRow - 1, 1).getValues().map(function (row) { return row[0]; });

  const rows = counts.map(function (count, i) {
    const change = i === 0 ? '' : (count - counts[i - 1]) / counts[i - 1];
    const window = counts.slice(Math.max(0, i - 2), i + 1);
    const moving = window.length < 3 ? '' : round1_(mean_(window));
    return [change, moving];
  });

  sheet.getRange(1, 6, 1, 2).setValues([['Change vs Last Week', 'Moving Avg (3 wk)']])
    .setFontWeight('bold');
  sheet.getRange(2, 6, rows.length, 2).setValues(rows);
  sheet.getRange(2, 6, rows.length, 1).setNumberFormat('+0%;-0%;0%');
}

/**
 * Подсвечивает на листе «Orders» заказы с необычным числом часов.
 * Правило межквартильного размаха (IQR): всё, что дальше чем 1,5 × IQR
 * от «средней половины» данных, считаем выбросом.
 */
function highlightHourOutliers() {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  const range = sheet.getRange(2, 9, lastRow - 1, 1); // колонка I — часы
  const hours = range.getValues().map(function (row) { return row[0]; });

  // Норму считаем по всем заказам, включая архив, а подсвечиваем ячейки на «Orders»
  const numbers = readOrders_()
    .map(function (order) { return order.hours; })
    .filter(function (h) { return typeof h === 'number'; });
  const q1 = percentile_(numbers, 0.25);
  const q3 = percentile_(numbers, 0.75);
  const iqr = q3 - q1;
  const low = q1 - 1.5 * iqr;
  const high = q3 + 1.5 * iqr;

  const marks = hours.map(function (h) {
    return typeof h === 'number' && (h < low || h > high);
  });
  const found = marks.filter(Boolean).length;

  // Выброс: жёлтая заливка, жирный шрифт и примечание с нормой.
  // В просроченных строках заливку перекрывает подсветка из модуля 2,
  // а жирный шрифт и примечание видны всегда
  range.setBackgrounds(marks.map(function (m) { return [m ? '#ffe599' : null]; })); // null — убрать заливку
  range.setFontWeights(marks.map(function (m) { return [m ? 'bold' : 'normal']; }));
  range.setNotes(marks.map(function (m, i) {
    return [m ? 'Outlier: ' + hours[i] + ' h. Normal range: up to ' + round1_(high) + ' h' : ''];
  }));

  SpreadsheetApp.getActive().toast(
    'Normal range: ' + round1_(Math.max(low, 0)) + '–' + round1_(high) + ' h. Outliers: ' + found,
    'Hour outliers');
}
