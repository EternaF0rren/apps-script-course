/**
 * Модуль 8, урок 2. Метрики по неделям и по типам заказов — на лист «Summary».
 *
 * Лист «Summary» после запуска:
 *   A–E — по неделям (только полные недели),
 *   F–G — тренды, их добавляет addTrendColumns из урока 3,
 *   J–P — по типам заказов.
 * Функция полностью перезаписывает лист, в том числе сводку из модуля 6.
 */
function buildSummary() {
  const orders = readOrders_();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Summary');
  sheet.clearContents();

  writeWeeks_(sheet, orders);
  writeTypes_(sheet, orders);
  SpreadsheetApp.getActive().toast('Summary updated', 'Module 8');
}

/** Понедельник той недели, в которую попадает дата. */
function weekStart_(date) {
  const daysFromMonday = (date.getDay() + 6) % 7; // пн → 0, вс → 6
  return new Date(date.getFullYear(), date.getMonth(), date.getDate() - daysFromMonday);
}

/** Блок «по неделям» в A1:E. */
function writeWeeks_(sheet, orders) {
  const now = new Date();
  const byWeek = {};
  orders.forEach(function (order) {
    if (!(order.created instanceof Date)) return;
    const start = weekStart_(order.created);
    const key = start.getTime();
    if (!byWeek[key]) byWeek[key] = { start: start, count: 0, hours: [], late: 0 };
    byWeek[key].count++;
    if (typeof order.hours === 'number') byWeek[key].hours.push(order.hours); // пустые часы не считаем
    if (order.late) byWeek[key].late++;
  });

  const weekMs = 7 * 24 * 60 * 60 * 1000;
  const rows = Object.keys(byWeek)
    .map(Number)
    .sort(function (a, b) { return a - b; })
    // Первая неделя тоже неполная: данные начинаются с её середины
    .slice(1)
    // Неполную текущую неделю не берём: в понедельник она всегда выглядит провалом
    .filter(function (key) { return key + weekMs <= now.getTime(); })
    .map(function (key) {
      const w = byWeek[key];
      return [w.start, w.count, round1_(mean_(w.hours)), round1_(median_(w.hours)), w.late / w.count];
    });

  sheet.getRange(1, 1, 1, 5)
    .setValues([['Week Of', 'Orders', 'Avg Hours', 'Median Hours', 'Overdue Share']])
    .setFontWeight('bold');
  if (rows.length === 0) return;
  sheet.getRange(2, 1, rows.length, 5).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('dd.mm');
  sheet.getRange(2, 5, rows.length, 1).setNumberFormat('0%');
}

/** Блок «по типам заказов» в J1:P. */
function writeTypes_(sheet, orders) {
  const byType = {};
  orders.forEach(function (order) {
    if (!byType[order.type]) byType[order.type] = { count: 0, hours: [], qc: [], late: 0 };
    const t = byType[order.type];
    t.count++;
    if (typeof order.hours === 'number') t.hours.push(order.hours); // у новых заказов часов ещё нет
    if (typeof order.qc === 'number') t.qc.push(order.qc);
    if (order.late) t.late++;
  });

  const rows = Object.keys(byType).sort().map(function (type) {
    const t = byType[type];
    return [
      type,
      t.count,
      round1_(mean_(t.hours)),
      round1_(median_(t.hours)),
      round1_(percentile_(t.hours, 0.9)),
      round1_(mean_(t.qc)),
      t.late / t.count,
    ];
  });

  sheet.getRange(1, 10, 1, 7)
    .setValues([['Type', 'Orders', 'Avg Hours', 'Median Hours', '90th Percentile', 'Avg QC Score', 'Overdue Share']])
    .setFontWeight('bold');
  sheet.getRange(2, 10, rows.length, 7).setValues(rows);
  sheet.getRange(2, 16, rows.length, 1).setNumberFormat('0%');
}
