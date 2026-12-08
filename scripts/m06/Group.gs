/**
 * Модуль 6, урок 5. Группировка: объект как словарь.
 *
 * Считаем по каждому исполнителю: сколько заказов, сколько часов, сколько
 * просрочек. Это то, что делает сводная таблица, — только с любыми правилами.
 * Результат — на лист «Summary». В модуле 8 к нему добавятся графики.
 */
function summarizeByWorker() {
  const ss = SpreadsheetApp.getActive();
  const values = readAllOrderRows_(); // «Orders» и «Archive» вместе — функция ниже
  const now = new Date();

  // Словарь: { 'Olga L.': { orders: 7, hours: 31.5, late: 1 }, ... }
  const byWorker = {};
  values.forEach(function (row) {
    const name = row[6];
    if (!byWorker[name]) byWorker[name] = { orders: 0, hours: 0, late: 0 };

    const stat = byWorker[name];
    stat.orders++;
    if (typeof row[8] === 'number') stat.hours += row[8]; // у новых заказов часов ещё нет

    const deadline = row[2], done = row[10];
    const isLate = done instanceof Date ? done > deadline : deadline < now;
    if (isLate) stat.late++;
  });

  const rows = Object.keys(byWorker).sort().map(function (name) {
    const s = byWorker[name];
    return [name, s.orders, Math.round(s.hours * 10) / 10, s.late, s.late / s.orders];
  });

  const out = ss.getSheetByName('Summary');
  out.clearContents();
  out.getRange(1, 1, 1, 5).setValues([['Assignee', 'Orders', 'Hours', 'Overdue', 'Overdue Share']])
    .setFontWeight('bold');
  out.getRange(2, 1, rows.length, 5).setValues(rows);
  out.getRange(2, 5, rows.length, 1).setNumberFormat('0%');
}

/**
 * Все заказы: строки листа «Orders» и листа «Archive» вместе, без шапок.
 * После архива из модуля 5 закрытые заказы живут на «Archive», а сводкам нужны все.
 * С архива берём только колонки A–L: последняя колонка «Archived At» здесь не нужна.
 */
function readAllOrderRows_() {
  const ss = SpreadsheetApp.getActive();
  const rows = ss.getSheetByName('Orders').getDataRange().getValues().slice(1);
  const archive = ss.getSheetByName('Archive');
  if (archive && archive.getLastRow() > 1) {
    archive.getRange(2, 1, archive.getLastRow() - 1, 12).getValues()
      .forEach(function (row) { rows.push(row); });
  }
  return rows.filter(function (row) { return row[0] !== ''; }); // пустые строки пропускаем
}

/** Короче: сколько заказов в каждом статусе. */
function countByStatus() {
  const values = readAllOrderRows_();
  const counts = {};
  values.forEach(function (row) { counts[row[4]] = (counts[row[4]] || 0) + 1; });
  console.log(counts); // { 'Done': 178, 'Problem': 10, 'In Progress': 8, 'In Review': 4 }
}
