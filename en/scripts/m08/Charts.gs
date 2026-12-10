/**
 * Module 8, lesson 4. Charts with a script.
 *
 * Charts are built on the "Dashboard" sheet from the data on the "Summary" sheet.
 * Running it again doesn't multiply copies: if a chart with this title already exists,
 * its data range is simply updated.
 */
function buildCharts() {
  const ss = SpreadsheetApp.getActive();
  const summary = ss.getSheetByName('Summary');
  const dash = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');

  const weeks = filledRows_(summary, 1);  // rows in the by-week block, including the header
  const types = filledRows_(summary, 10); // rows in the by-type block, including the header

  // 1. Line: orders by week and the moving average
  upsertChart_(dash, 'Orders by Week', function (builder) {
    builder.setChartType(Charts.ChartType.LINE)
      .addRange(summary.getRange(1, 1, weeks, 2)) // A — weeks, B — orders
      .addRange(summary.getRange(1, 7, weeks, 1)) // G — moving average
      .setPosition(2, 7, 0, 0);
  });

  // 2. Column: orders by type
  upsertChart_(dash, 'Orders by Type', function (builder) {
    builder.setChartType(Charts.ChartType.COLUMN)
      .addRange(summary.getRange(1, 10, types, 2)) // J — type, K — orders
      .setOption('legend', { position: 'none' })
      .setPosition(20, 7, 0, 0);
  });

  // 3. Combo: orders as columns, average hours as a line on the right axis
  upsertChart_(dash, 'Orders and Avg Hours', function (builder) {
    builder.setChartType(Charts.ChartType.COMBO)
      .addRange(summary.getRange(1, 1, weeks, 3)) // A — weeks, B — orders, C — average hours
      .setOption('seriesType', 'bars')
      .setOption('series', { 1: { type: 'line', targetAxisIndex: 1 } })
      .setPosition(20, 14, 0, 0);
  });
}

/**
 * Finds a chart by title and updates it, or creates it if there's none.
 * configure receives the chart "builder" and sets the type, data, and position.
 */
function upsertChart_(sheet, title, configure) {
  const existing = sheet.getCharts().filter(function (chart) {
    return chart.getOptions().get('title') === title;
  })[0];

  if (existing) {
    try {
      const builder = existing.modify().clearRanges();
      configure(builder);
      sheet.updateChart(builder.setNumHeaders(1).setOption('title', title).build());
      return;
    } catch (err) {
      // Sometimes Sheets can't update a chart (more often the combo one) and fails
      // with the error "Service Spreadsheets failed". Then we delete the old one and build it again
      sheet.removeChart(existing);
    }
  }

  const builder = sheet.newChart();
  configure(builder);
  builder.setNumHeaders(1) // the first row of the range holds the series names
    .setOption('title', title);
  sheet.insertChart(builder.build());
}

/** How many filled cells in a row there are in a column, starting from the first row. */
function filledRows_(sheet, column) {
  const values = sheet.getRange(1, column, sheet.getLastRow() || 1, 1).getValues();
  let count = 0;
  while (count < values.length && values[count][0] !== '') count++;
  return count;
}
