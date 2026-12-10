/**
 * Module 6, extra. Large volumes: processing in batches.
 *
 * One script run lasts no more than 6 minutes. If there are very many rows,
 * we process them in batches and remember where we stopped in script properties.
 * The next run (by hand or by a trigger every few minutes) continues from the same place.
 */
const BATCH_SIZE = 50;

function processInBatches() {
  const props = PropertiesService.getScriptProperties();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();

  let startRow = Number(props.getProperty('NEXT_ROW') || 2);
  if (startRow > lastRow) {
    props.deleteProperty('NEXT_ROW');
    console.log('All rows processed, starting over on the next run');
    return;
  }

  const n = Math.min(BATCH_SIZE, lastRow - startRow + 1);
  const range = sheet.getRange(startRow, 1, n, 12);
  const values = range.getValues();

  // Any heavy processing of a batch goes here. As an example: IDs to uppercase.
  const processed = values.map(function (row) {
    row[0] = String(row[0]).toUpperCase();
    return row;
  });
  range.setValues(processed);

  props.setProperty('NEXT_ROW', String(startRow + n));
  console.log('Processed rows ' + startRow + '–' + (startRow + n - 1));
}
