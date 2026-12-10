/**
 * Module 5, lesson 3. An archive of closed orders.
 *
 * Moves orders with the "Done" status delivered more
 * than ARCHIVE_AFTER_DAYS days ago to the "Archive" sheet. The working sheet stays short and fast.
 * Run: manually from the menu or once a week by a trigger (Triggers.gs).
 */

const ARCHIVE_AFTER_DAYS = 7;
const ORDER_COLUMNS = 12; // A–L: the order columns we move to the archive

function archiveDoneOrders() {
  const ss = SpreadsheetApp.getActive();
  const orders = ss.getSheetByName('Orders');
  const archive = ss.getSheetByName('Archive');

  const values = orders.getRange(2, 1, orders.getLastRow() - 1, ORDER_COLUMNS).getValues();
  const border = new Date(Date.now() - ARCHIVE_AFTER_DAYS * 24 * 60 * 60 * 1000);
  const now = new Date();

  // Row numbers in the spreadsheet (from 1) and the rows themselves that go to the archive
  const toMove = [];
  values.forEach(function (row, i) {
    const status = row[4];
    const done = row[10];
    if (status === 'Done' && done instanceof Date && done < border) {
      toMove.push({ sheetRow: i + 2, data: row.concat([now]) }); // + "Archived At"
    }
  });

  if (toMove.length === 0) {
    console.log('Nothing to archive');
    return;
  }

  // 1. Append to the archive in one call
  const archiveRows = toMove.map(function (item) { return item.data; });
  archive.getRange(archive.getLastRow() + 1, 1, archiveRows.length, archiveRows[0].length)
    .setValues(archiveRows);

  // 2. Delete from "Orders" bottom to top so row numbers don't shift
  toMove.slice().reverse().forEach(function (item) {
    orders.deleteRow(item.sheetRow);
  });

  console.log('Moved to archive: ' + toMove.length);
}
