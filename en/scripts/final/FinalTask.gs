/**
 * Final test, practical task (question F.26, 5 points).
 *
 * 1. Make a NEW copy of the sandbox (course website → "Make a copy of the sandbox")
 *    and don't change anything in it: the code is calculated from the original data.
 * 2. Paste this file into the script editor of the new copy.
 * 3. Complete the buildFinalTable_ function according to the task in the test.
 * 4. Run finalTask and choose the code from the execution log in the test.
 *
 * Don't change the checksum_ function: it turns your table into a short code.
 * If the table has an error in even one digit, the code will be different.
 */
function finalTask() {
  const rows = buildFinalTable_();
  console.log('Your table: ' + JSON.stringify(rows));
  console.log('Code for the test: ' + checksum_(rows));
}

/**
 * The task. On the "Orders" sheet, for each order type take only orders
 * with the "Done" status and calculate:
 *   - how many such orders there are;
 *   - the total hours (the "Hours" column), rounded to 0.1: Math.round(x * 10) / 10;
 *   - the average QC score, rounded to 0.01: Math.round(x * 100) / 100.
 * Return an array of rows [type, orders, hours, average score] without a header,
 * sorted alphabetically by type.
 */
function buildFinalTable_() {
  // Your code here
  return [];
}

/** A short code for the table: the first 6 characters of the MD5 of its text form. Don't change it. */
function checksum_(rows) {
  const text = JSON.stringify(rows);
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8);
  return bytes.slice(0, 3)
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); })
    .join('')
    .toUpperCase();
}
