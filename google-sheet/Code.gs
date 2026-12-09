/**
 * Viener Bikur Cholim – donation page → Google Sheet
 * Every time someone presses "Continue to secure payment" on the Strohli or
 * Mendelowitz page, one row is added to the tab named "Donations".
 * Paste this whole file into Extensions → Apps Script, then Deploy as a Web app.
 */
const TAB = 'Donations';
const HEADERS = ['Date & time','Family page','Amount','Level','Name','Address','City','State','Zip','Phone','Email','Message','Paid? (check in Cardknox)'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(TAB);
    if (!sh) { sh = ss.insertSheet(TAB); }
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#14213D').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
    }
    const clean = v => String(v == null ? '' : v).slice(0, 2000).replace(/^[=+\-@]/, "'$&");
    sh.appendRow([
      new Date(),
      clean(d.family), Number(d.amount) || 0, clean(d.level),
      clean(d.name), clean(d.address), clean(d.city), clean(d.state), clean(d.zip),
      clean(d.phone), clean(d.email), clean(d.message), ''
    ]);
    sh.getRange(sh.getLastRow(), 3).setNumberFormat('$#,##0.00');
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Viener Bikur Cholim donation sheet is connected.');
}
