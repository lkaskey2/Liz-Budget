/**
 * Liz's Budget – online storage.
 * Paste into Extensions > Apps Script of a new Google Sheet.
 * Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 */
const TAB = 'BudgetData';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.getRange(1, 1, 1, 3).setValues([['key', 'value', 'updated']]);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const data = {};
  rows.forEach(r => { if (r[0]) data[r[0]] = String(r[1]); });
  return out_({ ok: true, data: data });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  const put = body.put || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const keys = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
    const now = new Date();
    Object.keys(put).forEach(k => {
      const v = String(put[k]);
      if (v.length > 49000) throw new Error('too_big:' + k);
      const i = keys.indexOf(k);
      if (i >= 0) sh.getRange(i + 2, 2, 1, 2).setValues([[v, now]]);
      else { sh.appendRow([k, v, now]); keys.push(k); }
    });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true });
}
