/** @OnlyCurrentDoc */
/**
 * Shower survey → Google Sheets.
 * Paste into Extensions → Apps Script of the response spreadsheet, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the web-app URL into ENDPOINT in index.html.
 *
 * - Answers go to the "responses" sheet, one row per response, columns created automatically.
 * - Contact details (the optional "_contact" field) go to a separate "contacts" sheet,
 *   without the response id, so answers stay anonymous.
 */
const RESPONSES = 'responses';
const CONTACTS = 'contacts';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const contact = String(data._contact || '').trim();
    delete data._contact;
    if (contact) {
      const c = ss.getSheetByName(CONTACTS) || ss.insertSheet(CONTACTS);
      if (c.getLastRow() === 0) c.appendRow(['received_at', 'wants', 'contact']);
      c.appendRow([new Date(), data.f_join || '', contact]);
    }

    const sh = ss.getSheetByName(RESPONSES) || ss.insertSheet(RESPONSES);
    let headers = sh.getLastRow() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    Object.keys(data).forEach(function (k) { if (headers.indexOf(k) === -1) headers.push(k); });
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.appendRow(headers.map(function (h) { return data[h] === undefined ? '' : data[h]; }));

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** Open the web-app URL in a browser: if it says "ok", the deployment works. */
function doGet() {
  return ContentService.createTextOutput('ok');
}
