/** Race checkpoint logger - Google Apps Script backend.
 * Set Script Properties: SPREADSHEET_ID, API_TOKEN
 */
const SHEET_NAME = 'Rögzítések';

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'export') return exportRecords_(e.parameter.token || '');
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ellenőrzőpont rögzítő')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}


function saveRecord(chipCode, checkpoint) {
  chipCode = String(chipCode || '').trim();
  checkpoint = String(checkpoint || '').trim();

  // Minimális adatellenőrzés
  if (!/^\d{1,3}$/.test(chipCode)) {
    throw new Error(
      'A rajtszám csak számjegyekből állhat, és legfeljebb 3 számjegy lehet.'
    );
  }

  if (!checkpoint) {
    throw new Error('Nincs beállítva az ellenőrzőpont.');
  }

  const lock = LockService.getScriptLock();

  // Párhuzamos mentések védelme
  lock.waitLock(15000);

  try {
    const sheet = getSheet_();

    // Új rekord
    const id = Utilities.getUuid();
    const timestamp = new Date();

    // Egyetlen írási művelet
    sheet.appendRow([
      id,
      timestamp,
      chipCode,
      checkpoint
    ]);

    return {
      ok: true,
      id: id,
      timestamp: timestamp.toISOString()
    };

  } finally {
    lock.releaseLock();
  }
}


function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('A Script Properties SPREADSHEET_ID nincs beállítva.');
  const ss = SpreadsheetApp.openById(id);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['GoogleID', 'Időbélyeg', 'Rajtszám / chipkód', 'Ellenőrzőpont']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function exportRecords_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!expected || providedToken !== expected) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const sheet = getSheet_();
  const last = sheet.getLastRow();
  const rows = last < 2 ? [] : sheet.getRange(2, 1, last - 1, 4).getValues();
  const records = rows.map(r => ({
    id: String(r[0]),
    timestamp: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
    chip: String(r[2]),
    checkpoint: String(r[3])
  }));
  return ContentService.createTextOutput(JSON.stringify({ ok: true, records: records }))
    .setMimeType(ContentService.MimeType.JSON);
}
