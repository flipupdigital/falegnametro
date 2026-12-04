/**
 * Falegnametro → Google Sheet + report PDF su Google Drive
 *
 * Incolla questo codice in Estensioni → Apps Script del foglio e pubblicalo come "App web"
 * (Esegui come: Me · Chi ha accesso: Chiunque). Dopo ogni modifica: Gestisci deployment →
 * modifica → Nuova versione, altrimenti resta attiva la versione vecchia.
 *
 * Ogni test compilato:
 *  1. aggiunge una riga al foglio "Risposte" (le colonne si creano da sole);
 *  2. salva il report PDF nella cartella Drive "Falegnametro - Report" e mette il link
 *     nella colonna "report_pdf" della stessa riga, pronto da aprire e stampare.
 */
const SHEET_NAME = 'Risposte';
const FOLDER_NAME = 'Falegnametro - Report';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const incoming = JSON.parse(e.postData.contents);
    const sh = getSheet_();

    if (incoming.type === 'report') {
      saveReport_(sh, incoming);
    } else {
      appendRow_(sh, Object.assign({ data_ora: new Date() }, incoming, { report_pdf: '' }));
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function getHeaders_(sh, keys) {
  let headers = sh.getLastColumn() > 0
    ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    : [];
  const missing = keys.filter(k => headers.indexOf(k) === -1);
  if (missing.length) {
    headers = headers.concat(missing);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return headers;
}

function appendRow_(sh, data) {
  const headers = getHeaders_(sh, Object.keys(data));
  const row = headers.map(h => {
    const v = data[h];
    if (v === undefined || v === null) return '';
    if (Array.isArray(v)) return v.join(', ');
    if (typeof v === 'object' && !(v instanceof Date)) return JSON.stringify(v);
    return v;
  });
  sh.appendRow(row);
}

function saveReport_(sh, r) {
  const bytes = Utilities.base64Decode(r.pdf);
  const name = (r.filename || 'Falegnametro - report.pdf');
  const blob = Utilities.newBlob(bytes, 'application/pdf', name);
  const file = getFolder_().createFile(blob);

  const headers = getHeaders_(sh, ['id', 'report_pdf']);
  const idCol = headers.indexOf('id') + 1;
  const pdfCol = headers.indexOf('report_pdf') + 1;
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, idCol, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (ids[i][0] === r.id) {
      sh.getRange(i + 2, pdfCol).setRichTextValue(
        SpreadsheetApp.newRichTextValue().setText('Apri PDF').setLinkUrl(file.getUrl()).build());
      return;
    }
  }
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// Per controllare dal browser che l'app web risponda.
function doGet() {
  return ContentService.createTextOutput('Falegnametro: collegamento attivo');
}
