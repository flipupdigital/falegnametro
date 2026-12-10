/**
 * Falegnametro → Google Sheet + report PDF su Google Drive
 *
 * Progetto Apps Script autonomo (account admin@flipup.it), pubblicato come "App web"
 * (Esegui come: Me · Chi ha accesso: Chiunque). Dopo ogni modifica: Gestisci deployment →
 * modifica → Nuova versione, altrimenti resta attiva la versione vecchia.
 *
 * Ogni test compilato:
 *  1. aggiunge una riga al primo foglio del file (le colonne si creano da sole);
 *  2. salva il report PDF nella cartella Drive "Falegnametro - Report" e mette il link
 *     nella colonna "report_pdf" della stessa riga, pronto da aprire e stampare;
 *  3. manda una mail con il PDF allegato agli indirizzi di EMAIL_TO.
 */
const SHEET_ID = '1J6tp9yeqphRHcNpvuuchbUEzlMxT4IGOnRQ1OMv5Ucw'; // foglio "Risposte Falegnametro"
const FOLDER_NAME = 'Falegnametro - Report';
const EMAIL_TO = 'admin@flipup.it,assiaberetta@flipup.it,mariasolepasini@flipup.it,info@albricci.com';

function doPost(e) {
  const incoming = JSON.parse(e.postData.contents);
  if (incoming.type === 'report') {
    saveReport_(incoming);
  } else {
    withLock_(() => appendRow_(getSheet_(), Object.assign({ data_ora: new Date() }, incoming, { report_pdf: '' })));
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Il blocco serve solo per le scritture sul foglio (brevi): Drive e mail lavorano fuori,
// così con tanti test insieme (es. durante un evento) nessuno resta in coda fino al timeout.
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(120000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheets()[0];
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

function saveReport_(r) {
  const bytes = Utilities.base64Decode(r.pdf);
  const name = (r.filename || 'Falegnametro - report.pdf');
  const blob = Utilities.newBlob(bytes, 'application/pdf', name);
  const file = getFolder_().createFile(blob);
  const info = withLock_(() => {
    const sh = getSheet_();
    const found = findRow_(sh, r.id);
    if (found) {
      sh.getRange(found.row, found.headers.indexOf('report_pdf') + 1).setRichTextValue(
        SpreadsheetApp.newRichTextValue().setText('Apri PDF').setLinkUrl(file.getUrl()).build());
    }
    return found;
  });
  try { sendMail_(blob, file, info); } catch (err) { console.error(err); }
}

// Trova la riga del test (per id) e ne restituisce i dati.
function findRow_(sh, id) {
  const headers = getHeaders_(sh, ['id', 'report_pdf']);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const values = sh.getRange(2, 1, last - 1, headers.length).getValues();
  const idCol = headers.indexOf('id');
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i][idCol] === id) {
      const data = {};
      headers.forEach((h, k) => data[h] = values[i][k]);
      return { row: i + 2, headers: headers, data: data };
    }
  }
  return null;
}

function sendMail_(blob, file, info) {
  const d = (info && info.data) || {};
  const azienda = d.azienda || 'azienda';
  const righe = [
    ['Nome', d.nome], ['Azienda', d.azienda], ['Ruolo', d.ruolo], ['Città', d.citta], ['Email', d.email],
    ['Telefono', d.telefono], ['Indice Falegnametro', d.indice_falegnametro],
    ['Profilo', d.profilo], ['Priorità', d.priorita],
  ].filter(x => x[1] !== undefined && x[1] !== '');
  const testo = 'Nuovo check-up Falegnametro compilato.\n\n' +
    righe.map(x => x[0] + ': ' + x[1]).join('\n') +
    '\n\nIl report completo da stampare è in allegato.\nCopia su Drive: ' + file.getUrl();
  const html = '<p>Nuovo check-up <b>Falegnametro</b> compilato.</p><table cellpadding="4">' +
    righe.map(x => '<tr><td style="color:#6b6b6b">' + x[0] + '</td><td><b>' + esc_(x[1]) + '</b></td></tr>').join('') +
    '</table><p>Il report completo da stampare è in allegato.<br><a href="' + file.getUrl() + '">Copia su Drive</a></p>';
  MailApp.sendEmail({
    to: EMAIL_TO,
    subject: 'Falegnametro – ' + azienda + (d.citta ? ' (' + d.citta + ')' : '') + ' – report da stampare',
    body: testo, htmlBody: html, attachments: [blob], name: 'Falegnametro',
  });
}

function esc_(v) {
  return String(v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// Per controllare dal browser che l'app web risponda.
function doGet() {
  return ContentService.createTextOutput('Falegnametro: collegamento attivo');
}

// Da eseguire una volta per dare i permessi (foglio, Drive, mail).
function autorizza() {
  getSheet_();
  getFolder_();
  Logger.log('Mail rimanenti oggi: ' + MailApp.getRemainingDailyQuota());
}
