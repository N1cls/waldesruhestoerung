/**
 * Anmeldung "Haus Waldesruhestörung" -> Google Sheet "AnmeldungWaldesruhestörung"
 * https://docs.google.com/spreadsheets/d/1ZjBI5DcRXn6L8QGOT3K_Rd7n25dbTojwyNTVgVPEiF8
 *
 * Einrichtung:
 * 1. Die Anmeldeliste (Google Sheet) im Projektordner öffnen.
 * 2. Erweiterungen > Apps Script, diesen Code einfügen, speichern.
 * 3. Bereitstellen > Neue Bereitstellung > Typ "Web-App"
 *    - Ausführen als: Ich
 *    - Zugriff: Jeder
 * 4. Die Web-App-URL (endet auf /exec) in index.html bei SCRIPT_URL eintragen.
 *
 * Optional: Wenn das Skript NICHT an das Sheet gebunden ist, SHEET_ID setzen
 * (die lange ID aus der Sheet-URL zwischen /d/ und /edit).
 */
const SHEET_ID = '1ZjBI5DcRXn6L8QGOT3K_Rd7n25dbTojwyNTVgVPEiF8';
const SHEET_NAME = 'Tabellenblatt1'; // Blatt der Anmeldeliste "AnmeldungWaldesruhestörung"

const COLUMNS = [
  ['timestamp',     'Zeitstempel'],
  ['name',          'Name'],
  ['ticket',        'Ticket'],
  ['food',          'Essen'],
  ['food_comment',  'Essen – Details'],
  ['arrival',       'Anreise'],
  ['ride_from',     'Mitfahrt von'],
  ['ride_day',      'Mitfahrt Tag'],
  ['accommodation', 'Übernachtung'],
  ['comments',      'Anmerkungen'],
  ['support',       'Unterstützung'],
  ['support_other', 'Unterstützung – Sonstiges'],
];

function getSheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(COLUMNS.map(c => c[1]));
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    const row = COLUMNS.map(([key]) => {
      if (key === 'timestamp') return new Date();
      const v = String(p[key] || '').slice(0, 2000);
      // Formel-Injection verhindern
      return /^[=+\-@]/.test(v) ? "'" + v : v;
    });
    getSheet_().appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Anmeldung läuft.');
}

/** Einmal manuell ausführen, um Tabellenblatt und Kopfzeile anzulegen. */
function setup() {
  getSheet_();
}
