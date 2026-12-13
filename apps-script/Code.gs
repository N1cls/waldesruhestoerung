/**
 * Anmeldung "Haus Waldesruhestörung" -> Google Sheet "AnmeldungWaldesruhestörung"
 * https://docs.google.com/spreadsheets/d/1ZjBI5DcRXn6L8QGOT3K_Rd7n25dbTojwyNTVgVPEiF8
 *
 * Was das Skript macht:
 * - trägt jede Anmeldung als neue Zeile ein (Spalten werden über die Kopfzeile
 *   zugeordnet, die Reihenfolge der Spalten im Sheet ist also egal; fehlende
 *   Spalten wie "E-Mail" oder "ID" werden automatisch hinten angehängt)
 * - legt pro E-Mail-Adresse nur einen Eintrag an (ist sie schon da, meldet die Website
 *   "Du bist bereits angemeldet") und verhindert Doppel-Einträge bei erneutem Klick
 * - schickt eine Bestätigungsmail an die angegebene Adresse
 * - antwortet der Website mit {ok:true}, damit sie sicher "angemeldet" anzeigen kann
 *
 * Aktualisieren (die URL der Web-App bleibt dabei gleich):
 * 1. Im Sheet: Erweiterungen > Apps Script, den alten Code komplett durch diesen ersetzen, speichern.
 * 2. Einmal oben die Funktion "setup" auswählen und "Ausführen" klicken.
 *    Google fragt dann nach der Berechtigung, E-Mails in deinem Namen zu senden -> erlauben.
 * 3. Bereitstellen > Bereitstellungen verwalten > Stift-Symbol > Version: "Neue Version" > Bereitstellen.
 *    (NICHT "Neue Bereitstellung", sonst ändert sich die URL.)
 */
const SHEET_ID = '1ZjBI5DcRXn6L8QGOT3K_Rd7n25dbTojwyNTVgVPEiF8';
const SHEET_NAME = 'Tabellenblatt1';

// Absender-Name der Bestätigungsmail. Gesendet wird vom Google-Konto, dem das Skript gehört.
const MAIL_SENDER_NAME = 'Isi & Niclas';
const MAIL_SUBJECT = 'Du bist dabei: Haus Waldesruhestörung 🚀';

// Formularfeld -> Spaltenüberschrift im Sheet
const COLUMNS = [
  ['timestamp',     'Zeitstempel'],
  ['name',          'Name'],
  ['food',          'Essen'],
  ['food_comment',  'Essen – Details'],
  ['arrival',       'Anreise'],
  ['ride_from',     'Mitfahrt von'],
  ['ride_day',      'Mitfahrt Tag'],
  ['arrival_day',   'Anreisetag'],
  ['accommodation', 'Übernachtung'],
  ['comments',      'Anmerkungen'],
  ['support',       'Unterstützung'],
  ['support_other', 'Unterstützung – Sonstiges'],
  ['email',         'E-Mail'],
  ['mail_status',   'Bestätigung'],
  ['id',            'ID'],
];

function getSheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

/** Liefert {Überschrift: Spaltennummer} und hängt fehlende Spalten hinten an. */
function ensureHeaders_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  let changed = false;
  COLUMNS.forEach(([, title]) => {
    if (headers.indexOf(title) === -1) {
      headers.push(title);
      changed = true;
    }
  });
  if (changed) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  const map = {};
  headers.forEach((h, i) => { if (h) map[h] = i + 1; });
  return { map, width: headers.length };
}

function clean_(v) {
  v = String(v == null ? '' : v).trim().slice(0, 2000);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // Formel-Injection verhindern
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  const email = String(p.email || '').trim();
  if (!p.name || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) {
    return json_({ ok: false, error: 'Name oder E-Mail fehlt.' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let sheet, cols, row;
  try {
    sheet = getSheet_();
    cols = ensureHeaders_(sheet);

    // Doppelte Absendung (gleiche ID) erkennen
    const id = clean_(p.id);
    if (id && cols.map['ID'] && sheet.getLastRow() > 1) {
      const hit = sheet.getRange(2, cols.map['ID'], sheet.getLastRow() - 1, 1)
        .createTextFinder(id).matchEntireCell(true).findNext();
      if (hit) return json_({ ok: true, duplicate: true, mail: true });
    }

    // Ist diese E-Mail schon angemeldet? Dann keinen neuen Eintrag anlegen.
    if (emailExists_(email)) return json_({ ok: true, already: true });

    const values = new Array(cols.width).fill('');
    COLUMNS.forEach(([key, title]) => {
      const c = cols.map[title];
      if (!c) return;
      if (key === 'timestamp') values[c - 1] = new Date();
      else if (key === 'mail_status') values[c - 1] = 'wird gesendet';
      else values[c - 1] = clean_(p[key]);
    });
    sheet.appendRow(values);
    row = sheet.getLastRow();
  } finally {
    lock.releaseLock();
  }

  // Bestätigungsmail (Fehler hier verhindern die Anmeldung nicht)
  let mailOk = false;
  try {
    sendConfirmation_(p);
    mailOk = true;
  } catch (err) {
    console.error('Mail fehlgeschlagen: ' + err);
  }
  if (cols.map['Bestätigung']) {
    sheet.getRange(row, cols.map['Bestätigung']).setValue(mailOk ? 'gesendet' : 'Fehler');
  }

  return json_({ ok: true, mail: mailOk });
}

function esc_(s) {
  return String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

function sendConfirmation_(p) {
  const rows = [
    ['Anreise am', p.arrival_day],
    ['Essen', p.food + (p.food_comment ? ' (' + p.food_comment + ')' : '')],
    ['Anreise', p.arrival + (p.ride_from ? ' – ab ' + p.ride_from : '')],
    ['Übernachtung', p.accommodation],
    ['Unterstützung', [p.support, p.support_other].filter(String).join(' – ')],
    ['Anmerkungen', p.comments],
  ].filter(r => r[1]);

  const plain =
    'Hallo ' + p.name + ',\n\n' +
    'schön, dass du dabei bist! Deine Anmeldung für Haus Waldesruhestörung ist bei uns angekommen.\n\n' +
    rows.map(r => r[0] + ': ' + r[1]).join('\n') +
    '\n\nWenn sich etwas ändert, antworte einfach auf diese Mail.\n\nWir sehen uns im Juni!\nIsi & Niclas';

  const html =
    '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.55;color:#1a0630">' +
    '<p>Hallo ' + esc_(p.name) + ',</p>' +
    '<p>schön, dass du dabei bist! Deine Anmeldung für <b>Haus Waldesruhestörung</b> ist bei uns angekommen.</p>' +
    '<table style="border-collapse:collapse;margin:12px 0">' +
    rows.map(r => '<tr><td style="padding:4px 14px 4px 0;color:#6b5a8a;vertical-align:top">' + esc_(r[0]) +
      '</td><td style="padding:4px 0">' + esc_(r[1]) + '</td></tr>').join('') +
    '</table>' +
    '<p>Wenn sich etwas ändert, antworte einfach auf diese Mail.</p>' +
    '<p>Wir sehen uns im Juni!<br><b>Isi &amp; Niclas</b></p></div>';

  MailApp.sendEmail({
    to: String(p.email).trim(),
    subject: MAIL_SUBJECT,
    body: plain,
    htmlBody: html,
    name: MAIL_SENDER_NAME,
  });
}

/**
 * GET-Aufrufe der Website:
 *  ?check=<email>  -> prüft, ob die E-Mail schon in der Liste steht ({exists: true|false})
 *  sonst           -> nur "aufwecken" beim Öffnen des Formulars
 */
function doGet(e) {
  const check = String((e && e.parameter && e.parameter.check) || '').trim();
  if (!check) return json_({ ok: true });
  return json_({ ok: true, exists: emailExists_(check) });
}

function emailExists_(email) {
  const sheet = getSheet_();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const col = headers.indexOf('E-Mail') + 1;
  if (!col || sheet.getLastRow() < 2) return false;
  return !!sheet.getRange(2, col, sheet.getLastRow() - 1, 1)
    .createTextFinder(email).matchCase(false).matchEntireCell(true).findNext();
}

/** Einmal manuell ausführen: legt fehlende Spalten an und fragt die Mail-Berechtigung ab. */
function setup() {
  ensureHeaders_(getSheet_());
  console.log('Mail-Kontingent heute noch: ' + MailApp.getRemainingDailyQuota());
}
