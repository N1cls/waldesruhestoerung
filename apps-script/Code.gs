/**
 * Anmeldung "Haus Waldesruhestörung" -> Google Sheet "AnmeldungWaldesruhestörung"
 * https://docs.google.com/spreadsheets/d/1ZjBI5DcRXn6L8QGOT3K_Rd7n25dbTojwyNTVgVPEiF8
 *
 * Was das Skript macht:
 * - trägt jede Anmeldung als neue Zeile ein (Spalten werden über die Kopfzeile
 *   zugeordnet, die Reihenfolge der Spalten im Sheet ist also egal; fehlende
 *   Spalten wie "E-Mail" oder "Token" werden automatisch hinten angehängt)
 * - legt pro E-Mail-Adresse nur einen Eintrag an (ist sie schon da, meldet die Website
 *   "Du bist bereits angemeldet") und verhindert Doppel-Einträge bei erneutem Klick
 * - schickt eine Bestätigungsmail mit einem persönlichen Link, über den man die
 *   eigene Anmeldung später ändern kann (der Link enthält das "Token" aus dem Sheet)
 * - aktualisiert bei einer Änderung die bestehende Zeile (Spalte "Geändert")
 * - zählt die gebuchten Hotelzimmer: die Website zeigt, wie viele noch frei sind, und
 *   eine Buchung wird abgelehnt, wenn alle weg sind (Mitschläfer zählen nicht)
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

// Adresse der Website. Daraus wird der Änderungslink in der Mail gebaut.
// Bei einer eigenen Domain hier anpassen.
const SITE_URL = 'https://n1cls.github.io/waldesruhestoerung/';

// Absender-Name der Bestätigungsmail. Gesendet wird vom Google-Konto, dem das Skript gehört.
const MAIL_SENDER_NAME = 'Isi & Niclas';
const MAIL_SUBJECT = 'Du bist dabei: Haus Waldesruhestörung 🚀';
const MAIL_SUBJECT_UPDATE = 'Anmeldung geändert: Haus Waldesruhestörung ✏️';
const MAIL_SUBJECT_LINK = 'Dein Link zum Ändern: Haus Waldesruhestörung';

// Hotelzimmer: so viele gibt es insgesamt, und so viele davon können als
// Gruppenzimmer (bis 4 Personen) aufgebettet werden. Bei Bedarf hier ändern.
const HOTEL_ROOMS = 12;
const GROUP_ROOMS = 2;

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
  ['updated',       'Geändert'],
  ['token',         'Token'],
];

// Felder, die aus dem Formular kommen (und bei einer Änderung überschrieben werden)
const FORM_KEYS = ['name', 'email', 'food', 'food_comment', 'arrival', 'ride_from', 'ride_day',
  'arrival_day', 'accommodation', 'comments', 'support', 'support_other'];

const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const TOKEN_RE = /^[a-f0-9]{32}$/;

function getSheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

/** Liefert {map: {Überschrift: Spaltennummer}, width} und hängt fehlende Spalten hinten an. */
function ensureHeaders_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const added = [];
  COLUMNS.forEach(([, title]) => {
    if (headers.indexOf(title) === -1) {
      headers.push(title);
      added.push(title);
    }
  });
  if (added.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    // Das Token ist nur für den Änderungslink da: Spalte ausblenden, damit sie nicht stört.
    if (added.indexOf('Token') !== -1) sheet.hideColumns(headers.indexOf('Token') + 1);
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

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '').toLowerCase();
}

function editLink_(token) {
  return SITE_URL + '?edit=' + token;
}

/** Sucht value in der Spalte mit der Überschrift title. Gibt die Zeilennummer zurück oder 0. */
function findRow_(sheet, cols, title, value, ignoreCase) {
  const c = cols.map[title];
  if (!c || !value || sheet.getLastRow() < 2) return 0;
  const hit = sheet.getRange(2, c, sheet.getLastRow() - 1, 1)
    .createTextFinder(String(value)).matchCase(!ignoreCase).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

/** Liest eine Zeile als {feld: wert} (nach COLUMNS). */
function readRow_(sheet, cols, row) {
  const values = sheet.getRange(row, 1, 1, cols.width).getValues()[0];
  const out = {};
  COLUMNS.forEach(([key, title]) => {
    const c = cols.map[title];
    out[key] = c ? values[c - 1] : '';
  });
  return out;
}

function setMailStatus_(sheet, cols, row, ok) {
  if (cols.map['Bestätigung']) {
    sheet.getRange(row, cols.map['Bestätigung']).setValue(ok ? 'gesendet' : 'Fehler');
  }
}

function trySend_(p, token, kind) {
  try {
    sendConfirmation_(p, token, kind);
    return true;
  } catch (err) {
    console.error('Mail fehlgeschlagen: ' + err);
    return false;
  }
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'resend') return resendLink_(p.email);
  if (p.token) return updateEntry_(p);

  const email = String(p.email || '').trim();
  if (!p.name || !EMAIL_RE.test(email)) {
    return json_({ ok: false, error: 'Name oder E-Mail fehlt.' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let sheet, cols, row;
  const token = newToken_();
  try {
    sheet = getSheet_();
    cols = ensureHeaders_(sheet);

    // Doppelte Absendung (gleiche ID) erkennen
    if (findRow_(sheet, cols, 'ID', clean_(p.id), false)) return json_({ ok: true, duplicate: true, mail: true });

    // Ist diese E-Mail schon angemeldet? Dann keinen neuen Eintrag anlegen.
    if (findRow_(sheet, cols, 'E-Mail', email, true)) return json_({ ok: true, already: true });

    // Hotelzimmer noch frei?
    const full = roomCheck_(sheet, cols, p.accommodation, 0);
    if (full) return json_({ ok: false, full: full, rooms: roomStats_(sheet, cols, 0) });

    const values = new Array(cols.width).fill('');
    COLUMNS.forEach(([key, title]) => {
      const c = cols.map[title];
      if (!c) return;
      if (key === 'timestamp') values[c - 1] = new Date();
      else if (key === 'mail_status') values[c - 1] = 'wird gesendet';
      else if (key === 'token') values[c - 1] = token;
      else if (key === 'updated') values[c - 1] = '';
      else values[c - 1] = clean_(p[key]);
    });
    sheet.appendRow(values);
    row = sheet.getLastRow();
  } finally {
    lock.releaseLock();
  }

  // Bestätigungsmail (Fehler hier verhindern die Anmeldung nicht)
  const mailOk = trySend_(p, token, 'new');
  setMailStatus_(sheet, cols, row, mailOk);
  return json_({ ok: true, mail: mailOk });
}

/** Änderung über den persönlichen Link: überschreibt die bestehende Zeile. */
function updateEntry_(p) {
  const token = String(p.token || '').trim().toLowerCase();
  const email = String(p.email || '').trim();
  if (!TOKEN_RE.test(token)) return json_({ ok: false, error: 'notfound' });
  if (!p.name || !EMAIL_RE.test(email)) return json_({ ok: false, error: 'Name oder E-Mail fehlt.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let sheet, cols, row;
  try {
    sheet = getSheet_();
    cols = ensureHeaders_(sheet);
    row = findRow_(sheet, cols, 'Token', token, false);
    if (!row) return json_({ ok: false, error: 'notfound' });

    // Neue E-Mail gehört schon zu einer anderen Anmeldung?
    const other = findRow_(sheet, cols, 'E-Mail', email, true);
    if (other && other !== row) return json_({ ok: true, already: true });

    // Hotelzimmer noch frei? (die eigene bisherige Buchung zählt dabei nicht mit)
    const full = roomCheck_(sheet, cols, p.accommodation, row);
    if (full) return json_({ ok: false, full: full, rooms: roomStats_(sheet, cols, row) });

    const range = sheet.getRange(row, 1, 1, cols.width);
    const values = range.getValues()[0];
    FORM_KEYS.forEach(key => {
      const title = COLUMNS.find(c => c[0] === key)[1];
      const c = cols.map[title];
      if (c) values[c - 1] = clean_(p[key]);
    });
    if (cols.map['Geändert']) values[cols.map['Geändert'] - 1] = new Date();
    if (cols.map['Bestätigung']) values[cols.map['Bestätigung'] - 1] = 'wird gesendet';
    range.setValues([values]);
  } finally {
    lock.releaseLock();
  }

  const mailOk = trySend_(p, token, 'update');
  setMailStatus_(sheet, cols, row, mailOk);
  return json_({ ok: true, updated: true, mail: mailOk });
}

/** Schickt den Änderungslink (mit den aktuellen Angaben) nochmal an eine angemeldete Adresse. */
function resendLink_(rawEmail) {
  const email = String(rawEmail || '').trim();
  if (!EMAIL_RE.test(email)) return json_({ ok: false, error: 'E-Mail fehlt.' });

  // Höchstens eine Mail pro Adresse alle 10 Minuten
  const cache = CacheService.getScriptCache();
  const cacheKey = 'resend_' + Utilities.base64EncodeWebSafe(email.toLowerCase());
  if (cache.get(cacheKey)) return json_({ ok: true, sent: true });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let data, token;
  try {
    const sheet = getSheet_();
    const cols = ensureHeaders_(sheet);
    const row = findRow_(sheet, cols, 'E-Mail', email, true);
    if (!row) return json_({ ok: true, sent: false });
    data = readRow_(sheet, cols, row);
    token = String(data.token || '').trim().toLowerCase();
    if (!TOKEN_RE.test(token)) { // ältere Anmeldungen haben noch kein Token
      token = newToken_();
      sheet.getRange(row, cols.map['Token']).setValue(token);
    }
  } finally {
    lock.releaseLock();
  }

  const ok = trySend_(data, token, 'link');
  if (ok) cache.put(cacheKey, '1', 600);
  return json_({ ok: ok, sent: ok });
}

function esc_(s) {
  return String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

function sendConfirmation_(p, token, kind) {
  const rows = [
    ['Anreise am', p.arrival_day],
    ['Essen', p.food + (p.food_comment ? ' (' + p.food_comment + ')' : '')],
    ['Anreise', p.arrival + (p.ride_from ? ' – ab ' + p.ride_from : '')],
    ['Übernachtung', p.accommodation],
    ['Unterstützung', [p.support, p.support_other].filter(String).join(' – ')],
    ['Anmerkungen', p.comments],
  ].filter(r => r[1]);

  const intro = {
    new: 'schön, dass du dabei bist! Deine Anmeldung für Haus Waldesruhestörung ist bei uns angekommen.',
    update: 'deine Änderungen sind gespeichert. So sieht deine Anmeldung für Haus Waldesruhestörung jetzt aus:',
    link: 'hier ist dein persönlicher Link, um deine Anmeldung für Haus Waldesruhestörung zu ändern. Aktuell haben wir von dir:',
  }[kind] || '';
  const subject = { new: MAIL_SUBJECT, update: MAIL_SUBJECT_UPDATE, link: MAIL_SUBJECT_LINK }[kind] || MAIL_SUBJECT;
  const link = editLink_(token);

  const plain =
    'Hallo ' + p.name + ',\n\n' + intro + '\n\n' +
    rows.map(r => r[0] + ': ' + r[1]).join('\n') +
    '\n\nWenn sich etwas ändert, kannst du deine Anmeldung hier anpassen:\n' + link +
    '\n(Der Link gehört nur dir, bitte nicht weitergeben.)' +
    '\n\nWir sehen uns im Juni!\nIsi & Niclas';

  const html =
    '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.55;color:#1a0630">' +
    '<p>Hallo ' + esc_(p.name) + ',</p>' +
    '<p>' + esc_(intro).replace('Haus Waldesruhestörung', '<b>Haus Waldesruhestörung</b>') + '</p>' +
    '<table style="border-collapse:collapse;margin:12px 0">' +
    rows.map(r => '<tr><td style="padding:4px 14px 4px 0;color:#6b5a8a;vertical-align:top">' + esc_(r[0]) +
      '</td><td style="padding:4px 0">' + esc_(r[1]) + '</td></tr>').join('') +
    '</table>' +
    '<p>Wenn sich etwas ändert, kannst du deine Anmeldung jederzeit anpassen:</p>' +
    '<p><a href="' + esc_(link) + '" style="display:inline-block;background:#ff2d95;color:#ffffff;text-decoration:none;' +
    'font-weight:bold;padding:11px 20px;border-radius:999px">Anmeldung ändern ✏️</a></p>' +
    '<p style="font-size:12px;color:#6b5a8a">Der Link gehört nur dir, bitte nicht weitergeben.</p>' +
    '<p>Wir sehen uns im Juni!<br><b>Isi &amp; Niclas</b></p></div>';

  MailApp.sendEmail({
    to: String(p.email).trim(),
    subject: subject,
    body: plain,
    htmlBody: html,
    name: MAIL_SENDER_NAME,
  });
}

/**
 * GET-Aufrufe der Website:
 *  ?check=<email>  -> prüft, ob die E-Mail schon in der Liste steht ({exists: true|false})
 *  ?edit=<token>   -> liefert die Angaben zu einem Änderungslink ({found, data})
 *  ?rooms=1        -> freie Hotelzimmer ({rooms: {left, total, groupLeft, groupTotal}});
 *                     mit &token=<token> zählt die eigene Buchung nicht mit
 *  sonst           -> nur "aufwecken" beim Öffnen des Formulars
 */
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.edit) return getEntry_(q.edit);
  if (q.rooms) return getRooms_(q.token);
  const check = String(q.check || '').trim();
  if (!check) return json_({ ok: true });
  return json_({ ok: true, exists: emailExists_(check) });
}

function getEntry_(rawToken) {
  const token = String(rawToken || '').trim().toLowerCase();
  if (!TOKEN_RE.test(token)) return json_({ ok: true, found: false });
  const sheet = getSheet_();
  const cols = ensureHeaders_(sheet);
  const row = findRow_(sheet, cols, 'Token', token, false);
  if (!row) return json_({ ok: true, found: false });
  const all = readRow_(sheet, cols, row);
  const data = {};
  FORM_KEYS.forEach(k => { data[k] = String(all[k] == null ? '' : all[k]); });
  return json_({ ok: true, found: true, data: data });
}

function emailExists_(email) {
  const sheet = getSheet_();
  const cols = ensureHeaders_(sheet);
  return !!findRow_(sheet, cols, 'E-Mail', String(email).trim(), true);
}

/* ---------- Hotelzimmer ----------
 * Spalte "Übernachtung" enthält z. B.
 *   "Hotel · 2 Nächte (120 €) · Doppelzimmer"   -> Buchung, zählt
 *   "Hotel · schläft mit bei: Anna"             -> Mitschläfer, zählt nicht
 *   "Hotelzimmer (120 €)"                       -> ältere Buchung, zählt
 */
function isRoomBooking_(acc) {
  acc = String(acc || '');
  return acc.indexOf('Hotel') === 0 && acc.indexOf('schläft mit bei') === -1;
}

function isGroupBooking_(acc) {
  return isRoomBooking_(acc) && String(acc).indexOf('Gruppenzimmer') !== -1;
}

/** Freie Zimmer; exceptRow (Zeilennummer) wird nicht mitgezählt. */
function roomStats_(sheet, cols, exceptRow) {
  let booked = 0, group = 0;
  const c = cols.map['Übernachtung'];
  if (c && sheet.getLastRow() >= 2) {
    sheet.getRange(2, c, sheet.getLastRow() - 1, 1).getValues().forEach((r, i) => {
      if (i + 2 === exceptRow) return;
      if (isRoomBooking_(r[0])) booked++;
      if (isGroupBooking_(r[0])) group++;
    });
  }
  const left = Math.max(0, HOTEL_ROOMS - booked);
  // Gruppenzimmer gehören zu den Zimmern insgesamt: sind alle weg, gibt es auch keins mehr
  const groupLeft = Math.min(left, Math.max(0, GROUP_ROOMS - group));
  return { left: left, total: HOTEL_ROOMS, groupLeft: groupLeft, groupTotal: GROUP_ROOMS };
}

/** '' wenn die Übernachtung so geht, sonst 'hotel' (alle Zimmer weg) oder 'group'. */
function roomCheck_(sheet, cols, accommodation, exceptRow) {
  if (!isRoomBooking_(accommodation)) return '';
  const stats = roomStats_(sheet, cols, exceptRow);
  if (stats.left <= 0) return 'hotel';
  if (isGroupBooking_(accommodation) && stats.groupLeft <= 0) return 'group';
  return '';
}

function getRooms_(rawToken) {
  const sheet = getSheet_();
  const cols = ensureHeaders_(sheet);
  const token = String(rawToken || '').trim().toLowerCase();
  const own = TOKEN_RE.test(token) ? findRow_(sheet, cols, 'Token', token, false) : 0;
  return json_({ ok: true, rooms: roomStats_(sheet, cols, own) });
}

/** Einmal manuell ausführen: legt fehlende Spalten an und fragt die Mail-Berechtigung ab. */
function setup() {
  ensureHeaders_(getSheet_());
  console.log('Mail-Kontingent heute noch: ' + MailApp.getRemainingDailyQuota());
}
