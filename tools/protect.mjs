#!/usr/bin/env node
/**
 * Verschlüsselt den Inhalt hinter dem Passwort (oder entschlüsselt ihn zum Bearbeiten).
 *
 *   WRS_PASSWORD=... node tools/protect.mjs decrypt   # index.html -> private/protected.html + private/config.json
 *   WRS_PASSWORD=... node tools/protect.mjs encrypt   # private/*  -> index.html (Payload)
 *
 * Musik (optional): private/music.mp3 wird beim encrypt mit demselben Schlüssel nach
 * assets/music.enc verschlüsselt (beim decrypt wieder zurück). Ohne die Datei gibt es keinen Player.
 *
 * private/ ist in .gitignore: der Klartext landet nie im (öffentlichen) Repo.
 * Verfahren: PBKDF2-SHA256 (Passwort -> Schlüssel) + AES-256-GCM, wie im Browser (Web Crypto).
 * Passwort wird wie auf der Seite behandelt: Leerzeichen am Rand weg, Kleinbuchstaben.
 */
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { webcrypto as crypto } from 'node:crypto';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const INDEX = join(root, 'index.html');
const PRIV = join(root, 'private');
const ITER = 300000;
const MUSIC_PLAIN = join(PRIV, 'music.mp3');
const MUSIC_ENC = join(root, 'assets', 'music.enc');
const MUSIC_SRC = 'assets/music.enc';
const RE = /(<script id="payload" type="application\/json">)([\s\S]*?)(<\/script>)/;

const mode = process.argv[2];
const password = (process.env.WRS_PASSWORD || '').trim().toLowerCase();
if (!['encrypt', 'decrypt'].includes(mode) || !password) {
  console.error('Aufruf: WRS_PASSWORD=<passwort> node tools/protect.mjs encrypt|decrypt');
  process.exit(1);
}

const b64 = buf => Buffer.from(buf).toString('base64');
const unb64 = s => new Uint8Array(Buffer.from(s, 'base64'));

async function key(salt, iter) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' },
    base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

const index = readFileSync(INDEX, 'utf8');
if (!RE.test(index)) { console.error('Payload-Block in index.html nicht gefunden.'); process.exit(1); }

if (mode === 'encrypt') {
  const html = readFileSync(join(PRIV, 'protected.html'), 'utf8');
  const config = JSON.parse(readFileSync(join(PRIV, 'config.json'), 'utf8'));
  // Gleiches Passwort wie bisher? Dann Salt behalten, damit die (große) Musikdatei nicht
  // bei jeder Textänderung neu verschlüsselt und committet werden muss.
  let salt = crypto.getRandomValues(new Uint8Array(16));
  let k = null;
  try {
    const old = JSON.parse(index.match(RE)[2]);
    const oldKey = await key(unb64(old.salt), old.iter);
    await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(old.iv) }, oldKey, unb64(old.data));
    if (old.iter === ITER) { salt = unb64(old.salt); k = oldKey; }
  } catch { /* neues Passwort: neuer Salt */ }
  if (!k) k = await key(salt, ITER);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const media = {};
  if (existsSync(MUSIC_PLAIN)) {
    const mp3 = readFileSync(MUSIC_PLAIN);
    let same = false;
    if (existsSync(MUSIC_ENC)) {
      try {
        const buf = readFileSync(MUSIC_ENC);
        const cur = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: buf.subarray(0, 12) }, k, buf.subarray(12));
        same = Buffer.from(cur).equals(mp3);
      } catch { /* anderer Schlüssel oder andere Datei */ }
    }
    if (!same) {
      // Datei = 12 Byte IV + verschlüsselte MP3
      const mIv = crypto.getRandomValues(new Uint8Array(12));
      const mData = await crypto.subtle.encrypt({ name: 'AES-GCM', iv: mIv }, k, mp3);
      writeFileSync(MUSIC_ENC, Buffer.concat([Buffer.from(mIv), Buffer.from(mData)]));
      console.log(`assets/music.enc aktualisiert (${(mData.byteLength / 1048576).toFixed(1)} MB).`);
    }
    media.music = { src: MUSIC_SRC, type: 'audio/mpeg' };
  } else if (existsSync(MUSIC_ENC)) {
    // Ohne private/music.mp3 würde die alte Datei nicht mehr zum neuen Schlüssel passen
    console.error('assets/music.enc gibt es, private/music.mp3 aber nicht. Erst "decrypt" ausführen (oder assets/music.enc löschen).');
    process.exit(1);
  }
  const plain = new TextEncoder().encode(JSON.stringify({ html, config, media }));
  const data = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, k, plain);
  const payload = JSON.stringify({ v: 1, iter: ITER, salt: b64(salt), iv: b64(iv), data: b64(data) });
  writeFileSync(INDEX, index.replace(RE, (_, a, __, c) => a + payload + c));
  console.log(`index.html aktualisiert (${(data.byteLength / 1024).toFixed(1)} KB verschlüsselt).`);
} else {
  const p = JSON.parse(index.match(RE)[2]);
  let plain;
  const k = await key(unb64(p.salt), p.iter);
  try {
    plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(p.iv) }, k, unb64(p.data));
  } catch {
    console.error('Falsches Passwort.'); process.exit(1);
  }
  const { html, config, media } = JSON.parse(new TextDecoder().decode(plain));
  mkdirSync(PRIV, { recursive: true });
  writeFileSync(join(PRIV, 'protected.html'), html);
  writeFileSync(join(PRIV, 'config.json'), JSON.stringify(config, null, 2) + '\n');
  console.log('Entschlüsselt nach private/protected.html und private/config.json');
  if (media && media.music && existsSync(MUSIC_ENC)) {
    const buf = readFileSync(MUSIC_ENC);
    const mp3 = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: buf.subarray(0, 12) }, k, buf.subarray(12));
    writeFileSync(MUSIC_PLAIN, Buffer.from(mp3));
    console.log('Musik entschlüsselt nach private/music.mp3');
  }
}
