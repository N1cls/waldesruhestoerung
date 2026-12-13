#!/usr/bin/env node
/**
 * Verschlüsselt den Inhalt hinter dem Passwort (oder entschlüsselt ihn zum Bearbeiten).
 *
 *   WRS_PASSWORD=... node tools/protect.mjs decrypt   # index.html -> private/protected.html + private/config.json
 *   WRS_PASSWORD=... node tools/protect.mjs encrypt   # private/*  -> index.html (Payload)
 *
 * private/ ist in .gitignore: der Klartext landet nie im (öffentlichen) Repo.
 * Verfahren: PBKDF2-SHA256 (Passwort -> Schlüssel) + AES-256-GCM, wie im Browser (Web Crypto).
 * Passwort wird wie auf der Seite behandelt: Leerzeichen am Rand weg, Kleinbuchstaben.
 */
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { webcrypto as crypto } from 'node:crypto';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const INDEX = join(root, 'index.html');
const PRIV = join(root, 'private');
const ITER = 300000;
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
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const plain = new TextEncoder().encode(JSON.stringify({ html, config }));
  const data = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await key(salt, ITER), plain);
  const payload = JSON.stringify({ v: 1, iter: ITER, salt: b64(salt), iv: b64(iv), data: b64(data) });
  writeFileSync(INDEX, index.replace(RE, (_, a, __, c) => a + payload + c));
  console.log(`index.html aktualisiert (${(data.byteLength / 1024).toFixed(1)} KB verschlüsselt).`);
} else {
  const p = JSON.parse(index.match(RE)[2]);
  let plain;
  try {
    plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(p.iv) }, await key(unb64(p.salt), p.iter), unb64(p.data));
  } catch {
    console.error('Falsches Passwort.'); process.exit(1);
  }
  const { html, config } = JSON.parse(new TextDecoder().decode(plain));
  mkdirSync(PRIV, { recursive: true });
  writeFileSync(join(PRIV, 'protected.html'), html);
  writeFileSync(join(PRIV, 'config.json'), JSON.stringify(config, null, 2) + '\n');
  console.log('Entschlüsselt nach private/protected.html und private/config.json');
}
