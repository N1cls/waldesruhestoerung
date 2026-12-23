# Haus Waldesruhestörung – Einladung & Anmeldung

Statische Seite (`index.html`) mit Passwortschutz und Anmeldeformular. Die Anmeldungen landen über ein
Google Apps Script (`apps-script/Code.gs`) im Sheet „AnmeldungWaldesruhestörung“; jede Anmeldung bekommt
eine Bestätigungsmail.

## Aufbau

- `index.html` – öffentliche Hülle: Design, Hintergrund, Passwortabfrage und der **verschlüsselte** Inhalt
  (Infos, Formular, Danke-Seite, Script-URL) im Block `<script id="payload">`.
- `assets/` – Bilder (WebP, für Handy und Desktop in passender Größe).
- `apps-script/Code.gs` – Code für Erweiterungen → Apps Script im Sheet.
- `tools/protect.mjs` – ver-/entschlüsselt den Inhalt.

## Passwortschutz

Das Passwort steht nirgends im Quelltext. Der geschützte Inhalt ist mit AES-256-GCM verschlüsselt, der
Schlüssel wird im Browser per PBKDF2 aus dem Passwort abgeleitet. Ohne Passwort ist der Inhalt nicht lesbar.
Groß-/Kleinschreibung und Leerzeichen am Rand spielen beim Passwort keine Rolle.
Nach dem ersten Entsperren merkt sich das Gerät den Schlüssel (localStorage).

Hinweis: Bilder in `assets/` sind nicht verschlüsselt.

## Inhalte bearbeiten (Node.js ≥ 18)

```bash
WRS_PASSWORD='<passwort>' node tools/protect.mjs decrypt   # -> private/protected.html + private/config.json
# private/protected.html bearbeiten (Texte, Formular), private/config.json enthält die Script-URL
WRS_PASSWORD='<passwort>' node tools/protect.mjs encrypt   # -> schreibt den neuen Payload in index.html
```

`private/` steht in `.gitignore` und darf nicht committet werden.

**Musik:** Liegt beim `encrypt` eine Datei `private/music.mp3` vor, wird sie mit demselben Passwort nach
`assets/music.enc` verschlüsselt und auf der Seite abgespielt (startet beim Tippen auf „Let's Go“ bzw. beim
ersten Tippen, Button unten rechts zum Stummschalten). `decrypt` stellt `private/music.mp3` wieder her.
Track tauschen: neue MP3 als `private/music.mp3` ablegen, `encrypt`. Musik entfernen: `assets/music.enc`
und `private/music.mp3` löschen, `encrypt`.
Passwort ändern: mit dem alten Passwort `decrypt`, dann mit dem neuen `encrypt`.

## Anmeldung ändern

Jede Bestätigungsmail enthält einen persönlichen Link (`…/?edit=<token>`). Er öffnet das Formular mit den
bisherigen Angaben; beim Speichern wird die bestehende Zeile im Sheet überschrieben (Spalte „Geändert“).
Das Token steht in der ausgeblendeten Spalte „Token“. Wer schon angemeldet ist, kann sich den Link auf der
Website nochmal schicken lassen. Die Adresse der Website steht in `SITE_URL` oben in `apps-script/Code.gs`.

## Hotelzimmer

Im Formular legt die erste Person ein Zimmer an (Doppel-, Familien- oder Gruppenzimmer, 1 oder 2 Nächte).
Alle anderen sehen dieses Zimmer unter „Oder zu jemandem ins Zimmer“ mit Vorname und erstem Buchstaben des Nachnamens („Jan L.“) und freien Plätzen
und tippen es an. Doppel- und Familienzimmer haben 2 Plätze (das Beistellbett ist fürs Kind, Kinder melden
sich nicht extra an), Gruppenzimmer 4. Volle Zimmer verschwinden aus der Liste.

Das Script vergibt die Zimmernummer. Alle im selben Zimmer haben in der Spalte „Übernachtung“ denselben
Text, z. B. `Hotel · Zimmer 3 · Gruppenzimmer · 2 Nächte`. Wie viele Zimmer und Gruppenzimmer es gibt, steht
in `HOTEL_ROOMS` und `GROUP_ROOMS` oben in `apps-script/Code.gs`. Wer im Sheet einen Eintrag löscht oder auf
„Zelt“ ändert, gibt den Platz wieder frei; ein Zimmer ist frei, sobald niemand mehr drin steht.

## Fahrplan

Der Button „Fahrplan“ unten links öffnet den Fahrplan. Pflege in `private/protected.html` unter „FAHRPLAN“
(Erklärung steht dort im Kommentar). Zum Ausprobieren einer Uhrzeit: `?jetzt=2027-06-25T21:30` an die Adresse hängen.

## Apps Script aktualisieren

Siehe Kommentar oben in `apps-script/Code.gs`. Wichtig: beim Bereitstellen die bestehende Bereitstellung
mit „Neue Version“ bearbeiten, dann bleibt die URL gleich.
