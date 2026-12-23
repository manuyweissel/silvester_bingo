/**
 * Silvester-Bingo: Backend im Google Sheet.
 * Namen, Ideen, Karten und Codes stehen nur im Sheet, nie hier im Code.
 * @OnlyCurrentDoc
 */

const SEITE = 'https://manuyweissel.github.io/silvester_bingo/';
const GENERELL = 'Generell';
const FELDER = 24;
const MIN_TEXT = 3;
const MAX_TEXT = 80;

// ---------- Reine Logik (wird von test.js geprüft) ----------

/** Kommt der Name als eigenes Wort im Text vor? Auch "Tims", aber nicht "Stimmung". */
function nennt(text, name) {
  const woerter = s => ' ' + s.toLowerCase().split(/[^\p{L}\p{N}]+/u).filter(Boolean).join(' ');
  const t = woerter(text) + ' ';
  const n = woerter(name);
  return t.includes(n + ' ') || t.includes(n + 's ');
}

/** Text fürs Kartenfeld: Name davor, falls er im Text fehlt. */
function beschriftung(idee) {
  return idee.ueber === GENERELL || nennt(idee.text, idee.ueber)
    ? idee.text
    : idee.ueber + ': ' + idee.text;
}

function mische(liste) {
  const a = liste.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

/** Eine Karte pro Name, ohne Ideen über die Person selbst. Wirft bei unlösbaren Eingaben. */
function zieheKarten(ideen, namen) {
  if (!namen.length) throw new Error('Im Tab "Namen" steht noch niemand.');
  if (new Set(namen).size < namen.length) throw new Error('Im Tab "Namen" kommt ein Name doppelt vor.');

  const unbekannt = [...new Set(ideen.map(i => i.ueber))].filter(u => u !== GENERELL && !namen.includes(u));
  if (unbekannt.length) {
    throw new Error('Im Tab "Ideen" stehen Namen, die im Tab "Namen" fehlen: ' + unbekannt.join(', '));
  }

  const gesehen = new Set();
  const pool = [];
  ideen.forEach(idee => {
    const feld = beschriftung(idee);
    if (gesehen.has(feld.toLowerCase())) return;
    gesehen.add(feld.toLowerCase());
    pool.push({ ueber: idee.ueber, text: idee.text, feld: feld, benutzt: 0 });
  });

  const erlaubt = name => pool.filter(i => i.ueber !== name && !nennt(i.text, name));

  const zuWenig = namen.filter(n => erlaubt(n).length < FELDER);
  if (zuWenig.length) {
    throw new Error('Zu wenige Ideen (' + FELDER + ' nötig) für: ' +
      zuWenig.map(n => n + ' (' + erlaubt(n).length + ')').join(', '));
  }

  return namen.map(name => {
    // Erst mischen, dann stabil nach Nutzung sortieren: seltene Ideen zuerst, Gleichstand zufällig.
    const gezogen = mische(erlaubt(name)).sort((a, b) => a.benutzt - b.benutzt).slice(0, FELDER);
    gezogen.forEach(i => i.benutzt++);
    return { name: name, felder: mische(gezogen).map(i => i.feld) };
  });
}

/** Prüft eine Einsendung und gibt die bereinigte Idee zurück. */
function pruefeIdee(eingabe, einstellungen, namen, jetzt) {
  if (!einstellungen.gruppe || eingabe.code !== einstellungen.gruppe) {
    throw new Error('Der Link ist ungültig. Bitte nimm den Link aus der Gruppe.');
  }
  if (!istOffen(einstellungen, jetzt)) throw new Error('Der Einsendeschluss ist leider vorbei.');
  if (eingabe.ueber !== GENERELL && !namen.includes(eingabe.ueber)) {
    throw new Error('Bitte wähle aus, um wen es geht.');
  }
  const text = String(eingabe.text || '').replace(/\s+/g, ' ').trim();
  if (text.length < MIN_TEXT || text.length > MAX_TEXT) {
    throw new Error('Die Idee muss ' + MIN_TEXT + ' bis ' + MAX_TEXT + ' Zeichen lang sein.');
  }
  return { ueber: eingabe.ueber, text: text };
}

/** Ohne gültiges Datum im Sheet gibt es keinen Einsendeschluss. */
function istOffen(einstellungen, jetzt) {
  const s = einstellungen.schluss;
  return !(s && typeof s.getTime === 'function') || jetzt.getTime() <= s.getTime();
}

// ---------- Sheet ----------

function tab(name) {
  const t = SpreadsheetApp.getActive().getSheetByName(name);
  if (!t) throw new Error('Der Tab "' + name + '" fehlt. Bitte einmal "einrichten" ausführen.');
  return t;
}

/** Alle Zeilen ohne Kopfzeile, als getrimmte Texte. */
function zeilen(name) {
  return tab(name).getDataRange().getDisplayValues().slice(1).map(z => z.map(w => w.trim()));
}

function leseNamen() {
  return zeilen('Namen').map(z => z[0]).filter(Boolean);
}

function leseEinstellungen() {
  const t = tab('Einstellungen');
  return {
    gruppe: t.getRange('B1').getDisplayValue().trim(),
    druck: t.getRange('B2').getDisplayValue().trim(),
    schluss: t.getRange('B3').getValue(),
  };
}

// Apostroph davor = reiner Text. Sonst würde "=1+1" als Formel ausgeführt und "10/12" zum Datum.
const alsText = s => "'" + s;

const schluessel = buchstabe => buchstabe + Utilities.getUuid().replace(/-/g, '').slice(0, 16);

// ---------- Web-App ----------

function antworte(arbeit) {
  let ergebnis;
  try {
    ergebnis = arbeit();
  } catch (e) {
    ergebnis = { fehler: e.message };
  }
  return ContentService.createTextOutput(JSON.stringify(ergebnis)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return antworte(() => {
    const p = e.parameter;
    const alsKarte = z => ({ name: z[0], felder: z.slice(3, 3 + FELDER) });

    if (p.karte) {
      const zeile = zeilen('Karten').find(z => z[1] === p.karte);
      if (zeile) return alsKarte(zeile);
    } else {
      const einstellungen = leseEinstellungen();
      if (p.druck && p.druck === einstellungen.druck) return { karten: zeilen('Karten').filter(z => z[1]).map(alsKarte) };
      if (p.code && p.code === einstellungen.gruppe) {
        return { namen: leseNamen(), offen: istOffen(einstellungen, new Date()) };
      }
    }
    throw new Error('Der Link ist ungültig.');
  });
}

function doPost(e) {
  return antworte(() => {
    const idee = pruefeIdee(JSON.parse(e.postData.contents), leseEinstellungen(), leseNamen(), new Date());
    tab('Ideen').appendRow([idee.ueber, idee.text].map(alsText));
    return { ok: true };
  });
}

// ---------- Menü im Sheet ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Bingo')
    .addItem('Karten erzeugen', 'kartenErzeugen')
    .addItem('Einrichten', 'einrichten')
    .addToUi();
}

/** Legt fehlende Tabs an. Vorhandene bleiben unberührt, mehrfaches Ausführen schadet nicht. */
function einrichten() {
  const datei = SpreadsheetApp.getActive();
  datei.setSpreadsheetTimeZone('Europe/Berlin');
  const vorlagen = {
    Einstellungen: [
      ['Gruppen-Code', schluessel('g')],
      ['Druck-Code (geheim)', schluessel('d')],
      ['Einsendeschluss', Utilities.parseDate('2026-12-27 23:59', 'Europe/Berlin', 'yyyy-MM-dd HH:mm')],
      ['Link für die Gruppe', '="' + SEITE + '#code="&B1'],
      ['Link zum Drucken (geheim)', '="' + SEITE + 'karte.html#druck="&B2'],
    ],
    Namen: [['Name']],
    Ideen: [['Über wen', 'Text']],
    Karten: [['Name', 'Schlüssel', 'Handy-Link']],
  };
  Object.keys(vorlagen).forEach(name => {
    if (datei.getSheetByName(name)) return;
    const inhalt = vorlagen[name];
    const t = datei.insertSheet(name, datei.getNumSheets());
    t.getRange(1, 1, inhalt.length, inhalt[0].length).setValues(inhalt);
    if (name === 'Einstellungen') {
      t.getRange('B3').setNumberFormat('dd.mm.yyyy hh:mm');
      t.setColumnWidth(1, 200).setColumnWidth(2, 560);
    } else {
      t.setFrozenRows(1);
    }
  });
}

function kartenErzeugen() {
  const ui = SpreadsheetApp.getUi();
  const ziel = tab('Karten');
  if (ziel.getLastRow() > 1) {
    const antwort = ui.alert('Es gibt schon Karten. Neu erzeugen?',
      'Alle bisherigen Handy-Links und Ausdrucke gelten dann nicht mehr.', ui.ButtonSet.YES_NO);
    if (antwort !== ui.Button.YES) return;
  }

  let karten;
  try {
    const ideen = zeilen('Ideen').filter(z => z[1]).map(z => ({ ueber: z[0] || GENERELL, text: z[1] }));
    karten = zieheKarten(ideen, leseNamen());
  } catch (e) {
    ui.alert('Karten wurden nicht erzeugt', e.message, ui.ButtonSet.OK);
    return;
  }

  const kopf = ['Name', 'Schlüssel', 'Handy-Link'].concat(Array.from({ length: FELDER }, (_, i) => 'Feld ' + (i + 1)));
  const inhalt = karten.map(k => {
    const s = schluessel('k');
    return [k.name, s, SEITE + 'karte.html#karte=' + s].concat(k.felder).map(alsText);
  });
  ziel.clearContents();
  ziel.getRange(1, 1, inhalt.length + 1, kopf.length).setValues([kopf].concat(inhalt));
  ui.alert(karten.length + ' Karten erzeugt', 'Den Link zum Drucken findest du im Tab "Einstellungen".', ui.ButtonSet.OK);
}
