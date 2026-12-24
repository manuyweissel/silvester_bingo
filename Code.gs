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
const MAX_NAME = 20;

// ---------- Reine Logik (wird von test.js geprüft) ----------

/** Für Vergleiche: Kleinschreibung ohne Akzente, damit "Manu" auch "Manú" findet. */
const schlicht = s => s.toLowerCase().normalize('NFD').replace(/\p{M}/gu, '');

/** Kommt der Name als eigenes Wort im Text vor? Auch "Tims", aber nicht "Stimmung". */
function nennt(text, name) {
  const woerter = s => ' ' + schlicht(s).split(/[^\p{L}\p{N}]+/u).filter(Boolean).join(' ');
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

/** Bereinigt einen neu eingetippten Namen. Gibt es ihn schon (egal ob groß, klein oder ohne Akzent), zählt der vorhandene. */
function pruefeName(eingabe, namen) {
  const name = String(eingabe || '').replace(/\s+/g, ' ').trim();
  const bekannt = [GENERELL].concat(namen).find(n => schlicht(n) === schlicht(name));
  if (bekannt) return bekannt;
  if (name.length < 2 || name.length > MAX_NAME || !/\p{L}/u.test(name)) {
    throw new Error('Der Name muss 2 bis ' + MAX_NAME + ' Zeichen lang sein.');
  }
  return name;
}

/** Prüft eine Einsendung und gibt die bereinigte Idee zurück. */
function pruefeIdee(eingabe, einstellungen, namen, jetzt) {
  if (!einstellungen.gruppe || eingabe.code !== einstellungen.gruppe) {
    throw new Error('Der Link ist ungültig. Bitte nimm den Link aus der Gruppe.');
  }
  if (!istOffen(einstellungen, jetzt)) throw new Error('Der Einsendeschluss ist leider vorbei.');
  const ueber = eingabe.neu === true ? pruefeName(eingabe.ueber, namen) : eingabe.ueber;
  if (eingabe.neu !== true && ueber !== GENERELL && !namen.includes(ueber)) {
    throw new Error('Bitte wähle aus, um wen es geht.');
  }
  const text = String(eingabe.text || '').replace(/\s+/g, ' ').trim();
  if (text.length < MIN_TEXT || text.length > MAX_TEXT) {
    throw new Error('Die Idee muss ' + MIN_TEXT + ' bis ' + MAX_TEXT + ' Zeichen lang sein.');
  }
  return { ueber: ueber, text: text };
}

/** Ohne gültiges Datum im Sheet gibt es keinen Einsendeschluss. */
function istOffen(einstellungen, jetzt) {
  const s = einstellungen.schluss;
  return !(s && typeof s.getTime === 'function') || jetzt.getTime() <= s.getTime();
}

/** Nach dem Einsendeschluss braucht es neue Karten. Die von davor waren nur zur Probe. */
function kartenFehlen(einstellungen, jetzt) {
  return !istOffen(einstellungen, jetzt) && !(einstellungen.erzeugt > einstellungen.schluss);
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

function leseIdeen() {
  return zeilen('Ideen').filter(z => z[1]).map(z => ({ ueber: z[0] || GENERELL, text: z[1] }));
}

function leseEinstellungen() {
  const t = tab('Einstellungen');
  return {
    gruppe: t.getRange('B1').getDisplayValue().trim(),
    druck: t.getRange('B2').getDisplayValue().trim(),
    schluss: t.getRange('B3').getValue(),
    erzeugt: t.getRange('B6').getValue(), // trägt schreibeKarten() ein
  };
}

// Apostroph davor = reiner Text. Sonst würde "=1+1" als Formel ausgeführt und "10/12" zum Datum.
const alsText = s => "'" + s;

const schluessel = buchstabe => buchstabe + Utilities.getUuid().replace(/-/g, '').slice(0, 16);

// ---------- Karten ----------

function schreibeKarten() {
  const karten = zieheKarten(leseIdeen(), leseNamen());
  const kopf = ['Name', 'Schlüssel', 'Handy-Link'].concat(Array.from({ length: FELDER }, (_, i) => 'Feld ' + (i + 1)));
  const inhalt = karten.map(k => {
    const s = schluessel('k');
    return [k.name, s, SEITE + 'karte.html#karte=' + s].concat(k.felder).map(alsText);
  });
  const ziel = tab('Karten');
  ziel.clearContents();
  ziel.getRange(1, 1, inhalt.length + 1, kopf.length).setValues([kopf].concat(inhalt));
  tab('Einstellungen').getRange(6, 1, 1, 2).setValues([['Karten erzeugt am', new Date()]]).setNumberFormat('dd.mm.yyyy hh:mm');
  return karten.length;
}

/**
 * Erzeugt die Karten beim ersten Aufruf nach dem Einsendeschluss und sagt, ob welche entstanden sind.
 * Bewusst ohne Zeit-Auslöser: Der bräuchte eine zusätzliche Google-Freigabe.
 */
function kartenNachSchluss(einstellungen) {
  if (!kartenFehlen(einstellungen, new Date())) return false;
  const sperre = LockService.getScriptLock();
  sperre.waitLock(20000);
  try {
    const fehlen = kartenFehlen(leseEinstellungen(), new Date()); // Vielleicht war gerade jemand schneller.
    if (fehlen) schreibeKarten();
    SpreadsheetApp.flush();
    return fehlen;
  } finally {
    sperre.releaseLock();
  }
}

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
      if (p.druck && p.druck === einstellungen.druck) {
        kartenNachSchluss(einstellungen);
        return { karten: zeilen('Karten').filter(z => z[1]).map(alsKarte) };
      }
      if (p.code && p.code === einstellungen.gruppe) {
        // Klappt es nicht, erfahren das nicht die Gäste, sondern du: beim Öffnen des Sheets und beim Drucken.
        try { kartenNachSchluss(einstellungen); } catch (e) { console.warn(e.message); }
        const { schluss } = einstellungen;
        return { namen: leseNamen(), offen: istOffen(einstellungen, new Date()), schluss, neueNamen: true, anzahl: leseIdeen().length };
      }
    }
    throw new Error('Der Link ist ungültig.');
  });
}

function doPost(e) {
  return antworte(() => {
    const eingabe = JSON.parse(e.postData.contents);
    // Legen zwei Leute gleichzeitig denselben Namen an, soll er nur einmal entstehen.
    const sperre = eingabe.neu === true ? LockService.getScriptLock() : null;
    if (sperre) sperre.waitLock(10000);
    const namen = leseNamen();
    const idee = pruefeIdee(eingabe, leseEinstellungen(), namen, new Date());
    if (idee.ueber !== GENERELL && !namen.includes(idee.ueber)) tab('Namen').appendRow([alsText(idee.ueber)]);
    if (sperre) {
      SpreadsheetApp.flush();
      sperre.releaseLock();
    }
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

  const zeige = (titel, text) => SpreadsheetApp.getActive().toast(text, titel, -1);
  try {
    if (kartenNachSchluss(leseEinstellungen())) zeige('Die Karten sind da', 'Die Links für alle stehen im Tab "Karten".');
  } catch (e) {
    zeige('Noch keine Karten', e.message);
  }
}

/** Legt fehlende Tabs an. Vorhandene bleiben unberührt, mehrfaches Ausführen schadet nicht. */
function einrichten() {
  const datei = SpreadsheetApp.getActive();
  datei.setSpreadsheetTimeZone('Europe/Berlin');
  const vorlagen = {
    Einstellungen: [
      ['Gruppen-Code', schluessel('g')],
      ['Druck-Code (geheim)', schluessel('d')],
      ['Einsendeschluss', Utilities.parseDate('2026-12-30 23:59', 'Europe/Berlin', 'yyyy-MM-dd HH:mm')],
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
  if (tab('Karten').getLastRow() > 1) {
    const antwort = ui.alert('Es gibt schon Karten. Neu erzeugen?',
      'Alle bisherigen Handy-Links und Ausdrucke gelten dann nicht mehr.', ui.ButtonSet.YES_NO);
    if (antwort !== ui.Button.YES) return;
  }

  let anzahl;
  try {
    anzahl = schreibeKarten();
  } catch (e) {
    ui.alert('Karten wurden nicht erzeugt', e.message, ui.ButtonSet.OK);
    return;
  }

  if (leseEinstellungen().schluss > new Date()) {
    ui.alert(anzahl + ' Probekarten erzeugt', 'Nach dem Einsendeschluss entstehen von selbst neue, dann gelten diese nicht mehr. ' +
      'Sollen sie früher fertig sein, stell den Einsendeschluss vor.', ui.ButtonSet.OK);
  } else {
    ui.alert(anzahl + ' Karten erzeugt', 'Den Link zum Drucken findest du im Tab "Einstellungen".', ui.ButtonSet.OK);
  }
}
