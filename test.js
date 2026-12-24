// Prüft die Logik aus Code.gs ohne Google: node test.js
const assert = require('node:assert');
const vm = require('node:vm');
vm.runInThisContext(require('node:fs').readFileSync(__dirname + '/Code.gs', 'utf8'));

const namen = Array.from({ length: 18 }, (_, i) => 'Person' + String.fromCharCode(65 + i));
const ideen = Array.from({ length: 80 }, (_, i) => ({
  ueber: i % 4 === 0 ? 'Generell' : namen[i % 18],
  text: 'macht Sache ' + i,
}));

for (let runde = 0; runde < 200; runde++) {
  const karten = zieheKarten(ideen, namen);
  assert.deepStrictEqual(karten.map(k => k.name), namen);
  karten.forEach(k => {
    assert.strictEqual(new Set(k.felder).size, 24, 'Feld doppelt auf einer Karte');
    assert(!k.felder.some(f => nennt(f, k.name)), k.name + ' steht auf der eigenen Karte');
  });
  assert.strictEqual(new Set(karten.flatMap(k => k.felder)).size, 80, 'Nicht jede Idee kommt vor');
}

// Erwähnt eine Idee nebenbei jemanden, landet sie auch auf dessen Karte nicht.
const kuss = { ueber: 'PersonA', text: 'küsst PersonB' };
zieheKarten([...ideen, kuss], namen).slice(0, 2).forEach(k => assert(!k.felder.some(f => f.includes('küsst'))));

assert(nennt('Tims Hose reißt', 'Tim') && nennt('Dann tanzt Anna B. los', 'Anna B.'));
assert(!nennt('Die Stimmung kippt', 'Tim'));
assert(nennt('Manus Glas fällt um', 'Manú') && nennt('manú tanzt', 'Manu'));
assert.strictEqual(pruefeName('manu', ['Manú']), 'Manú');
assert.strictEqual(beschriftung({ ueber: 'Tim', text: 'schläft ein' }), 'Tim: schläft ein');
assert.strictEqual(beschriftung({ ueber: 'Tim', text: 'Tim schläft ein' }), 'Tim schläft ein');

// Doppelte Ideen zählen nur einmal, unlösbare Eingaben brechen mit klarer Meldung ab.
assert.throws(() => zieheKarten([...ideen.slice(0, 20), ...ideen.slice(0, 20)], namen), /Zu wenige Ideen/);
assert.throws(() => zieheKarten([...ideen, { ueber: 'Fremd', text: 'xyz' }], namen), /fehlen: Fremd/);
assert.throws(() => zieheKarten(ideen, [...namen, 'PersonA']), /doppelt/);

const einstellungen = { gruppe: 'g1', schluss: new Date('2026-12-27T22:59:00Z') };
const vorher = new Date('2026-12-24T12:00:00Z');
const pruefe = (aenderung, e = einstellungen, jetzt = vorher) =>
  pruefeIdee({ code: 'g1', ueber: 'PersonA', text: 'tanzt', ...aenderung }, e, namen, jetzt);
assert.deepStrictEqual(pruefe({ text: '  tanzt \n wild ' }), { ueber: 'PersonA', text: 'tanzt wild' });
assert.throws(() => pruefe({ code: 'falsch' }), /ungültig/);
assert.throws(() => pruefe({ code: '' }, { gruppe: '' }), /ungültig/);
assert.throws(() => pruefe({ ueber: 'Fremd' }), /um wen/);
assert.throws(() => pruefe({ text: '   ' }), /Zeichen/);
assert.throws(() => pruefe({ text: 'x'.repeat(81) }), /Zeichen/);
assert.throws(() => pruefe({}, einstellungen, new Date('2026-12-28T00:00:00Z')), /Einsendeschluss/);

// Neue Namen: nur mit neu-Kennzeichen, vorhandene werden wiedererkannt.
assert.strictEqual(pruefe({ ueber: '  Oma   Erna ', neu: true }).ueber, 'Oma Erna');
assert.strictEqual(pruefe({ ueber: 'persona', neu: true }).ueber, 'PersonA');
assert.strictEqual(pruefe({ ueber: 'generell', neu: true }).ueber, 'Generell');
for (const ueber of ['', 'X', '123', 'x'.repeat(21)]) assert.throws(() => pruefe({ ueber, neu: true }), /Der Name muss/);
assert.throws(() => pruefe({ ueber: 'Erna', neu: true, code: 'falsch' }), /ungültig/);

// Karten entstehen nach dem Einsendeschluss genau einmal. Probekarten von davor zählen nicht, ohne Datum passiert nichts.
const { schluss } = einstellungen;
const danach = new Date('2026-12-28T08:00:00Z');
assert(!kartenFehlen({ schluss, erzeugt: '' }, vorher));
assert(kartenFehlen({ schluss, erzeugt: '' }, danach));
assert(kartenFehlen({ schluss, erzeugt: vorher }, danach));
assert(!kartenFehlen({ schluss, erzeugt: new Date('2026-12-28T00:00:00Z') }, danach));
assert(!kartenFehlen({ schluss: '', erzeugt: '' }, danach));

console.log('Alles in Ordnung.');
