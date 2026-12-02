/**
 * 2 € monetų kolekcija – Google Apps Script tarpininkas tarp puslapio ir Google Sheets.
 *
 * Įdiegimas (išsamiau README.md):
 *  1. Atidaryk Google Sheets lentelę → Plėtiniai (Extensions) → Apps Script.
 *  2. Įklijuok šį failą vietoj Code.gs turinio, išsaugok.
 *  3. Paleisk funkciją setup() (viršuje pasirink „setup“ → Run), leisk prieigą.
 *     Žurnale (Execution log) bus parodytas slaptas raktas – nusikopijuok.
 *     setup() taip pat įjungia savaitinį nuotraukų pildymą (fillPhotos).
 *  4. Deploy → New deployment → Web app:
 *       Execute as: Me,  Who has access: Anyone.
 *     Nusikopijuok gautą nuorodą, kuri baigiasi /exec.
 *
 * Stulpeliai „Euro“ lape: A pastaba/data, B šalis, C kaina (fono spalva = būsena), D tema,
 * I – monetos nuotraukos nuoroda (pildoma automatiškai iš ECB arba ranka).
 */

const SHEET_NAME = 'Euro';
const PHOTO_COL = 9;           // I stulpelis
const PHOTO_FROM_YEAR = 2004;  // nuotraukos visiems metams
const COLORS = { 0: '#f9f9f9', 1: '#99cc00', 2: '#999999' }; // neturiu, turiu, laukiu

function setup() {
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN', token);
  }
  // savaitinis nuotraukų pildymas (pirmadieniais ~6 val.)
  ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'fillPhotos'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('fillPhotos').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).create();
  Logger.log('Slaptas raktas: ' + token);
  Logger.log('Savaitinis nuotraukų pildymas įjungtas. Dabar užpildau nuotraukas…');
  fillPhotos();
}

function doGet(e) {
  return respond_(e && e.parameter && e.parameter.token, read_);
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ error: 'blogas užklausos formatas' }); }
  if (body.action === 'photos') return respond_(body.token, fillPhotos);
  return respond_(body.token, function () { return write_(body.ops || []); });
}

function respond_(token, fn) {
  const expected = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!expected || token !== expected) return out_({ error: 'neteisingas raktas' });
  try {
    return out_(fn());
  } catch (err) {
    return out_({ error: String(err && err.message || err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('nerastas lapas „' + SHEET_NAME + '“');
  return sh;
}

/** Grąžina A–H reikšmes (kaip rodoma lentelėje), C ir G fono spalvas bei I (nuotraukas). */
function read_() {
  const sh = sheet_();
  const n = Math.max(sh.getLastRow(), 1);
  return {
    values: sh.getRange(1, 1, n, 8).getDisplayValues(),
    bgC: sh.getRange(1, 3, n, 1).getBackgrounds().map(function (r) { return r[0]; }),
    bgG: sh.getRange(1, 7, n, 1).getBackgrounds().map(function (r) { return r[0]; }),
    photo: sh.getRange(1, PHOTO_COL, n, 1).getDisplayValues().map(function (r) { return r[0]; })
  };
}

/**
 * ops: [{type:'bg', row, col, c, status}] arba [{type:'val', row, col, c, f, value}]
 *  row – eilutės numeris (nuo 1), col – būsenos stulpelis (2 = C, 6 = G, skaičiuojant nuo 0),
 *  c – tikėtina šalis toje eilutėje (apsauga, jei eilutės pasislinko), f – laukas d/c/i/m/p.
 */
function write_(ops) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const OFF = { d: -2, c: -1, i: 0, m: 1 };
    const done = [], skipped = [];
    // šalies pakeitimus atliekam paskutinius, kad kiti tos eilutės pakeitimai dar atpažintų seną šalį
    ops = ops.slice().sort(function (a, b) { return (a.f === 'c') - (b.f === 'c'); });
    ops.forEach(function (o) {
      const row = Number(o.row), col = Number(o.col);
      if (!(row >= 1) || (col !== 2 && col !== 6)) { skipped.push(o); return; }
      // patikrinam, ar eilutėje vis dar ta pati šalis (šalis – stulpelis prieš būseną)
      const country = norm_(sh.getRange(row, col).getDisplayValue());
      if (o.c && country !== norm_(o.c)) { skipped.push(o); return; }
      if (o.type === 'bg') {
        sh.getRange(row, col + 1).setBackground(COLORS[o.status] || COLORS[0]);
      } else if (o.type === 'val' && (OFF.hasOwnProperty(o.f) || (o.f === 'p' && col === 2))) {
        const cell = o.f === 'p' ? sh.getRange(row, PHOTO_COL) : sh.getRange(row, col + 1 + OFF[o.f]);
        const v = String(o.value == null ? '' : o.value);
        if (v === '') cell.clearContent();
        else if (o.f !== 'p' && /^-?\d+(?:[.,]\d+)?$/.test(v)) cell.setValue(parseFloat(v.replace(',', '.')));
        else cell.setValue(v);
      } else { skipped.push(o); return; }
      done.push(o);
    });
    SpreadsheetApp.flush();
    return { ok: true, done: done.length, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

function norm_(s) {
  return String(s || '').replace(/\s+/g, ' ').trim().replace(/^"+|"+$/g, '').trim().toLowerCase();
}

/* ------------------------------------------------------------------
 * Nuotraukos iš ECB: https://www.ecb.europa.eu/euro/coins/comm/html/comm_<METAI>.en.html
 * Užpildo tuščius I langelius monetoms nuo PHOTO_FROM_YEAR. Ranka įrašytų nuorodų neliečia.
 * ------------------------------------------------------------------ */
function fillPhotos() {
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 1) return { ok: true, filled: 0 };
  const vals = sh.getRange(1, 1, n, 4).getDisplayValues();
  const photos = sh.getRange(1, PHOTO_COL, n, 1).getDisplayValues();
  const ecb = {};   // metai -> [{country, feature, img}]
  let year = null, filled = 0;
  for (let i = 0; i < n; i++) {
    const a = norm_(vals[i][0]), b = vals[i][1], d = vals[i][3];
    if (/^(year |total)/.test(a)) continue;
    if (/^\d{4}(\s|$)/.test(a) && !b && !vals[i][2] && !d) { year = parseInt(a, 10); continue; }
    if (!year || year < PHOTO_FROM_YEAR || !b || photos[i][0]) continue;
    if (!ecb[year]) ecb[year] = ecbCoins_(year);
    const url = bestMatch_(ecb[year], b, d);
    if (url) { sh.getRange(i + 1, PHOTO_COL).setValue(url); filled++; }
  }
  Logger.log('Užpildyta nuotraukų: ' + filled);
  return { ok: true, filled: filled };
}

function ecbCoins_(year) {
  const url = 'https://www.ecb.europa.eu/euro/coins/comm/html/comm_' + year + '.en.html';
  let html = '';
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) return [];
    html = res.getContentText();
  } catch (err) { return []; }
  const base = 'https://www.ecb.europa.eu/euro/coins/comm/html/';
  const coins = [];
  // kiekviena moneta prasideda paveikslėliu, po jo – šalis, „Feature:“, aprašymas
  const parts = html.split(/<img\b/i).slice(1);
  parts.forEach(function (p) {
    const m = p.match(/\bsrc\s*=\s*["']([^"']+)["']/i);
    if (!m) return;
    let src = m[1];
    if (!/comm_\d{4}\//.test(src) || !/\.(jpe?g|png|webp)(\?|$)/i.test(src)) return;
    if (!/^https?:/i.test(src)) src = src.charAt(0) === '/' ? 'https://www.ecb.europa.eu' + src : base + src.replace(/^\.\//, '');
    const text = p.slice(p.indexOf('>') + 1).replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<[^>]+>/g, '\n').replace(/&nbsp;/g, ' ')
      .replace(/&amp;/g, '&').replace(/&#8217;|&rsquo;/g, '’').replace(/&quot;/g, '"').replace(/\n\s*\n+/g, '\n');
    const f = text.match(/Feature:\s*([^\n]+)/i);
    const file = decodeURIComponent(src.split('/').pop().replace(/\.[a-z]+(\?.*)?$/i, ''));
    const fromFile = file.replace(/[_-]?\d+$/, '').replace(/[_-]+/g, ' ').trim();
    const firstLine = (text.split('\n').map(function (s) { return s.trim(); }).filter(String)[0] || '');
    coins.push({ country: norm_(firstLine.length < 30 ? firstLine : fromFile), fileCountry: norm_(fromFile), feature: f ? f[1].trim() : '', img: src });
  });
  return coins;
}

function bestMatch_(coins, country, theme) {
  const c = countryKey_(country);
  const cands = coins.filter(function (k) { return countryKey_(k.country) === c || countryKey_(k.fileCountry) === c; });
  if (!cands.length) return '';
  const tw = words_(theme);
  let best = null, bestScore = 0;
  cands.forEach(function (k) {
    const fw = words_(k.feature);
    let s = 0;
    tw.forEach(function (w) { if (fw.indexOf(w) >= 0) s++; });
    if (s > bestScore) { best = k; bestScore = s; }
  });
  if (best && bestScore >= 2) return best.img;
  if (cands.length === 1 && (bestScore >= 1 || !tw.length)) return cands[0].img;
  return ''; // neaišku, kuri iš kelių – geriau nieko nerašyti
}

function countryKey_(s) {
  s = norm_(s).replace(/\s*(1st|2nd|\*)$/, '').replace(/\s+\d+$/, '');
  if (s.indexOf('vatican') === 0) return 'vatican';
  if (s === 'portugalija') return 'portugal';
  return s;
}

function words_(s) {
  const stop = { the: 1, of: 1, and: 1, a: 1, an: 1, in: 1, to: 1, for: 1, on: 1, at: 1, by: 1, de: 1, la: 1, years: 1, year: 1, anniversary: 1, th: 1, birth: 1, death: 1 };
  return norm_(s).replace(/[^a-z0-9à-ž\s]/gi, ' ').split(/\s+/).filter(function (w) { return w.length > 2 && !stop[w]; });
}
