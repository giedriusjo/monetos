/* ==================================================================
 * A DALIS. Tarpininkas tarp kolekcijos puslapio (GitHub) ir lentelės
 * ================================================================== */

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
 * ops: [{type:'bg', row, col, c, status}], [{type:'val', row, col, c, f, value}] arba [{type:'del', row, col, c, m}]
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
    // trynimai – patys paskutiniai ir nuo apačios, kad kitų pakeitimų eilučių numeriai nepasislinktų
    ops = ops.slice().sort(function (a, b) {
      const da = a.type === 'del', db = b.type === 'del';
      if (da !== db) return da - db;
      if (da) return Number(b.row) - Number(a.row);
      return (a.f === 'c') - (b.f === 'c');
    });
    ops.forEach(function (o) {
      const row = Number(o.row), col = Number(o.col);
      if (!(row >= 1) || (col !== 2 && col !== 6)) { skipped.push(o); return; }
      // patikrinam, ar eilutėje vis dar ta pati šalis (šalis – stulpelis prieš būseną)
      const country = norm_(sh.getRange(row, col).getDisplayValue());
      if (o.c && country !== norm_(o.c)) { skipped.push(o); return; }
      if (o.type === 'del') {
        // dar kartą patikrinam temą, kad neištrintume ne tos monetos
        if (norm_(sh.getRange(row, col + 2).getDisplayValue()) !== norm_(o.m)) { skipped.push(o); return; }
        if (col === 2 && sh.getRange(row, 6).getDisplayValue().trim()) {
          // eilutėje yra ir antra moneta (E–H) – išvalom tik šią (A–D ir nuotrauką)
          sh.getRange(row, 1, 1, 4).clearContent(); sh.getRange(row, 3).setBackground(null);
          sh.getRange(row, PHOTO_COL).clearContent();
        } else if (col === 6) {
          sh.getRange(row, 5, 1, 4).clearContent(); sh.getRange(row, 7).setBackground(null);
        } else {
          sh.deleteRow(row); // metų ir bendra suma persiskaičiuoja pačios
        }
      } else if (o.type === 'bg') {
        sh.getRange(row, col + 1).setBackground(COLORS[o.status] || COLORS[0]);
      } else if (o.type === 'val' && (OFF.hasOwnProperty(o.f) || (o.f === 'p' && col === 2))) {
        const cell = o.f === 'p' ? sh.getRange(row, PHOTO_COL) : sh.getRange(row, col + 1 + OFF[o.f]);
        const v = String(o.value == null ? '' : o.value);
        if (v === '') cell.clearContent();
        else if (o.f === 'i' && /^\s*-?\d+(?:[.,]\d+)?\s*€\s*$/.test(v)) {
          // kaina visada su €: skaičius + € formatas
          const num = parseFloat(v.replace('€', '').replace(',', '.'));
          cell.setValue(num).setNumberFormat(Number.isInteger(num) ? '#,##0"€"' : '#,##0.00"€"');
        }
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

/* ==================================================================
 * B DALIS. Naujienų rinkėjas ir perkėlimas (meniu „2 € monetos“)
 * ================================================================== */

/**
 * 2 € proginių monetų naujienų rinkėjas + pusiau automatinis perkėlimas (veikia be Claude)
 *
 * 1) „Patikrinti naujienas dabar“ (arba kas savaitę automatiškai):
 *    - perskaito zwei-euro.com naujienų srautą (RSS);
 *    - atrenka naujienas apie šių ir kitų CONFIG.YEARS_AHEAD metų monetas;
 *    - palygina su skirtuku „Euro“ ir įrašo į skirtuką „Naujienos“ su būsena ir nuotrauka;
 *    - (nebūtina) atsiunčia el. laišką su santrauka.
 *
 * 2) „Perkelti pažymėtas į Euro“:
 *    - skirtuke „Naujienos“ įrašai temą (K), jei nori – planuojamą datą (L), uždedi varnelę (M);
 *    - skriptas įterpia eilutę(-es) į teisingų metų sekciją „Euro“ skirtuke
 *      (Vokietijai – 5 eilutės A, D, G, J, F), pažymi „neturiu“, prideda nuotrauką,
 *      pataiso metų ir bendrą sumą; jei metų sekcijos nėra – ją sukuria;
 *    - esamų eilučių niekada netrina ir nekeičia.
 */

const CONFIG = {
  RSS_URL: 'https://zwei-euro.com/en/rss.xml',
  SHEET_ID: '1B5MiXhmyL5631Rr4EVd77p6WYcuXs6e_CcJdkoaWoN0',
  EURO_SHEET: 'Euro',
  NEWS_SHEET: 'Naujienos',
  YEARS_AHEAD: 2,          // tikrinami metai: šie + 2
  FETCH_IMAGES: true,      // ieškoti monetos nuotraukos naujienos puslapyje
  SEND_EMAIL: true,        // siųsti laišką, kai randama naujų naujienų
  EMAIL_TO: '',            // tuščia = tavo Google paskyros el. paštas
  WEEKDAY: 'MONDAY',       // savaitinio tikrinimo diena
  HOUR: 8,                 // valanda (lentelės laiko juostoje)
  NOT_OWNED_COLOR: '#F9F9F9',
  GERMAN_MINTS: ['A', 'D', 'G', 'J', 'F'],
};

// „Naujienos“ skirtuko stulpeliai
const HEADERS = ['Data', 'Metai', 'Šalis', 'Antraštė', 'Nuoroda', 'Nuotrauka',
                 'Būsena', 'Eilutė „Euro“', 'Pridėta', 'Peržiūra',
                 'Tema (įrašyk, EN)', 'Planuojama data', 'Perkelti', 'Perkelta'];
const COL = { DATE: 1, YEAR: 2, COUNTRY: 3, TITLE: 4, LINK: 5, IMG: 6, STATUS: 7, EURO_ROW: 8,
              ADDED: 9, PREVIEW: 10, THEME: 11, PLANNED: 12, MOVE: 13, DONE: 14 };

// Šalių pavadinimai ir būdvardžiai → pavadinimas kaip „Euro“ skirtuke
const COUNTRY_WORDS = {
  'andorra': 'Andorra', 'andorran': 'Andorra',
  'austria': 'Austria', 'austrian': 'Austria',
  'belgium': 'Belgium', 'belgian': 'Belgium',
  'bulgaria': 'Bulgaria', 'bulgarian': 'Bulgaria',
  'croatia': 'Croatia', 'croatian': 'Croatia',
  'cyprus': 'Cyprus', 'cypriot': 'Cyprus',
  'estonia': 'Estonia', 'estonian': 'Estonia',
  'finland': 'Finland', 'finnish': 'Finland',
  'france': 'France', 'french': 'France',
  'germany': 'Germany', 'german': 'Germany',
  'greece': 'Greece', 'greek': 'Greece',
  'ireland': 'Ireland', 'irish': 'Ireland',
  'italy': 'Italy', 'italian': 'Italy',
  'latvia': 'Latvia', 'latvian': 'Latvia',
  'lithuania': 'Lithuania', 'lithuanian': 'Lithuania',
  'luxembourg': 'Luxembourg', 'luxembourgish': 'Luxembourg',
  'malta': 'Malta', 'maltese': 'Malta',
  'monaco': 'Monaco', 'monegasque': 'Monaco',
  'netherlands': 'Netherlands', 'dutch': 'Netherlands',
  'portugal': 'Portugal', 'portuguese': 'Portugal',
  'san marino': 'San Marino', 'sammarinese': 'San Marino',
  'slovakia': 'Slovakia', 'slovak': 'Slovakia',
  'slovenia': 'Slovenia', 'slovenian': 'Slovenia',
  'spain': 'Spain', 'spanish': 'Spain',
  'vatican': 'Vatican', 'holy see': 'Vatican',
};

// Žodžiai, kurie nieko nesako apie monetos temą
const STOP = new Set([
  'euro', 'coin', 'commemorative', 'anniversary', 'year', 'first', 'second', 'third',
  'design', 'unveil', 'unveiled', 'announce', 'announced', 'issue', 'issued', 'official',
  'officially', 'theme', 'with', 'from', 'that', 'this', 'into', 'their', 'will', 'planned',
  'plan', 'continue', 'serie', 'motif', 'revealed', 'present', 'presented', 'released',
  'release', 'national', 'side', 'mint', 'country', 'countrie', 'state', 'birth', 'death',
  'today', 'next', 'world', 'heritage', 'unesco', 'site', 'also', 'about', 'after', 'before',
  'again', 'more', 'under', 'over', 'what', 'when', 'where', 'here', 'look', 'like',
]);
Object.keys(COUNTRY_WORDS).forEach(k => k.split(' ').forEach(w => STOP.add(w.replace(/s$/, ''))));

/* ------------------------------------------------------------------ */
/*  Meniu ir laikmatis                                                 */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('2 € monetos')
    .addItem('Patikrinti naujienas dabar', 'checkNews')
    .addItem('Perkelti pažymėtas į „Euro“', 'transferSelected')
    .addSeparator()
    .addItem('Puslapio slaptas raktas', 'showToken')
    .addSeparator()
    .addItem('Įjungti savaitinį tikrinimą', 'setupWeeklyTrigger')
    .addItem('Išjungti savaitinį tikrinimą', 'removeTriggers')
    .addToUi();
}

function setupWeeklyTrigger() {
  removeTriggers();
  ScriptApp.newTrigger('checkNews')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay[CONFIG.WEEKDAY])
    .atHour(CONFIG.HOUR)
    .create();
  toast_('Savaitinis tikrinimas įjungtas: ' + CONFIG.WEEKDAY + ', apie ' + CONFIG.HOUR + ' val.');
}

function removeTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'checkNews')
    .forEach(t => ScriptApp.deleteTrigger(t));
  toast_('Savaitinis tikrinimas išjungtas.');
}

/* ------------------------------------------------------------------ */
/*  1) Naujienų tikrinimas                                             */
/* ------------------------------------------------------------------ */

function checkNews() {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = ss_();
    const now = new Date();
    const minYear = now.getFullYear();
    const maxYear = minYear + CONFIG.YEARS_AHEAD;

    const items = fetchFeed_();
    const sheet = getNewsSheet_(ss);
    const idx = buildEuroIndex_(ss);

    const lastRow = sheet.getLastRow();
    const seen = new Set(lastRow > 1
      ? sheet.getRange(2, COL.LINK, lastRow - 1, 1).getValues().map(r => String(r[0]))
      : []);

    const out = [];
    items.forEach(item => {
      if (!item.link || seen.has(item.link)) return;
      const year = pickYear_(item.title, minYear, maxYear) || pickYear_(item.desc, minYear, maxYear);
      if (!year) return;
      const country = detectCountry_(item.title);
      const m = matchStatus_(country, year, item.title, idx);
      const img = CONFIG.FETCH_IMAGES ? findCoinImage_(item.link) : '';
      out.push([item.date, year, country || '', item.title, item.link, img, m.status, m.row, now]);
      seen.add(item.link);
    });

    if (out.length) {
      const start = sheet.getLastRow() + 1;
      sheet.getRange(start, 1, out.length, 9).setValues(out);
      sheet.getRange(start, COL.PREVIEW, out.length, 1).setFormulas(
        out.map(() => ['=IF(INDIRECT("F"&ROW())="","",IMAGE(INDIRECT("F"&ROW())))']));
      sheet.getRange(start, COL.MOVE, out.length, 1).insertCheckboxes();

      const total = sheet.getLastRow() - 1;
      sheet.getRange(2, 1, total, HEADERS.length).sort({ column: COL.DATE, ascending: false });
      sheet.getRange(2, COL.DATE, total, 1).setNumberFormat('yyyy-mm-dd');
      sheet.getRange(2, COL.ADDED, total, 1).setNumberFormat('yyyy-mm-dd hh:mm');
      sheet.setRowHeights(2, total, 60);

      if (CONFIG.SEND_EMAIL) sendEmail_(out);
    }

    const msg = out.length ? 'Rasta naujų naujienų: ' + out.length : 'Naujų naujienų nerasta';
    Logger.log(msg);
    toast_(msg);
    return out.length;
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/*  2) Pažymėtų naujienų perkėlimas į „Euro“                           */
/* ------------------------------------------------------------------ */

function transferSelected() {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = ss_();
    const news = getNewsSheet_(ss);
    const euro = ss.getSheetByName(CONFIG.EURO_SHEET);
    if (!euro) throw new Error('Nerastas skirtukas „' + CONFIG.EURO_SHEET + '“');

    const last = news.getLastRow();
    if (last < 2) { toast_('Skirtuke „Naujienos“ nėra eilučių.'); return; }
    const data = news.getRange(2, 1, last - 1, HEADERS.length).getValues();
    const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    let moved = 0, skipped = 0;

    data.forEach((r, i) => {
      const rowNo = i + 2;
      if (r[COL.MOVE - 1] !== true || String(r[COL.DONE - 1]).trim()) return;

      const year = Number(r[COL.YEAR - 1]);
      const countryRaw = String(r[COL.COUNTRY - 1]).trim();
      const theme = String(r[COL.THEME - 1]).trim();
      const planned = String(r[COL.PLANNED - 1]).trim();
      const img = String(r[COL.IMG - 1]).trim();

      const missing = [];
      if (!(year >= 2004 && year <= 2100)) missing.push('metai (B)');
      if (!countryRaw) missing.push('šalis (C)');
      if (!theme) missing.push('tema (K)');
      if (missing.length) {
        setDone_(news, rowNo, 'Neperkelta – trūksta: ' + missing.join(', '));
        skipped++;
        return;
      }

      const country = detectCountry_(countryRaw) || countryRaw;
      const dup = findDuplicate_(euro, year, country, theme);
      if (dup) {
        setDone_(news, rowNo, 'Neperkelta – „Euro“ eil. ' + dup.row + ' jau yra: ' + dup.theme +
                 '. Jei tai kita moneta, pakeisk temą (K) ir išvalyk šį langelį.');
        skipped++;
        return;
      }

      const note = (planned || String(year)) + ' · zwei-euro (auto)';
      const rows = country === 'Germany'
        ? CONFIG.GERMAN_MINTS.map((mint, j) => [j === 0 ? note : '', country, mint, theme, img])
        : [[note, country, '', theme, img]];

      const at = insertCoins_(euro, year, rows);
      setDone_(news, rowNo, 'Perkelta ' + stamp + ' → „Euro“ eil. ' + at +
               (rows.length > 1 ? '–' + (at + rows.length - 1) : ''));
      moved++;
    });

    fixGrandTotal_(euro);
    toast_('Perkelta: ' + moved + (skipped ? ', nepavyko: ' + skipped + ' (žr. stulpelį „Perkelta“)' : ''));
  } finally {
    lock.releaseLock();
  }
}

/** Randa metų sekciją „Euro“ skirtuke: {yearRow, header, first, last} arba null. */
function locateSection_(sh, year) {
  const lastRow = sh.getLastRow();
  const vals = sh.getRange(1, 1, lastRow, 2).getValues();
  let yearRow = -1;
  for (let i = 0; i < vals.length; i++) {
    const m = String(vals[i][0]).trim().match(/^Year\s+(\d{4})\s+total/i);
    if (m && Number(m[1]) === Number(year)) { yearRow = i + 1; break; }
  }
  if (yearRow < 0) return null;

  let header = -1;
  for (let r = yearRow + 1; r <= Math.min(yearRow + 4, lastRow); r++) {
    if (String(vals[r - 1][0]).trim() === String(year) && !String(vals[r - 1][1]).trim()) { header = r; break; }
  }
  if (header < 0) throw new Error(year + ' m. sekcijoje nerasta antraštės eilutė su metais – patikrink lentelę.');

  let last = header;
  while (last < lastRow && String(vals[last][1]).trim()) last++;
  return { yearRow: yearRow, header: header, first: header + 1, last: last };
}

/** Sukuria naują metų sekciją tinkamoje vietoje (prieš pirmą senesnių metų sekciją). */
function createSection_(sh, year) {
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  const yearRows = [];
  vals.forEach((v, i) => {
    const m = String(v[0]).trim().match(/^Year\s+(\d{4})\s+total/i);
    if (m) yearRows.push({ row: i + 1, year: Number(m[1]) });
  });
  const older = yearRows.find(y => y.year < year);
  const pos = older ? older.row : 2;
  const refYear = older ? older.year : (yearRows.length ? yearRows[0].year : null);

  const k = 5; // „Year total“, tuščia, antraštė, 2 tuščios
  sh.insertRowsBefore(pos, k);
  const maxCol = sh.getMaxColumns();
  sh.getRange(pos, 1, k, maxCol).clear();

  if (refYear !== null) {
    const ref = locateSection_(sh, refYear);
    if (ref) {
      sh.getRange(ref.yearRow, 1, 1, maxCol).copyFormatToRange(sh, 1, maxCol, pos, pos);
      sh.getRange(ref.header, 1, 1, maxCol).copyFormatToRange(sh, 1, maxCol, pos + 2, pos + 2);
    }
  }
  sh.getRange(pos, 1).setValue('Year ' + year + ' total:');
  sh.getRange(pos, 3).setFormula('=COUNTA(B' + (pos + 3) + ':B' + (pos + 3) + ')');
  sh.getRange(pos + 2, 1).setValue(year);
  return { yearRow: pos, header: pos + 2, first: pos + 3, last: pos + 2 };
}

/** Įterpia monetų eilutes sekcijos gale. rows: [[A, B, C, D, I], ...]. Grąžina pirmos eilutės nr. */
function insertCoins_(sh, year, rows) {
  const sec = locateSection_(sh, year) || createSection_(sh, year);
  const n = rows.length;
  const maxCol = sh.getMaxColumns();

  sh.insertRowsAfter(sec.last, n);
  const start = sec.last + 1;
  const end = start + n - 1;

  // Formatą imam iš paskutinės monetos eilutės (arba iš kitos sekcijos, jei ši tuščia)
  const tpl = sec.last > sec.header ? sec.last : templateCoinRow_(sh, year);
  if (tpl) sh.getRange(tpl, 1, 1, maxCol).copyFormatToRange(sh, 1, maxCol, start, end);

  sh.getRange(start, 1, n, 4).setValues(rows.map(r => r.slice(0, 4)));
  sh.getRange(start, 3, n, 1).setBackground(CONFIG.NOT_OWNED_COLOR);
  rows.forEach((r, j) => { if (r[4]) sh.getRange(start + j, 9).setValue(r[4]); });

  sh.getRange(sec.yearRow, 3).setFormula('=COUNTA(B' + sec.first + ':B' + end + ')');
  return start;
}

/** Pirmos monetos eilutė kurioje nors kitoje metų sekcijoje – formatui kopijuoti. */
function templateCoinRow_(sh, exceptYear) {
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const m = String(vals[i][0]).trim().match(/^Year\s+(\d{4})\s+total/i);
    if (m && Number(m[1]) !== Number(exceptYear)) {
      const sec = locateSection_(sh, Number(m[1]));
      if (sec && sec.last > sec.header) return sec.first;
    }
  }
  return null;
}

/** Ar tokia moneta jau yra tų metų sekcijoje? */
function findDuplicate_(sh, year, country, theme) {
  const sec = locateSection_(sh, year);
  if (!sec || sec.last < sec.first) return null;
  const vals = sh.getRange(sec.first, 1, sec.last - sec.first + 1, 4).getValues();
  const t = normalize_(theme), tt = tokens_(theme);
  for (let i = 0; i < vals.length; i++) {
    if (normCountry_(vals[i][1]) !== normalize_(country)) continue;
    const d = String(vals[i][3]).trim();
    const dt = tokens_(d);
    const overlap = tt.filter(w => dt.includes(w)).length;
    const minLen = Math.min(tt.length, dt.length) || 1;
    if (normalize_(d) === t || (overlap >= 2 && overlap >= 0.6 * minLen)) {
      return { row: sec.first + i, theme: d };
    }
  }
  return null;
}

/** Užtikrina, kad bendra suma C1 skaičiuotų visas eilutes. */
function fixGrandTotal_(sh) {
  const c1 = sh.getRange(1, 3);
  const f = c1.getFormula();
  if (/^=COUNTA\(B\d+:B\d+\)$/i.test(f)) {
    c1.setFormula('=COUNTA(B2:B' + Math.max(3000, sh.getLastRow() + 100) + ')');
  }
}

function setDone_(sheet, row, text) {
  sheet.getRange(row, COL.DONE).setValue(text);
}

/* ------------------------------------------------------------------ */
/*  RSS                                                                */
/* ------------------------------------------------------------------ */

function fetchFeed_() {
  const res = UrlFetchApp.fetch(CONFIG.RSS_URL, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    throw new Error('Naujienų srautas nepasiekiamas (HTTP ' + res.getResponseCode() + ')');
  }
  const root = XmlService.parse(res.getContentText()).getRootElement();
  const items = [];

  if (root.getName() === 'rss') {                       // RSS 2.0
    root.getChild('channel').getChildren('item').forEach(it => {
      items.push({
        title: clean_(it.getChildText('title')),
        link: String(it.getChildText('link') || '').trim(),
        date: toDate_(it.getChildText('pubDate')),
        desc: clean_(it.getChildText('description')),
      });
    });
  } else if (root.getName() === 'feed') {               // Atom
    const ns = root.getNamespace();
    root.getChildren('entry', ns).forEach(e => {
      const linkEl = e.getChildren('link', ns).find(l => {
        const rel = l.getAttribute('rel');
        return !rel || rel.getValue() === 'alternate';
      });
      items.push({
        title: clean_(e.getChildText('title', ns)),
        link: linkEl ? linkEl.getAttribute('href').getValue() : '',
        date: toDate_(e.getChildText('published', ns) || e.getChildText('updated', ns)),
        desc: clean_(e.getChildText('summary', ns)),
      });
    });
  }
  return items;
}

/* ------------------------------------------------------------------ */
/*  Palyginimas su „Euro“ skirtuku (tik skaitymas)                     */
/* ------------------------------------------------------------------ */

function buildEuroIndex_(ss) {
  const sh = ss.getSheetByName(CONFIG.EURO_SHEET);
  if (!sh) throw new Error('Nerastas skirtukas „' + CONFIG.EURO_SHEET + '“');
  const vals = sh.getRange(1, 1, sh.getLastRow(), 4).getValues();
  const idx = {};
  let year = null;

  vals.forEach((r, i) => {
    const a = String(r[0]).trim();
    const yearRow = a.match(/^Year\s+(\d{4})\s+total/i);      // „Year 2027 total:“
    const special = a.match(/^(\d{4})\s+[A-Za-z]+$/);         // „2022 Erasmus“
    if (yearRow || special) {
      year = (yearRow || special)[1];
      idx[year] = idx[year] || [];
      return;
    }
    if (year && String(r[1]).trim()) {
      idx[year].push({ row: i + 1, country: normCountry_(r[1]), theme: String(r[3] || '').trim() });
    }
  });
  return idx;
}

function matchStatus_(country, year, title, idx) {
  const list = idx[String(year)];
  if (!list) return { status: 'NAUJA – ' + year + ' m. sekcijos lentelėje dar nėra', row: '' };
  if (!country) return { status: 'Šalis neatpažinta – patikrink', row: '' };

  const same = list.filter(e => e.country === normalize_(country));
  if (!same.length) return { status: 'NAUJA – ' + country + ' ' + year + ' m. lentelėje nėra', row: '' };

  const tt = tokens_(title);
  let best = null;
  same.forEach(e => {
    const et = tokens_(e.theme);
    const score = tt.filter(w => et.includes(w)).length;
    if (!best || score > best.score) best = { score: score, row: e.row, theme: e.theme };
  });
  if (best.score > 0) return { status: 'Turbūt jau yra: ' + best.theme, row: best.row };

  const themes = [];
  same.forEach(e => { if (!themes.some(x => x.theme === e.theme)) themes.push(e); });
  return {
    status: 'GALIMAI NAUJA – lentelėje ' + country + ' ' + year + ' m. jau yra: ' +
            themes.map(x => x.theme || '(be temos)').join('; '),
    row: themes.map(x => x.row).join(', '),
  };
}

/* ------------------------------------------------------------------ */
/*  Nuotrauka iš naujienos puslapio                                    */
/* ------------------------------------------------------------------ */

function findCoinImage_(url) {
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) return '';
    // Tik pagrindinė straipsnio dalis, kad nepagautume kitų monetų nuotraukų
    const html = res.getContentText().split(/Find it on eBay|Auf eBay finden/)[0];
    const re = /(?:https:\/\/zwei-euro\.com)?\/images\/wp\/[^"'\s()<>]+?\.(?:webp|jpe?g|png)/gi;
    let m;
    while ((m = re.exec(html)) !== null) {
      let u = m[0];
      if (/leer-Muster|placeholder|coming_soon/i.test(u)) continue;   // „dizainas dar nežinomas“
      if (u.startsWith('/')) u = 'https://zwei-euro.com' + u;
      return u;
    }
  } catch (e) {
    Logger.log('Nepavyko gauti nuotraukos: ' + url + ' – ' + e);
  }
  return '';
}

/* ------------------------------------------------------------------ */
/*  „Naujienos“ skirtukas ir laiškas                                   */
/* ------------------------------------------------------------------ */

function getNewsSheet_(ss) {
  let sh = ss.getSheetByName(CONFIG.NEWS_SHEET);
  if (!sh) sh = ss.insertSheet(CONFIG.NEWS_SHEET);

  const current = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0].map(String);
  if (current.join('|') !== HEADERS.join('|')) {
    // Naujas skirtukas arba senesnė versija – sutvarkom antraštes ir naujus stulpelius
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.getRange(1, COL.THEME, 1, 3).setBackground('#FFF2CC');          // pildomi stulpeliai
    sh.setFrozenRows(1);
    [95, 55, 95, 380, 220, 180, 340, 90, 120, 80, 280, 110, 70, 260]
      .forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.getRange('D:D').setWrap(true);
    sh.getRange('G:G').setWrap(true);
    sh.getRange('N:N').setWrap(true);
    const n = sh.getLastRow() - 1;
    if (n > 0) sh.getRange(2, COL.MOVE, n, 1).insertCheckboxes();
  }
  return sh;
}

function sendEmail_(rows) {
  const to = CONFIG.EMAIL_TO || Session.getEffectiveUser().getEmail();
  if (!to) return;
  const body = rows.map(r =>
    r[1] + ' · ' + (r[2] || '?') + ' · ' + r[3] + '\n  ' + r[6] + '\n  ' + r[4]
  ).join('\n\n');
  MailApp.sendEmail(to, '2 € monetos: naujų naujienų – ' + rows.length,
    body + '\n\nVisos naujienos – skirtuke „' + CONFIG.NEWS_SHEET + '“. ' +
    'Norėdamas perkelti: įrašyk temą (K), uždėk varnelę (M) ir meniu „2 € monetos“ → „Perkelti pažymėtas į Euro“.');
}

/* ------------------------------------------------------------------ */
/*  Pagalbinės funkcijos                                               */
/* ------------------------------------------------------------------ */

function detectCountry_(text) {
  const t = ' ' + normalize_(text) + ' ';
  let best = null, bestPos = Infinity;
  Object.keys(COUNTRY_WORDS).forEach(k => {
    const pos = t.indexOf(' ' + k + ' ');
    if (pos >= 0 && pos < bestPos) { bestPos = pos; best = COUNTRY_WORDS[k]; }
  });
  return best;
}

function pickYear_(text, minYear, maxYear) {
  const years = String(text || '').match(/\b20\d{2}\b/g) || [];
  const hit = years.map(Number).find(y => y >= minYear && y <= maxYear);
  return hit || null;
}

function normCountry_(s) {
  return normalize_(s)
    .replace(/\d+(st|nd|rd|th)?/g, ' ')
    .replace(/\bcity\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function tokens_(s) {
  return normalize_(s).split(' ')
    .map(w => w.replace(/s$/, ''))
    .filter(w => w.length >= 4 && !/^\d/.test(w) && !STOP.has(w));
}

function normalize_(s) {
  return String(s || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9 ]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function clean_(s) {
  return String(s || '').replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
}

function toDate_(s) {
  const d = new Date(s);
  return isNaN(d.getTime()) ? new Date() : d;
}

function toast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, '2 € monetos', 8); } catch (e) { /* paleista laikmačiu */ }
}

/** Parodo puslapio slaptą raktą (meniu „2 € monetos“ → „Puslapio slaptas raktas“). */
function showToken() {
  const t = PropertiesService.getScriptProperties().getProperty('TOKEN');
  SpreadsheetApp.getUi().alert('Puslapio slaptas raktas',
    t ? 'Įvesk jį puslapio „Nustatymuose“:\n\n' + t + '\n\nNiekam jo neduok.' : 'Rakto dar nėra – paleisk funkciją setup().',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Lentelė: aktyvi (meniu) arba atidaryta pagal ID (laikmatis). */
function ss_() {
  try { const a = SpreadsheetApp.getActive(); if (a) return a; } catch (e) {}
  return SpreadsheetApp.openById(CONFIG.SHEET_ID);
}
