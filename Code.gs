/**
 * 2 € proginių monetų naujienų rinkėjas + pusiau automatinis perkėlimas (veikia be Claude)
 *
 * 1) „Patikrinti naujienas dabar“ (arba kas savaitę automatiškai):
 *    - perskaito zwei-euro.com naujienų srautą (RSS);
 *    - atrenka naujienas apie šių ir kitų CONFIG.YEARS_AHEAD metų monetas;
 *    - palygina su skirtuku „Euro“ ir įrašo į skirtuką „Naujienos“ su būsena ir nuotrauka;
 *    - (nebūtina) atsiunčia el. laišką su santrauka.
 *
 * 3) Web app kolekcijos puslapiui (GitHub): doGet grąžina sąrašą, doPost įrašo spalvas/reikšmes.
 *    Apsaugota slaptažodžiu (meniu „Puslapio (Web app) slaptažodis“).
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
    .addItem('Puslapio (Web app) slaptažodis', 'showApiKey')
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

/* ------------------------------------------------------------------ */
/*  3) Web app kolekcijos puslapiui                                    */
/* ------------------------------------------------------------------ */

function ss_() {
  try { const a = SpreadsheetApp.getActive(); if (a) return a; } catch (e) {}
  return SpreadsheetApp.openById(CONFIG.SHEET_ID);
}

function apiKey_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('API_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 16); props.setProperty('API_KEY', k); }
  return k;
}

function showApiKey() {
  SpreadsheetApp.getUi().alert('Puslapio slaptažodis',
    'Įvesk jį kolekcijos puslapyje, kai paklaus:\n\n' + apiKey_() +
    '\n\nNiekam jo neduok – su juo galima keisti lentelę.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== apiKey_()) return json_({ ok: false, error: 'bad_key' });
  try { return json_({ ok: true, groups: readCollection_() }); }
  catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  if (b.key !== apiKey_()) return json_({ ok: false, error: 'bad_key' });
  try {
    if (b.action === 'news') return json_({ ok: true, found: checkNews() });
    const n = applyRequests_(b.requests || []);
    return json_({ ok: true, applied: n });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

/** Tas pats sąrašas, kurį puslapis gauna Claude viduje. */
function readCollection_() {
  const sh = ss_().getSheetByName(CONFIG.EURO_SHEET);
  const n = sh.getLastRow();
  const vals = sh.getRange(1, 1, n, 9).getDisplayValues();
  const bgC = sh.getRange(1, 3, n, 1).getBackgrounds();
  const bgG = sh.getRange(1, 7, n, 1).getBackgrounds();
  const cl = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^"+|"+$/g, '').trim();
  const G = []; let cur = null;
  vals.forEach((raw, i) => {
    const row = i + 1, v = raw.map(cl), photo = /^https?:\/\//i.test(v[8]) ? v[8] : '';
    if (/^(year |total)/i.test(v[0])) return;
    if (/^\d{4}(\s|$)/.test(v[0]) && !v.slice(1, 8).some(Boolean)) { cur = { t: v[0], r: [] }; G.push(cur); return; }
    if (!cur) return;
    if (v[1]) cur.r.push({ d: v[0], c: v[1], i: v[2], m: v[3], p: photo, s: hexStatus_(bgC[i][0]), w: [row, 2] });
    if (v[5]) cur.r.push({ d: v[4], c: v[5], i: v[6], m: v[7], p: '', s: hexStatus_(bgG[i][0]), w: [row, 6] });
  });
  return G;
}

function hexStatus_(hex) {
  const m = String(hex || '').match(/^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i);
  if (!m) return 0;
  const r = parseInt(m[1], 16) / 255, g = parseInt(m[2], 16) / 255, b = parseInt(m[3], 16) / 255;
  if (g > 0.65 && b < 0.35 && r < g) return 1;
  if (Math.abs(r - g) < 0.05 && Math.abs(g - b) < 0.05 && r < 0.85) return 2;
  return 0;
}

/** Vykdo puslapio siunčiamus pakeitimus: fono spalvą ir langelių reikšmes (tik „Euro“, stulpeliai A–H). */
function applyRequests_(reqs) {
  const sh = ss_().getSheetByName(CONFIG.EURO_SHEET);
  const sheetId = sh.getSheetId();
  const cellOf = rg => {
    if (!rg || rg.sheetId !== sheetId) throw new Error('netinkamas lapas');
    const row = rg.startRowIndex + 1, col = rg.startColumnIndex + 1;
    if (row < 2 || col < 1 || col > 9) throw new Error('netinkamas langelis');
    return sh.getRange(row, col);
  };
  const hex = c => '#' + ['red', 'green', 'blue']
    .map(k => ('0' + Math.round((c[k] || 0) * 255).toString(16)).slice(-2)).join('');
  let n = 0;
  reqs.forEach(q => {
    if (q.repeatCell) {
      const f = q.repeatCell.cell.userEnteredFormat || {};
      const c = (f.backgroundColorStyle && f.backgroundColorStyle.rgbColor) || f.backgroundColor;
      if (c) { cellOf(q.repeatCell.range).setBackground(hex(c)); n++; }
    } else if (q.updateCells) {
      const v = ((q.updateCells.rows || [])[0] || {}).values || [{}];
      const u = (v[0] || {}).userEnteredValue;
      const cell = cellOf(q.updateCells.range);
      const nf = ((v[0] || {}).userEnteredFormat || {}).numberFormat;
      if (nf && nf.pattern) cell.setNumberFormat(nf.pattern);
      if (!u) cell.setValue('');
      else if ('numberValue' in u) cell.setValue(u.numberValue);
      else cell.setValue(String(u.stringValue || ''));
      n++;
    }
  });
  return n;
}
