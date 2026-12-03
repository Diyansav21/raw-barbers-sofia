/**
 * Raw Barbers – записване на часове в Google таблица
 * --------------------------------------------------
 * Поставя се в: Google таблица → Разширения → Apps Script.
 * Сайтът изпраща всеки запазен час тук и той се появява като нов ред в лист „Записвания“.
 * Към сайта се връщат САМО заетите часове (бръснар, ден, час) – без имена и телефони.
 * „Моите часове“: всеки клиент получава 4-цифрен код (колона „Код“). С телефона и кода си
 * клиентът вижда своите часове и може да ги мести или отказва до 2 часа преди началото.
 * Ако клиент си забрави кода – бръснарят го вижда в колона „Код“ и може да му го каже.
 */

const SHEET_NAME = 'Записвания';
const TZ = 'Europe/Sofia';
const BARBERS = { abudi: 'Абуди', sashko: 'Сашко' };
const OPEN = '10:00', CLOSE = '20:00';
const STATUSES = ['Нов', 'Потвърден', 'Дошъл', 'Не дойде', 'Отменен', 'Преместен'];
const INACTIVE = ['Отменен', 'Преместен'];       // тези часове не заемат място
const CHANGE_HOURS = 2;                           // до колко часа преди началото клиентът може да мести/отказва
const MAX_TRIES = 5;                              // грешни кодове подред, преди входът да се заключи за 15 минути
const HEAD = ['Ден', 'Дата', 'Час', 'До', 'Бръснар', 'Клиент', 'Телефон', 'Услуга', 'Цена €', 'Бележка', 'Статус', 'Записан на', '_start', '_barber', '_min', 'Код', '_id', '_svc'];
// Колони (1 = A)
const C = { name: 6, phone: 7, service: 8, price: 9, status: 11, start: 13, barber: 14, min: 15, code: 16, id: 17, svc: 18 };
const WD = ['нд', 'пн', 'вт', 'ср', 'чт', 'пт', 'сб'];

/* ===================== Бързина: кеш =====================
 * Отговорите за „заети часове“ и „моите часове“ се пазят в кеша на Google за кратко,
 * за да не се чете таблицата при всяко отваряне на сайта. Всяка промяна (от сайта или
 * ръчно в таблицата – чрез onEdit) изчиства кеша, така че данните винаги са верни.
 */
const CACHE_TTL = 300;                 // секунди
const cache_ = () => CacheService.getScriptCache();
function bust_() { cache_().removeAll(['busy', 'rows']); }
/** Ръчна промяна в таблицата (напр. статус „Отменен“) → сайтът я вижда веднага */
function onEdit() { bust_(); }

let SHEET = null;                      // в рамките на една заявка отваряме листа само веднъж
function sheet_() {
  if (SHEET) return SHEET;
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (sh && cache_().get('ready_' + STYLE_VER)) return (SHEET = sh);   // проверките са правени скоро
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME, 0);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.getRange('A:Z').setNumberFormat('@'); // всичко като текст – Google да не „поправя“ дати и телефони
    const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
    if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  }
  // По-стари таблици: добавяме новите колони (Код, _id, _svc)
  if (sh.getRange(1, C.code).getValue() !== 'Код') {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.getRange(1, C.code, sh.getMaxRows(), 3).setNumberFormat('@');
  }
  if (sh.getRange('A1').getNote() !== STYLE_VER) {
    try { style_(ss, sh); } catch (err) { console.error('Оформление: ' + err); } // оформлението никога не спира записването
  }
  cache_().put('ready_' + STYLE_VER, '1', 21600);
  return (SHEET = sh);
}

/* ===================== Оформление ===================== */
const STYLE_VER = 'стил v3';
const UPCOMING = 'Предстоящи';
const COL = {
  green: '#1F3A2E', cream: '#EFE4CF', brass: '#C49A55',
  dayA: '#FFFFFF', dayB: '#F6F1E6', today: '#FFF3CD', line: '#E2DACB', muted: '#9AA0A6'
};
// [ширина, подравняване] за колони A..L
const WIDTHS = [[48, 'center'], [92, 'center'], [62, 'center'], [62, 'center'], [92, 'center'], [150, 'left'],
  [125, 'left'], [250, 'left'], [70, 'center'], [210, 'left'], [112, 'center'], [125, 'center']];

/** Еднакъв вид за „Записвания“ и „Предстоящи“ (колоните са същите A–M) */
function look_(sh, isMain) {
  const rows = Math.max(sh.getMaxRows(), 1000);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  const head = sh.getRange(1, 1, 1, 12);
  head.setBackground(COL.green).setFontColor(COL.cream).setFontWeight('bold').setFontSize(11)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 38);
  sh.setFrozenRows(1);
  const body = sh.getRange(2, 1, rows - 1, 12);
  body.setFontFamily('Roboto').setFontSize(11).setVerticalAlignment('middle').setFontColor('#202124')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
    .setBorder(null, null, true, null, null, true, COL.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(2, rows - 1, 32);
  WIDTHS.forEach(([w, a], i) => { sh.setColumnWidth(i + 1, w); sh.getRange(2, i + 1, rows - 1, 1).setHorizontalAlignment(a); });
  sh.getRange(2, 3, rows - 1, 1).setFontWeight('bold').setFontSize(12);   // Час
  sh.getRange(2, 6, rows - 1, 1).setFontWeight('bold');                   // Клиент
  sh.getRange(2, 8, rows - 1, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP); // Услуга
  sh.getRange(2, 10, rows - 1, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP).setFontColor('#5F6368'); // Бележка
  sh.getRange(2, 12, rows - 1, 1).setFontSize(9).setFontColor(COL.muted); // Записан на
  sh.setColumnWidth(C.code, 70);
  sh.getRange(1, C.code).setBackground(COL.green).setFontColor(COL.cream).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(2, C.code, rows - 1, 1).setHorizontalAlignment('center').setFontFamily('Roboto Mono').setFontSize(11).setFontColor('#5F6368')
    .setBorder(null, null, true, null, null, true, COL.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.hideColumns(C.start, 3);                 // _start, _barber, _min
  sh.hideColumns(C.id, 2);                    // _id, _svc

  const all = sh.getRange(2, 1, rows - 1, 12);
  const R = () => SpreadsheetApp.newConditionalFormatRule();
  const sep = sep_();
  const F = f => f.replace(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/g, sep);   // формулите – според езика на таблицата
  const day = 'IFERROR(DATEVALUE(LEFT($M2,10)),0)';
  const rules = [
    // Отменен – сиво и задраскано
    R().whenFormulaSatisfied(F('=OR($K2="Отменен",$K2="Преместен")')).setBackground('#F1F3F4').setFontColor(COL.muted).setStrikethrough(true).setRanges([all]).build(),
    // Бръснари – цветен „етикет“
    R().whenTextEqualTo('Абуди').setBackground('#DCE8F7').setFontColor('#174EA6').setBold(true).setRanges([sh.getRange(2, 5, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Сашко').setBackground('#F9E2CF').setFontColor('#8A3B0F').setBold(true).setRanges([sh.getRange(2, 5, rows - 1, 1)]).build(),
    // Статус
    R().whenTextEqualTo('Нов').setBackground('#FFE9A8').setFontColor('#6B4E00').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Потвърден').setBackground('#CDEBD6').setFontColor('#0D652D').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Дошъл').setBackground('#1F3A2E').setFontColor('#EFE4CF').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Не дойде').setBackground('#F6D3D3').setFontColor('#A3272B').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    // Минали дни – бледо
    R().whenFormulaSatisfied(F(`=AND($M2<>"",${day}<TODAY())`)).setFontColor(COL.muted).setBackground('#FAFAFA').setRanges([all]).build(),
    // Днес – топъл жълт ред
    R().whenFormulaSatisfied(F(`=${day}=TODAY()`)).setBackground(COL.today).setRanges([all]).build(),
    // Редуване по дни – всеки ден е отделен блок
    R().whenFormulaSatisfied(F(`=AND($M2<>"",ISODD(${day}))`)).setBackground(COL.dayB).setRanges([all]).build()
  ];
  sh.setConditionalFormatRules(rules);
  if (isMain) {
    sh.getRange(2, C.status, rows - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
  }
}

/** В таблици с десетична запетая (напр. български език) аргументите във формулите се делят с „;“ */
function sep_() {
  const loc = String(SpreadsheetApp.getActive().getSpreadsheetLocale() || 'en');
  return /^(en|ja|zh|ko|th|he|iw|hi|ms|fil|ga|cy|sw|mt|zu|yo)/.test(loc) ? ',' : ';';
}

function style_(ss, sh) {
  look_(sh, true);
  sh.setTabColor(COL.brass);
  // Лист „Предстоящи“ – само днешните и бъдещите неотменени часове, подредени по време (само за четене)
  let up = ss.getSheetByName(UPCOMING);
  if (!up) up = ss.insertSheet(UPCOMING, 0);
  up.clear();
  up.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  const S = `'${SHEET_NAME}'!`;
  up.getRange('A2').setFormula(
    `=IFERROR(SORT(FILTER(${S}A2:R, ${S}M2:M<>"", IFERROR(DATEVALUE(LEFT(${S}M2:M,10)),0)>=TODAY(), ${S}K2:K<>"Отменен", ${S}K2:K<>"Преместен"), 13, TRUE), "Няма предстоящи часове")`
      .replace(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/g, sep_()));
  look_(up, false);
  up.setTabColor(COL.green);
  up.getRange('L1').setNote('Статусът се сменя в лист „Записвания“.');
  ss.setActiveSheet(up); ss.moveActiveSheet(1);
  sh.getRange('A1').setNote(STYLE_VER);
}

/** Еднократно: пусни тази функция от редактора, за да се създаде листът и да дадеш разрешения. */
function setup() {
  const sh = sheet_();
  style_(SpreadsheetApp.getActive(), sh); // прилага оформлението отново
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const toMin_ = t => { const [h, m] = String(t).split(':').map(Number); return h * 60 + m; };
const hhmm_ = m => ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2);

/** Google понякога превръща текста в дата – връщаме го обратно в 'yyyy-MM-dd HH:mm' */
const startText_ = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v);

/** Телефон в един вид: 0888 123 456 / +359888123456 / 00359… → 359888123456 */
function norm_(p) {
  let d = String(p || '').replace(/\D/g, '');
  if (d.startsWith('00')) d = d.slice(2);
  if (d.length === 10 && d.startsWith('0')) d = '359' + d.slice(1);
  return d;
}
const nowText_ = (plusHours) => Utilities.formatDate(new Date(Date.now() + (plusHours || 0) * 3600e3), TZ, 'yyyy-MM-dd HH:mm');

/** Всички редове: { row: номер на реда, r: стойности, st: 'yyyy-MM-dd HH:mm' } */
function rows_() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues()
    .map((r, i) => ({ row: i + 2, r, st: startText_(r[C.start - 1]) }));
}
/** Същото като rows_(), но от кеша (само за четене – за записи винаги четем наново) */
function rowsCached_() {
  const hit = cache_().get('rows');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const all = rows_();
  const json = JSON.stringify(all);
  if (json.length < 95000) cache_().put('rows', json, CACHE_TTL);
  return all;
}
const isActive_ = x => INACTIVE.indexOf(String(x.r[C.status - 1])) < 0 && !!x.st;

/** Всички активни записвания от днес нататък */
function active_(all) {
  const today = nowText_().slice(0, 10);
  return (all || rows_()).filter(x => isActive_(x) && x.st.slice(0, 10) >= today)
    .map(x => ({ b: String(x.r[C.barber - 1]), d: x.st.slice(0, 10), s: x.st.slice(11, 16), m: Number(x.r[C.min - 1]) || 30, id: String(x.r[C.id - 1]) }));
}

/** Кодът на клиента с този телефон (или '' ако още няма) */
function codeFor_(all, np) {
  const hit = all.find(x => norm_(x.r[C.phone - 1]) === np && String(x.r[C.code - 1]).trim());
  return hit ? String(hit.r[C.code - 1]).trim() : '';
}

/** Проверка на телефон + код, с ограничение на грешните опити */
function auth_(all, phone, code) {
  const np = norm_(phone);
  if (np.length < 8) return { error: 'data' };
  const cache = CacheService.getScriptCache(), key = 'try_' + np;
  const tries = Number(cache.get(key) || 0);
  if (tries >= MAX_TRIES) return { error: 'locked' };
  const real = codeFor_(all, np);
  if (!real || String(code || '').trim() !== real) {
    cache.put(key, String(tries + 1), 900);
    return { error: real ? 'badcode' : 'nouser' };
  }
  cache.remove(key);
  return { np, code: real };
}

/** Един час, както го вижда клиентът */
function view_(x) {
  const r = x.r, st = x.st, status = String(r[C.status - 1]);
  let svc = {};
  try { svc = JSON.parse(String(r[C.svc - 1] || '{}')); } catch (e) {}
  return {
    id: String(r[C.id - 1]), date: st.slice(0, 10), time: st.slice(11, 16), end: String(r[3]),
    barberId: String(r[C.barber - 1]), barber: String(r[4]), service: String(r[C.service - 1]),
    price: String(r[C.price - 1]), status, svc,
    canChange: !!String(r[C.id - 1]) && INACTIVE.indexOf(status) < 0 && status !== 'Дошъл' && status !== 'Не дойде' && st >= nowText_(CHANGE_HOURS)
  };
}

/** Сайтът пита: кои часове са заети? (без лични данни) */
function doGet() {
  const hit = cache_().get('busy');
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const out = JSON.stringify({ ok: true, v: 2, busy: active_().map(({ b, d, s, m }) => ({ b, d, s, m })) });
  cache_().put('busy', out, CACHE_TTL);
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/** Всички действия от сайта: записване (по подразбиране), „mine“, „cancel“ */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse(e.postData.contents || '{}');
    if (b.website) return json_({ ok: true }); // капан за ботове
    if (b.action === 'mine') return json_(mine_(b));
    if (b.action === 'cancel') return json_(cancel_(b));
    return json_(book_(b));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

/** „Моите часове“ – всички часове на клиента */
function mine_(b) {
  const all = rowsCached_(), a = auth_(all, b.phone, b.code);
  if (a.error) return { ok: false, error: a.error };
  const own = all.filter(x => norm_(x.r[C.phone - 1]) === a.np && x.st);
  // Името, с което клиентът се записва най-често (при равенство – първото)
  const cnt = {};
  own.forEach(x => { const n = String(x.r[C.name - 1]).trim(); if (n) cnt[n] = (cnt[n] || 0) + 1; });
  const name = Object.keys(cnt).sort((p, q) => cnt[q] - cnt[p])[0] || '';
  return { ok: true, name, list: own.map(view_) };
}

/** Отказ на час */
function cancel_(b) {
  const all = rows_(), a = auth_(all, b.phone, b.code);
  if (a.error) return { ok: false, error: a.error };
  if (!b.id) return { ok: false, error: 'notfound' };
  const x = all.find(y => String(y.r[C.id - 1]) === String(b.id) && norm_(y.r[C.phone - 1]) === a.np);
  if (!x) return { ok: false, error: 'notfound' };
  if (!view_(x).canChange) return { ok: false, error: 'late' };
  sheet_().getRange(x.row, C.status).setValue('Отменен');
  bust_();
  return { ok: true };
}

/** Нов час (или преместване, ако има moveId) */
function book_(b) {
  const name = String(b.name || '').trim().slice(0, 60);
  const phone = String(b.phone || '').trim().slice(0, 25);
  const date = String(b.date || '');
  const time = String(b.time || '');
  const min = Math.max(10, Math.min(240, Number(b.duration) || 30));
  if (!name || !/^[+\d][\d\s\-().\/]{6,24}$/.test(phone)) return { ok: false, error: 'data' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !/^\d{2}:\d{2}$/.test(time)) return { ok: false, error: 'data' };
  const start = toMin_(time), end = start + min;
  if (start < toMin_(OPEN) || end > toMin_(CLOSE)) return { ok: false, error: 'hours' };
  if (`${date} ${time}` < nowText_()) return { ok: false, error: 'past' };

  const all = rows_(), np = norm_(phone);
  const existing = codeFor_(all, np);
  let authed = false;

  // Преместване: старият час трябва да е на същия клиент и да може още да се мести
  let old = null;
  if (b.moveId) {
    const a = auth_(all, phone, b.code);
    if (a.error) return { ok: false, error: a.error };
    authed = true;
    old = all.find(y => String(y.r[C.id - 1]) === String(b.moveId) && norm_(y.r[C.phone - 1]) === np);
    if (!old) return { ok: false, error: 'notfound' };
    if (!view_(old).canChange) return { ok: false, error: 'late' };
  } else if (existing && String(b.code || '').trim() === existing) {
    authed = true;
  }

  // Кой бръснар е свободен (при „Първи свободен“ пробваме всички). Старият час не се брои за зает.
  const wanted = (Array.isArray(b.barbers) ? b.barbers : [b.barberId]).filter(id => BARBERS[id]);
  const oldId = old ? String(old.r[C.id - 1]) : null;
  const taken = active_(all).filter(x => x.id !== oldId);
  const freeId = wanted.find(id => !taken.some(x => x.b === id && x.d === date && toMin_(x.s) < end && start < toMin_(x.s) + x.m));
  if (!freeId) return { ok: false, error: 'taken' };

  const sh = sheet_();
  if (old) sh.getRange(old.row, C.status).setValue('Преместен');

  const code = existing || ('000' + Math.floor(Math.random() * 10000)).slice(-4);
  const id = Utilities.getUuid().slice(0, 8);
  const svc = JSON.stringify({ s: String(b.serviceId || '').slice(0, 20), a: (Array.isArray(b.addonIds) ? b.addonIds : []).slice(0, 6).map(String) });
  const d = new Date(date + 'T12:00:00');
  const note = String(b.note || '').slice(0, 300);
  const row = [
    WD[d.getDay()],
    date.split('-').reverse().join('.'),
    time, hhmm_(end),
    BARBERS[freeId], name, phone,
    String(b.service || '').slice(0, 200),
    String(b.price || ''),
    old ? ('Преместен от ' + old.st.slice(8, 10) + '.' + old.st.slice(5, 7) + ' ' + old.st.slice(11, 16) + (note ? ' · ' + note : '')) : note,
    'Нов',
    Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm'),
    `${date} ${time}`, freeId, String(min),
    code, id, svc
  ];
  const at = sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]); // като текст, без автоматични дати
  // Подреждаме по дата и час – най-близките часове са най-горе
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort({ column: C.start, ascending: true });
  bust_();

  // Кодът се връща само на нов клиент или на клиент, който вече го е въвел.
  // Ако номерът има код, но той не е подаден – часът се записва, но кодът не се показва (защита).
  return { ok: true, barber: freeId, id, code: (authed || !existing) ? code : undefined, linked: !!existing && !authed, moved: !!old };
}
