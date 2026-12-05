/**
 * Raw Barbers – записване на часове в Google таблица
 * --------------------------------------------------
 * Поставя се в: Google таблица → Разширения → Apps Script.
 *
 * Листове:
 *  • „Абуди“ и „Сашко“ – графикът на всеки бръснар. Тук влизат часовете от сайта, а бръснарят
 *    може да впише и час на ръка (клиент по телефона). Вписаният час веднага става зает в сайта.
 *    Изтрит ред или статус „Отменен“ освобождава часа.
 *  • „Предстоящи“ – общ преглед на двамата (обновява се сам, само за четене).
 *
 * Към сайта се връщат САМО заетите часове (бръснар, ден, час) – без имена и телефони.
 * „Моите часове“: всеки клиент получава 4-цифрен код (колона „Код“). С телефона и кода си
 * клиентът вижда своите часове и може да ги мести или отказва до 2 часа преди началото.
 */

const TZ = 'Europe/Sofia';
const BARBERS = { abudi: 'Абуди', sashko: 'Сашко' };                 // id → име на листа
const TAB_COLORS = { abudi: '#4A7BC8', sashko: '#D9822B' };
const OPEN = '10:00', CLOSE = '20:00';
const STATUSES = ['Нов', 'Потвърден', 'Дошъл', 'Не дойде', 'Отменен', 'Преместен'];
const INACTIVE = ['Отменен', 'Преместен'];       // тези часове не заемат място
const CHANGE_HOURS = 2;                           // до колко часа преди началото клиентът може да мести/отказва
const MAX_TRIES = 5;                              // грешни кодове подред, преди входът да се заключи за 15 минути
const MINUTES = []; for (let m = 10; m <= 120; m += 5) MINUTES.push(String(m)); MINUTES.push('150', '180', '240');
// Услуги: име → [минути, цена €]. При избор на услуга на ръка Мин и Цена се попълват сами.
const SERVICE_INFO = {
  'Мъжко подстригване': [30, 18], 'Подстригване с преливане': [45, 22], 'Подстригване + брада': [60, 30],
  'Оформяне на брада': [30, 14], 'Подстригване на деца': [30, 14], 'Класическо бръснене': [30, 16],
  'Военна подстрижка': [20, 12], 'Боядисване на коса': [45, 25], 'Къдрене': [90, 45]
};
const SERVICES = Object.keys(SERVICE_INFO);
const SOURCES = ['Сайт', 'Телефон', 'На място', 'Ръчно'];
const HELP = 'Нов час на ръка: избери Дата, после Час (показват се само свободните) и напиши името на клиента.\nУслуга → Мин и Цена се попълват сами.\nЧасът веднага става зает в сайта.\nОтказ: статус „Отменен“ или изтрий реда.';

// Колони в листа на бръснаря (1 = A)
const HEAD = ['📅 Дата', 'Час', 'Мин', 'Клиент', 'Телефон', 'Услуга', 'Цена €', 'Бележка', 'Статус', 'Източник', 'Код', 'Записан на', '_id', '_svc'];
const C = { date: 1, time: 2, min: 3, name: 4, phone: 5, service: 6, price: 7, note: 8, status: 9, source: 10, code: 11, created: 12, id: 13, svc: 14 };
const VERSION = 'v7';
const UPCOMING = 'Предстоящи';
const OLD_SHEET = 'Записвания', OLD_RENAMED = 'Стари записвания';
const COL = { green: '#1F3A2E', cream: '#EFE4CF', brass: '#C49A55', dayB: '#F6F1E6', today: '#FFF3CD', line: '#E2DACB', muted: '#9AA0A6' };

/* ===================== Помощни ===================== */
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const toMin_ = t => { const [h, m] = String(t).split(':').map(Number); return h * 60 + m; };
const hhmm_ = m => ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2);
const nowText_ = (plusHours) => Utilities.formatDate(new Date(Date.now() + (plusHours || 0) * 3600e3), TZ, 'yyyy-MM-dd HH:mm');
const ss_ = () => SpreadsheetApp.getActive();
let SS_TZ = null;
const ssTz_ = () => SS_TZ || (SS_TZ = ss_().getSpreadsheetTimeZone() || TZ);

/** Телефон в един вид: 0888 123 456 / +359888123456 / 00359… → 359888123456 */
function norm_(p) {
  let d = String(p || '').replace(/\D/g, '');
  if (d.startsWith('00')) d = d.slice(2);
  if (d.length === 10 && d.startsWith('0')) d = '359' + d.slice(1);
  return d;
}
/** Дата от клетка (истинска дата или текст „5.12.2026“ / „2026-12-05“) → 'yyyy-MM-dd' */
function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ssTz_(), 'yyyy-MM-dd');
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${('0' + m[2]).slice(-2)}-${('0' + m[3]).slice(-2)}`;
  m = s.match(/(\d{1,2})[./](\d{1,2})[./](\d{2,4})/);
  if (m) return `${m[3].length === 2 ? '20' + m[3] : m[3]}-${('0' + m[2]).slice(-2)}-${('0' + m[1]).slice(-2)}`;
  return '';
}
/** Час от клетка („10:00“, „9.30“ или време) → 'HH:mm' */
function timeKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ssTz_(), 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2})[:.](\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
/** В таблици с десетична запетая (напр. български език) аргументите във формулите се делят с „;“ */
function sep_() {
  const loc = String(ss_().getSpreadsheetLocale() || 'en');
  return /^(en|ja|zh|ko|th|he|iw|hi|ms|fil|ga|cy|sw|mt|zu|yo)/.test(loc) ? ',' : ';';
}
const F_ = f => f.replace(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/g, sep_());

/* ===================== Кеш (бързина) =====================
 * Отговорите се пазят за кратко в кеша на Google. Всяка промяна – от сайта или ръчно
 * в таблицата (onEdit) – изчиства кеша, така че сайтът винаги вижда вярното.
 */
const CACHE_TTL = 60;      // изтрит цял ред не задейства onEdit – затова кешът живее най-много минута
const cache_ = () => CacheService.getScriptCache();
function bust_() { cache_().removeAll(['busy', 'recs']); }

/** Всяка ръчна промяна в таблицата: кешът се чисти, празните полета се попълват и „Предстоящи“ се обновява */
function onEdit(e) {
  bust_();
  READY = true;   // при редакция листовете вече съществуват – не пускаме тежкото оформяне (простите тригери имат 30 сек.)
  try {
    const sh = e && e.range ? e.range.getSheet() : null;
    if (!sh || Object.values(BARBERS).indexOf(sh.getName()) < 0) return;
    autofill_(sh, e.range.getRow(), e.range.getNumRows());
    guard_(sh, e.range.getRow(), e.range.getNumRows(), e.range.getColumn());
    refreshUpcoming_();
  } catch (err) { console.error(err); }
}
/** Всички възможни начални часове (през 15 минути) */
function allTimes_() { const t = []; for (let m = toMin_(OPEN); m < toMin_(CLOSE); m += 15) t.push(hhmm_(m)); return t; }
const DV_ = () => SpreadsheetApp.newDataValidation();
const timeRule_ = list => DV_().requireValueInList(list.length ? list : ['няма свободни'], true).setAllowInvalid(false)
  .setHelpText('Показват се само свободните часове за този ден').build();

/**
 * Пази от двойно записване при ръчно вписване:
 *  • щом е избрана дата, падащото меню „Час“ на реда показва само свободните часове на този бръснар
 *    (според продължителността на часа и всички останали часове – от сайта и ръчни);
 *  • ако все пак се избере зает час, той се изчиства и излиза съобщение.
 */
function guard_(sh, row, rows, col) {
  const r0 = Math.max(row, 2), n = Math.min(row + rows, sh.getLastRow() + 1) - r0;
  if (n < 1 || n > 400) return;
  const bid = Object.keys(BARBERS).find(id => BARBERS[id] === sh.getName());
  const today = nowText_().slice(0, 10), nowMin = toMin_(nowText_().slice(11, 16));
  const mine = sheetRecs_(sh, bid).filter(isActive_);
  const block = sh.getRange(r0, 1, n, C.status).getValues();
  for (let r = r0; r < r0 + n; r++) {
    const v = block[r - r0];
    const date = dateKey_(v[C.date - 1]), time = timeKey_(v[C.time - 1]);
    const min = Number(String(v[C.min - 1]).replace(/\D/g, '')) || 30;
    const cell = sh.getRange(r, C.time);
    if (!date) { cell.setDataValidation(timeRule_(allTimes_())); continue; }
    const others = mine.filter(x => x.date === date && x.row !== r);
    const clash = t => others.find(x => toMin_(x.time) < toMin_(t) + min && toMin_(t) < toMin_(x.time) + x.min);
    const free = date < today ? allTimes_() : allTimes_().filter(t =>
      toMin_(t) + min <= toMin_(CLOSE) && !(date === today && toMin_(t) <= nowMin) && !clash(t));
    cell.setDataValidation(timeRule_(free));
    const st = String(v[C.status - 1]).trim();
    const hit = time && INACTIVE.indexOf(st) < 0 && date >= today ? clash(time) : null;
    if (hit) {
      const who = `${hit.time}–${hhmm_(toMin_(hit.time) + hit.min)}${hit.name ? ' (' + hit.name + ')' : ''}`;
      if (col === C.time || col === C.date) {
        cell.setValue('');
        cell.setNote('Часът беше зает: ' + who + '. Избери свободен час от списъка.');
        ss_().toast(`${time} е зает при ${BARBERS[bid]}: ${who}. Избери друг час.`, 'Зает час', 8);
      } else {
        cell.setNote('⚠ Застъпва се с ' + who);
        ss_().toast(`Часът ${time} вече се застъпва с ${who}. Смени часа.`, 'Застъпване', 8);
      }
    } else if (cell.getNote()) cell.setNote('');
  }
}

/** Ръчно вписан ред: услуга → минути и цена; нов час → статус „Потвърден“ и източник „Ръчно“ */
function autofill_(sh, row, rows) {
  const r0 = Math.max(row, 2), n = Math.min(row + rows, sh.getLastRow() + 1) - r0;
  if (n < 1 || n > 200) return;
  const rng = sh.getRange(r0, 1, n, C.source), vals = rng.getValues();
  let changed = false;
  vals.forEach(r => {
    const info = SERVICE_INFO[String(r[C.service - 1]).trim()];
    if (info && r[C.min - 1] === '') { r[C.min - 1] = String(info[0]); changed = true; }
    if (info && r[C.price - 1] === '') { r[C.price - 1] = String(info[1]); changed = true; }
    if (r[C.date - 1] !== '' && r[C.time - 1] !== '') {
      if (r[C.status - 1] === '') { r[C.status - 1] = 'Потвърден'; changed = true; }
      if (r[C.source - 1] === '') { r[C.source - 1] = 'Ръчно'; changed = true; }
    }
  });
  if (changed) rng.setValues(vals);
}
/** Меню „Raw Barbers“ в таблицата */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Raw Barbers')
    .addItem('Обнови свободните часове', 'refreshFree')
    .addItem('Подреди по дата и час', 'sortAll')
    .addItem('Обнови „Предстоящи“', 'refreshUpcoming')
    .addItem('Обнови оформлението', 'setup')
    .addSeparator()
    .addItem('Версия ' + VERSION, 'about')
    .addToUi();
}
function about() { ss_().toast('Кодът е версия ' + VERSION + '. Заетите часове се махат от менюто „Час“, след като изберете дата.', 'Raw Barbers', 8); }
/** Ръчно от менюто: преизчислява свободните часове за всички редове на отворения лист */
function refreshFree() {
  ensure_();
  const sh = ss_().getActiveSheet();
  if (Object.values(BARBERS).indexOf(sh.getName()) < 0) { ss_().toast('Отвори листа на Абуди или Сашко.', 'Raw Barbers', 5); return; }
  guard_(sh, 2, Math.max(sh.getLastRow() - 1, 1), 0);
  ss_().toast('Менютата „Час“ показват само свободните часове.', 'Готово', 5);
}
function sortAll() { Object.keys(BARBERS).forEach(id => sortSheet_(barberSheet_(id))); refreshUpcoming_(); bust_(); }
function refreshUpcoming() { refreshUpcoming_(); }

/* ===================== Листове ===================== */
let READY = false;
/** Подготвя всичко веднъж (листове, оформление, преместване на старите записи) */
function ensure_(force) {
  if (READY && !force) return;
  if (!force && cache_().get('ready_' + VERSION)) { READY = true; return; }
  const ss = ss_();
  let created = false;
  Object.keys(BARBERS).forEach(id => {
    let sh = ss.getSheetByName(BARBERS[id]);
    if (!sh) { sh = ss.insertSheet(BARBERS[id]); created = true; }
    if (force || sh.getRange('A1').getNote().indexOf(VERSION) < 0) {
      try { styleBarber_(sh, id); guard_(sh, 2, Math.max(sh.getLastRow() - 1, 1), 0); } catch (err) { console.error(err); }
    }
  });
  migrateOld_();
  let up = ss.getSheetByName(UPCOMING);
  if (!up) { up = ss.insertSheet(UPCOMING); created = true; }
  if (force || up.getRange('A1').getNote() !== VERSION) { try { styleUpcoming_(up); } catch (err) { console.error(err); } }
  // ред на листовете: Предстоящи, Абуди, Сашко
  // ред на листовете (само при създаване, за да не прескача отворения лист): Предстоящи, Абуди, Сашко
  if (created) [UPCOMING, BARBERS.abudi, BARBERS.sashko].forEach((n, i) => { const s = ss.getSheetByName(n); if (s) { ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); } });
  ['Sheet1', 'Лист1', 'Лист 1'].forEach(n => { const s = ss.getSheetByName(n); if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s); });
  cache_().put('ready_' + VERSION, '1', 21600);
  READY = true;
}
const barberSheet_ = id => { ensure_(); return ss_().getSheetByName(BARBERS[id]); };

/** Еднократно от редактора: създава/обновява листовете и оформлението */
function setup() { ensure_(true); refreshUpcoming_(); bust_(); }

function styleBarber_(sh, id) {
  const rows = Math.max(sh.getMaxRows(), 1000);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() < HEAD.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEAD.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setBackground(COL.green).setFontColor(COL.cream)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 38); sh.setFrozenRows(1); sh.setTabColor(TAB_COLORS[id]);
  const n = rows - 1, R = c => sh.getRange(2, c, n, 1);
  // формати: дата като дата (с ден от седмицата), всичко друго като текст
  sh.getRange(2, 2, n, HEAD.length - 1).setNumberFormat('@');
  R(C.date).setNumberFormat('ddd, dd.mm.yyyy');
  sh.getRange(2, 1, n, HEAD.length).setFontFamily('Roboto').setFontSize(11).setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
    .setBorder(null, null, true, null, null, true, COL.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(2, n, 32);
  const W = [[118, 'center'], [62, 'center'], [52, 'center'], [150, 'left'], [125, 'left'], [230, 'left'], [64, 'center'],
    [200, 'left'], [108, 'center'], [74, 'center'], [62, 'center'], [118, 'center']];
  W.forEach(([w, a], i) => { sh.setColumnWidth(i + 1, w); R(i + 1).setHorizontalAlignment(a); });
  R(C.time).setFontWeight('bold').setFontSize(12);
  R(C.name).setFontWeight('bold');
  R(C.service).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  R(C.note).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP).setFontColor('#5F6368');
  R(C.source).setFontSize(9).setFontColor(COL.brass);
  R(C.code).setFontFamily('Roboto Mono').setFontColor('#5F6368');
  R(C.created).setFontSize(9).setFontColor(COL.muted);
  sh.hideColumns(C.id, 2);

  // падащи менюта – така ръчно вписаният час винаги е в правилния вид
  const DV = DV_, times = allTimes_();
  R(C.date).setDataValidation(DV().requireDate().setAllowInvalid(false).setHelpText('Двоен клик (на телефона – докосни) → излиза календар').build());
  R(C.time).setDataValidation(DV().requireValueInList(times, true).setAllowInvalid(false).setHelpText('Избери час от списъка').build());
  R(C.min).setDataValidation(DV().requireValueInList(MINUTES, true).setAllowInvalid(true).setHelpText('Колко минути (празно = 30)').build());
  R(C.service).setDataValidation(DV().requireValueInList(SERVICES, true).setAllowInvalid(true).build());
  R(C.status).setDataValidation(DV().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
  R(C.source).setDataValidation(DV().requireValueInList(SOURCES, true).setAllowInvalid(true).build());
  sh.getRange('A1').setNote(HELP + '\n\n' + VERSION);

  const all = sh.getRange(2, 1, n, C.created);
  const NR = () => SpreadsheetApp.newConditionalFormatRule();
  const st = c => sh.getRange(2, c, n, 1);
  sh.setConditionalFormatRules([
    NR().whenFormulaSatisfied(F_('=OR($I2="Отменен",$I2="Преместен")')).setBackground('#F1F3F4').setFontColor(COL.muted).setStrikethrough(true).setRanges([all]).build(),
    NR().whenTextEqualTo('Нов').setBackground('#FFE9A8').setFontColor('#6B4E00').setBold(true).setRanges([st(C.status)]).build(),
    NR().whenTextEqualTo('Потвърден').setBackground('#CDEBD6').setFontColor('#0D652D').setBold(true).setRanges([st(C.status)]).build(),
    NR().whenTextEqualTo('Дошъл').setBackground('#1F3A2E').setFontColor('#EFE4CF').setBold(true).setRanges([st(C.status)]).build(),
    NR().whenTextEqualTo('Не дойде').setBackground('#F6D3D3').setFontColor('#A3272B').setBold(true).setRanges([st(C.status)]).build(),
    NR().whenFormulaSatisfied(F_('=AND($A2<>"",$A2<TODAY())')).setFontColor(COL.muted).setBackground('#FAFAFA').setRanges([all]).build(),
    NR().whenFormulaSatisfied('=$A2=TODAY()').setBackground(COL.today).setRanges([all]).build(),
    NR().whenFormulaSatisfied(F_('=AND($A2<>"",ISODD($A2))')).setBackground(COL.dayB).setRanges([all]).build()
  ]);
}

/* ===================== Четене на всички часове ===================== */
/** Всички редове от листовете на бръснарите като записи */
function recs_() {
  ensure_();
  const out = [];
  Object.keys(BARBERS).forEach(bid => { const sh = ss_().getSheetByName(BARBERS[bid]); if (sh) out.push(...sheetRecs_(sh, bid)); });
  return out;
}
/** Редовете на един бръснар */
function sheetRecs_(sh, bid) {
  const out = [], n = sh.getLastRow() - 1;
  if (n < 1) return out;
  sh.getRange(2, 1, n, HEAD.length).getValues().forEach((r, i) => {
      const date = dateKey_(r[C.date - 1]), time = timeKey_(r[C.time - 1]);
      if (!date || !time) return;                       // празен или непълен ред
      out.push({
        bid, row: i + 2, date, time, st: `${date} ${time}`,
        min: Number(String(r[C.min - 1]).replace(/\D/g, '')) || 30,
        name: String(r[C.name - 1]).trim(), phone: String(r[C.phone - 1]).trim(),
        service: String(r[C.service - 1]).trim(), price: String(r[C.price - 1]).trim(),
        status: String(r[C.status - 1]).trim(), code: String(r[C.code - 1]).trim(),
        id: String(r[C.id - 1]).trim(), svc: String(r[C.svc - 1]).trim()
      });
  });
  return out;
}
/** Същото, но от кеша (само за четене; за записи винаги четем наново) */
function recsCached_() {
  const hit = cache_().get('recs');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const all = recs_(), json = JSON.stringify(all);
  if (json.length < 95000) cache_().put('recs', json, CACHE_TTL);
  return all;
}
const isActive_ = x => INACTIVE.indexOf(x.status) < 0;

/** Активните часове от днес нататък (заемат място) */
function active_(all) {
  const today = nowText_().slice(0, 10);
  return (all || recs_()).filter(x => isActive_(x) && x.date >= today)
    .map(x => ({ b: x.bid, d: x.date, s: x.time, m: x.min, id: x.id }));
}

/* ===================== „Предстоящи“ ===================== */
const UP_HEAD = ['Дата', 'Час', 'До', 'Бръснар', 'Клиент', 'Телефон', 'Услуга', 'Цена €', 'Бележка', 'Статус', 'Код'];
function styleUpcoming_(up) {
  up.clear();
  const rows = Math.max(up.getMaxRows(), 500), n = rows - 1;
  up.getRange(1, 1, 1, UP_HEAD.length).setValues([UP_HEAD]).setBackground(COL.green).setFontColor(COL.cream)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  up.setRowHeight(1, 38); up.setFrozenRows(1); up.setTabColor(COL.green);
  up.getRange(2, 2, n, UP_HEAD.length - 1).setNumberFormat('@');
  up.getRange(2, 1, n, 1).setNumberFormat('ddd, dd.mm.yyyy');
  up.getRange(2, 1, n, UP_HEAD.length).setFontFamily('Roboto').setFontSize(11).setVerticalAlignment('middle')
    .setBorder(null, null, true, null, null, true, COL.line, SpreadsheetApp.BorderStyle.SOLID);
  up.setRowHeights(2, n, 32);
  [[118, 'center'], [62, 'center'], [62, 'center'], [92, 'center'], [150, 'left'], [125, 'left'], [230, 'left'], [64, 'center'], [200, 'left'], [108, 'center'], [62, 'center']]
    .forEach(([w, a], i) => { up.setColumnWidth(i + 1, w); up.getRange(2, i + 1, n, 1).setHorizontalAlignment(a); });
  up.getRange(2, 2, n, 1).setFontWeight('bold').setFontSize(12);
  up.getRange(2, 5, n, 1).setFontWeight('bold');
  const all = up.getRange(2, 1, n, UP_HEAD.length), NR = () => SpreadsheetApp.newConditionalFormatRule(), col = c => up.getRange(2, c, n, 1);
  up.setConditionalFormatRules([
    NR().whenTextEqualTo(BARBERS.abudi).setBackground('#DCE8F7').setFontColor('#174EA6').setBold(true).setRanges([col(4)]).build(),
    NR().whenTextEqualTo(BARBERS.sashko).setBackground('#F9E2CF').setFontColor('#8A3B0F').setBold(true).setRanges([col(4)]).build(),
    NR().whenTextEqualTo('Нов').setBackground('#FFE9A8').setFontColor('#6B4E00').setBold(true).setRanges([col(10)]).build(),
    NR().whenTextEqualTo('Потвърден').setBackground('#CDEBD6').setFontColor('#0D652D').setBold(true).setRanges([col(10)]).build(),
    NR().whenFormulaSatisfied('=$A2=TODAY()').setBackground(COL.today).setRanges([all]).build(),
    NR().whenFormulaSatisfied(F_('=AND($A2<>"",ISODD($A2))')).setBackground(COL.dayB).setRanges([all]).build()
  ]);
  up.getRange('A1').setNote(VERSION);
}
/** Пренаписва „Предстоящи“ – всички активни часове от днес нататък, подредени по време */
function refreshUpcoming_(all) {
  ensure_();
  const up = ss_().getSheetByName(UPCOMING);
  const today = nowText_().slice(0, 10);
  const list = (all || recs_()).filter(x => isActive_(x) && x.date >= today).sort((a, b) => a.st < b.st ? -1 : a.st > b.st ? 1 : 0);
  const last = up.getLastRow();
  if (last > 1) up.getRange(2, 1, last - 1, UP_HEAD.length).clearContent();
  if (!list.length) { up.getRange(2, 1).setValue(''); up.getRange(2, 5).setValue('Няма предстоящи часове'); return; }
  up.getRange(2, 1, list.length, UP_HEAD.length).setValues(list.map(x => [
    x.date, x.time, hhmm_(toMin_(x.time) + x.min), BARBERS[x.bid], x.name, x.phone, x.service, x.price, '', x.status || 'Нов', x.code
  ]));
}

/** Подрежда листа на бръснаря по дата и час */
function sortSheet_(sh) {
  const n = sh.getLastRow() - 1;
  if (n > 1) sh.getRange(2, 1, n, HEAD.length).sort([{ column: C.date, ascending: true }, { column: C.time, ascending: true }]);
}

/* ===================== Старите записи → листовете на бръснарите ===================== */
function migrateOld_() {
  const ss = ss_(), old = ss.getSheetByName(OLD_SHEET);
  if (!old) return;
  const n = old.getLastRow() - 1;
  if (n > 0) {
    const hdr = old.getRange(1, 1, 1, old.getLastColumn()).getValues()[0].map(String);
    const ix = h => hdr.indexOf(h);
    const vals = old.getRange(2, 1, n, hdr.length).getValues();
    const by = {};
    vals.forEach(r => {
      const bid = String(r[ix('_barber')] || '').trim();
      let start = r[ix('_start')];
      start = start instanceof Date ? Utilities.formatDate(start, ssTz_(), 'yyyy-MM-dd HH:mm') : String(start || '');
      if (!BARBERS[bid] || !/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(start)) return;
      (by[bid] = by[bid] || []).push([
        start.slice(0, 10), start.slice(11, 16), String(r[ix('_min')] || '30'), r[ix('Клиент')], String(r[ix('Телефон')] || ''),
        r[ix('Услуга')], String(r[ix('Цена €')] || ''), r[ix('Бележка')], r[ix('Статус')] || 'Нов', 'Сайт',
        ix('Код') >= 0 ? String(r[ix('Код')] || '') : '', String(r[ix('Записан на')] || ''),
        ix('_id') >= 0 ? String(r[ix('_id')] || '') : '', ix('_svc') >= 0 ? String(r[ix('_svc')] || '') : ''
      ]);
    });
    Object.keys(by).forEach(bid => {
      const sh = ss.getSheetByName(BARBERS[bid]);
      sh.getRange(sh.getLastRow() + 1, 1, by[bid].length, HEAD.length).setValues(by[bid]);
      sortSheet_(sh);
    });
  }
  old.setName(OLD_RENAMED);           // пазим стария лист за справка, но вече не се чете
  old.setTabColor('#9AA0A6');
  ss.setActiveSheet(old); ss.moveActiveSheet(ss.getSheets().length);
}

/* ===================== Код и вход ===================== */
function codeFor_(all, np) {
  const hit = all.find(x => norm_(x.phone) === np && x.code);
  return hit ? hit.code : '';
}
function auth_(all, phone, code) {
  const np = norm_(phone);
  if (np.length < 8) return { error: 'data' };
  const cache = cache_(), key = 'try_' + np;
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
  let svc = {};
  try { svc = JSON.parse(x.svc || '{}'); } catch (e) {}
  const status = x.status || 'Нов';
  return {
    id: x.id, date: x.date, time: x.time, end: hhmm_(toMin_(x.time) + x.min),
    barberId: x.bid, barber: BARBERS[x.bid], service: x.service, price: x.price, status, svc,
    canChange: !!x.id && INACTIVE.indexOf(status) < 0 && status !== 'Дошъл' && status !== 'Не дойде' && x.st >= nowText_(CHANGE_HOURS)
  };
}

/* ===================== Сайтът ===================== */
/** Кои часове са заети (без лични данни) */
function doGet() {
  const hit = cache_().get('busy');
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const out = JSON.stringify({ ok: true, v: 2, busy: active_(recsCached_()).map(({ b, d, s, m }) => ({ b, d, s, m })) });
  cache_().put('busy', out, CACHE_TTL);
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/** Всички действия: записване (по подразбиране), „mine“, „cancel“ */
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

function mine_(b) {
  const all = recsCached_(), a = auth_(all, b.phone, b.code);
  if (a.error) return { ok: false, error: a.error };
  const own = all.filter(x => norm_(x.phone) === a.np);
  const cnt = {};
  own.forEach(x => { if (x.name) cnt[x.name] = (cnt[x.name] || 0) + 1; });
  const name = Object.keys(cnt).sort((p, q) => cnt[q] - cnt[p])[0] || '';
  return { ok: true, name, list: own.map(view_) };
}

function cancel_(b) {
  const all = recs_(), a = auth_(all, b.phone, b.code);
  if (a.error) return { ok: false, error: a.error };
  if (!b.id) return { ok: false, error: 'notfound' };
  const x = all.find(y => y.id === String(b.id) && norm_(y.phone) === a.np);
  if (!x) return { ok: false, error: 'notfound' };
  if (!view_(x).canChange) return { ok: false, error: 'late' };
  barberSheet_(x.bid).getRange(x.row, C.status).setValue('Отменен');
  x.status = 'Отменен';
  bust_();
  try { refreshUpcoming_(all); } catch (err) {}
  return { ok: true };
}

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

  const all = recs_(), np = norm_(phone);
  const existing = codeFor_(all, np);
  let authed = false, old = null;
  if (b.moveId) {
    const a = auth_(all, phone, b.code);
    if (a.error) return { ok: false, error: a.error };
    authed = true;
    old = all.find(y => y.id === String(b.moveId) && norm_(y.phone) === np);
    if (!old) return { ok: false, error: 'notfound' };
    if (!view_(old).canChange) return { ok: false, error: 'late' };
  } else if (existing && String(b.code || '').trim() === existing) {
    authed = true;
  }

  // Кой бръснар е свободен (вкл. ръчно вписаните часове). Старият час при преместване не се брои.
  const wanted = (Array.isArray(b.barbers) ? b.barbers : [b.barberId]).filter(id => BARBERS[id]);
  const taken = active_(all).filter(x => !(old && x.id && x.id === old.id));
  const freeId = wanted.find(id => !taken.some(x => x.b === id && x.d === date && toMin_(x.s) < end && start < toMin_(x.s) + x.m));
  if (!freeId) return { ok: false, error: 'taken' };

  if (old) { barberSheet_(old.bid).getRange(old.row, C.status).setValue('Преместен'); old.status = 'Преместен'; }

  const code = existing || ('000' + Math.floor(Math.random() * 10000)).slice(-4);
  const id = Utilities.getUuid().slice(0, 8);
  const svc = JSON.stringify({ s: String(b.serviceId || '').slice(0, 20), a: (Array.isArray(b.addonIds) ? b.addonIds : []).slice(0, 6).map(String) });
  const note = String(b.note || '').slice(0, 300);
  const row = [
    date, time, String(min), name, phone,
    String(b.service || '').slice(0, 200), String(b.price || ''),
    old ? ('Преместен от ' + old.date.slice(8, 10) + '.' + old.date.slice(5, 7) + ' ' + old.time + (note ? ' · ' + note : '')) : note,
    'Нов', 'Сайт', code, Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm'), id, svc
  ];
  const sh = barberSheet_(freeId);
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);   // датата става истинска дата, останалото е текст
  sortSheet_(sh);
  bust_();
  try { refreshUpcoming_(); } catch (err) {}

  // Кодът се връща само на нов клиент или на клиент, който вече го е въвел.
  return { ok: true, barber: freeId, id, code: (authed || !existing) ? code : undefined, linked: !!existing && !authed, moved: !!old };
}
