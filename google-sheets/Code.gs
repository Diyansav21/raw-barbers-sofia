/**
 * Raw Barbers – записване на часове в Google таблица
 * --------------------------------------------------
 * Поставя се в: Google таблица → Разширения → Apps Script.
 * Сайтът изпраща всеки запазен час тук и той се появява като нов ред в лист „Записвания“.
 * Към сайта се връщат САМО заетите часове (бръснар, ден, час) – без имена и телефони.
 */

const SHEET_NAME = 'Записвания';
const TZ = 'Europe/Sofia';
const BARBERS = { abudi: 'Абуди', sashko: 'Сашко' };
const OPEN = '10:00', CLOSE = '20:00';
const STATUSES = ['Нов', 'Потвърден', 'Дошъл', 'Не дойде', 'Отменен'];
const HEAD = ['Ден', 'Дата', 'Час', 'До', 'Бръснар', 'Клиент', 'Телефон', 'Услуга', 'Цена €', 'Бележка', 'Статус', 'Записан на', '_start', '_barber', '_min'];
// Колони (1 = A)
const C = { status: 11, start: 13, barber: 14, min: 15 };
const WD = ['нд', 'пн', 'вт', 'ср', 'чт', 'пт', 'сб'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME, 0);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.getRange('A:Z').setNumberFormat('@'); // всичко като текст – Google да не „поправя“ дати и телефони
    const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
    if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  }
  if (sh.getRange('A1').getNote() !== STYLE_VER) {
    try { style_(ss, sh); } catch (err) { console.error('Оформление: ' + err); } // оформлението никога не спира записването
  }
  return sh;
}

/* ===================== Оформление ===================== */
const STYLE_VER = 'стил v2';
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
  if (sh.getMaxColumns() >= 13) sh.hideColumns(13, Math.min(3, sh.getMaxColumns() - 12));

  const all = sh.getRange(2, 1, rows - 1, 12);
  const R = () => SpreadsheetApp.newConditionalFormatRule();
  const day = 'IFERROR(DATEVALUE(LEFT($M2,10)),0)';
  const rules = [
    // Отменен – сиво и задраскано
    R().whenFormulaSatisfied('=$K2="Отменен"').setBackground('#F1F3F4').setFontColor(COL.muted).setStrikethrough(true).setRanges([all]).build(),
    // Бръснари – цветен „етикет“
    R().whenTextEqualTo('Абуди').setBackground('#DCE8F7').setFontColor('#174EA6').setBold(true).setRanges([sh.getRange(2, 5, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Сашко').setBackground('#F9E2CF').setFontColor('#8A3B0F').setBold(true).setRanges([sh.getRange(2, 5, rows - 1, 1)]).build(),
    // Статус
    R().whenTextEqualTo('Нов').setBackground('#FFE9A8').setFontColor('#6B4E00').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Потвърден').setBackground('#CDEBD6').setFontColor('#0D652D').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Дошъл').setBackground('#1F3A2E').setFontColor('#EFE4CF').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    R().whenTextEqualTo('Не дойде').setBackground('#F6D3D3').setFontColor('#A3272B').setBold(true).setRanges([sh.getRange(2, 11, rows - 1, 1)]).build(),
    // Минали дни – бледо
    R().whenFormulaSatisfied(`=AND($M2<>"",${day}<TODAY())`).setFontColor(COL.muted).setBackground('#FAFAFA').setRanges([all]).build(),
    // Днес – топъл жълт ред
    R().whenFormulaSatisfied(`=${day}=TODAY()`).setBackground(COL.today).setRanges([all]).build(),
    // Редуване по дни – всеки ден е отделен блок
    R().whenFormulaSatisfied(`=AND($M2<>"",ISODD(${day}))`).setBackground(COL.dayB).setRanges([all]).build()
  ];
  sh.setConditionalFormatRules(rules);
  if (isMain) {
    sh.getRange(2, C.status, rows - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
  }
}

function style_(ss, sh) {
  look_(sh, true);
  sh.setTabColor(COL.brass);
  // Лист „Предстоящи“ – само днешните и бъдещите неотменени часове, подредени по време (само за четене)
  let up = ss.getSheetByName(UPCOMING);
  if (!up) up = ss.insertSheet(UPCOMING, 0);
  up.clear();
  up.getRange(1, 1, 1, 13).setValues([HEAD.slice(0, 13)]);
  const S = `'${SHEET_NAME}'!`;
  // В таблици с десетична запетая (напр. български език) аргументите се делят с „;“
  const loc = String(ss.getSpreadsheetLocale() || 'en');
  const sep = /^(en|ja|zh|ko|th|he|iw|hi|ms|fil|ga|cy|sw|mt|zu|yo)/.test(loc) ? ',' : ';';
  up.getRange('A2').setFormula(
    `=IFERROR(SORT(FILTER(${S}A2:M, ${S}M2:M<>"", IFERROR(DATEVALUE(LEFT(${S}M2:M,10)),0)>=TODAY(), ${S}K2:K<>"Отменен"), 13, TRUE), "Няма предстоящи часове")`
      .replace(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/g, sep));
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

/** Всички активни (неотменени) записвания от днес нататък */
function active_() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return sh.getRange(2, 1, n, HEAD.length).getValues()
    .map(r => ({ r, st: startText_(r[C.start - 1]) }))
    .filter(x => x.r[C.status - 1] !== 'Отменен' && x.st && x.st.slice(0, 10) >= today)
    .map(x => ({ b: String(x.r[C.barber - 1]), d: x.st.slice(0, 10), s: x.st.slice(11, 16), m: Number(x.r[C.min - 1]) || 30 }));
}

/** Сайтът пита: кои часове са заети? (без лични данни) */
function doGet() {
  return json_({ ok: true, busy: active_() });
}

/** Сайтът изпраща нов час */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse(e.postData.contents || '{}');
    if (b.website) return json_({ ok: true }); // капан за ботове

    // Проверки
    const name = String(b.name || '').trim().slice(0, 60);
    const phone = String(b.phone || '').trim().slice(0, 25);
    const date = String(b.date || '');
    const time = String(b.time || '');
    const min = Math.max(10, Math.min(240, Number(b.duration) || 30));
    if (!name || !/^[+\d][\d\s\-().\/]{6,24}$/.test(phone)) return json_({ ok: false, error: 'data' });
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !/^\d{2}:\d{2}$/.test(time)) return json_({ ok: false, error: 'data' });
    const start = toMin_(time), end = start + min;
    if (start < toMin_(OPEN) || end > toMin_(CLOSE)) return json_({ ok: false, error: 'hours' });
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    if (`${date} ${time}` < now) return json_({ ok: false, error: 'past' });

    // Кой бръснар е свободен (ако клиентът е избрал „Първи свободен“, пробваме всички)
    const wanted = (Array.isArray(b.barbers) ? b.barbers : [b.barberId]).filter(id => BARBERS[id]);
    const taken = active_();
    const freeId = wanted.find(id => !taken.some(x => x.b === id && x.d === date && toMin_(x.s) < end && start < toMin_(x.s) + x.m));
    if (!freeId) return json_({ ok: false, error: 'taken' });

    const d = new Date(date + 'T12:00:00');
    const row = [
      WD[d.getDay()],
      date.split('-').reverse().join('.'),
      time, hhmm_(end),
      BARBERS[freeId], name, phone,
      String(b.service || '').slice(0, 200),
      String(b.price || ''),
      String(b.note || '').slice(0, 300),
      'Нов',
      Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm'),
      `${date} ${time}`, freeId, String(min)
    ];
    const sh = sheet_();
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]); // като текст, без автоматични дати
    // Подреждаме по дата и час – най-близките часове са най-горе
    if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort({ column: C.start, ascending: true });

    return json_({ ok: true, barber: freeId });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
