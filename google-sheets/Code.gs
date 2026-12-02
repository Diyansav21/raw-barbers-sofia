/**
 * Raw Barbers – записване на часове в Google таблица
 * --------------------------------------------------
 * Поставя се в: Google таблица → Разширения → Apps Script.
 * Сайтът изпраща всеки запазен час тук и той се появява като нов ред в лист „Записвания“.
 * Към сайта се връщат САМО заетите часове (бръснар, ден, час) – без имена и телефони.
 */

// По желание: имейли, на които да идва известие за всеки нов час. Пример: ['abudi@gmail.com', 'sashko@gmail.com']
const NOTIFY_EMAILS = [];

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
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#1F3A2E').setFontColor('#EFE4CF');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@'); // всичко като текст – Google да не „поправя“ дати и телефони
    sh.getRange(2, C.status, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
    sh.hideColumns(C.start, 3);
    [60, 95, 60, 60, 90, 140, 130, 260, 70, 220, 105, 140].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
    if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  }
  return sh;
}

/** Еднократно: пусни тази функция от редактора, за да се създаде листът и да дадеш разрешения. */
function setup() {
  sheet_();
  SpreadsheetApp.getActive().toast('Листът „Записвания“ е готов.');
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const toMin_ = t => { const [h, m] = String(t).split(':').map(Number); return h * 60 + m; };
const hhmm_ = m => ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2);

/** Всички активни (неотменени) записвания от днес нататък */
function active_() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return sh.getRange(2, 1, n, HEAD.length).getValues()
    .filter(r => r[C.status - 1] !== 'Отменен' && r[C.start - 1] && String(r[C.start - 1]).slice(0, 10) >= today)
    .map(r => ({ b: String(r[C.barber - 1]), d: String(r[C.start - 1]).slice(0, 10), s: String(r[C.start - 1]).slice(11, 16), m: Number(r[C.min - 1]) || 30 }));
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
    sh.appendRow(row);
    // Подреждаме по дата и час – най-близките часове са най-горе
    if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort({ column: C.start, ascending: true });

    if (NOTIFY_EMAILS.length) {
      try {
        MailApp.sendEmail(NOTIFY_EMAILS.join(','), `Нов час: ${row[1]} ${time} – ${BARBERS[freeId]}`,
          `${name}, ${phone}\n${row[7]}\n${WD[d.getDay()]}, ${row[1]} от ${time} до ${row[3]} при ${BARBERS[freeId]}\nЦена: ${row[8]} €${row[9] ? '\nБележка: ' + row[9] : ''}\n\n${SpreadsheetApp.getActive().getUrl()}`);
      } catch (err) { /* известието не е задължително */ }
    }
    return json_({ ok: true, barber: freeId });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
