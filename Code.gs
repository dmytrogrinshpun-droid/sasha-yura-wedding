/**
 * Бэкенд RSVP: Google Sheets + почта.
 * Каждый ответ: строка в листе «Ответы», строки по номерам в «Номера»,
 * письмо обоим организаторам с актуальным Excel во вложении.
 * Остатки номеров гостям не показываются, но сервер не даст забронировать сверх фонда.
 */

const NOTIFY = ['ВАШ_EMAIL@gmail.com', 'EMAIL_НЕВЕСТЫ@gmail.com'];   // ← впишите почты (только в Apps Script, не в GitHub)
const SEND_GUEST_CONFIRMATION = true;   // письмо-подтверждение гостю

// Номерной фонд: должен совпадать с ROOMS на сайте
const INVENTORY = {
  'standard|double': 4, 'standard|twin': 1,
  'superior|double': 8, 'superior|twin': 6,
  'junior|double': 6,   'junior|twin': 3,
  'premier|double': 6,  'premier|twin': 4,
  'suite|any': 1,
};
const BED = { double: 'Одна кровать', twin: 'Две кровати', any: '—' };

const SH_ANSWERS = 'Ответы';
const SH_ROOMS = 'Номера';
const HEAD = ['ID', 'Дата', 'Имя и фамилия', 'Email', 'Телефон', 'Вариант', 'Взрослые', 'Дети', 'Дети: возраст и кровати',
  'Ночей', 'Проживание', 'Номера', 'Пожелание соседей', 'Сумма, GEL', 'Сумма, USD (показано гостю)', 'Дни (без проживания)', 'Язык', 'Номер назначен', 'Оплачено'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  const a = ss.getSheetByName(SH_ANSWERS) || ss.insertSheet(SH_ANSWERS);
  if (a.getLastRow() === 0) { a.appendRow(HEAD); a.setFrozenRows(1); a.getRange(1, 1, 1, HEAD.length).setFontWeight('bold'); }
  const r = ss.getSheetByName(SH_ROOMS) || ss.insertSheet(SH_ROOMS);
  if (r.getLastRow() === 0) {
    r.appendRow(['ID ответа', 'Гость', 'Тип', 'Кровать', 'Доп. кровати', 'Детская кроватка', 'Ночей', 'Цена/ночь, GEL', 'Сумма, GEL', 'Номер (назначить)', 'Статус']);
    r.setFrozenRows(1); r.getRange(1, 1, 1, 11).setFontWeight('bold');
  }
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
  if (s1 && ss.getSheets().length > 2 && s1.getLastRow() === 0) ss.deleteSheet(s1);
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Все варианты включают ночь на субботу, поэтому номер занят на весь уикенд
function bookedCounts() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_ROOMS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 3, sh.getLastRow() - 1, 9).getValues().forEach(row => {
    const status = String(row[8]).toLowerCase();
    if (/отмен|cancel/.test(status)) return;
    const type = String(row[0]).toLowerCase();
    const bed = Object.keys(BED).find(k => BED[k] === row[1]) || 'any';
    out[type + '|' + bed] = (out[type + '|' + bed] || 0) + 1;
  });
  return out;
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'availability') return json({ booked: bookedCounts() });
  return json({ ok: true });
}

function kidsText(kids) {
  return (kids || []).map((k, i) => 'реб. ' + (i + 1) + (k.cot ? ' (кроватка)' : ' (без кроватки)')).join(', ');
}
function stayText(d) {
  if (d.roomShare === 'share') return d.mates === 1 ? 'Совместно, вдвоём' : 'Совместно, втроём';
  if (d.roomShare === 'own') return 'Свой номер (один)';
  return d.nights > 0 ? 'Номер(а)' : '';
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.name || !d.email) return json({ ok: false, error: 'Не хватает имени или email.' });

    const booked = bookedCounts(), want = {};
    (d.rooms || []).forEach(r => { const k = r.type + '|' + r.bed; want[k] = (want[k] || 0) + 1; });
    for (const k in want) {
      if (!(k in INVENTORY)) return json({ ok: false, error: 'Неизвестный тип номера.' });
      if ((booked[k] || 0) + want[k] > INVENTORY[k]) return json({ ok: false, booked, error: 'taken' });
    }

    const ss = SpreadsheetApp.getActive();
    const id = 'R' + Utilities.formatDate(new Date(), 'Asia/Tbilisi', 'MMddHHmmss');
    const now = Utilities.formatDate(new Date(), 'Asia/Tbilisi', 'yyyy-MM-dd HH:mm');
    const roomsTxt = (d.rooms || []).map(r => r.name + ' · ' + BED[r.bed] + (r.extra ? ' +' + r.extra + ' доп.' : '') + (r.cot ? ' +кроватка' : '')).join('; ');
    const usd = d.rangeUsd ? d.rangeUsd[0] + '–' + d.rangeUsd[1] + ' (ориентир.)' : (d.totalUsd || '');
    const evMap = { rehearsal: 'Пт ужин', wedding: 'Сб свадьба', pool: 'Вс у бассейна' };

    ss.getSheetByName(SH_ANSWERS).appendRow([
      id, now, d.name, d.email, d.phone || '', d.packageTitle, d.adults, (d.kids || []).length, kidsText(d.kids),
      d.nights, stayText(d), roomsTxt, d.roommateWish || '', d.total || '', usd,
      (d.events || []).map(x => evMap[x] || x).join(', '), (d.lang || 'ru').toUpperCase(), '', ''
    ]);
    const rs = ss.getSheetByName(SH_ROOMS);
    (d.rooms || []).forEach(r => rs.appendRow([id, d.name, r.name, BED[r.bed], r.extra || 0, r.cot ? 'да' : '', d.nights, r.price, r.price * d.nights, '', 'забронирован']));
    SpreadsheetApp.flush();

    notify(id, d, roomsTxt, usd, ss);
    if (SEND_GUEST_CONFIRMATION && d.package !== 'decline') confirmGuest(d, roomsTxt);
    return json({ ok: true, id });
  } catch (err) {
    return json({ ok: false, error: 'Ошибка сервера: ' + err.message });
  } finally {
    lock.releaseLock();
  }
}

function notify(id, d, roomsTxt, usd, ss) {
  const xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setName('wedding-rsvp.xlsx');
  const rows = [
    ['Вариант', d.packageTitle], ['Язык', (d.lang || 'ru').toUpperCase()], ['Email', d.email], ['Телефон', d.phone || '—'],
    ['Гости', d.adults + ' взр.' + ((d.kids || []).length ? ' + дети: ' + kidsText(d.kids) : '')],
    ['Ночей', d.nights], ['Проживание', stayText(d) || '—'], ['Номера', roomsTxt || '—'], ['Пожелание соседей', d.roommateWish || '—'],
    ['Сумма', d.total ? d.total + ' GEL / ' + usd + ' USD' : usd ? usd + ' USD' : '—'],
    ['Дни (без проживания)', (d.events || []).join(', ') || '—'],
  ];
  const html = '<h2 style="font-family:Georgia">' + d.name + '</h2><table cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:14px">' +
    rows.map(r => '<tr><td style="color:#888">' + r[0] + '</td><td><b>' + String(r[1]).replace(/</g, '&lt;') + '</b></td></tr>').join('') +
    '</table><p style="color:#888;font-size:12px">ID ' + id + ' · <a href="' + ss.getUrl() + '">Открыть таблицу</a></p>';
  MailApp.sendEmail({ to: NOTIFY.join(','), subject: 'Свадьба · новый ответ: ' + d.name + ' — ' + d.packageTitle, htmlBody: html, attachments: [xlsx] });
}

const GUEST_MAIL = {
  ru: { subj: 'Саша & Юра · ваш ответ получен', hi: 'Привет', got: 'Мы получили ваш ответ. Вот что вы выбрали:', nights: 'ноч.', sum: 'Стоимость',
        pay: 'Проживание оплачивается самостоятельно на месте, в отеле. Если что-то изменится, просто ответьте на это письмо.', bye: 'Уже считаем дни до нашей встречи! С любовью, Саша и Юра ♡',
        pkg: { fri_sat: 'Пятница + суббота', sat: 'Только суббота', elsewhere: 'Без проживания в отеле' }, share1: 'совместное размещение, вдвоём', share2: 'совместное размещение, втроём' },
  en: { subj: 'Sasha & Yura · we got your RSVP', hi: 'Hi', got: 'We’ve received your RSVP. Here’s what you chose:', nights: 'night(s)', sum: 'Price',
        pay: 'Accommodation is paid for individually at the hotel. If anything changes, just reply to this email.', bye: 'We’re already counting down the days! With love, Sasha & Yura ♡',
        pkg: { fri_sat: 'Friday + Saturday', sat: 'Saturday only', elsewhere: 'Not staying at the resort' }, share1: 'shared with one other guest', share2: 'shared with two other guests' },
};

function confirmGuest(d, roomsTxt) {
  const m = GUEST_MAIL[d.lang] || GUEST_MAIL.ru;
  const stay = d.roomShare === 'share' ? (d.mates === 1 ? m.share1 : m.share2) : roomsTxt;
  const price = d.rangeUsd ? '$' + d.rangeUsd[0] + '–' + d.rangeUsd[1] : d.totalUsd ? '$' + d.totalUsd : '';
  const body = '<p>' + m.hi + ', ' + d.name.split(' ')[0] + '!</p><p>' + m.got + '</p><ul>' +
    '<li>' + (m.pkg[d.package] || d.packageTitle) + '</li>' +
    (stay ? '<li>' + stay + ', ' + d.nights + ' ' + m.nights + '</li>' : '') + (price ? '<li>' + m.sum + ': ' + price + '</li>' : '') +
    '</ul>' + (d.nights > 0 ? '<p>' + m.pay + '</p>' : '') + '<p>' + m.bye + '</p>';
  MailApp.sendEmail({ to: d.email, replyTo: NOTIFY[0], subject: m.subj, htmlBody: body });
}
