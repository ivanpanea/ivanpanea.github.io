/**
 * Народный бюджет Комрата 2027 — приём заявок с сайта ivanpanea.github.io/budget/
 *
 * Что делает каждая заявка:
 *   1. строка в Google Таблице «Народный бюджет 2027 — заявки» (все данные, включая личные);
 *   2. запись в Google Документе «… — предложения жителей (для слушаний)»: тема, место, проблема,
 *      предложение, БЕЗ имени, телефона и адреса — его можно распечатать и нести на слушания;
 *   3. уведомление в Telegram-бот.
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   BOT_TOKEN — токен бота от @BotFather (вставляете сами, в код его не писать);
 *   CHAT_ID   — заполняет функция setupTelegram();
 *   SHEET_ID, DOC_ID — заполняет функция setup().
 * Порядок подключения: budget/backend/ИНСТРУКЦИЯ.md
 */

var TZ = 'Europe/Chisinau';
var HEAD = ['Дата', '№', 'Имя', 'Фамилия', 'Телефон', 'Адрес проживания', 'Тема',
            'Где (место)', 'Проблема', 'Что сделать', 'Язык', 'На сайт'];
var COL_PUBLISH = HEAD.length; // последняя колонка: галочка «На сайт»

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }

/** 1. Запустить один раз: создаёт Таблицу и Документ на вашем Google Диске. */
function setup() {
  if (!prop_('SHEET_ID')) {
    var ss = SpreadsheetApp.create('Народный бюджет 2027 — заявки (личные данные)');
    ss.setSpreadsheetTimeZone(TZ);
    var sh = ss.getSheets()[0];
    sh.setName('Заявки');
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#012147').setFontColor('#ffffff');
    sh.setColumnWidths(8, 3, 280);
    setProp_('SHEET_ID', ss.getId());
  }
  if (!prop_('DOC_ID')) {
    var doc = DocumentApp.create('Народный бюджет 2027 — предложения жителей (для слушаний)');
    setProp_('DOC_ID', doc.getId());
    var b = doc.getBody();
    var h = b.getParagraphs()[0];
    h.setText('Предложения жителей мун. Комрат к проекту бюджета на 2027 год');
    h.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    b.appendParagraph('Собраны в рамках инициативы «Народный бюджет» муниципального советника Ивана Пани ' +
      '(8–12 декабря 2026). Публичные слушания: 14 декабря 2026, 10:00. Личные данные заявителей не приводятся; ' +
      'заявки с именами и телефонами хранятся отдельно.');
    doc.saveAndClose();
    setProp_('DOC_ID', doc.getId());
  }
  Logger.log('Таблица:  https://docs.google.com/spreadsheets/d/' + prop_('SHEET_ID'));
  Logger.log('Документ: https://docs.google.com/document/d/' + prop_('DOC_ID'));
}

/** 2. Напишите своему боту /start в Telegram, затем запустите эту функцию. */
function setupTelegram() {
  var token = prop_('BOT_TOKEN');
  if (!token) throw new Error('Сначала добавьте свойство скрипта BOT_TOKEN');
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getUpdates', { muteHttpExceptions: true });
  var r = JSON.parse(res.getContentText());
  if (!r.ok) throw new Error('Telegram ответил: ' + (r.description || res.getResponseCode()) +
    '. Если у бота включён webhook, впишите CHAT_ID вручную.');
  var ups = (r.result || []).filter(function (u) { return u.message && u.message.chat; });
  if (!ups.length) throw new Error('Бот не видит сообщений. Напишите ему /start и запустите ещё раз.');
  var chat = ups[ups.length - 1].message.chat;
  setProp_('CHAT_ID', String(chat.id));
  sendTelegram_('✅ Бот подключён. Сюда будут приходить заявки «Народного бюджета».');
  Logger.log('CHAT_ID = ' + chat.id + ' (' + (chat.username || chat.first_name || chat.title || '') + ')');
}

/** 3. Проверка без сайта: добавляет тестовую заявку и шлёт уведомление. Потом удалите строку теста. */
function testSubmit() {
  var out = doPost({ parameter: {
    name: 'Тест', surname: 'Тестов', phone: '+373 79 000 000', address: 'ул. Тестовая, 1',
    topic: 'Другое', place: 'ТЕСТ', problem: 'Проверка формы', action: 'Удалить эту строку', consent: 'yes', t: '10000'
  } });
  Logger.log(out.getContent());
}

/** Удаляет тестовые заявки (место начинается с «ТЕСТ») из Таблицы и Документа. */
function removeTests() {
  var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0];
  for (var r = sh.getLastRow(); r >= 2; r--) {
    if (/^ТЕСТ/.test(String(sh.getRange(r, 8).getValue()))) sh.deleteRow(r);
  }
  try { var doc = DocumentApp.openById(prop_('DOC_ID')), b = doc.getBody(); }
  catch (err) { Logger.log('Документ не открылся, пересоберите его функцией rebuildDoc: ' + err); return; }
  b.appendParagraph(' '); // последний абзац документа удалить нельзя — оставляем пустой хвост
  var ps = b.getParagraphs();
  for (var i = ps.length - 2; i >= 0; i--) {
    if (/^№ \d+\. ТЕСТ/.test(ps[i].getText())) {
      for (var j = Math.min(i + 2, ps.length - 2); j >= i; j--) ps[j].removeFromParent();
      ps = b.getParagraphs();
    }
  }
  doc.saveAndClose();
}

/** Пересобирает документ для слушаний из Таблицы (без личных данных) и переключает DOC_ID на новый документ. */
function rebuildDoc() {
  var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0];
  var doc = DocumentApp.create('Народный бюджет 2027 — предложения жителей (для слушаний)');
  var b = doc.getBody();
  var h = b.getParagraphs()[0];
  h.setText('Предложения жителей мун. Комрат к проекту бюджета на 2027 год');
  h.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  b.appendParagraph('Собраны в рамках инициативы «Народный бюджет» муниципального советника Ивана Пани ' +
    '(8–12 декабря 2026). Публичные слушания: 14 декабря 2026, 10:00. Личные данные заявителей не приводятся; ' +
    'заявки с именами и телефонами хранятся отдельно.');
  var last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, HEAD.length).getValues().forEach(function (r) {
      if (/^ТЕСТ/.test(String(r[7]))) return;
      addIdea_(b, r[1], unsafe_(r[7]), unsafe_(r[6]), unsafe_(r[8]), unsafe_(r[9]));
    });
  }
  doc.saveAndClose();
  setProp_('DOC_ID', doc.getId());
  Logger.log('Новый документ: https://docs.google.com/document/d/' + doc.getId());
}

function addIdea_(b, n, place, topic, problem, action) {
  b.appendParagraph('№ ' + n + '. ' + place + ' · ' + topic).setHeading(DocumentApp.ParagraphHeading.HEADING3);
  b.appendParagraph('Проблема: ' + problem);
  b.appendParagraph('Предложение: ' + action);
}

/** Приём заявки с сайта. */
function doPost(e) {
  var p = (e && e.parameter) || {};
  if (p.website) return json_({ ok: true, n: 0 });          // ловушка для ботов
  if (Number(p.t || 0) < 3000) return json_({ ok: false, error: 'fast' }); // заполнено быстрее 3 с — бот

  var f = {
    name: clean_(p.name, 60), surname: clean_(p.surname, 60), phone: clean_(p.phone, 30),
    address: clean_(p.address, 150), topic: clean_(p.topic, 60), place: clean_(p.place, 150),
    problem: clean_(p.problem, 1500), action: clean_(p.action, 1500), lang: p.lang === 'ro' ? 'ro' : 'ru'
  };
  if (!f.name || !f.surname || f.phone.replace(/\D/g, '').length < 8 || !f.address || !f.topic ||
      !f.place || !f.problem || !f.action || p.consent !== 'yes') {
    return json_({ ok: false, error: 'fields' });
  }

  var now = new Date(), n;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0];
    n = sh.getLastRow(); // строка 1 — заголовок, поэтому первая заявка получает №1
    sh.appendRow([now, n, safe_(f.name), safe_(f.surname), safe_(f.phone), safe_(f.address), safe_(f.topic),
                  safe_(f.place), safe_(f.problem), safe_(f.action), f.lang, false]);
    sh.getRange(sh.getLastRow(), COL_PUBLISH).insertCheckboxes();

  } finally {
    lock.releaseLock();
  }

  var docWarn = '';
  try {
    var doc = DocumentApp.openById(prop_('DOC_ID'));
    addIdea_(doc.getBody(), n, f.place, f.topic, f.problem, f.action);
    doc.saveAndClose();
  } catch (err) {
    console.error('Документ: ' + err); // заявка уже в Таблице; документ можно пересобрать функцией rebuildDoc
    docWarn = '\n\n⚠️ В документ для слушаний не записано — запустите rebuildDoc.';
  }

  try {
    sendTelegram_(
      '🆕 <b>Заявка № ' + n + '</b> · Народный бюджет\n' +
      '🕒 ' + Utilities.formatDate(now, TZ, 'dd.MM.yyyy HH:mm') + (f.lang === 'ro' ? ' · RO' : '') + '\n\n' +
      '👤 ' + esc_(f.name + ' ' + f.surname) + '\n' +
      '📞 ' + esc_(f.phone) + '\n' +
      '🏠 ' + esc_(f.address) + '\n\n' +
      '📌 <b>' + esc_(f.topic) + '</b>\n' +
      '📍 ' + esc_(f.place) + '\n' +
      '❗ ' + esc_(f.problem) + '\n' +
      '✅ ' + esc_(f.action) + docWarn);
  } catch (err) {
    console.error('Telegram: ' + err); // заявка уже сохранена, сайт получит «принято»
  }
  return json_({ ok: true, n: n });
}

/** Для сайта: число заявок и идеи, отмеченные галочкой «На сайт» (без личных данных). */
function doGet() {
  var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0];
  var last = sh.getLastRow();
  var ideas = [];
  if (last > 1) {
    sh.getRange(2, 1, last - 1, HEAD.length).getValues().forEach(function (r) {
      if (r[COL_PUBLISH - 1] === true) ideas.push({ place: unsafe_(r[7]), text: unsafe_(r[9]) });
    });
  }
  return json_({ ok: true, count: Math.max(0, last - 1), ideas: ideas });
}

/* CHAT_ID находится сам: берётся чат, где боту написали /start. */
function findChat_(token) {
  var r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getUpdates',
    { muteHttpExceptions: true }).getContentText());
  var ups = (r.result || []).filter(function (u) { return u.message && u.message.chat && u.message.chat.type === 'private'; });
  if (!ups.length) return '';
  var id = String(ups[ups.length - 1].message.chat.id);
  setProp_('CHAT_ID', id);
  return id;
}

function sendTelegram_(text) {
  var token = prop_('BOT_TOKEN'), chat = prop_('CHAT_ID');
  if (token && !chat) chat = findChat_(token);
  if (!token || !chat) throw new Error('Нет BOT_TOKEN или CHAT_ID');
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: 'HTML', disable_web_page_preview: true })
  });
  if (res.getResponseCode() !== 200) throw new Error(res.getContentText());
}

function clean_(v, max) { return String(v || '').replace(/[\u0000-\u0008\u000B-\u001F]/g, '').trim().slice(0, max); }
/* Текст, начинающийся с = + - @, Таблица приняла бы за формулу. */
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function unsafe_(v) { v = String(v || ''); return v.charAt(0) === "'" ? v.slice(1) : v; }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
