/**
 * Народный бюджет Комрата 2027 — приём заявок с сайта ivanpanea.github.io/budget/
 *
 * Что делает каждая заявка:
 *   1. строка в Google Таблице «Народный бюджет 2027 — заявки» (все данные, включая личные);
 *   2. запись в Google Документе «… — предложения жителей (для слушаний)»: тема, место, проблема,
 *      предложение, БЕЗ имени, телефона и адреса — его можно распечатать и нести на слушания;
 *   3. уведомление в Telegram-бот.
 * Плюс подписка: жители пишут боту /start, попадают на лист «Подписчики», а вы рассылаете им новости
 * командой /send текст прямо из Telegram (см. setupBot и pollBot ниже).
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
var COL_PUBLISH = HEAD.length; // галочка «На сайт» (12-я колонка)
var HEAD_EXTRA = ['Широта', 'Долгота', 'Откуда']; // 13–15-я колонки: точка на карте и источник (бюджет / обращение)
var GEO_BOX = { latMin: 46.24, latMax: 46.36, lngMin: 28.56, lngMax: 28.76 }; // Комрат с запасом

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
    sh.getRange(2, 1, last - 1, HEAD.length + HEAD_EXTRA.length).getValues().forEach(function (r) {
      if (/^ТЕСТ/.test(String(r[7]))) return;
      addIdea_(b, r[1], unsafe_(r[7]), unsafe_(r[6]), unsafe_(r[8]), unsafe_(r[9]), r[14]);
    });
  }
  doc.saveAndClose();
  setProp_('DOC_ID', doc.getId());
  Logger.log('Новый документ: https://docs.google.com/document/d/' + doc.getId());
}

function addIdea_(b, n, place, topic, problem, action, src) {
  b.appendParagraph('№ ' + n + '. ' + place + ' · ' + topic + (src === 'обращение' ? ' (обращение с главной страницы)' : ''))
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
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
  var lat = Number(p.lat), lng = Number(p.lng);
  var geo = isFinite(lat) && isFinite(lng) && lat >= GEO_BOX.latMin && lat <= GEO_BOX.latMax &&
            lng >= GEO_BOX.lngMin && lng <= GEO_BOX.lngMax && p.lat !== '' && p.lng !== '';
  var src = p.source === 'problem' ? 'обращение' : 'бюджет';
  if (!geo) { lat = ''; lng = ''; } else { lat = Math.round(lat * 1e6) / 1e6; lng = Math.round(lng * 1e6) / 1e6; }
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
                  safe_(f.place), safe_(f.problem), safe_(f.action), f.lang, false, lat, lng, src]);
    sh.getRange(sh.getLastRow(), COL_PUBLISH).insertCheckboxes();
    if (sh.getRange(1, COL_PUBLISH + HEAD_EXTRA.length).getValue() !== HEAD_EXTRA[HEAD_EXTRA.length - 1]) {
      sh.getRange(1, COL_PUBLISH + 1, 1, HEAD_EXTRA.length).setValues([HEAD_EXTRA]).setFontWeight('bold').setBackground('#012147').setFontColor('#ffffff');
    }

  } finally {
    lock.releaseLock();
  }

  var docWarn = '';
  try {
    var doc = DocumentApp.openById(prop_('DOC_ID'));
    addIdea_(doc.getBody(), n, f.place, f.topic, f.problem, f.action, src);
    doc.saveAndClose();
  } catch (err) {
    console.error('Документ: ' + err); // заявка уже в Таблице; документ можно пересобрать функцией rebuildDoc
    docWarn = '\n\n⚠️ В документ для слушаний не записано — запустите rebuildDoc.';
  }

  try {
    sendTelegram_(
      (src === 'обращение' ? '📨 <b>Обращение № ' + n + '</b> · с главной страницы\n' : '🆕 <b>Заявка № ' + n + '</b> · Народный бюджет\n') +
      '🕒 ' + Utilities.formatDate(now, TZ, 'dd.MM.yyyy HH:mm') + (f.lang === 'ro' ? ' · RO' : '') + '\n\n' +
      '👤 ' + esc_(f.name + ' ' + f.surname) + '\n' +
      '📞 ' + esc_(f.phone) + '\n' +
      '🏠 ' + esc_(f.address) + '\n\n' +
      '📌 <b>' + esc_(f.topic) + '</b>\n' +
      '📍 ' + esc_(f.place) + '\n' +
      '❗ ' + esc_(f.problem) + '\n' +
      '✅ ' + esc_(f.action) +
      (geo ? '\n🗺 <a href="https://maps.google.com/?q=' + lat + ',' + lng + '">точка на карте</a>' : '') + docWarn);
  } catch (err) {
    console.error('Telegram: ' + err); // заявка уже сохранена, сайт получит «принято»
  }
  return json_({ ok: true, n: n });
}

/** Для сайта: число заявок и идеи, отмеченные галочкой «На сайт» (без личных данных). */
function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.panel) return json_(panel_(q.panel, Number(q.days) || 30));
  var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0];
  var last = sh.getLastRow();
  var ideas = [];
  if (last > 1) {
    sh.getRange(2, 1, last - 1, HEAD.length + HEAD_EXTRA.length).getValues().forEach(function (r) {
      if (r[COL_PUBLISH - 1] !== true) return;
      var it = { place: unsafe_(r[7]), text: unsafe_(r[9]), src: r[14] || 'бюджет' };
      if (typeof r[12] === 'number' && typeof r[13] === 'number') { it.lat = r[12]; it.lng = r[13]; }
      ideas.push(it);
    });
  }
  return json_({ ok: true, count: Math.max(0, last - 1), ideas: ideas, bot: prop_('BOT_NAME') });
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

/* ================= Панель разработчика (ivanpanea.github.io/panel/) ================= */

/** 5. Запустить один раз: создаёт секретный ключ панели и присылает вам в Telegram личную ссылку.
 *  Для статистики посещений добавьте свойство скрипта GC_TOKEN — ключ API GoatCounter
 *  (ivanpanea.goatcounter.com → ваше имя вверху → API → новый ключ с правом чтения статистики). */
function setupPanel() {
  var key = prop_('ADMIN_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, ''); setProp_('ADMIN_KEY', key); }
  var link = 'https://ivanpanea.github.io/panel/#k=' + key;
  try { sendTelegram_('🔐 Ваша панель сайта (никому не пересылайте):\n' + link); } catch (e) {}
  Logger.log('Панель: ' + link + (prop_('GC_TOKEN') ? '' : '\nСтатистики посещений не будет, пока нет свойства GC_TOKEN.'));
}

function panel_(key, days) {
  var real = prop_('ADMIN_KEY');
  if (!real || String(key) !== real) { Utilities.sleep(800); return { ok: false, error: 'key' }; }
  days = Math.min(Math.max(days, 1), 365);
  var cacheKey = 'panel' + days, cache = CacheService.getScriptCache(), hit = cache.get(cacheKey);
  if (hit) return JSON.parse(hit);

  var since = new Date(Date.now() - days * 864e5), out = { ok: true, days: days, updated: new Date().toISOString() };

  /* заявки и обращения — без имён, телефонов и адресов */
  var sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheets()[0], last = sh.getLastRow();
  var rows = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length + HEAD_EXTRA.length).getValues() : [];
  rows = rows.filter(function (r) { return !/^ТЕСТ/.test(String(r[7])); });
  var f = { total: rows.length, budget: 0, problem: 0, geo: 0, published: 0, inRange: 0, byDay: {}, byTopic: {}, recent: [] };
  rows.forEach(function (r) {
    var src = r[14] || 'бюджет';
    if (src === 'обращение') f.problem++; else f.budget++;
    if (typeof r[12] === 'number') f.geo++;
    if (r[COL_PUBLISH - 1] === true) f.published++;
    f.byTopic[r[6]] = (f.byTopic[r[6]] || 0) + 1;
    var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (d >= since) { f.inRange++; var k = Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); f.byDay[k] = (f.byDay[k] || 0) + 1; }
  });
  f.recent = rows.slice(-15).reverse().map(function (r) {
    return { date: Utilities.formatDate(r[0] instanceof Date ? r[0] : new Date(r[0]), TZ, 'dd.MM HH:mm'), n: r[1], src: r[14] || 'бюджет',
             topic: unsafe_(r[6]), place: unsafe_(r[7]), problem: unsafe_(r[8]).slice(0, 220), geo: typeof r[12] === 'number', pub: r[COL_PUBLISH - 1] === true };
  });
  out.forms = f;

  /* подписчики бота */
  try {
    var ss = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheetByName('Подписчики');
    var sv = ss && ss.getLastRow() > 1 ? ss.getRange(2, 1, ss.getLastRow() - 1, 6).getValues() : [];
    var sb = { active: 0, total: sv.length, byDay: {}, bySource: {} };
    sv.forEach(function (r) {
      if (r[5] === true) sb.active++;
      var src = r[4] || 'без метки'; sb.bySource[src] = (sb.bySource[src] || 0) + 1;
      var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
      if (d >= since) { var k = Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); sb.byDay[k] = (sb.byDay[k] || 0) + 1; }
    });
    out.subs = sb;
    out.bot = prop_('BOT_NAME');
  } catch (e) { out.subs = null; }

  /* посещения из GoatCounter */
  out.gc = gcStats_(since);

  cache.put(cacheKey, JSON.stringify(out), 300); // 5 минут
  return out;
}

function gcStats_(since) {
  var token = prop_('GC_TOKEN');
  if (!token) return { error: 'no_token' };
  var fmt = function (d) { return Utilities.formatDate(d, 'UTC', "yyyy-MM-dd'T'HH':00:00Z'"); };
  var qs = '?start=' + encodeURIComponent(fmt(since)) + '&end=' + encodeURIComponent(fmt(new Date(Date.now() + 36e5)));
  var base = 'https://ivanpanea.goatcounter.com/api/v0/stats/';
  var urls = { total: base + 'total' + qs, hits: base + 'hits' + qs + '&limit=100', refs: base + 'toprefs' + qs + '&limit=30',
               systems: base + 'systems' + qs + '&limit=10', sizes: base + 'sizes' + qs + '&limit=10', locations: base + 'locations' + qs + '&limit=15' };
  var names = Object.keys(urls);
  var req = function (n) { return { url: urls[n], muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' } }; };
  /* GoatCounter разрешает 4 запроса в секунду — шлём двумя партиями по 3 */
  var resps = UrlFetchApp.fetchAll(names.slice(0, 3).map(req));
  Utilities.sleep(1100);
  resps = resps.concat(UrlFetchApp.fetchAll(names.slice(3).map(req)));
  var out = {};
  names.forEach(function (n, i) {
    var code = resps[i].getResponseCode();
    if (code !== 200) { out[n] = { error: code }; return; }
    var j = JSON.parse(resps[i].getContentText());
    if (n === 'total') out.total = { total: j.total, events: j.total_events, days: (j.stats || []).map(function (s) { return { day: s.day, n: s.daily }; }) };
    else if (n === 'hits') out.hits = (j.hits || []).map(function (h) {
      return { path: h.path, title: h.title, event: !!h.event, n: h.count, days: (h.stats || []).map(function (s) { return s.daily; }) };
    });
    else out[n] = (j.stats || j.refs || []).map(function (s) { return { name: s.name || '(напрямую)', n: s.count }; });
  });
  return out;
}

/* ================= Подписка через бота ================= */

/** 4. Запустить один раз: включает подписку (лист «Подписчики» и проверку бота раз в минуту). */
function setupBot() {
  var token = prop_('BOT_TOKEN');
  if (!token) throw new Error('Сначала добавьте свойство скрипта BOT_TOKEN');
  var me = tg_('getMe', {});
  setProp_('BOT_NAME', me.result.username);
  subsSheet_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'pollBot') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('pollBot').timeBased().everyMinutes(1).create();
  sendTelegram_('✅ Подписка включена. Ссылка для жителей: https://t.me/' + me.result.username + '?start=site\n\n' +
    'Команды (работают только у вас):\n/send текст — разослать подписчикам\n/count — сколько подписчиков');
  Logger.log('Бот: @' + me.result.username);
}

function subsSheet_() {
  var ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  var sh = ss.getSheetByName('Подписчики');
  if (!sh) {
    sh = ss.insertSheet('Подписчики');
    sh.appendRow(['Дата', 'chat_id', 'Имя', 'Username', 'Откуда', 'Активен']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#012147').setFontColor('#ffffff');
  }
  return sh;
}

/** Запускается сам раз в минуту: читает новые сообщения боту. */
function pollBot() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var offset = Number(prop_('TG_OFFSET') || 0);
    var r = tg_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message'] });
    (r.result || []).forEach(function (u) {
      setProp_('TG_OFFSET', String(u.update_id + 1));
      try { handleUpdate_(u); } catch (err) { console.error('Бот: ' + err); }
    });
  } finally {
    lock.releaseLock();
  }
}

function handleUpdate_(u) {
  var m = u.message;
  if (!m || !m.chat || m.chat.type !== 'private') return;
  var id = String(m.chat.id), text = String(m.text || '').trim(), admin = id === prop_('CHAT_ID');
  var who = [m.from && m.from.first_name, m.from && m.from.last_name].filter(Boolean).join(' ');

  if (admin && /^\/send(@\w+)?\s+/i.test(text)) {
    var msg = text.replace(/^\/send(@\w+)?\s+/i, '');
    setProp_('PENDING_SEND', msg);
    reply_(id, '📣 Разослать это ' + activeSubs_().length + ' подписчикам?\n\n' + msg + '\n\n/confirm — отправить, /cancel — отменить');
    return;
  }
  if (admin && /^\/confirm/i.test(text)) {
    var pending = prop_('PENDING_SEND');
    if (!pending) { reply_(id, 'Нечего отправлять. Сначала /send текст'); return; }
    PropertiesService.getScriptProperties().deleteProperty('PENDING_SEND');
    var res = broadcast_(pending);
    reply_(id, '✅ Отправлено: ' + res.ok + (res.gone ? '. Отписались/заблокировали: ' + res.gone : ''));
    return;
  }
  if (admin && /^\/cancel/i.test(text)) { PropertiesService.getScriptProperties().deleteProperty('PENDING_SEND'); reply_(id, 'Отменено.'); return; }
  if (admin && /^\/count/i.test(text)) { reply_(id, 'Подписчиков: ' + activeSubs_().length); return; }

  if (/^\/start/i.test(text)) {
    var src = (text.split(/\s+/)[1] || '').slice(0, 30);
    var isNew = setSub_(id, who, m.from && m.from.username, src, true);
    reply_(id, 'Здравствуйте! Вы подписались на новости муниципального советника Ивана Пани.\n\n' +
      'Пришлю итоги слушаний по бюджету Комрата и как Совет проголосовал по идеям жителей. Пишу редко и по делу.\n\n' +
      'Идею или вопрос можно написать прямо сюда — я прочитаю.\nОтписаться: /stop');
    if (isNew && !admin) {
      try { sendTelegram_('➕ Новый подписчик: ' + esc_(who || id) + ' (всего ' + activeSubs_().length + ')'); } catch (e) {}
    }
    return;
  }
  if (/^\/stop/i.test(text)) {
    setSub_(id, who, m.from && m.from.username, '', false);
    reply_(id, 'Вы отписались. Вернуться можно командой /start');
    return;
  }
  if (admin) return;
  if (text) {
    sendTelegram_('💬 <b>Сообщение боту</b> от ' + esc_(who || 'жителя') +
      (m.from && m.from.username ? ' (@' + esc_(m.from.username) + ')' : '') + ':\n\n' + esc_(text.slice(0, 3000)));
    reply_(id, 'Спасибо! Передал Ивану Пане.');
  }
}

/* Возвращает true, если это новая подписка. */
function setSub_(id, name, username, src, active) {
  var sh = subsSheet_(), last = sh.getLastRow();
  if (last > 1) {
    var ids = sh.getRange(2, 2, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) {
        var was = sh.getRange(i + 2, 6).getValue() === true;
        sh.getRange(i + 2, 6).setValue(active);
        return active && !was;
      }
    }
  }
  if (!active) return false;
  sh.appendRow([new Date(), "'" + id, safe_(clean_(name, 80)), clean_(username, 40), clean_(src, 30), true]);
  return true;
}

function activeSubs_() {
  var sh = subsSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6).getValues()
    .map(function (r, i) { return { row: i + 2, id: String(r[1]).replace(/^'/, ''), active: r[5] === true }; })
    .filter(function (s) { return s.active; });
}

function broadcast_(text) {
  var sh = subsSheet_(), ok = 0, gone = 0;
  activeSubs_().forEach(function (s, i) {
    var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('BOT_TOKEN') + '/sendMessage', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ chat_id: s.id, text: text, disable_web_page_preview: false })
    });
    var code = res.getResponseCode();
    if (code === 200) ok++;
    else if (code === 403 || code === 400) { gone++; sh.getRange(s.row, 6).setValue(false); }
    if (i % 25 === 24) Utilities.sleep(1100); // лимит Telegram ~30 сообщений в секунду
  });
  return { ok: ok, gone: gone };
}

function reply_(chat, text) {
  tg_('sendMessage', { chat_id: chat, text: text, disable_web_page_preview: true });
}

function tg_(method, body) {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('BOT_TOKEN') + '/' + method, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(body)
  });
  var r = JSON.parse(res.getContentText());
  if (!r.ok) throw new Error('Telegram ' + method + ': ' + (r.description || res.getResponseCode()));
  return r;
}

function clean_(v, max) { return String(v || '').replace(/[\u0000-\u0008\u000B-\u001F]/g, '').trim().slice(0, max); }
/* Текст, начинающийся с = + - @, Таблица приняла бы за формулу. */
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function unsafe_(v) { v = String(v || ''); return v.charAt(0) === "'" ? v.slice(1) : v; }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
