/**
 * Telegram.js — особистий бот власника.
 *
 * Безпека:
 *  - токен бота лежить ЛИШЕ в Script Properties (TG_BOT_TOKEN), його вписує власник вручну; у репозиторії його немає;
 *  - Telegram надсилає оновлення на адресу /exec?tg=<TG_SECRET>; запити без правильного секрету відкидаються;
 *  - бот відповідає тільки одному чату (TG_OWNER_CHAT_ID). Власник "закріплюється" командою /start
 *    протягом TG.CLAIM_MINUTES після tgSetup_(); далі всіх інших бот мовчки ігнорує;
 *  - лише особисті чати (групи ігноруються).
 *
 * Черга повідомлень: аркуш _tg_outbox. Будь-хто з доступом до Таблиці (наприклад, задачі Claude через конектор
 * Google Sheets) дописує рядок [час, тема, текст] з порожнім статусом; processInbox (кожні 15 хв) надсилає його власнику.
 * Статус 'skip' — зберегти без надсилання (доступно через команди, напр. /prices).
 */

var TG = {
  OUTBOX_SHEET: '_tg_outbox',
  OUTBOX_COLUMNS: ['created_at', 'topic', 'text', 'status', 'sent_at', 'note'],
  CLAIM_MINUTES: 30,
  MAX_LEN: 4000,          // ліміт Telegram 4096 символів на повідомлення
  MAX_SEND_PER_RUN: 20,
  WEBAPP_URL: 'https://script.google.com/macros/s/AKfycbxCMG-OrAaM8EQRqtNgJ3dJDE2HBfM9nbkHE2Ceit8akYdxnjEL6AM8seyvfYnbOlDD/exec',
  DATA_CHECK_HOUR: 9,     // щоденна перевірка даних — у перший запуск processInbox після 9:00
  STALE_HOURS: 36,        // продажі вважаються застарілими, якщо нових даних не було стільки годин
  TOPICS: {
    prices: 'Ціни на телевізори', prices_report: 'Звіт по цінах',
    english_son: 'Англійська для сина', english_me: 'Моя англійська', data: 'Дані ТРІБО'
  }
};

function tgProps_() { return PropertiesService.getScriptProperties(); }

/** Виклик Bot API. Повертає розібрану відповідь {ok, result|description}. */
function tgApi_(method, payload) {
  var token = tgProps_().getProperty('TG_BOT_TOKEN');
  if (!token) throw new Error('Немає TG_BOT_TOKEN у Script Properties');
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json; charset=utf-8',
    payload: JSON.stringify(payload || {}), muteHttpExceptions: true
  });
  var body = r.getContentText ? r.getContentText() : '';
  try { return JSON.parse(body); } catch (e) { return { ok: false, description: 'HTTP ' + r.getResponseCode() }; }
}

/** Ділить довгий текст на частини ≤ MAX_LEN, по можливості — по рядках. */
function tgChunks_(text) {
  text = String(text || '').trim();
  if (!text) return [];
  var out = [];
  while (text.length > TG.MAX_LEN) {
    var cut = text.lastIndexOf('\n', TG.MAX_LEN);
    if (cut < TG.MAX_LEN / 2) cut = TG.MAX_LEN;
    out.push(text.slice(0, cut));
    text = text.slice(cut).replace(/^\n+/, '');
  }
  if (text) out.push(text);
  return out;
}

/** Надсилає простий текст (без розмітки — нічого не треба екранувати). */
function tgSend_(chatId, text) {
  var parts = tgChunks_(text), last = { ok: true };
  for (var i = 0; i < parts.length; i++) {
    last = tgApi_('sendMessage', { chat_id: chatId, text: parts[i], disable_web_page_preview: true });
    if (!last.ok) return last;
  }
  return last;
}

/**
 * Налаштування бота (запускається через RUN_TASK кнопкою run).
 * Потрібно спершу вписати TG_BOT_TOKEN у Script Properties.
 */
function tgSetup_() {
  var props = tgProps_(), lines = [];
  if (!props.getProperty('TG_BOT_TOKEN')) {
    lines.push('СТОП: додайте властивість TG_BOT_TOKEN (Project Settings → Script Properties) і запустіть run ще раз.');
    console.log(lines.join('\n'));
    return lines;
  }
  var me = tgApi_('getMe', {});
  if (!me.ok) { lines.push('Токен не підходить: ' + me.description); console.log(lines.join('\n')); return lines; }
  lines.push('Бот: @' + me.result.username);

  if (!props.getProperty('TG_SECRET')) props.setProperty('TG_SECRET', newToken_());
  var wh = tgApi_('setWebhook', {
    url: TG.WEBAPP_URL + '?tg=' + props.getProperty('TG_SECRET'),
    allowed_updates: ['message'], drop_pending_updates: true, max_connections: 1
  });
  lines.push('Webhook: ' + (wh.ok ? 'OK' : 'ПОМИЛКА ' + wh.description));

  tgApi_('setMyCommands', { commands: [
    { command: 'help', description: 'Що вміє бот' },
    { command: 'prices', description: 'Останній звіт по цінах на телевізори' },
    { command: 'english', description: 'Останні уроки англійської' },
    { command: 'status', description: 'Стан даних ТРІБО' },
    { command: 'last', description: 'Останні 5 повідомлень' }
  ] });

  getOrCreateSheet_(getSpreadsheet_(), TG.OUTBOX_SHEET, TG.OUTBOX_COLUMNS);

  if (props.getProperty('TG_OWNER_CHAT_ID')) {
    lines.push('Власник уже закріплений. Щоб змінити — видаліть TG_OWNER_CHAT_ID і запустіть run знову.');
  } else {
    props.setProperty('TG_CLAIM_UNTIL', String(Date.now() + TG.CLAIM_MINUTES * 60000));
    lines.push('Тепер протягом ' + TG.CLAIM_MINUTES + ' хв напишіть боту /start — і він закріпиться за вами.');
  }
  log_(getSpreadsheet_(), { source: 'telegram', status: 'OK', message: lines.join(' | ') });
  console.log(lines.join('\n'));
  return lines;
}

/** Обробка вхідного оновлення від Telegram (викликається з doPost, якщо є ?tg=). */
function tgWebhook_(e, update) {
  var props = tgProps_();
  var secret = props.getProperty('TG_SECRET');
  if (!secret || !e || !e.parameter || e.parameter.tg !== secret) return ContentService.createTextOutput('denied');
  try {
    if (!update || update.update_id === undefined) return ContentService.createTextOutput('ok');
    // Telegram може повторити той самий запит — обробляємо кожне оновлення один раз
    var cache = CacheService.getScriptCache(), key = 'tgu:' + update.update_id;
    if (cache.get(key)) return ContentService.createTextOutput('ok');
    cache.put(key, '1', 21600);

    var msg = update.message;
    if (!msg || !msg.chat || msg.chat.type !== 'private') return ContentService.createTextOutput('ok');
    var chatId = String(msg.chat.id), text = String(msg.text || '').trim();
    var owner = props.getProperty('TG_OWNER_CHAT_ID');

    if (!owner) {
      var until = Number(props.getProperty('TG_CLAIM_UNTIL') || 0);
      if (/^\/start\b/.test(text) && Date.now() < until) {
        props.setProperty('TG_OWNER_CHAT_ID', chatId);
        props.deleteProperty('TG_CLAIM_UNTIL');
        log_(getSpreadsheet_(), { source: 'telegram', status: 'OK', message: 'Власника бота закріплено' });
        tgSend_(chatId, 'Готово! Бот закріплено за вами — іншим він не відповідатиме.\n\n' + tgHelpText_());
      }
      return ContentService.createTextOutput('ok');
    }
    if (chatId !== owner) return ContentService.createTextOutput('ok'); // чужі — мовчки

    tgSend_(chatId, tgHandleCommand_(text));
  } catch (err) {
    log_(getSpreadsheet_(), { source: 'telegram', status: 'ERROR', message: 'webhook: ' + err });
  }
  return ContentService.createTextOutput('ok');
}

function tgHelpText_() {
  return 'Що я вмію:\n' +
    '/prices — останній звіт по цінах на телевізори\n' +
    '/english — останні уроки англійської (для сина і ваші)\n' +
    '/status — стан даних ТРІБО (коли надходили звіти, помилки)\n' +
    '/last — останні 5 повідомлень\n\n' +
    'Ще я сам надсилаю: гарячі пропозиції по телевізорах, уроки англійської, нагадування і попередження про проблеми в даних.';
}

function tgHandleCommand_(text) {
  var cmd = (text.match(/^\/([a-z_]+)/i) || [])[1];
  cmd = cmd ? cmd.toLowerCase() : '';
  if (cmd === 'start' || cmd === 'help') return tgHelpText_();
  if (cmd === 'prices') return tgLatest_(['prices_report', 'prices'], 1) || 'Звітів по цінах ще немає — перший прийде після ранкової перевірки.';
  if (cmd === 'english') {
    var a = tgLatest_(['english_son'], 1), b = tgLatest_(['english_me'], 1);
    return (a || b) ? [a, b].filter(String).join('\n\n— — —\n\n') : 'Уроків ще немає.';
  }
  if (cmd === 'status') return tgDataStatus_();
  if (cmd === 'last') return tgLatest_(null, 5) || 'Повідомлень ще немає.';
  return 'Не знаю такої команди. Ось що я вмію:\n\n' + tgHelpText_();
}

/** Останні n записів черги (з потрібними темами, якщо задано), новіші першими. */
function tgLatest_(topics, n) {
  var sh = getSpreadsheet_().getSheetByName(TG.OUTBOX_SHEET);
  if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, TG.OUTBOX_COLUMNS.length).getValues(), out = [];
  for (var i = rows.length - 1; i >= 0 && out.length < n; i--) {
    var topic = String(rows[i][1] || ''), body = String(rows[i][2] || '').trim();
    if (!body || (topics && topics.indexOf(topic) < 0)) continue;
    out.push('[' + (TG.TOPICS[topic] || topic || 'повідомлення') + ' · ' + String(rows[i][0]).slice(0, 16).replace('T', ' ') + ']\n' + body);
  }
  return out.join('\n\n');
}

/** Надсилає власнику нові рядки черги. Викликається з processInbox. */
function tgFlushOutbox_() {
  var props = tgProps_(), owner = props.getProperty('TG_OWNER_CHAT_ID');
  if (!owner || !props.getProperty('TG_BOT_TOKEN')) return 0;
  var ss = getSpreadsheet_(), sh = ss.getSheetByName(TG.OUTBOX_SHEET);
  if (!sh || sh.getLastRow() < 2) return 0;
  var n = sh.getLastRow() - 1, rows = sh.getRange(2, 1, n, TG.OUTBOX_COLUMNS.length).getValues(), sent = 0;
  for (var i = 0; i < rows.length && sent < TG.MAX_SEND_PER_RUN; i++) {
    if (String(rows[i][3] || '') !== '' || !String(rows[i][2] || '').trim()) continue;
    var title = TG.TOPICS[String(rows[i][1] || '')];
    var res = tgSend_(owner, (title ? title + '\n\n' : '') + String(rows[i][2]).trim());
    sh.getRange(i + 2, 4, 1, 3).setValues([[res.ok ? 'sent' : 'error', nowIso_(), res.ok ? '' : String(res.description || '').slice(0, 300)]]);
    sent++;
  }
  return sent;
}

/** Додає повідомлення в чергу (для перевірок усередині скрипта). */
function tgQueue_(topic, text) {
  var sh = getOrCreateSheet_(getSpreadsheet_(), TG.OUTBOX_SHEET, TG.OUTBOX_COLUMNS);
  sh.appendRow([nowIso_(), topic, text, '', '', '']);
}

// ---------- перевірки даних ТРІБО ----------

/** Нові помилки в _log з часу останньої перевірки → одне повідомлення. Щодня після 9:00 — свіжість і собівартість. */
function tgDataChecks_() {
  var props = tgProps_();
  if (!props.getProperty('TG_OWNER_CHAT_ID')) return;
  var ss = getSpreadsheet_();

  // 1) помилки завантаження
  var lastSeen = props.getProperty('TG_LOG_SEEN') || '';
  var log = ss.getSheetByName(CONFIG.SHEET_LOG);
  if (log && log.getLastRow() > 1) {
    var rows = log.getRange(2, 1, log.getLastRow() - 1, 10).getValues(), errs = [], newest = lastSeen;
    rows.forEach(function (r) {
      var t = String(r[0] || '');
      if (t > newest) newest = t;
      if (lastSeen && t > lastSeen && r[8] === 'ERROR' && r[1] !== 'telegram') errs.push(t.slice(5, 16).replace('T', ' ') + ' ' + r[1] + (r[2] ? '/' + r[2] : '') + ': ' + String(r[9]).slice(0, 200));
    });
    props.setProperty('TG_LOG_SEEN', newest);
    if (errs.length) tgQueue_('data', '⚠️ Помилки завантаження даних (' + errs.length + '):\n' + errs.slice(-8).join('\n'));
  }

  // 2) раз на день
  var today = nowIso_().slice(0, 10), hour = Number(nowIso_().slice(11, 13));
  if (hour < TG.DATA_CHECK_HOUR || props.getProperty('TG_DAILY_DONE') === today) return;
  props.setProperty('TG_DAILY_DONE', today);
  var problems = tgDataProblems_(ss);
  if (problems.length) tgQueue_('data', '⚠️ Перевірка даних:\n' + problems.join('\n'));
}

/** Список проблем: давно не було продажів, продані позиції без собівартості. */
function tgDataProblems_(ss) {
  var out = [], last = tgLastReceived_(ss);
  ['sales', 'planfact'].forEach(function (ds) {
    var t = last[ds];
    if (!t) return;
    var hours = (Date.now() - new Date(t).getTime()) / 3600000;
    var dow = new Date().getDay(); // у неділю і понеділок зранку звітів могло не бути з вихідних
    var limit = (dow === 0 || dow === 1) ? TG.STALE_HOURS + 48 : TG.STALE_HOURS;
    if (hours > limit) out.push('• «' + ds + '»: нових даних не було ' + Math.round(hours) + ' год (останні — ' + t.slice(0, 16).replace('T', ' ') + ')');
  });
  var miss = tgMissingCost_(ss);
  if (miss.count) out.push('• Без собівартості за ' + miss.month + ': ' + miss.count + ' позицій (напр.: ' + miss.examples.join('; ') + ')');
  return out;
}

/** Останній час отримання даних для кожного набору (з аркуша _control). */
function tgLastReceived_(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_CONTROL), res = {};
  if (!sh || sh.getLastRow() < 2) return res;
  sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach(function (r) {
    var ds = String(r[0] || ''), t = r[7] instanceof Date ? r[7].toISOString() : String(r[7] || '');
    if (ds && t && (!res[ds] || t > res[ds])) res[ds] = t;
  });
  return res;
}

/** Позиції останнього місяця план-факту з фактичними продажами, але без фактичної собівартості. */
function tgMissingCost_(ss) {
  var sh = ss.getSheetByName(DATASETS.planfact.sheet), res = { count: 0, month: '', examples: [] };
  if (!sh || sh.getLastRow() < 2) return res;
  var cols = DATASETS.planfact.columns, ix = function (c) { return cols.indexOf(c); };
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).getValues();
  var monthOf = function (v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM') : String(v).slice(0, 7); };
  var month = '';
  rows.forEach(function (r) { var m = monthOf(r[ix('month')]); if (m > month) month = m; });
  var seen = {};
  rows.forEach(function (r) {
    if (monthOf(r[ix('month')]) !== month) return;
    if (Number(r[ix('sum_fact')]) > 0 && !(Number(r[ix('cost_fact')]) > 0)) {
      var item = String(r[ix('item')] || '').trim();
      if (item && !seen[item]) { seen[item] = 1; res.count++; if (res.examples.length < 3) res.examples.push(item.slice(0, 40)); }
    }
  });
  res.month = month;
  return res;
}

/** Текст для /status. */
function tgDataStatus_() {
  var ss = getSpreadsheet_(), last = tgLastReceived_(ss), lines = ['Стан даних ТРІБО:'];
  Object.keys(last).sort().forEach(function (ds) { lines.push('• ' + ds + ': останнє надходження ' + last[ds].slice(0, 16).replace('T', ' ')); });
  if (lines.length === 1) lines.push('• даних ще не надходило');
  var p = tgDataProblems_(ss);
  lines.push('');
  lines.push(p.length ? 'Проблеми:\n' + p.join('\n') : 'Проблем не знайдено ✅');
  return lines.join('\n');
}
