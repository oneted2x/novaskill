/**
 * Бот принимает email в Telegram и пишет его на лист «Задача 2» этой таблицы.
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   BOT_TOKEN: токен от @BotFather
 *   WEBAPP_URL: адрес веб-приложения, заканчивается на /exec
 *
 * После развёртывания запустите setup() один раз.
 */
const SHEET_EMAILS = 'Задача 2';
const SHEET_TASK1 = 'Задание №1';
const EMAIL_IN_TEXT = /[a-z0-9][a-z0-9._%+-]*@[a-z0-9-]+(?:\.[a-z0-9-]+)+/gi;
const TEXT = {
  start: 'Привет! Пришлите email, и я запишу его в таблицу.\n\nТаблица открыта для всех по ссылке, поэтому лучше отправить тестовый адрес.',
  none: 'Не вижу email в сообщении. Пример: name@example.com',
  error: 'Не получилось записать адрес. Попробуйте ещё раз через минуту.',
};

function doPost(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const secret = props.getProperty('WEBHOOK_SECRET');
    if (secret && e.parameter.key === secret) handleUpdate_(JSON.parse(e.postData.contents));
  } catch (err) {
    console.error('doPost failed: ' + err.name);
  }
  // HtmlService, а не ContentService: второй отвечает редиректом, и Telegram повторяет запрос.
  return HtmlService.createHtmlOutput('ok');
}

function handleUpdate_(update) {
  const msg = update.message;
  if (!msg || !msg.chat) return;

  // Telegram может прислать одно обновление повторно.
  const cache = CacheService.getScriptCache();
  const cacheKey = 'u' + update.update_id;
  if (cache.get(cacheKey)) return;
  cache.put(cacheKey, '1', 21600);

  const text = msg.text || msg.caption || '';
  if (/^\/(start|help)\b/.test(text)) return send_(msg.chat.id, TEXT.start);

  const emails = extractEmails_(text);
  if (!emails.length) return send_(msg.chat.id, TEXT.none);

  let reply;
  try {
    reply = formatReply_(saveEmails_(emails));
  } catch (err) {
    console.error('save failed: ' + err.name);
    reply = TEXT.error;
  }
  send_(msg.chat.id, reply);
}

function extractEmails_(text) {
  const found = (text.match(EMAIL_IN_TEXT) || []).map(function (s) { return s.toLowerCase(); });
  return found.filter(function (s, i) {
    return found.indexOf(s) === i && s.length <= 254 && !/\.\.|\.@/.test(s) && /\.[a-z][a-z0-9-]*[a-z0-9]$/.test(s);
  });
}

function saveEmails_(emails) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = emailSheet_();
    const last = sheet.getLastRow();
    const known = last > 1
      ? sheet.getRange(2, 2, last - 1, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); })
      : [];
    const added = emails.filter(function (m) { return known.indexOf(m) === -1; });
    if (added.length) {
      const now = new Date();
      sheet.getRange(last + 1, 1, added.length, 2).setValues(added.map(function (m) { return [now, m]; }));
      SpreadsheetApp.flush();
    }
    return { added: added, dup: emails.filter(function (m) { return added.indexOf(m) === -1; }) };
  } finally {
    lock.releaseLock();
  }
}

function formatReply_(r) {
  const out = [];
  if (r.added.length) out.push('Записал в таблицу: ' + r.added.join(', '));
  if (r.dup.length) out.push('Уже есть в таблице: ' + r.dup.join(', '));
  return out.join('\n');
}

function emailSheet_() {
  const book = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sheet = book.getSheetByName(SHEET_EMAILS);
  if (!sheet) {
    sheet = book.insertSheet(SHEET_EMAILS, book.getNumSheets());
    sheet.getRange(1, 1, 1, 2).setValues([['Дата и время', 'Email']]).setFontWeight('bold');
    sheet.getRange('A2:A').setNumberFormat('dd.MM.yyyy HH:mm:ss');
    sheet.getRange('B2:B').setNumberFormat('@');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 320);
  }
  return sheet;
}

function send_(chatId, text) {
  return telegram_('sendMessage', { chat_id: chatId, text: text });
}

function telegram_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  let res;
  try {
    res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true,
    });
  } catch (err) {
    throw new Error('Telegram недоступен: ' + method); // исходная ошибка содержит токен
  }
  const body = JSON.parse(res.getContentText());
  if (!body.ok) throw new Error('Telegram: ' + body.description);
  return body.result;
}

/** Запустить один раз после развёртывания. Повторный запуск безопасен. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const url = (props.getProperty('WEBAPP_URL') || '').trim();
  if (!props.getProperty('BOT_TOKEN')) throw new Error('Добавьте свойство BOT_TOKEN');
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) throw new Error('WEBAPP_URL должен заканчиваться на /exec');

  props.setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  if (!props.getProperty('WEBHOOK_SECRET')) props.setProperty('WEBHOOK_SECRET', Utilities.getUuid());
  task1Sheet_();
  emailSheet_();
  telegram_('setWebhook', {
    url: url + '?key=' + props.getProperty('WEBHOOK_SECRET'),
    allowed_updates: ['message'], max_connections: 5, drop_pending_updates: true,
  });
  console.log('Готово. Бот: https://t.me/' + telegram_('getMe', {}).username);
}

/** Если бот молчит: покажет последнюю ошибку доставки, без секретов. */
function checkWebhook() {
  const i = telegram_('getWebhookInfo', {});
  console.log('Подключён: ' + Boolean(i.url) + '; в очереди: ' + i.pending_update_count + '; ошибка: ' + (i.last_error_message || 'нет'));
}

function task1Sheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (book.getSheetByName(SHEET_TASK1)) return;
  const sheet = book.insertSheet(SHEET_TASK1, 0);
  const rows = [
    ['Что', 'Ответ'],
    ['Опубликованная страница', 'ВСТАВИТЬ ССЫЛКУ'],
    ['Исходный код', 'ВСТАВИТЬ ССЫЛКУ'],
    ['Краткий вывод', 'Переходить на собственный отдел стоит, но поэтапно. Подрядчик фиксирует около 57 часов активности в день при потребности 48, но медиана первого ответа 8 ч 40 мин: вероятная проблема в графике и контроле, а не в числе людей. Нужны 7 менеджеров в смене, 10 в базовом штате при графике 5/2 и 12 с резервом. Подрядчика оставить на дни запусков; стоимость сравнить до найма, этих данных в задании нет.'],
    ['Фактическое время работы', 'ЗАПОЛНИТЬ'],
    ['AI-инструменты', 'Claude Code (Claude Opus 5.6): анализ задания, код страницы и бота, проверка'],
    ['Что добавить следующим шагом', 'Сравнение стоимости подрядчика и штата, почасовой поток заявок, график смен'],
  ];
  sheet.getRange(1, 1, rows.length, 2).setValues(rows).setWrap(true).setVerticalAlignment('top');
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 640);
}
