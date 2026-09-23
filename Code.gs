/**
 * «Контроль вопросов» — установочный скрипт.
 * Запускается ОДИН раз, создаёт три листа и заполняет настройки.
 * Повторный запуск безопасен: существующие листы не трогаются.
 */

// ID таблицы прописан явно, потому что скрипт живёт отдельно от неё
// (не внутри книги) — getActiveSpreadsheet() тут работать не будет.
var SS_ID = 'ВСТАВЬТЕ_ID_ТАБЛИЦЫ';

function setup() {
  var ss = SpreadsheetApp.openById(SS_ID);
  createQuestions_(ss);
  createLog_(ss);
  createSettings_(ss);
  removeDefaultSheet_(ss);
  return 'Структура создана: Вопросы, Журнал, Настройки';
}

/**
 * Лист «Вопросы» — главный, по строке на вопрос.
 * «Последнее движение» отдельно от «Создан»: именно по нему
 * бот поймёт, что вопрос завис без изменений.
 */
function createQuestions_(ss) {
  if (ss.getSheetByName('Вопросы')) return;
  var sheet = ss.insertSheet('Вопросы', 0);
  var head = ['№', 'Создан', 'Вопрос', 'Теги', 'Статус', 'Срок', 'Последнее движение', 'Итог'];
  sheet.getRange(1, 1, 1, head.length).setValues([head])
    .setFontWeight('bold').setBackground('#e8eaed');
  sheet.setFrozenRows(1);
  var widths = [45, 90, 380, 160, 110, 90, 130, 380];
  for (var i = 0; i < widths.length; i++) sheet.setColumnWidth(i + 1, widths[i]);

  // Статусы выпадающим списком: бот и человек должны писать одинаковые
  // слова, иначе напоминания и фильтры промахнутся.
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Новый', 'В работе', 'Ждёт ответа', 'Закрыт'], true)
    .setAllowInvalid(false).build();
  sheet.getRange(2, 5, 500, 1).setDataValidation(rule);

  sheet.getRange(2, 2, 500, 1).setNumberFormat('dd.MM.yyyy');
  sheet.getRange(2, 6, 500, 1).setNumberFormat('dd.MM.yyyy');
  sheet.getRange(2, 7, 500, 1).setNumberFormat('dd.MM.yyyy HH:mm');
  sheet.getRange(2, 3, 500, 2).setWrap(true);
  sheet.getRange(2, 8, 500, 1).setWrap(true);

  // Закрытые гасим серым, просроченные красим: открытая таблица
  // должна сама показывать, куда смотреть, без чтения всех строк.
  var rules = [];
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$E2="Закрыт"')
    .setFontColor('#9e9e9e')
    .setRanges([sheet.getRange('A2:H500')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($F2<>"";$F2<TODAY();$E2<>"Закрыт")')
    .setBackground('#fce8e6')
    .setRanges([sheet.getRange('A2:H500')]).build());
  sheet.setConditionalFormatRules(rules);
}

/**
 * Лист «Журнал» — накопительная лента заметок.
 * Отдельно от вопросов, потому что заметок у одного вопроса много,
 * и в одну клетку они читаемо не помещаются.
 */
function createLog_(ss) {
  if (ss.getSheetByName('Журнал')) return;
  var sheet = ss.insertSheet('Журнал', 1);
  sheet.getRange(1, 1, 1, 3).setValues([['№ вопроса', 'Дата', 'Заметка']])
    .setFontWeight('bold').setBackground('#e8eaed');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 90);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 600);
  sheet.getRange(2, 2, 1000, 1).setNumberFormat('dd.MM.yyyy HH:mm');
  sheet.getRange(2, 3, 1000, 1).setWrap(true);
}

/**
 * Лист «Настройки» — токен и параметры лежат в таблице, а не в коде,
 * чтобы менять их без редактора скриптов.
 */
function createSettings_(ss) {
  if (ss.getSheetByName('Настройки')) return;
  var sheet = ss.insertSheet('Настройки');
  var data = [
    ['Параметр', 'Значение', 'Пояснение'],
    ['Токен бота', 'ВСТАВЬТЕ_ТОКЕН_БОТА', 'Выдаёт @BotFather'],
    ['Мой Telegram ID', 'ВАШ_TELEGRAM_ID', 'Бот отвечает только на этот ID'],
    ['Дней без движения', 5, 'Через столько дней тишины вопрос считается зависшим'],
    ['Час напоминания', 9, 'Во сколько бот проверяет таблицу (0-23, время Самары)']
  ];
  sheet.getRange(2, 2).setNumberFormat('@');
  sheet.getRange(1, 1, data.length, 3).setValues(data);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e8eaed');
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 340);
  sheet.setColumnWidth(3, 420);
}

/** Пустой «Лист1» из новой таблицы только мешает. */
function removeDefaultSheet_(ss) {
  var def = ss.getSheetByName('Лист1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
}


/* ================== БОТ ================== */

// Настройки читаем из таблицы при каждом обращении, а не кешируем:
// поменяли час напоминания в листе — оно сразу подхватилось, без правки кода.
function cfg_(key) {
  var sh = SpreadsheetApp.openById(SS_ID).getSheetByName('Настройки');
  var v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === key) return v[i][1];
  return '';
}

function send_(text) {
  UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') + '/sendMessage', {
    method: 'post',
    payload: { chat_id: String(cfg_('Мой Telegram ID')), text: text },
    muteHttpExceptions: true
  });
}

// Telegram шлёт сюда каждое сообщение. Отвечаем всегда 200,
// иначе Telegram будет слать одно и то же сообщение по кругу.
function doPost(e) {
  try {
    var upd = JSON.parse(e.postData.contents);
    var msg = upd.message;
    if (msg && msg.text && String(msg.chat.id) === String(cfg_('Мой Telegram ID'))) {
      handle_(msg.text.trim());
    }
  } catch (err) {
    send_('Ошибка: ' + err);
  }
  return ContentService.createTextOutput('ok');
}

// Диалог создания вопроса ведём через ScriptProperties: Apps Script
// не помнит состояние между запросами, а вопрос заводится в три шага.
function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var state = props.getProperty('state');

  if (text === '/cancel') { props.deleteProperty('state'); send_('Отменил.'); return; }
  if (state && text.charAt(0) !== '/') { continueDialog_(state, text, props); return; }
  if (text.charAt(0) === '/') { command_(text); return; }
  newQuestion_(text, props);
}

function sheet_(name) { return SpreadsheetApp.openById(SS_ID).getSheetByName(name); }

function newQuestion_(text, props) {
  var sh = sheet_('Вопросы');
  var last = sh.getLastRow();
  var num = last < 2 ? 1 : Number(sh.getRange(last, 1).getValue()) + 1;
  var now = new Date();
  sh.getRange(last + 1, 1, 1, 7).setValues([[num, now, text, '', 'Новый', '', now]]);
  props.setProperty('state', 'tags:' + num);
  send_('Вопрос №' + num + ' записан.\n\nТеги через запятую (или «-» пропустить):');
}

function continueDialog_(state, text, props) {
  var parts = state.split(':');
  var num = Number(parts[1]);
  var row = findRow_(num);
  if (!row) { props.deleteProperty('state'); send_('Вопрос №' + num + ' не найден.'); return; }

  if (parts[0] === 'tags') {
    if (text !== '-') sheet_('Вопросы').getRange(row, 4).setValue(text);
    props.setProperty('state', 'due:' + num);
    send_('Срок: «сегодня», «завтра», «неделя», дата 15.09.2026 или «-» без срока:');
    return;
  }
  if (parts[0] === 'due') {
    var due = parseDue_(text);
    if (text !== '-' && !due) { send_('Не понял срок. Повторите: сегодня / завтра / неделя / 15.09.2026 / -'); return; }
    if (due) sheet_('Вопросы').getRange(row, 6).setValue(due);
    props.deleteProperty('state');
    send_('Готово. Вопрос №' + num + ' в работе.');
  }
}

function parseDue_(t) {
  var d = new Date();
  t = t.toLowerCase();
  if (t === 'сегодня') return d;
  if (t === 'завтра') { d.setDate(d.getDate() + 1); return d; }
  if (t === 'неделя') { d.setDate(d.getDate() + 7); return d; }
  var m = t.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return null;
}

function findRow_(num) {
  var sh = sheet_('Вопросы');
  var v = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (var i = 0; i < v.length; i++) if (Number(v[i][0]) === num) return i + 2;
  return 0;
}

// Любое изменение вопроса обновляет «Последнее движение» — иначе
// напоминание про зависшие вопросы будет считать по дате создания.
function touch_(row) { sheet_('Вопросы').getRange(row, 7).setValue(new Date()); }

function command_(text) {
  var sp = text.indexOf(' ');
  var cmd = (sp === -1 ? text : text.slice(0, sp)).toLowerCase();
  var arg = sp === -1 ? '' : text.slice(sp + 1).trim();

  if (cmd === '/start' || cmd === '/help') return help_();
  if (cmd === '/open') return listOpen_();
  if (cmd === '/find') return find_(arg);
  if (cmd === '/note') return note_(arg);
  if (cmd === '/close') return close_(arg);
  if (cmd === '/status') return status_(arg);
  send_('Не знаю такой команды. /help — список.');
}

function help_() {
  send_('Просто напишите текст — заведу вопрос.\n\n' +
    '/open — открытые вопросы\n' +
    '/find слово — поиск\n' +
    '/note 7 текст — заметка в журнал\n' +
    '/status 7 в работе — сменить статус\n' +
    '/close 7 итог — закрыть с итогом\n' +
    '/cancel — прервать диалог');
}

function rows_() {
  var sh = sheet_('Вопросы');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
}

function fmt_(d) { return d ? Utilities.formatDate(new Date(d), 'Europe/Samara', 'dd.MM.yyyy') : ''; }

function listOpen_() {
  var out = [], all = rows_();
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (r[4] === 'Закрыт' || !r[0]) continue;
    out.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] + (r[5] ? ' — срок ' + fmt_(r[5]) : ''));
  }
  send_(out.length ? 'Открытые вопросы:\n\n' + out.join('\n\n') : 'Открытых вопросов нет.');
}

// Ищем и по тексту вопроса, и по тегам, и по итогу: «чем закончилось»
// чаще всего вспоминают именно словом из итога.
function find_(q) {
  if (!q) return send_('Что искать? Например: /find оплата');
  var out = [], all = rows_(), n = q.toLowerCase();
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    var hay = (r[2] + ' ' + r[3] + ' ' + r[7]).toLowerCase();
    if (hay.indexOf(n) === -1) continue;
    out.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] + (r[7] ? '\nИтог: ' + r[7] : ''));
  }
  send_(out.length ? 'Нашёл ' + out.length + ':\n\n' + out.join('\n\n') : 'Ничего не нашёл по «' + q + '».');
}

function splitNum_(arg) {
  var sp = arg.indexOf(' ');
  if (sp === -1) return null;
  var num = Number(arg.slice(0, sp));
  if (!num) return null;
  return { num: num, text: arg.slice(sp + 1).trim() };
}

function note_(arg) {
  var p = splitNum_(arg);
  if (!p) return send_('Формат: /note 7 текст заметки');
  var row = findRow_(p.num);
  if (!row) return send_('Вопрос №' + p.num + ' не найден.');
  sheet_('Журнал').appendRow([p.num, new Date(), p.text]);
  touch_(row);
  send_('Записал в журнал вопроса №' + p.num + '.');
}

function status_(arg) {
  var p = splitNum_(arg);
  if (!p) return send_('Формат: /status 7 в работе');
  var row = findRow_(p.num);
  if (!row) return send_('Вопрос №' + p.num + ' не найден.');
  var map = { 'новый': 'Новый', 'в работе': 'В работе', 'ждёт ответа': 'Ждёт ответа', 'ждет ответа': 'Ждёт ответа', 'закрыт': 'Закрыт' };
  var st = map[p.text.toLowerCase()];
  if (!st) return send_('Статусы: новый / в работе / ждёт ответа / закрыт');
  sheet_('Вопросы').getRange(row, 5).setValue(st);
  touch_(row);
  send_('Вопрос №' + p.num + ': ' + st);
}

function close_(arg) {
  var p = splitNum_(arg);
  if (!p) return send_('Формат: /close 7 чем закончилось');
  var row = findRow_(p.num);
  if (!row) return send_('Вопрос №' + p.num + ' не найден.');
  var sh = sheet_('Вопросы');
  sh.getRange(row, 5).setValue('Закрыт');
  sh.getRange(row, 8).setValue(p.text);
  touch_(row);
  send_('Вопрос №' + p.num + ' закрыт.');
}

/* ============ НАПОМИНАНИЯ И ПОДКЛЮЧЕНИЕ ============ */

// Молчим, когда всё в порядке: если бот пишет каждый день «всё хорошо»,
// его сообщения перестают читать, и настоящее напоминание потеряется тоже.
function checkReminders() {
  var all = rows_(), today = new Date();
  today.setHours(0, 0, 0, 0);
  var quiet = Number(cfg_('Дней без движения')) || 5;
  var late = [], stuck = [];

  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    if (r[5] && new Date(r[5]) < today) {
      late.push('№' + r[0] + ' ' + r[2] + ' (срок ' + fmt_(r[5]) + ')');
      continue;
    }
    var moved = r[6] ? new Date(r[6]) : new Date(r[1]);
    var days = Math.floor((today - moved) / 86400000);
    if (days >= quiet) stuck.push('№' + r[0] + ' ' + r[2] + ' (тишина ' + days + ' дн.)');
  }

  var msg = [];
  if (late.length) msg.push('ПРОСРОЧЕНО:\n' + late.join('\n'));
  if (stuck.length) msg.push('ЗАВИСЛО:\n' + stuck.join('\n'));
  if (msg.length) send_(msg.join('\n\n'));
}

// Запускается один раз руками после публикации веб-приложения:
// говорит Telegram, на какой адрес слать сообщения.
function setWebhook() {
  var url = ScriptApp.getService().getUrl();
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/setWebhook?url=' + encodeURIComponent(url), { muteHttpExceptions: true });
  return r.getContentText();
}

// Ставит ежедневную проверку на час из листа «Настройки».
function installTrigger() {
  var all = ScriptApp.getProjectTriggers();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getHandlerFunction() === 'checkReminders') ScriptApp.deleteTrigger(all[i]);
  }
  ScriptApp.newTrigger('checkReminders').timeBased()
    .atHour(Number(cfg_('Час напоминания')) || 9).everyDays(1).create();
  return 'Напоминание поставлено';
}

// Часовой пояс книги задаём кодом: новой таблице Google ставит
// американскую зону, и все даты в ней уезжают на 11 часов.
function fixTimeZone() {
  var ss = SpreadsheetApp.openById(SS_ID);
  ss.setSpreadsheetTimeZone('Europe/Samara');
  return ss.getSpreadsheetTimeZone();
}

/* ============ ОПРОС ВМЕСТО ВЕБХУКА ============ */

// Apps Script на каждый POST отвечает переадресацией, а Telegram считает
// это сбоем и повторяет доставку — поэтому сообщения забираем сами.
function pollUpdates() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return;

  for (var i = 0; i < data.result.length; i++) {
    var u = data.result[i];
    // offset двигаем ДО обработки: если обработка упадёт, сообщение
    // не будет крутиться по кругу и слать один и тот же ответ.
    props.setProperty('offset', String(u.update_id + 1));
    var msg = u.message;
    if (msg && msg.text && String(msg.chat.id) === String(cfg_('Мой Telegram ID'))) {
      handle_(msg.text.trim());
    }
  }
}

function installPolling() {
  var all = ScriptApp.getProjectTriggers();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getHandlerFunction() === 'pollUpdates') ScriptApp.deleteTrigger(all[i]);
  }
  ScriptApp.newTrigger('pollUpdates').timeBased().everyMinutes(1).create();
  UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') + '/deleteWebhook',
    { muteHttpExceptions: true });
  return 'Опрос включён, вебхук снят';
}

function addAiSettings() {
  var sh = sheet_('Настройки');
  var have = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; });
  if (have.indexOf('Ключ OpenRouter') === -1) {
    sh.appendRow(['Ключ OpenRouter', 'ВСТАВЬТЕ_КЛЮЧ_OPENROUTER', 'openrouter.ai → Keys']);
  }
  if (have.indexOf('Модель') === -1) {
    sh.appendRow(['Модель', 'deepseek/deepseek-v4-flash-0731', 'Менять здесь, код трогать не нужно']);
  }
  return 'Настройки ИИ добавлены';
}


/* ================== РАЗБОР СВОБОДНОГО ТЕКСТА ================== */
/* Ниже handle_ определён заново и заменяет вариант выше: в конце файла
   лежит актуальная версия, старая осталась как история и не вызывается. */

function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var pending = props.getProperty('pending');
  var t = text.trim();

  if (t === '/cancel') { props.deleteProperty('pending'); send_('Отменил.'); return; }

  // Пока висит предложение модели, принимаем только «да» или «нет»:
  // иначе случайная фраза молча превратится в запись в таблице.
  if (pending) {
    if (/^(да|ага|ок|окей|верно|записывай)$/i.test(t)) {
      props.deleteProperty('pending');
      aiApply_(JSON.parse(pending));
      return;
    }
    if (/^(нет|не надо|отмена)$/i.test(t)) {
      props.deleteProperty('pending');
      send_('Не записал.');
      return;
    }
    send_('Жду «да» или «нет». Или /cancel.');
    return;
  }

  if (t.charAt(0) === '/') { command_(t); return; }
  aiRoute_(t, props);
}

// Модель не имеет доступа к таблице: она только переводит фразу
// в понятную команду, пишет всё равно скрипт и только после «да».
function aiRoute_(text, props) {
  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    list.push('№' + r[0] + ': ' + r[2] + (r[3] ? ' (теги: ' + r[3] + ')' : ''));
  }

  var sys = 'Ты разбираешь сообщения владельца списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без пояснений и без markdown, поля: ' +
    '{"action":"new|note|status|close|unclear","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто"}. ' +
    'new — заводится новый вопрос, text это формулировка. ' +
    'note — заметка к существующему вопросу, num обязателен. ' +
    'status — смена статуса. close — закрытие, text это итог. ' +
    'unclear — если непонятно, к чему относится.';

  var res = ask_(sys, text);
  if (!res || !res.action) return send_('Модель не ответила. Попробуйте ещё раз или командой, /help.');
  if (res.action === 'unclear') return send_('Не понял, к чему это. Уточните или заведите командой, /help.');

  props.setProperty('pending', JSON.stringify(res));
  send_(describe_(res) + '\n\nЗаписать? да / нет');
}

function describe_(r) {
  if (r.action === 'new') return 'Новый вопрос: ' + r.text +
    (r.tags ? '\nТеги: ' + r.tags : '') + (r.due ? '\nСрок: ' + r.due : '');
  if (r.action === 'note') return 'Заметка к №' + r.num + ': ' + r.text;
  if (r.action === 'status') return 'Вопрос №' + r.num + ' → статус «' + r.status + '»';
  if (r.action === 'close') return 'Закрыть №' + r.num + '. Итог: ' + r.text;
  return 'Непонятно';
}

function aiApply_(r) {
  if (r.action === 'new') return addQuestion_(r.text, r.tags, r.due);
  if (r.action === 'note') return addNote_(Number(r.num), r.text);
  if (r.action === 'status') return setStatus_(Number(r.num), r.status);
  if (r.action === 'close') return closeQ_(Number(r.num), r.text);
  send_('Нечего применять.');
}

function ask_(sys, user) {
  var payload = {
    model: cfg_('Модель'),
    temperature: 0,
    messages: [{ role: 'system', content: sys }, { role: 'user', content: user }]
  };
  var r = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + cfg_('Ключ OpenRouter') },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  try {
    var out = JSON.parse(r.getContentText()).choices[0].message.content;
    // Модель иногда оборачивает ответ в markdown, несмотря на запрет —
    // отрезаем всё до первой фигурной скобки и после последней.
    out = out.replace(/^[^{]*/, '').replace(/[^}]*$/, '');
    return JSON.parse(out);
  } catch (e) {
    return null;
  }
}

/* Записывающие функции для разбора: команды выше делают то же самое,
   но принимают строку вида «7 текст», а сюда приходят готовые поля. */

function addQuestion_(text, tags, due) {
  var sh = sheet_('Вопросы');
  var last = sh.getLastRow();
  var num = last < 2 ? 1 : Number(sh.getRange(last, 1).getValue()) + 1;
  var now = new Date();
  sh.getRange(last + 1, 1, 1, 7).setValues([[num, now, text, tags || '', 'Новый', parseDue_(due) || '', now]]);
  send_('Вопрос №' + num + ' записан.');
}

function addNote_(num, text) {
  var row = findRow_(num);
  if (!row) return send_('Вопрос №' + num + ' не найден.');
  sheet_('Журнал').appendRow([num, new Date(), text]);
  touch_(row);
  send_('Записал в журнал вопроса №' + num + '.');
}

function setStatus_(num, raw) {
  var row = findRow_(num);
  if (!row) return send_('Вопрос №' + num + ' не найден.');
  var map = { 'новый': 'Новый', 'в работе': 'В работе', 'ждёт ответа': 'Ждёт ответа',
    'ждет ответа': 'Ждёт ответа', 'закрыт': 'Закрыт' };
  var st = map[String(raw).toLowerCase()];
  if (!st) return send_('Статусы: новый / в работе / ждёт ответа / закрыт');
  sheet_('Вопросы').getRange(row, 5).setValue(st);
  touch_(row);
  send_('Вопрос №' + num + ': ' + st);
}

function closeQ_(num, result) {
  var row = findRow_(num);
  if (!row) return send_('Вопрос №' + num + ' не найден.');
  var sh = sheet_('Вопросы');
  sh.getRange(row, 5).setValue('Закрыт');
  sh.getRange(row, 8).setValue(result);
  touch_(row);
  send_('Вопрос №' + num + ' закрыт.');
}


/* ================== ГОЛОСОВЫЕ ================== */
/* pollUpdates определён заново и заменяет вариант выше: добавлена
   ветка для голосовых, всё остальное работает как раньше. */

function pollUpdates() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return;

  for (var i = 0; i < data.result.length; i++) {
    var u = data.result[i];
    props.setProperty('offset', String(u.update_id + 1));
    var msg = u.message;
    if (!msg || String(msg.chat.id) !== String(cfg_('Мой Telegram ID'))) continue;
    if (msg.text) { handle_(msg.text.trim()); continue; }
    if (msg.voice) { handleVoice_(msg.voice.file_id, props); continue; }
    send_('Понимаю только текст и голосовые.');
  }
}

// Голосовое уходит в модель целиком, без отдельного распознавания:
// одна модель и слышит, и сразу разбирает — меньше сервисов и ключей.
function handleVoice_(fileId, props) {
  var token = cfg_('Токен бота');
  var info = JSON.parse(UrlFetchApp.fetch(
    'https://api.telegram.org/bot' + token + '/getFile?file_id=' + fileId,
    { muteHttpExceptions: true }).getContentText());
  if (!info.ok) return send_('Не смог забрать голосовое из Telegram.');

  var blob = UrlFetchApp.fetch(
    'https://api.telegram.org/file/bot' + token + '/' + info.result.file_path,
    { muteHttpExceptions: true }).getBlob();
  var b64 = Utilities.base64Encode(blob.getBytes());

  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var q = all[i];
    if (!q[0] || q[4] === 'Закрыт') continue;
    list.push('№' + q[0] + ': ' + q[2] + (q[3] ? ' (теги: ' + q[3] + ')' : ''));
  }

  var sys = 'Прослушай запись на русском языке. Говорит владелец списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без пояснений и без markdown, поля: ' +
    '{"action":"new|note|status|close|unclear","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто","heard":"что услышал дословно"}. ' +
    'new — новый вопрос. note — заметка к существующему, num обязателен. ' +
    'status — смена статуса. close — закрытие, text это итог. unclear — если непонятно.';

  var res = askAudio_(sys, b64);
  if (!res || !res.action) return send_('Модель не разобрала запись. Попробуйте текстом.');
  if (res.action === 'unclear') {
    return send_('Услышал: ' + (res.heard || '—') + '\n\nНо не понял, к чему это отнести.');
  }

  props.setProperty('pending', JSON.stringify(res));
  send_('Услышал: ' + (res.heard || '—') + '\n\n' + describe_(res) + '\n\nЗаписать? да / нет');
}

function askAudio_(sys, b64) {
  var model = cfg_('Модель для голоса') || 'google/gemini-3.8-flash';
  var payload = {
    model: model,
    temperature: 0,
    messages: [
      { role: 'system', content: sys },
      { role: 'user', content: [
        { type: 'text', text: 'Разбери эту запись.' },
        { type: 'input_audio', input_audio: { data: b64, format: 'ogg' } }
      ] }
    ]
  };
  var r = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + cfg_('Ключ OpenRouter') },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var raw = r.getContentText();
  try {
    var out = JSON.parse(raw).choices[0].message.content;
    out = out.replace(/^[^{]*/, '').replace(/[^}]*$/, '');
    return JSON.parse(out);
  } catch (e) {
    // Текст ошибки кладём в журнал скрипта: чаще всего это отказ
    // модели принять формат ogg, и это видно только здесь.
    console.log('askAudio_ ошибка: ' + raw.slice(0, 400));
    return null;
  }
}


/* ================== ПОИСК ПО ВОПРОСАМ ================== */
/* handle_ и aiRoute_ определены здесь заново и заменяют варианты выше:
   добавлено действие «найти» и диалог с уточняющим вопросом. */

function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var t = text.trim();

  if (t === '/cancel') {
    props.deleteProperty('pending');
    props.deleteProperty('search');
    send_('Отменил.');
    return;
  }

  var pending = props.getProperty('pending');
  if (pending) {
    if (/^(да|ага|ок|окей|верно|записывай)$/i.test(t)) {
      props.deleteProperty('pending');
      aiApply_(JSON.parse(pending));
      return;
    }
    if (/^(нет|не надо|отмена)$/i.test(t)) {
      props.deleteProperty('pending');
      send_('Не записал.');
      return;
    }
    send_('Жду «да» или «нет». Или /cancel.');
    return;
  }

  // Незакрытый поиск важнее нового разбора: ответ на уточняющий вопрос
  // сам по себе бессмысленен и должен вернуться в тот же поиск.
  var search = props.getProperty('search');
  if (search && t.charAt(0) !== '/') {
    searchStep_(JSON.parse(search), t, props);
    return;
  }

  if (t.charAt(0) === '/') { command_(t); return; }
  aiRoute_(t, props);
}

function aiRoute_(text, props) {
  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    list.push('№' + r[0] + ': ' + r[2] + (r[3] ? ' (теги: ' + r[3] + ')' : ''));
  }

  var sys = 'Ты разбираешь сообщения владельца списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без пояснений и без markdown, поля: ' +
    '{"action":"new|note|status|close|find|unclear","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто","words":["слово"]}. ' +
    'new — новый вопрос. note — заметка к существующему, num обязателен. ' +
    'status — смена статуса. close — закрытие, text это итог. ' +
    'find — человек СПРАШИВАЕТ о прошлом: чем закончилось, что решили, что было. ' +
    'Для find заполни words: корни слов для поиска по таблице, включая синонимы ' +
    'и без окончаний (гели → «гел», «смазк», «лубрикант»). Остальные поля пустые. ' +
    'unclear — если непонятно.';

  var res = ask_(sys, text);
  if (!res || !res.action) return send_('Модель не ответила. Попробуйте ещё раз или командой, /help.');
  if (res.action === 'unclear') return send_('Не понял, к чему это. Уточните или заведите командой, /help.');

  if (res.action === 'find') {
    searchStep_({ q: text, words: res.words || [] }, '', props);
    return;
  }

  props.setProperty('pending', JSON.stringify(res));
  send_(describe_(res) + '\n\nЗаписать? да / нет');
}

// Отсев делаем в таблице по корням слов, а не отдаём модели весь список:
// так поиск не сломается, когда вопросов станет несколько сотен.
function pickRows_(words) {
  var all = rows_(), out = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0]) continue;
    var hay = (r[2] + ' ' + r[3] + ' ' + r[7]).toLowerCase();
    for (var w = 0; w < words.length; w++) {
      if (words[w] && hay.indexOf(String(words[w]).toLowerCase()) !== -1) { out.push(r); break; }
    }
  }
  // Ничего не нашлось по словам — отдаём последние вопросы целиком,
  // иначе человек получит «не найдено» там, где просто слова другие.
  if (!out.length) out = all.slice(-40);
  return out.slice(-40);
}

function notesFor_(nums) {
  var sh = sheet_('Журнал');
  if (sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues(), out = [];
  for (var i = 0; i < v.length; i++) {
    if (nums.indexOf(Number(v[i][0])) !== -1) {
      out.push('№' + v[i][0] + ' ' + fmt_(v[i][1]) + ': ' + v[i][2]);
    }
  }
  return out.slice(-40);
}

// Один шаг поиска: и первый заход, и ответ на уточняющий вопрос.
// История диалога копится в reply, чтобы модель видела весь разговор.
function searchStep_(state, answer, props) {
  if (answer) state.q = state.q + '\nУточнение от человека: ' + answer;

  var picked = pickRows_(state.words || []);
  var nums = [], lines = [];
  for (var i = 0; i < picked.length; i++) {
    var r = picked[i];
    nums.push(Number(r[0]));
    lines.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] +
      (r[3] ? ' | теги: ' + r[3] : '') +
      ' | заведён ' + fmt_(r[1]) +
      (r[7] ? ' | итог: ' + r[7] : ' | итога нет'));
  }
  var notes = notesFor_(nums);

  var sys = 'Ты отвечаешь владельцу списка рабочих вопросов на вопрос о прошлом. ' +
    'Сегодня ' + fmt_(new Date()) + '.\n\nВОПРОСЫ:\n' + (lines.join('\n') || 'нет') +
    '\n\nЗАМЕТКИ ИЗ ЖУРНАЛА:\n' + (notes.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON: {"reply":"ответ человеку"} либо {"ask":"один уточняющий вопрос"}. ' +
    'ask используй, только если подходящих вопросов несколько и они правда различаются — ' +
    'спрашивай ровно про то, чем они отличаются (товар, срок, участник). ' +
    'В reply указывай номер вопроса, статус и чем закончилось. Пиши коротко, по-русски. ' +
    'Если ничего подходящего нет — так и скажи в reply.';

  var res = ask_(sys, state.q);
  if (!res) { props.deleteProperty('search'); return send_('Модель не ответила. Попробуйте /find слово.'); }

  if (res.ask) {
    props.setProperty('search', JSON.stringify(state));
    send_(res.ask);
    return;
  }

  props.deleteProperty('search');
  send_(res.reply || 'Ничего не нашёл.');
}


/* ============ ОФОРМЛЕНИЕ ОТВЕТОВ И БЫСТРЫЙ РЕЖИМ ============ */
/* send_, searchStep_ и pollUpdates определены здесь заново и заменяют
   варианты выше. Старые остались как история и не вызываются. */

// Telegram понимает простую HTML-разметку, но при битом теге отклоняет
// всё сообщение — поэтому на отказ повторяем отправку без тегов.
function send_(text) {
  var url = 'https://api.telegram.org/bot' + cfg_('Токен бота') + '/sendMessage';
  var chat = String(cfg_('Мой Telegram ID'));
  var r = UrlFetchApp.fetch(url, {
    method: 'post',
    payload: { chat_id: chat, text: text, parse_mode: 'HTML' },
    muteHttpExceptions: true
  });
  if (r.getResponseCode() === 200) return;
  UrlFetchApp.fetch(url, {
    method: 'post',
    payload: { chat_id: chat, text: String(text).replace(/<[^>]+>/g, '') },
    muteHttpExceptions: true
  });
}

function daysQuiet_(row) {
  var moved = row[6] ? new Date(row[6]) : new Date(row[1]);
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  return Math.max(0, Math.floor((today - moved) / 86400000));
}

function searchStep_(state, answer, props) {
  if (answer) state.q = state.q + '\nУточнение от человека: ' + answer;

  var picked = pickRows_(state.words || []);
  var nums = [], lines = [];
  for (var i = 0; i < picked.length; i++) {
    var r = picked[i];
    nums.push(Number(r[0]));
    lines.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] +
      (r[3] ? ' | теги: ' + r[3] : '') +
      ' | заведён ' + fmt_(r[1]) +
      ' | срок ' + (r[5] ? fmt_(r[5]) : 'нет') +
      ' | без движения ' + daysQuiet_(r) + ' дн.' +
      (r[7] ? ' | итог: ' + r[7] : ' | итога нет'));
  }
  var notes = notesFor_(nums);

  var sys = 'Ты отвечаешь владельцу списка рабочих вопросов на вопрос о прошлом. ' +
    'Сегодня ' + fmt_(new Date()) + '.\n\nВОПРОСЫ:\n' + (lines.join('\n') || 'нет') +
    '\n\nЗАМЕТКИ ИЗ ЖУРНАЛА:\n' + (notes.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON: {"reply":"ответ"} либо {"ask":"один уточняющий вопрос"}. ' +
    'ask — только если подходящих вопросов несколько и они правда различаются; ' +
    'спрашивай ровно про то, чем они отличаются: товар, срок, участник.\n\n' +
    'reply оформляй строго по образцу, это разметка Telegram HTML, ' +
    'переносы строк ставь символами backslash-n:\n' +
    '<b>Вопрос №1</b> — Новый\n' +
    'Срок 21.09.2026, без движения 3 дн.\n\n' +
    '<b>Итог:</b> текст итога. Если итога нет, поставь строку <b>Итога нет.</b>\n\n' +
    '<b>Из журнала:</b>\n08.09 — заметка\n10.09 — заметка\n\n' +
    'Блок журнала опускай, если заметок нет. Разрешены только теги b и i. ' +
    'Пиши коротко, по-русски, без вводных фраз.';

  var res = ask_(sys, state.q);
  if (!res) { props.deleteProperty('search'); return send_('Модель не ответила. Попробуйте /find слово.'); }

  if (res.ask) {
    props.setProperty('search', JSON.stringify(state));
    send_(res.ask);
    return;
  }

  props.deleteProperty('search');
  send_(res.reply || 'Ничего не нашёл.');
}

// Пока идёт диалог, минутного расписания мало. Поймав сообщение, скрипт
// остаётся слушать и проверяет каждые 10 секунд, пока вы пишете.
// Дольше держать нельзя: у Google свой суточный лимит на работу скриптов.
function pollUpdates() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(500)) return; // предыдущий запуск ещё слушает
  try {
    if (!pollOnce_()) return;
    var until = Date.now() + 180000;
    while (Date.now() < until) {
      Utilities.sleep(10000);
      // Каждое новое сообщение продлевает окно: диалог не обрывается,
      // пока человек думает над ответом.
      if (pollOnce_()) until = Date.now() + 180000;
    }
  } finally {
    lock.releaseLock();
  }
}

// Возвращает true, если что-то обработали — по этому признаку
// pollUpdates решает, оставаться ли в быстром режиме.
function pollOnce_() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return false;

  var handled = false;
  for (var i = 0; i < data.result.length; i++) {
    var u = data.result[i];
    props.setProperty('offset', String(u.update_id + 1));
    var msg = u.message;
    if (!msg || String(msg.chat.id) !== String(cfg_('Мой Telegram ID'))) continue;
    handled = true;
    if (msg.text) { handle_(msg.text.trim()); continue; }
    if (msg.voice) { handleVoice_(msg.voice.file_id, props); continue; }
    send_('Понимаю только текст и голосовые.');
  }
  return handled;
}


/* ============ СКЛЕЙКА СООБЩЕНИЙ И ОЧЕРЕДЬ ============ */
/* handle_ и pollOnce_ определены здесь заново и заменяют варианты выше. */

// Telegram шлёт комментарий и пересылку двумя отдельными сообщениями,
// даже если человек писал их как одно целое. Поэтому всё, что пришло
// подряд в пределах 30 секунд, разбираем как один текст.
function pollOnce_() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return false;

  var handled = false, chunk = [], lastDate = 0;

  for (var i = 0; i < data.result.length; i++) {
    var u = data.result[i];
    props.setProperty('offset', String(u.update_id + 1));
    var msg = u.message;
    if (!msg || String(msg.chat.id) !== String(cfg_('Мой Telegram ID'))) continue;
    handled = true;

    if (msg.voice) {
      if (chunk.length) { handle_(chunk.join('\n\n')); chunk = []; }
      handleVoice_(msg.voice.file_id, props);
      continue;
    }
    if (!msg.text) { send_('Понимаю только текст и голосовые.'); continue; }

    if (chunk.length && msg.date - lastDate > 30) {
      handle_(chunk.join('\n\n'));
      chunk = [];
    }
    chunk.push(withAuthor_(msg));
    lastDate = msg.date;
  }

  if (chunk.length) handle_(chunk.join('\n\n'));
  return handled;
}

// Автора пересылки сохраняем прямо в тексте: иначе в журнале
// останется поручение без следа, от кого оно пришло.
function withAuthor_(msg) {
  var t = msg.text.trim();
  var from = null;
  if (msg.forward_from) {
    from = [msg.forward_from.first_name, msg.forward_from.last_name].join(' ').trim();
  } else if (msg.forward_origin && msg.forward_origin.sender_user) {
    from = [msg.forward_origin.sender_user.first_name, msg.forward_origin.sender_user.last_name].join(' ').trim();
  } else if (msg.forward_sender_name) {
    from = msg.forward_sender_name;
  } else if (msg.forward_from_chat && msg.forward_from_chat.title) {
    from = msg.forward_from_chat.title;
  }
  return from ? ('Переслано от ' + from + ': ' + t) : t;
}

function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var t = text.trim();

  if (t === '/cancel') {
    props.deleteProperty('pending');
    props.deleteProperty('search');
    props.deleteProperty('queue');
    send_('Отменил.');
    return;
  }

  var pending = props.getProperty('pending');
  if (pending) {
    if (/^(да|ага|ок|окей|верно|записывай)$/i.test(t)) {
      props.deleteProperty('pending');
      aiApply_(JSON.parse(pending));
      queueNext_(props);
      return;
    }
    if (/^(нет|не надо|отмена)$/i.test(t)) {
      props.deleteProperty('pending');
      send_('Не записал.');
      queueNext_(props);
      return;
    }
    // Сообщение, пришедшее во время ожидания, раньше просто пропадало.
    // Теперь оно ждёт своей очереди и разберётся сразу после ответа.
    queuePush_(props, t);
    send_('Принял, разберу следующим. Сначала: да или нет?');
    return;
  }

  var search = props.getProperty('search');
  if (search && t.charAt(0) !== '/') {
    searchStep_(JSON.parse(search), t, props);
    return;
  }

  if (t.charAt(0) === '/') { command_(t); return; }
  aiRoute_(t, props);
}

function queuePush_(props, t) {
  var q = JSON.parse(props.getProperty('queue') || '[]');
  q.push(t);
  props.setProperty('queue', JSON.stringify(q));
}

function queueNext_(props) {
  var q = JSON.parse(props.getProperty('queue') || '[]');
  if (!q.length) return;
  var next = q.shift();
  props.setProperty('queue', JSON.stringify(q));
  handle_(next);
}


/* ============ НЕСКОЛЬКО ДЕЛ В ОДНОМ СООБЩЕНИИ ============ */
/* handle_, aiRoute_ и addQuestion_ определены здесь заново и заменяют
   варианты выше. Старые остались как история и не вызываются. */

// В одном сообщении часто лежит несколько дел: своя заметка плюс
// пересланное поручение. Поэтому модель возвращает список действий —
// иначе всё схлопывается в одну запись.
function aiRoute_(text, props) {
  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    list.push('№' + r[0] + ': ' + r[2] + (r[3] ? ' (теги: ' + r[3] + ')' : ''));
  }

  var sys = 'Ты разбираешь сообщения владельца списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без markdown: {"actions":[ ... ]} либо {"ask":"один короткий вопрос"}.\n' +
    'Каждый элемент actions: {"action":"new|note|status|close|find","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто","words":["корень"]}.\n\n' +
    'ВАЖНО: в одном сообщении может быть несколько разных дел — верни несколько элементов. ' +
    'Пересланное чужое поручение почти всегда отдельная новая задача, а не заметка: ' +
    'у него свой результат. В text для new перенеси суть поручения и укажи, от кого оно.\n' +
    'note — только когда текст явно продолжает конкретный существующий вопрос.\n' +
    'find — человек спрашивает о прошлом; заполни words корнями слов с синонимами.\n' +
    'ask — если не уверен, новая это задача или заметка, или непонятно, ' +
    'к какому вопросу относится. Спроси коротко и по делу.';

  var res = ask_(sys, text);
  if (!res) return send_('Модель не ответила. Попробуйте ещё раз или командой, /help.');

  if (res.ask) {
    props.setProperty('route', JSON.stringify({ q: text }));
    send_(res.ask);
    return;
  }

  var acts = res.actions || [];
  if (!acts.length) return send_('Не понял, к чему это. Уточните или заведите командой, /help.');

  if (acts.length === 1 && acts[0].action === 'find') {
    searchStep_({ q: text, words: acts[0].words || [] }, '', props);
    return;
  }

  props.setProperty('pending', JSON.stringify(acts));
  send_(describeAll_(acts) + '\n\nЗаписать? да / нет');
}

function describeAll_(acts) {
  if (acts.length === 1) return describe_(acts[0]);
  var out = [];
  for (var i = 0; i < acts.length; i++) out.push((i + 1) + '. ' + describe_(acts[i]));
  return 'Понял так, записей: ' + acts.length + '\n\n' + out.join('\n\n');
}

// Заметку без номера цепляем к вопросу, созданному в этой же пачке:
// человек одним сообщением и заводит задачу, и что-то по ней отмечает.
function aiApplyAll_(acts) {
  var lastNum = 0;
  for (var i = 0; i < acts.length; i++) {
    var a = acts[i];
    if (a.action === 'new') { lastNum = addQuestion_(a.text, a.tags, a.due); continue; }
    if (a.action === 'note') { addNote_(Number(a.num) || lastNum, a.text); continue; }
    if (a.action === 'status') { setStatus_(Number(a.num) || lastNum, a.status); continue; }
    if (a.action === 'close') { closeQ_(Number(a.num) || lastNum, a.text); continue; }
  }
}

function addQuestion_(text, tags, due) {
  var sh = sheet_('Вопросы');
  var last = sh.getLastRow();
  var num = last < 2 ? 1 : Number(sh.getRange(last, 1).getValue()) + 1;
  var now = new Date();
  sh.getRange(last + 1, 1, 1, 7).setValues([[num, now, text, tags || '', 'Новый', parseDue_(due) || '', now]]);
  send_('Вопрос №' + num + ' записан.');
  return num;
}

function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var t = text.trim();

  if (t === '/cancel') {
    props.deleteProperty('pending');
    props.deleteProperty('search');
    props.deleteProperty('route');
    props.deleteProperty('queue');
    send_('Отменил.');
    return;
  }

  var pending = props.getProperty('pending');
  if (pending) {
    if (/^(да|ага|ок|окей|верно|записывай)$/i.test(t)) {
      props.deleteProperty('pending');
      aiApplyAll_(JSON.parse(pending));
      queueNext_(props);
      return;
    }
    if (/^(нет|не надо|отмена)$/i.test(t)) {
      props.deleteProperty('pending');
      send_('Не записал.');
      queueNext_(props);
      return;
    }
    queuePush_(props, t);
    send_('Принял, разберу следующим. Сначала: да или нет?');
    return;
  }

  // Ответ на уточняющий вопрос при заведении: возвращаем исходный текст
  // модели вместе с пояснением, чтобы она решила уже уверенно.
  var route = props.getProperty('route');
  if (route && t.charAt(0) !== '/') {
    props.deleteProperty('route');
    var r0 = JSON.parse(route);
    aiRoute_(r0.q + '\nПояснение от человека: ' + t, props);
    return;
  }

  var search = props.getProperty('search');
  if (search && t.charAt(0) !== '/') {
    searchStep_(JSON.parse(search), t, props);
    return;
  }

  if (t.charAt(0) === '/') { command_(t); return; }
  aiRoute_(t, props);
}


/* aiRoute_ определён здесь заново: уточнено правило про пересылку
   с комментарием. Предыдущая версия выше не вызывается. */

function aiRoute_(text, props) {
  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    list.push('№' + r[0] + ': ' + r[2] + (r[3] ? ' (теги: ' + r[3] + ')' : ''));
  }

  // Правило про пересылку с комментарием вынесено отдельно и жёстко:
  // Telegram делит одну мысль на два сообщения, и без этого модель
  // превращает пояснение человека в самостоятельную задачу.
  var sys = 'Ты разбираешь сообщения владельца списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без markdown: {"actions":[ ... ]} либо {"ask":"один короткий вопрос"}.\n' +
    'Каждый элемент actions: {"action":"new|note|status|close|find","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто","words":["корень"]}.\n\n' +
    'ПЕРЕСЫЛКА С КОММЕНТАРИЕМ: если есть строка «Переслано от ...» и рядом текст человека — ' +
    'это ОДНА задача. Суть берётся из пересланного, а текст человека — пояснение к ней: ' +
    'срок, что сделать по итогам, уточнение. Не делай из комментария отдельную задачу. ' +
    'В text укажи, от кого поручение, и включи пояснение человека.\n' +
    'Пересланное поручение — новая задача, а не заметка к существующей.\n' +
    'Несколько элементов в actions — только если в сообщении явно разные, не связанные дела.\n' +
    'note — только когда текст явно продолжает конкретный существующий вопрос.\n' +
    'find — человек спрашивает о прошлом; заполни words корнями слов с синонимами.\n' +
    'ask — если не уверен, новая это задача или заметка, или к какому вопросу относится.';

  var res = ask_(sys, text);
  if (!res) return send_('Модель не ответила. Попробуйте ещё раз или командой, /help.');

  if (res.ask) {
    props.setProperty('route', JSON.stringify({ q: text }));
    send_(res.ask);
    return;
  }

  var acts = res.actions || [];
  if (!acts.length) return send_('Не понял, к чему это. Уточните или заведите командой, /help.');

  if (acts.length === 1 && acts[0].action === 'find') {
    searchStep_({ q: text, words: acts[0].words || [] }, '', props);
    return;
  }

  props.setProperty('pending', JSON.stringify(acts));
  send_(describeAll_(acts) + '\n\nЗаписать? да / нет');
}


/* ============ СКРИНШОТЫ И ФОТО ============ */
/* pollOnce_ и withAuthor_ определены здесь заново и заменяют варианты выше. */

// Картинка приходит с подписью или рядом с текстовым комментарием —
// поэтому собираем пачку целиком (тексты + картинки) и разбираем вместе.
function pollOnce_() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return false;

  var handled = false, g = { texts: [], photos: [] }, lastDate = 0;

  for (var i = 0; i < data.result.length; i++) {
    var u = data.result[i];
    props.setProperty('offset', String(u.update_id + 1));
    var msg = u.message;
    if (!msg || String(msg.chat.id) !== String(cfg_('Мой Telegram ID'))) continue;
    handled = true;

    if (msg.voice) {
      flushGroup_(g, props); g = { texts: [], photos: [] };
      handleVoice_(msg.voice.file_id, props);
      continue;
    }

    if ((g.texts.length || g.photos.length) && msg.date - lastDate > 30) {
      flushGroup_(g, props); g = { texts: [], photos: [] };
    }
    lastDate = msg.date;

    if (msg.photo && msg.photo.length) {
      // Telegram даёт несколько размеров одной картинки — берём самый крупный,
      // иначе мелкий текст на скриншоте модель не прочитает.
      g.photos.push(msg.photo[msg.photo.length - 1].file_id);
    } else if (msg.document && /^image\//.test(msg.document.mime_type || '')) {
      g.photos.push(msg.document.file_id);
    }

    var t = withAuthor_(msg);
    if (t) g.texts.push(t);

    if (!t && !(msg.photo || msg.document)) send_('Понимаю текст, голосовые и картинки.');
  }

  flushGroup_(g, props);
  return handled;
}

function flushGroup_(g, props) {
  if (!g.texts.length && !g.photos.length) return;
  if (g.photos.length) handleImages_(g.photos, g.texts.join('\n\n'), props);
  else handle_(g.texts.join('\n\n'));
}

// Подпись к картинке лежит не в text, а в caption — учитываем оба.
function withAuthor_(msg) {
  var t = String(msg.text || msg.caption || '').trim();
  if (!t) return '';
  var from = null;
  if (msg.forward_from) {
    from = [msg.forward_from.first_name, msg.forward_from.last_name].join(' ').trim();
  } else if (msg.forward_origin && msg.forward_origin.sender_user) {
    from = [msg.forward_origin.sender_user.first_name, msg.forward_origin.sender_user.last_name].join(' ').trim();
  } else if (msg.forward_sender_name) {
    from = msg.forward_sender_name;
  } else if (msg.forward_from_chat && msg.forward_from_chat.title) {
    from = msg.forward_from_chat.title;
  }
  return from ? ('Переслано от ' + from + ': ' + t) : t;
}

// Правила разбора те же, что для текста: картинка — просто другой способ
// принести поручение, логика «одна задача или несколько» не меняется.
function handleImages_(fileIds, note, props) {
  if (props.getProperty('pending')) {
    return send_('Сначала ответьте «да» или «нет» на предыдущее, потом пришлите картинку ещё раз.');
  }
  var token = cfg_('Токен бота');
  var content = [{ type: 'text', text: note ? ('Комментарий человека: ' + note) : 'Комментария нет.' }];

  for (var i = 0; i < fileIds.length; i++) {
    var info = JSON.parse(UrlFetchApp.fetch(
      'https://api.telegram.org/bot' + token + '/getFile?file_id=' + fileIds[i],
      { muteHttpExceptions: true }).getContentText());
    if (!info.ok) continue;
    var blob = UrlFetchApp.fetch(
      'https://api.telegram.org/file/bot' + token + '/' + info.result.file_path,
      { muteHttpExceptions: true }).getBlob();
    var mime = blob.getContentType() || 'image/jpeg';
    if (!/^image\//.test(mime)) mime = 'image/jpeg';
    content.push({ type: 'image_url',
      image_url: { url: 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes()) } });
  }
  if (content.length === 1) return send_('Не смог забрать картинку из Telegram.');

  var all = rows_(), list = [];
  for (var k = 0; k < all.length; k++) {
    var q = all[k];
    if (!q[0] || q[4] === 'Закрыт') continue;
    list.push('№' + q[0] + ': ' + q[2] + (q[3] ? ' (теги: ' + q[3] + ')' : ''));
  }

  var sys = 'Ты разбираешь сообщения владельца списка рабочих вопросов. ' +
    'Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' + (list.join('\n') || 'нет') + '\n\n' +
    'К сообщению приложены скриншоты — обычно переписки или задания. Прочитай текст на них, ' +
    'пойми, кто что поручает, и учти комментарий человека.\n' +
    'Верни ТОЛЬКО JSON, без markdown: {"actions":[ ... ]} либо {"ask":"один короткий вопрос"}.\n' +
    'Каждый элемент actions: {"action":"new|note|status|close","num":число или null,' +
    '"text":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто"}.\n' +
    'Поручение со скриншота плюс комментарий человека — ОДНА задача: суть из скриншота, ' +
    'комментарий — срок или уточнение. В text укажи, от кого поручение, если это видно.\n' +
    'Несколько элементов — только если на скриншоте явно разные, не связанные дела.\n' +
    'note — только когда явно продолжает существующий вопрос.\n' +
    'ask — если текст на картинке не читается или непонятно, что записывать.';

  var res = askMulti_(sys, content);
  if (!res) return send_('Модель не разобрала картинку. Попробуйте переслать текстом.');

  if (res.ask) {
    props.setProperty('route', JSON.stringify({ q: (note || '') + '\n[к сообщению был приложен скриншот]' }));
    send_(res.ask);
    return;
  }

  var acts = res.actions || [];
  if (!acts.length) return send_('Не понял, что записывать с этой картинки.');
  props.setProperty('pending', JSON.stringify(acts));
  send_(describeAll_(acts) + '\n\nЗаписать? да / нет');
}

// Картинки читает та же модель, что слушает голосовые:
// текстовая модель изображения не принимает.
function askMulti_(sys, content) {
  var payload = {
    model: cfg_('Модель для голоса') || 'google/gemini-3.8-flash',
    temperature: 0,
    messages: [{ role: 'system', content: sys }, { role: 'user', content: content }]
  };
  var r = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + cfg_('Ключ OpenRouter') },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var raw = r.getContentText();
  try {
    var out = JSON.parse(raw).choices[0].message.content;
    out = out.replace(/^[^{]*/, '').replace(/[^}]*$/, '');
    return JSON.parse(out);
  } catch (e) {
    console.log('askMulti_ ошибка: ' + raw.slice(0, 400));
    return null;
  }
}


/* ================== ЛИСТ «ИНСТРУКЦИИ» ================== */

// Инструкция живёт в самой таблице, а не в отдельном документе:
// кто открыл таблицу — тот сразу видит, как ею пользоваться.
// Запуск повторно безопасен: лист очищается и заполняется заново.
function createInstructions() {
  var ss = SpreadsheetApp.openById(SS_ID);
  var sh = ss.getSheetByName('ИНСТРУКЦИИ') || ss.insertSheet('ИНСТРУКЦИИ', 0);
  sh.clear();

  var H = '#';  // метка заголовка раздела
  var rows = [
    [H, 'КОНТРОЛЬ ВОПРОСОВ — как это устроено и как работать'],
    ['', ''],

    [H, 'ЗАЧЕМ'],
    ['Назначение', 'Не упускать непроработанные вопросы, быстро находить, чем закончился любой вопрос, и получать напоминания о зависших.'],
    ['', ''],

    [H, 'ИЗ ЧЕГО СОСТОИТ'],
    ['Telegram-бот', '@sergey_question_bot. Сюда пишете, диктуете, пересылаете и присылаете скриншоты. Отвечает только владельцу.'],
    ['Лист «Вопросы»', 'Главный список: по строке на вопрос. Номер, дата, формулировка, теги, статус, срок, последнее движение, итог.'],
    ['Лист «Журнал»', 'Лента заметок по вопросам с датами. Сюда попадает ход работы, а в «Вопросы» — только итог.'],
    ['Лист «Настройки»', 'Токен бота, Telegram ID, ключ и модель ИИ, час напоминания, сколько дней тишины считать зависанием.'],
    ['Скрипт Google', 'Apps Script «Проект без названия» на Google Диске. Раз в минуту забирает сообщения из Telegram и пишет в таблицу.'],
    ['ИИ (OpenRouter)', 'Разбирает свободный текст, голос и картинки: понимает, новый это вопрос или заметка, вытаскивает срок и теги. К таблице доступа не имеет — записывает всегда скрипт и только после вашего «да».'],
    ['', ''],

    [H, 'КАК ЗАВЕСТИ ВОПРОС'],
    ['Текстом', 'Просто напишите боту обычной фразой: «надо согласовать цены на гели с Львом до четверга».'],
    ['Голосом', 'Надиктуйте голосовое. Бот покажет, что услышал, и как понял.'],
    ['Пересылкой', 'Перешлите сообщение руководителя и допишите комментарий (например, срок). Бот склеит их в одну задачу и укажет, от кого поручение.'],
    ['Скриншотом', 'Пришлите картинку переписки или задания, можно с подписью. Бот прочитает текст на ней.'],
    ['Подтверждение', 'На всё бот отвечает «Понял так… Записать? да / нет». Без вашего «да» ничего не записывается.'],
    ['Если бот спросил', 'Иногда бот уточняет: новый это вопрос или заметка к существующему. Ответьте обычными словами.'],
    ['', ''],

    [H, 'КАК ВЕСТИ ВОПРОС'],
    ['Заметка', '«по вопросу 3 созвонился с юкассой, ждут документы» — бот предложит заметку в журнал.'],
    ['Статус', '«вопрос 3 в работе» / «жду ответа по 3» — бот предложит сменить статус.'],
    ['Закрыть', '«вопрос 3 закрыт, подключили через юкассу» — бот закроет и запишет итог.'],
    ['Статусы', 'Новый → В работе → Ждёт ответа → Закрыт.'],
    ['', ''],

    [H, 'КАК НАЙТИ, ЧЕМ ЗАКОНЧИЛОСЬ'],
    ['Спросить боту', '«что там было по ценам конкурентов?» — бот найдёт вопрос, покажет статус, срок, итог и заметки из журнала. Если похожих несколько — уточнит.'],
    ['Открытые', 'Команда /open — список всех незакрытых вопросов.'],
    ['', ''],

    [H, 'НАПОМИНАНИЯ'],
    ['Когда', 'Каждый день в час из листа «Настройки» (сейчас 9:00). Если всё в порядке — бот молчит.'],
    ['Просрочено', 'Срок прошёл, а вопрос не закрыт.'],
    ['Зависло', 'Нет ни заметки, ни смены статуса столько дней, сколько указано в «Настройках».'],
    ['', ''],

    [H, 'КОМАНДЫ (если нужно точно, без ИИ)'],
    ['/open', 'Открытые вопросы.'],
    ['/find слово', 'Поиск по тексту, тегам и итогам.'],
    ['/note 7 текст', 'Заметка к вопросу №7.'],
    ['/status 7 в работе', 'Сменить статус вопроса №7.'],
    ['/close 7 итог', 'Закрыть вопрос №7 с итогом.'],
    ['/cancel', 'Сбросить ожидание «да/нет» или уточнения.'],
    ['', ''],

    [H, 'ВОЗМОЖНЫЕ ПРОБЛЕМЫ И ЧТО ДЕЛАТЬ'],
    ['Бот не ответил сразу', 'Норма: в тишине он проверяет сообщения раз в минуту. Подождите до минуты. Когда идёт диалог, отвечает за секунды.'],
    ['Бот не отвечает совсем', 'Откройте script.google.com → Мои триггеры. Должен быть триггер pollUpdates «каждую минуту». Если нет — в редакторе скрипта выберите функцию installPolling и нажмите «Выполнить».'],
    ['Бот прислал одно и то же много раз', 'Снова включился старый способ связи (вебхук). В редакторе скрипта запустите installPolling — он его отключит.'],
    ['Бот ответил, а в «Вопросах» пусто', 'Скорее всего это заметка — она в листе «Журнал». Если это должна была быть новая задача — ответьте «нет» и напишите «заведи новую задачу: …».'],
    ['«Жду да или нет»', 'Бот ждёт подтверждения по прошлому сообщению. Ответьте «да» / «нет» или отправьте /cancel.'],
    ['«Модель не ответила»', 'Сбой или закончились деньги на OpenRouter. Проверьте баланс на openrouter.ai → Credits. Пока — пользуйтесь командами.'],
    ['«Не понял, к чему это»', 'Переформулируйте конкретнее или используйте команду.'],
    ['Скриншот не прочитался', 'Пришлите крупнее или перешлите текстом.'],
    ['Неверное время в таблице', 'Часовой пояс таблицы: Файл → Настройки → Часовой пояс → Самара.'],
    ['Сменили токен бота', 'Вставьте новый токен в «Настройки», ячейка B2.'],
    ['', ''],

    [H, 'ВАЖНО ПЕРЕД ТЕМ, КАК ДАТЬ ДОСТУП ДРУГИМ'],
    ['Секреты', 'В листе «Настройки» лежат токен бота и ключ ИИ. Перед тем как давать ссылку на таблицу, скройте этот лист (правый клик по вкладке → Скрыть) и выдайте только право «Просмотр».'],
    ['', ''],

    [H, 'ОГРАНИЧЕНИЯ'],
    ['Кто пишет', 'Бот принимает сообщения только от владельца. Остальных игнорирует.'],
    ['Картинки в очереди', 'Если бот ждёт «да/нет», новую картинку он не запомнит — пришлите её после ответа.'],
    ['Лимит Google', 'У Google суточный лимит на работу скриптов. Быстрый режим включается только на время диалога, поэтому в тишине ответ — до минуты.']
  ];

  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.setColumnWidth(1, 230);
  sh.setColumnWidth(2, 760);
  sh.getRange(1, 1, rows.length, 2).setWrap(true).setVerticalAlignment('top').setFontSize(11);
  sh.getRange(1, 1, rows.length, 1).setFontWeight('bold');

  // Заголовки разделов выделяем цветной полосой на всю ширину,
  // чтобы глаз цеплялся за структуру, а не читал сплошной текст.
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] !== H) continue;
    var rg = sh.getRange(i + 1, 1, 1, 2);
    rg.merge().setValue(rows[i][1]).setFontWeight('bold')
      .setBackground(i === 0 ? '#3c4043' : '#e8eaed')
      .setFontColor(i === 0 ? '#ffffff' : '#202124')
      .setFontSize(i === 0 ? 14 : 12);
  }
  sh.setHiddenGridlines(true);
  return 'Лист ИНСТРУКЦИИ создан';
}


// setup определён заново: теперь подготовка таблицы включает и лист
// с инструкцией. Повторный запуск безопасен — существующие листы
// не пересоздаются, а инструкция просто обновляется.
function setup() {
  var ss = SpreadsheetApp.openById(SS_ID);
  createQuestions_(ss);
  createLog_(ss);
  createSettings_(ss);
  createInstructions();
  return 'Таблица готова, инструкция обновлена';
}


/* aiApplyAll_ определён заново и заменяет вариант выше. */

// Голосовая ветка кладёт в ожидание одно действие, а текстовая — список.
// Раньше «да» на голосовое проходило по пустому циклу и молча ничего
// не записывало. Теперь одно действие оборачиваем в список, а если
// в итоге ничего не записалось — говорим об этом, а не молчим.
function aiApplyAll_(acts) {
  if (!Array.isArray(acts)) acts = acts ? [acts] : [];
  var lastNum = 0, done = 0;
  for (var i = 0; i < acts.length; i++) {
    var a = acts[i] || {};
    if (a.action === 'new') { lastNum = addQuestion_(a.text, a.tags, a.due); done++; continue; }
    if (a.action === 'note') { addNote_(Number(a.num) || lastNum, a.text); done++; continue; }
    if (a.action === 'status') { setStatus_(Number(a.num) || lastNum, a.status); done++; continue; }
    if (a.action === 'close') { closeQ_(Number(a.num) || lastNum, a.text); done++; continue; }
  }
  if (!done) send_('Ничего не записал: не распознал, что именно сохранять. Пришлите ещё раз.');
}
