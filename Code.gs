/**
 * «Контроль вопросов» — Google Таблица + Telegram-бот + разбор через ИИ.
 * Скрипт лежит отдельно от книги и обращается к ней по ID.
 */

var SS_ID = 'ВСТАВЬТЕ_ID_ТАБЛИЦЫ';

/* ================== УСТАНОВКА ================== */

function setup() {
  var ss = SpreadsheetApp.openById(SS_ID);
  createQuestions_(ss);
  createLog_(ss);
  createSettings_(ss);
  createPromptSheet_(ss);
  ss.setSpreadsheetTimeZone('Europe/Samara');
  createInstructions();
  return 'Таблица готова';
}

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
  // должна сама показывать, куда смотреть.
  var rules = [];
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$E2="Закрыт"').setFontColor('#9e9e9e')
    .setRanges([sheet.getRange('A2:H500')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($F2<>"";$F2<TODAY();$E2<>"Закрыт")').setBackground('#fce8e6')
    .setRanges([sheet.getRange('A2:H500')]).build());
  sheet.setConditionalFormatRules(rules);
}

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

function createSettings_(ss) {
  if (ss.getSheetByName('Настройки')) return;
  var sheet = ss.insertSheet('Настройки');
  sheet.getRange(2, 2).setNumberFormat('@'); // токен текстом, иначе Google его испортит
  sheet.getRange(1, 1, 8, 3).setValues([
    ['Параметр', 'Значение', 'Пояснение'],
    ['Токен бота', 'ВСТАВЬТЕ_ТОКЕН_БОТА', 'Выдаёт @BotFather'],
    ['Мой Telegram ID', 'ВАШ_TELEGRAM_ID', 'Бот отвечает только на этот ID'],
    ['Дней без движения', 5, 'Через столько дней тишины вопрос считается зависшим'],
    ['Час напоминания', 9, 'Во сколько бот проверяет таблицу (0-23)'],
    ['Ключ OpenRouter', 'ВСТАВЬТЕ_КЛЮЧ_OPENROUTER', 'openrouter.ai, раздел Keys'],
    ['Модель', 'deepseek/deepseek-v4-flash-0731', 'Разбор текста'],
    ['Часов до вопроса об итоге', 2, 'Через сколько часов после «Закрыт» бот спросит про итог']
  ]);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e8eaed');
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 340);
  sheet.setColumnWidth(3, 420);
}

// Строку про задержку дописываем отдельно: у таблиц, созданных раньше,
// её ещё нет, а пересоздавать лист «Настройки» нельзя — там токены.
function ensureSettings_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('settings_delay_added')) return;
  var ss = SpreadsheetApp.openById(SS_ID);
  createPromptSheet_(ss);
  var sh = sheet_('Настройки');
  var have = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; });
  if (have.indexOf('Часов до вопроса об итоге') === -1) {
    sh.appendRow(['Часов до вопроса об итоге', 2,
      'Через сколько часов после статуса «Закрыт» бот спросит про итог']);
  }
  props.setProperty('settings_delay_added', '1');
}

/* ================== ОБЩЕЕ ================== */

// Настройки читаем из таблицы, а не держим в коде: поменяли модель
// или час напоминания в листе — подхватилось сразу.
function cfg_(key) {
  var sh = sheet_('Настройки');
  var v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === key) return v[i][1];
  return '';
}

function sheet_(name) { return SpreadsheetApp.openById(SS_ID).getSheetByName(name); }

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

// Кнопка под сообщением: нажатие приходит отдельным типом события
// (callback_query), обычной отправкой её не сделать.
function sendWithButton_(text, label, data) {
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: String(cfg_('Мой Telegram ID')),
      text: text,
      parse_mode: 'HTML',
      reply_markup: { inline_keyboard: [[{ text: label, callback_data: data }]] }
    }),
    muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) send_(String(text).replace(/<[^>]+>/g, ''));
}

function rows_() {
  var sh = sheet_('Вопросы');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
}

function findRow_(num) {
  var sh = sheet_('Вопросы');
  if (sh.getLastRow() < 2) return 0;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < v.length; i++) if (Number(v[i][0]) === num) return i + 2;
  return 0;
}

// Любое изменение вопроса обновляет «Последнее движение» — иначе
// напоминание про зависшие будет считать от даты создания.
function touch_(row) { sheet_('Вопросы').getRange(row, 7).setValue(new Date()); }

function fmt_(d) { return d ? Utilities.formatDate(new Date(d), 'Europe/Samara', 'dd.MM.yyyy') : ''; }

function daysQuiet_(row) {
  var moved = row[6] ? new Date(row[6]) : new Date(row[1]);
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  return Math.max(0, Math.floor((today - moved) / 86400000));
}

function parseDue_(t) {
  var d = new Date();
  t = String(t || '').toLowerCase().trim();
  if (!t || t === '-') return null;
  if (t === 'сегодня') return d;
  if (t === 'завтра') { d.setDate(d.getDate() + 1); return d; }
  if (t === 'неделя') { d.setDate(d.getDate() + 7); return d; }
  var m = t.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return null;
}

/* ================== ВХОДЯЩИЕ СООБЩЕНИЯ ================== */

// Apps Script на POST отвечает переадресацией, Telegram считает это сбоем
// и шлёт сообщение по кругу — поэтому забираем сообщения сами.
// Пока идёт диалог, минутного расписания мало: поймав сообщение,
// остаёмся слушать и проверяем каждые 10 секунд. Дольше держать нельзя,
// у Google свой суточный лимит на время работы скриптов.
function pollUpdates() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(500)) return; // предыдущий запуск ещё слушает
  try {
    ensureTriggers_();
    watchTick_();
    if (!pollOnce_()) return;
    // Google убивает скрипт на шестой минуте. Если досидеть до лимита,
    // выполнение обрывается прямо посреди обработки и сообщение теряется,
    // поэтому выходим заранее — следующий запуск подхватит через минуту.
    var hardStop = Date.now() + 210000;
    var until = Date.now() + 180000;
    while (Date.now() < until && Date.now() < hardStop) {
      Utilities.sleep(10000);
      watchTick_();
      if (pollOnce_()) until = Date.now() + 180000;
    }
  } finally {
    lock.releaseLock();
  }
}

// Telegram шлёт комментарий и пересылку двумя сообщениями, даже если
// человек писал их как одно целое. Поэтому всё, что пришло подряд
// в пределах 30 секунд, собираем в пачку и разбираем вместе.
function pollOnce_() {
  var props = PropertiesService.getScriptProperties();
  var offset = Number(props.getProperty('offset') || 0);
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/getUpdates?timeout=0&offset=' + offset, { muteHttpExceptions: true });
  var data = JSON.parse(r.getContentText());
  if (!data.ok || !data.result.length) return false;

  var handled = false, g = { texts: [], photos: [] }, lastDate = 0;
  var maxId = offset;

  try {
    for (var i = 0; i < data.result.length; i++) {
      var u = data.result[i];
      maxId = u.update_id + 1;

    if (u.callback_query) {
      handled = true;
      handleCallback_(u.callback_query, props);
      continue;
    }

    var msg = u.message;
    if (!msg || String(msg.chat.id) !== String(cfg_('Мой Telegram ID'))) continue;
    handled = true;

    if (msg.voice) {
      // Голосовое всегда превращаем в текст и кладём в общую пачку.
      // Отдельная ветка разбора затирала предложение, собранное из текста,
      // и одно из двух сообщений молча пропадало.
      var heard = transcribeVoice_(msg.voice.file_id);
      if (!heard) { send_('Не разобрал запись. Напишите текстом.'); continue; }
      send_('Услышал: ' + heard);
      if (props.getProperty('await_progress') || props.getProperty('await_result')) {
        flushGroup_(g, props); g = { texts: [], photos: [] };
        handle_(heard);
        continue;
      }
      if (g.texts.length && msg.date - lastDate > 30) {
        flushGroup_(g, props); g = { texts: [], photos: [] };
      }
      lastDate = msg.date;
      g.texts.push(voiceWithAuthor_(msg, heard));
      continue;
    }

    if ((g.texts.length || g.photos.length) && msg.date - lastDate > 30) {
      flushGroup_(g, props); g = { texts: [], photos: [] };
    }
    lastDate = msg.date;

    if (msg.photo && msg.photo.length) {
      // Telegram даёт несколько размеров одной картинки — берём самый
      // крупный, иначе мелкий текст на скриншоте не прочитается.
      g.photos.push(msg.photo[msg.photo.length - 1].file_id);
    } else if (msg.document && /^image\//.test(msg.document.mime_type || '')) {
      g.photos.push(msg.document.file_id);
    }

    var t = withAuthor_(msg);
    if (t) g.texts.push(t);
    if (!t && !(msg.photo || msg.document)) send_('Понимаю текст, голосовые и картинки.');
  }

  flushGroup_(g, props);
  } finally {
    // Отметку о прочитанном ставим в самом конце. Если Google оборвёт
    // выполнение посреди разбора, сообщение останется в Telegram
    // и следующий запуск возьмёт его заново, а не потеряет.
    props.setProperty('offset', String(maxId));
  }
  return handled;
}

function flushGroup_(g, props) {
  if (!g.texts.length && !g.photos.length) return;
  if (g.photos.length) handleImages_(g.photos, g.texts.join('\n\n'), props);
  else handle_(g.texts.join('\n\n'));
}

// Автора пересылки сохраняем прямо в тексте: иначе в журнале останется
// поручение без следа, от кого оно пришло.
// Подпись к картинке лежит не в text, а в caption — учитываем оба.
function withAuthor_(msg) {
  var t = String(msg.text || msg.caption || '').trim();
  if (!t) return '';
  var from = null;
  if (msg.forward_from) {
    from = [msg.forward_from.first_name, msg.forward_from.last_name].join(' ').trim();
  } else if (msg.forward_origin && msg.forward_origin.sender_user) {
    from = [msg.forward_origin.sender_user.first_name,
            msg.forward_origin.sender_user.last_name].join(' ').trim();
  } else if (msg.forward_sender_name) {
    from = msg.forward_sender_name;
  } else if (msg.forward_from_chat && msg.forward_from_chat.title) {
    from = msg.forward_from_chat.title;
  }
  return from ? ('Переслано от ' + from + ': ' + t) : t;
}

function handleCallback_(cq, props) {
  // Telegram держит «часики» на кнопке, пока не подтвердишь нажатие.
  UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') +
    '/answerCallbackQuery?callback_query_id=' + cq.id, { muteHttpExceptions: true });
  if (String(cq.from.id) !== String(cfg_('Мой Telegram ID'))) return;

  var m = String(cq.data || '').match(/^res:(\d+)$/);
  if (m) {
    props.setProperty('await_result', m[1]);
    send_('Вопрос №' + m[1] + '. Опишите одним сообщением:\n\n' +
      '— как решился вопрос\n— какие были обстоятельства\n— чем вы руководствовались\n\n' +
      'Или /cancel, чтобы не отвечать сейчас.');
    return;
  }

  var p = String(cq.data || '').match(/^late:(\d+)$/);
  if (p) {
    props.setProperty('await_progress', p[1]);
    send_('Вопрос №' + p[1] + '. Напишите своими словами, как продвигается ' +
      'и когда планируете закончить.\n\nЕсли назовёте новый срок — перенесу. ' +
      'Или /cancel.');
    return;
  }

  var k = String(cq.data || '').match(/^keep:(\d+)$/);
  if (k) keepAnswer_(k[1], props);
}

function handle_(text) {
  var props = PropertiesService.getScriptProperties();
  var t = text.trim();

  if (t === '/cancel') {
    props.deleteProperty('pending');
    props.deleteProperty('search');
    props.deleteProperty('route');
    props.deleteProperty('queue');
    props.deleteProperty('await_result');
    props.deleteProperty('await_progress');
    send_('Отменил.');
    return;
  }

  // Ответ про ход работы: модель вынимает из фразы новый срок и заметку.
  // Записываем сразу, без «да/нет» — человек уже нажал кнопку.
  var progress = props.getProperty('await_progress');
  if (progress && t.charAt(0) !== '/') {
    props.deleteProperty('await_progress');
    applyProgress_(Number(progress), t);
    return;
  }

  // Ответ на кнопку «Ответить» пишем прямо в «Итог», не спрашивая
  // подтверждения: человек уже нажал кнопку, намерение однозначно.
  var awaiting = props.getProperty('await_result');
  if (awaiting && t.charAt(0) !== '/') {
    var row = findRow_(Number(awaiting));
    props.deleteProperty('await_result');
    if (!row) return send_('Вопрос №' + awaiting + ' не найден.');
    sheet_('Вопросы').getRange(row, 8).setValue(t);
    touch_(row);
    send_('Записал итог по вопросу №' + awaiting + '.');
    return;
  }

  // Пока висит предложение модели, принимаем только «да» или «нет»:
  // иначе случайная фраза молча превратится в запись в таблице.
  var pending = props.getProperty('pending');
  if (pending) {
    if (/^(да|ага|ок|окей|верно|записывай)$/i.test(t)) {
      props.deleteProperty('pending');
      aiApplyAll_(JSON.parse(pending));
      if (!nextPending_(props)) queueNext_(props);
      return;
    }
    if (/^(нет|не надо|отмена)$/i.test(t)) {
      props.deleteProperty('pending');
      send_('Не записал.');
      if (!nextPending_(props)) queueNext_(props);
      return;
    }
    // Сообщение, пришедшее во время ожидания, раньше просто пропадало.
    queuePush_(props, t);
    send_('Принял, разберу следующим. Сначала: да или нет?');
    return;
  }

  // Одинокое «да» без ожидания — обычно второе подтверждение подряд.
  // Отдавать его модели бессмысленно: она начинает переспрашивать.
  if (/^(да|ага|ок|окей|верно|нет|не надо|отмена)$/i.test(t)) {
    send_('Подтверждать нечего — я ничего не жду.');
    return;
  }

  // Ответ на уточняющий вопрос при заведении: возвращаем исходный текст
  // модели вместе с пояснением, чтобы она решила уже уверенно.
  var route = props.getProperty('route');
  if (route && t.charAt(0) !== '/') {
    props.deleteProperty('route');
    aiRoute_(JSON.parse(route).q + '\nПояснение от человека: ' + t, props);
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

/* ================== КОМАНДЫ ================== */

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
  if (cmd === '/check') {
    checkReminders();
    watchTick_();
    return send_('Проверил. Если выше ничего не пришло — всё в порядке.');
  }
  send_('Не знаю такой команды. /help — список.');
}

function help_() {
  send_('Пишите обычным текстом, голосом или картинкой — разберу сам ' +
    'и покажу, что понял.\n\n' +
    'Команды, если нужно точно:\n' +
    '/open — открытые вопросы\n' +
    '/find слово — поиск\n' +
    '/note 7 текст — заметка\n' +
    '/status 7 в работе — статус\n' +
    '/close 7 итог — закрыть\n' +
    '/check — проверить просроченные прямо сейчас\n' +
    '/cancel — отменить');
}

function listOpen_() {
  var out = [], all = rows_();
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    out.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] + (r[5] ? ' — срок ' + fmt_(r[5]) : ''));
  }
  send_(out.length ? 'Открытые вопросы:\n\n' + out.join('\n\n') : 'Открытых вопросов нет.');
}

// Ищем и по тексту, и по тегам, и по итогу: «чем закончилось»
// чаще всего вспоминают словом именно из итога.
function find_(q) {
  if (!q) return send_('Что искать? Например: /find оплата');
  var out = [], all = rows_(), n = q.toLowerCase();
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if ((r[2] + ' ' + r[3] + ' ' + r[7]).toLowerCase().indexOf(n) === -1) continue;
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
  addNote_(p.num, p.text);
}

function status_(arg) {
  var p = splitNum_(arg);
  if (!p) return send_('Формат: /status 7 в работе');
  setStatus_(p.num, p.text);
}

function close_(arg) {
  var p = splitNum_(arg);
  if (!p) return send_('Формат: /close 7 чем закончилось');
  closeQ_(p.num, p.text);
}

/* ================== ЗАПИСЬ В ТАБЛИЦУ ================== */

function addQuestion_(text, tags, due) {
  var sh = sheet_('Вопросы');
  var last = sh.getLastRow();
  var num = last < 2 ? 1 : Number(sh.getRange(last, 1).getValue()) + 1;
  var now = new Date();
  sh.getRange(last + 1, 1, 1, 7)
    .setValues([[num, now, text, tags || '', 'Новый', parseDue_(due) || '', now]]);
  send_('Вопрос №' + num + ' записан.');
  return num;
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

// Заметку без номера цепляем к вопросу, созданному в этой же пачке:
// человек одним сообщением и заводит задачу, и что-то по ней отмечает.
// Голосовая ветка кладёт одно действие, текстовая — список, поэтому
// одиночное действие оборачиваем в список, а не молчим.
function aiApplyAll_(acts) {
  if (!Array.isArray(acts)) acts = acts ? [acts] : [];
  var lastNum = 0, done = 0;
  for (var i = 0; i < acts.length; i++) {
    var a = acts[i] || {};
    if (a.action === 'new') {
      lastNum = addQuestion_(a.text, a.tags, a.due);
      // Подробности не лезут в строку списка, но и терять их нельзя:
      // кладём первой заметкой в журнал этого же вопроса.
      if (a.details && String(a.details).trim()) {
        sheet_('Журнал').appendRow([lastNum, new Date(), String(a.details).trim()]);
      }
      done++;
      continue;
    }
    if (a.action === 'note') { addNote_(Number(a.num) || lastNum, a.text); done++; continue; }
    if (a.action === 'status') { setStatus_(Number(a.num) || lastNum, a.status); done++; continue; }
    if (a.action === 'close') { closeQ_(Number(a.num) || lastNum, a.text); done++; continue; }
    if (a.action === 'sheet_new') { createUserSheet_(a.sheet || a.text, a.columns); done++; continue; }
    if (a.action === 'column_add') { addColumns_(a.sheet, a.columns); done++; continue; }
  }
  if (!done) send_('Ничего не записал: не распознал, что именно сохранять. Пришлите ещё раз.');
}

/* ================== РАЗБОР ЧЕРЕЗ ИИ ================== */

// Модель не имеет доступа к таблице: она только переводит фразу
// в понятную команду, пишет всё равно скрипт и только после «да».
function aiRoute_(text, props) {
  var sys = routeRules_('Ты разбираешь сообщения владельца списка рабочих вопросов.');
  var res = ask_(sys, text);
  if (!res) return send_('Модель не ответила. Попробуйте ещё раз или командой, /help.');
  applyRouteResult_(res, text, props);
}

// Правила разбора общие для текста, голоса и картинок — различается
// только способ доставки, поэтому текст задания собираем в одном месте.
function routeRules_(intro) {
  var all = rows_(), list = [];
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0] || r[4] === 'Закрыт') continue;
    list.push('№' + r[0] + ': ' + r[2] + (r[3] ? ' (теги: ' + r[3] + ')' : ''));
  }
  return intro + ' Сегодня ' + fmt_(new Date()) + '. Открытые вопросы:\n' +
    (list.join('\n') || 'нет') + '\n\n' +
    'Верни ТОЛЬКО JSON, без markdown: {"actions":[ ... ]} либо {"ask":"один короткий вопрос"}.\n' +
    'Каждый элемент actions: {"action":"new|note|status|close|find|answer|rule|sheet_new|column_add",' +
    '"num":число или null,"sheet":"имя листа","columns":["колонка"],' +
    '"text":"строка","details":"строка","tags":"через запятую","due":"дд.мм.гггг или пусто",' +
    '"status":"Новый|В работе|Ждёт ответа|Закрыт или пусто","words":["корень"]}.\n\n' +
    'sheet_new — просят завести новый лист: в sheet имя, в columns названия колонок.\n' +
    'column_add — просят добавить колонку: в sheet имя листа, в columns что добавить. ' +
    'Колонки добавляются только в конец листа, вставить в середину нельзя.\n' +
    'answer — человек просит не записать, а ПОМОЧЬ: написать промпт для другой нейросети, ' +
    'разобрать историю вопроса, предложить план, дать совет, что-то объяснить. ' +
    'Для answer заполни num (если речь о конкретном вопросе) и words (корни слов для поиска), ' +
    'в text положи саму просьбу. Ничего в таблицу при этом не пишется.\n' +
    'rule — человек задаёт правило моего поведения на будущее («всегда...», «больше не...», ' +
    '«запомни, что...»). В text положи формулировку правила.\n' +
    'ДЛИНА: для new поле text — это строка списка, максимум 12 слов, ' +
    'по делу и в повелительном наклонении. Всё остальное — кто поручил, цифры, ' +
    'названия разделов, что с чем сравнить, на что обратить внимание — клади в details ' +
    'и ничего не выбрасывай. details пиши связно, не куском стенограммы. ' +
    'Если подробностей нет, details оставь пустым.\n' +
    'ПЕРЕСЫЛКА С КОММЕНТАРИЕМ: если есть строка «Переслано от ...» и рядом текст человека — ' +
    'это ОДНА задача. Суть берётся из пересланного, а текст человека — пояснение к ней: ' +
    'срок, что сделать по итогам, уточнение. Не делай из комментария отдельную задачу. ' +
    'В text укажи, от кого поручение, и включи пояснение человека.\n' +
    'Пересланное поручение — новая задача, а не заметка к существующей.\n' +
    'Несколько элементов в actions — только если в сообщении явно разные, не связанные дела.\n' +
    'note — только когда текст явно продолжает конкретный существующий вопрос.\n' +
    'find — человек спрашивает о прошлом; заполни words корнями слов с синонимами.\n' +
    'ask — если не уверен, новая это задача или заметка, или к какому вопросу относится.' +
    promptRules_();
}

function applyRouteResult_(res, text, props) {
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

  // Просьба помочь и новое правило выполняются сразу: в таблицу с задачами
  // они ничего не пишут, подтверждать нечего.
  if (acts.length === 1 && acts[0].action === 'answer') {
    answerStep_(acts[0], text, props);
    return;
  }
  if (acts.length === 1 && acts[0].action === 'rule') {
    addPromptRule_('Правило', acts[0].text || text);
    return;
  }
  proposePending_(acts, props);
}

// Новое предложение не затирает старое: пока не ответили «да/нет»,
// следующий разбор ждёт очереди, иначе первая задача теряется молча.
function proposePending_(acts, props) {
  if (props.getProperty('pending')) {
    var more = JSON.parse(props.getProperty('pending_more') || '[]');
    more.push(acts);
    props.setProperty('pending_more', JSON.stringify(more));
    send_('Есть ещё одна запись — покажу, как ответите на предыдущую.');
    return;
  }
  props.setProperty('pending', JSON.stringify(acts));
  send_(describeAll_(acts) + '\n\nЗаписать? да / нет');
}

function nextPending_(props) {
  var more = JSON.parse(props.getProperty('pending_more') || '[]');
  if (!more.length) return false;
  var acts = more.shift();
  props.setProperty('pending_more', JSON.stringify(more));
  props.setProperty('pending', JSON.stringify(acts));
  send_(describeAll_(acts) + '\n\nЗаписать? да / нет');
  return true;
}

function describe_(r) {
  if (r.action === 'new') return 'Новый вопрос: ' + r.text +
    (r.tags ? '\nТеги: ' + r.tags : '') + (r.due ? '\nСрок: ' + r.due : '') +
    (r.details && String(r.details).trim() ? '\nПодробности уйдут в журнал.' : '');
  if (r.action === 'note') return 'Заметка к №' + r.num + ': ' + r.text;
  if (r.action === 'status') return 'Вопрос №' + r.num + ' → статус «' + r.status + '»';
  if (r.action === 'close') return 'Закрыть №' + r.num + '. Итог: ' + r.text;
  if (r.action === 'sheet_new') return 'Новый лист «' + (r.sheet || r.text) + '»' +
    (r.columns && r.columns.length ? '\nКолонки: ' + r.columns.join(', ') : '');
  if (r.action === 'column_add') return 'В лист «' + r.sheet + '» добавить колонки: ' +
    ((r.columns || []).join(', ') || '—') + '\n(встанут в конец, существующее не сдвинется)';
  return 'Непонятно';
}

function describeAll_(acts) {
  if (acts.length === 1) return describe_(acts[0]);
  var out = [];
  for (var i = 0; i < acts.length; i++) out.push((i + 1) + '. ' + describe_(acts[i]));
  return 'Понял так, записей: ' + acts.length + '\n\n' + out.join('\n\n');
}

function ask_(sys, user) {
  return callModel_(cfg_('Модель'), sys, user);
}

// Голос и картинки читает мультимодальная модель: текстовая их не примет.
function askMulti_(sys, content) {
  return callModel_(cfg_('Модель для голоса') || 'google/gemini-3.8-flash', sys, content);
}

function callModel_(model, sys, userContent) {
  var payload = {
    model: model,
    temperature: 0,
    messages: [{ role: 'system', content: sys }, { role: 'user', content: userContent }]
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
    // Модель иногда оборачивает ответ в markdown, несмотря на запрет —
    // отрезаем всё до первой фигурной скобки и после последней.
    out = out.replace(/^[^{]*/, '').replace(/[^}]*$/, '');
    return JSON.parse(out);
  } catch (e) {
    console.log('Ответ модели не разобран: ' + raw.slice(0, 400));
    return null;
  }
}

/* ================== ГОЛОС И КАРТИНКИ ================== */

function tgFileBlob_(fileId) {
  var token = cfg_('Токен бота');
  var info = JSON.parse(UrlFetchApp.fetch(
    'https://api.telegram.org/bot' + token + '/getFile?file_id=' + fileId,
    { muteHttpExceptions: true }).getContentText());
  if (!info.ok) return null;
  return UrlFetchApp.fetch(
    'https://api.telegram.org/file/bot' + token + '/' + info.result.file_path,
    { muteHttpExceptions: true }).getBlob();
}

// Голосовые больше не разбираются отдельной веткой: запись сначала
// расшифровывается в текст (transcribeVoice_) и попадает в общую пачку
// вместе с текстовыми сообщениями. Так комментарий и пересланная запись
// читаются как одно целое, а не как два независимых задания.

// Скриншот переписки — просто другой способ принести поручение,
// логика «одна задача или несколько» та же, что для текста.
function handleImages_(fileIds, note, props) {
  if (props.getProperty('pending')) {
    return send_('Сначала ответьте «да» или «нет» на предыдущее, потом пришлите картинку ещё раз.');
  }
  var content = [{ type: 'text', text: note ? ('Комментарий человека: ' + note) : 'Комментария нет.' }];
  for (var i = 0; i < fileIds.length; i++) {
    var blob = tgFileBlob_(fileIds[i]);
    if (!blob) continue;
    var mime = blob.getContentType() || 'image/jpeg';
    if (!/^image\//.test(mime)) mime = 'image/jpeg';
    content.push({ type: 'image_url',
      image_url: { url: 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes()) } });
  }
  if (content.length === 1) return send_('Не смог забрать картинку из Telegram.');

  var sys = routeRules_('Ты разбираешь сообщения владельца списка рабочих вопросов.') +
    '\nК сообщению приложены скриншоты — обычно переписки или задания. ' +
    'Прочитай текст на них, пойми, кто что поручает, и учти комментарий человека. ' +
    'Поручение со скриншота плюс комментарий — ОДНА задача.';

  var res = askMulti_(sys, content);
  if (!res) return send_('Модель не разобрала картинку. Попробуйте переслать текстом.');
  applyRouteResult_(res, (note || '') + '\n[к сообщению был приложен скриншот]', props);
}

/* ================== ПОИСК ПО ВОПРОСАМ ================== */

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
    'reply оформляй по образцу, это разметка Telegram HTML, ' +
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

/* ================== НАПОМИНАНИЯ ================== */

// Сколько ждать после закрытия, прежде чем спросить про итог.
// Значение берём из листа, чтобы менять без правки кода.
function askDelayMs_() {
  var h = Number(cfg_('Часов до вопроса об итоге'));
  if (!h || h <= 0) h = 2;
  return h * 3600000;
}

// Срабатывает, как только в таблице меняют статус на «Закрыт».
// Сразу дёргать человека рано: он мог пойти писать итог. Поэтому
// ставим отметку «спросить позже», а не шлём сообщение.
function onSheetEdit(e) {
  try {
    var rg = e.range;
    if (rg.getSheet().getName() !== 'Вопросы') return;
    if (rg.getColumn() !== 5 || rg.getNumRows() !== 1) return;
    if (String(e.value || '') !== 'Закрыт') return;
    var row = rg.getRow();
    if (row < 2) return;
    var d = rg.getSheet().getRange(row, 1, 1, 8).getValues()[0];
    if (!d[0] || String(d[7] || '').trim()) return;
    watchAdd_(Number(d[0]), Date.now() + askDelayMs_());
  } catch (err) {
    // Триггер таблицы падает молча, поэтому ошибку отправляем себе.
    send_('Сбой при отметке закрытия: ' + err);
  }
}

function watchAdd_(num, when) {
  var props = PropertiesService.getScriptProperties();
  var asked = JSON.parse(props.getProperty('asked') || '[]');
  if (asked.indexOf(num) !== -1) return; // уже спрашивали — не надоедаем
  var w = JSON.parse(props.getProperty('watch') || '{}');
  if (w[num]) return;
  w[num] = when;
  props.setProperty('watch', JSON.stringify(w));
}

// Вызывается каждую минуту вместе с опросом Telegram.
function watchTick_() {
  var props = PropertiesService.getScriptProperties();
  var w = JSON.parse(props.getProperty('watch') || '{}');
  var keys = Object.keys(w);
  if (!keys.length) return;

  var asked = JSON.parse(props.getProperty('asked') || '[]');
  var now = Date.now(), changed = false;

  for (var i = 0; i < keys.length; i++) {
    var num = Number(keys[i]);
    if (now < Number(w[keys[i]])) continue;

    var row = findRow_(num);
    delete w[keys[i]];
    changed = true;
    if (!row) continue;

    var d = sheet_('Вопросы').getRange(row, 1, 1, 8).getValues()[0];
    if (String(d[4]) !== 'Закрыт') continue;   // передумали закрывать
    if (String(d[7] || '').trim()) continue;   // итог написали сами

    sendWithButton_(
      'Вижу, что вопрос <b>№' + d[0] + '</b> закрыт: ' + d[2] +
      '\n\nНо графа «Итог» пустая. Напишите, как решился вопрос, ' +
      'какие были обстоятельства и чем вы руководствовались.',
      'Ответить', 'res:' + d[0]);
    asked.push(num);
    props.setProperty('asked', JSON.stringify(asked));
  }
  if (changed) props.setProperty('watch', JSON.stringify(w));
}

// Молчим, когда всё в порядке: бот, который каждый день пишет
// «всё хорошо», перестаёт читаться вместе с важными напоминаниями.
// Про итоги здесь не спрашиваем — только ставим отметку, спросит watchTick_,
// иначе вопрос приходил бы каждое утро.
function checkReminders() {
  var all = rows_(), today = new Date();
  today.setHours(0, 0, 0, 0);
  var quiet = Number(cfg_('Дней без движения')) || 5;
  var stuck = [];

  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (!r[0]) continue;

    if (r[4] === 'Закрыт') {
      if (!String(r[7] || '').trim()) watchAdd_(Number(r[0]), Date.now());
      continue;
    }
    // Просроченные больше не идут общим списком: по каждому отдельный
    // разговор с кнопкой, иначе одинаковая простыня каждое утро
    // перестаёт читаться вместе с важным.
    if (r[5] && new Date(r[5]) < today) { askAboutLate_(r); continue; }

    if (daysQuiet_(r) >= quiet) {
      stuck.push('№' + r[0] + ' ' + r[2] + ' (тишина ' + daysQuiet_(r) + ' дн.)');
    }
  }

  if (stuck.length) send_('<b>ЗАВИСЛО:</b>\n' + stuck.join('\n'));
}

// Спросил — замолчал. Повторяем не раньше чем через 3 дня, а по вопросам
// в статусе «Ждёт ответа» — раз в неделю: там ждут не нас, и дёргать
// человека каждый день не за что.
function askAboutLate_(r) {
  var num = Number(r[0]);
  var waiting = (r[4] === 'Ждёт ответа');
  var gapDays = waiting ? 7 : 3;

  var props = PropertiesService.getScriptProperties();
  var log = JSON.parse(props.getProperty('late_asked') || '{}');
  var last = Number(log[num] || 0);
  if (last && Date.now() - last < gapDays * 86400000) return;

  var text = waiting
    ? 'Вопрос <b>№' + num + '</b> ждёт ответа, а срок ' + fmt_(r[5]) + ' уже прошёл.\n\n' +
      r[2] + '\n\nОт кого ждём и не пора ли поторопить?'
    : 'Срок по вопросу <b>№' + num + '</b> прошёл (' + fmt_(r[5]) + ').\n\n' +
      r[2] + '\n\nКак продвигается и когда планируете закончить?';

  sendWithButton_(text, 'Ответить', 'late:' + num);
  log[num] = Date.now();
  props.setProperty('late_asked', JSON.stringify(log));
}

/* ================== РАСПИСАНИЯ ================== */

// Скрипт сам следит за своими расписаниями: если триггера нет,
// ставит его при ближайшем запуске. Человеку включать ничего не нужно.
function ensureTriggers_() {
  ensureSettings_();
  var all = ScriptApp.getProjectTriggers();
  var haveEdit = false, haveDaily = false;
  for (var i = 0; i < all.length; i++) {
    var f = all[i].getHandlerFunction();
    if (f === 'onSheetEdit') haveEdit = true;
    if (f === 'checkReminders') haveDaily = true;
  }
  if (!haveEdit) ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(SS_ID).onEdit().create();
  if (!haveDaily) {
    ScriptApp.newTrigger('checkReminders').timeBased()
      .atHour(Number(cfg_('Час напоминания')) || 9).everyDays(1).create();
  }
}

// Запускается руками один раз после установки: включает опрос Telegram.
// Остальные расписания скрипт поставит себе сам.
function installPolling() {
  var all = ScriptApp.getProjectTriggers();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getHandlerFunction() === 'pollUpdates') ScriptApp.deleteTrigger(all[i]);
  }
  ScriptApp.newTrigger('pollUpdates').timeBased().everyMinutes(1).create();
  UrlFetchApp.fetch('https://api.telegram.org/bot' + cfg_('Токен бота') + '/deleteWebhook',
    { muteHttpExceptions: true });
  return 'Опрос включён';
}

/* ================== ЛИСТ «ИНСТРУКЦИИ» ================== */

// Инструкция живёт в самой таблице, а не в отдельном документе:
// кто открыл таблицу — тот сразу видит, как ею пользоваться.
// Повторный запуск безопасен: лист очищается и заполняется заново.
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
    ['Telegram-бот', 'Сюда пишете, диктуете, пересылаете и присылаете скриншоты. Отвечает только владельцу.'],
    ['Лист «Вопросы»', 'Главный список: по строке на вопрос. Номер, дата, формулировка, теги, статус, срок, последнее движение, итог.'],
    ['Лист «Журнал»', 'Лента заметок по вопросам с датами. Сюда попадает ход работы, а в «Вопросы» — только итог.'],
    ['Лист «Настройки»', 'Токен бота, Telegram ID, ключ и модель ИИ, час напоминания, дни тишины, задержка вопроса об итоге.'],
    ['Скрипт Google', 'Раз в минуту забирает сообщения из Telegram и пишет в таблицу. Во время диалога отвечает за секунды.'],
    ['ИИ (OpenRouter)', 'Разбирает свободный текст, голос и картинки. К таблице доступа не имеет — записывает скрипт и только после вашего «да».'],
    ['', ''],
    [H, 'КАК ЗАВЕСТИ ВОПРОС'],
    ['Текстом', 'Напишите боту обычной фразой: «надо согласовать цены с Львом до четверга».'],
    ['Голосом', 'Надиктуйте голосовое. Бот покажет, что услышал, и как понял.'],
    ['Пересылкой', 'Перешлите сообщение руководителя и допишите комментарий. Бот склеит их в одну задачу и укажет, от кого поручение.'],
    ['Скриншотом', 'Пришлите картинку переписки, можно с подписью. Бот прочитает текст на ней.'],
    ['Подтверждение', 'На всё бот отвечает «Понял так… Записать? да / нет». Без «да» ничего не записывается.'],
    ['', ''],
    [H, 'КАК ВЕСТИ ВОПРОС'],
    ['Заметка', '«по вопросу 3 созвонился с юкассой, ждут документы» — бот предложит заметку в журнал.'],
    ['Статус', '«вопрос 3 в работе» / «жду ответа по 3» — бот предложит сменить статус.'],
    ['Закрыть', '«вопрос 3 закрыт, подключили через юкассу» — бот закроет и запишет итог.'],
    ['Статусы', 'Новый → В работе → Ждёт ответа → Закрыт.'],
    ['', ''],
    [H, 'ИТОГ ПОСЛЕ ЗАКРЫТИЯ'],
    ['Как работает', 'Поставили статус «Закрыт» прямо в таблице и не написали итог — бот подождёт (по умолчанию 2 часа) и спросит, приложив кнопку «Ответить».'],
    ['Ответ', 'Нажмите кнопку и напишите текстом: как решился вопрос, какие были обстоятельства, чем руководствовались. Ответ уйдёт прямо в графу «Итог».'],
    ['Сколько ждать', 'Меняется в «Настройках», строка «Часов до вопроса об итоге».'],
    ['', ''],
    [H, 'КАК НАЙТИ, ЧЕМ ЗАКОНЧИЛОСЬ'],
    ['Спросить боту', '«что там было по ценам конкурентов?» — бот найдёт вопрос, покажет статус, срок, итог и заметки. Если похожих несколько — уточнит.'],
    ['Открытые', 'Команда /open — все незакрытые вопросы.'],
    ['', ''],
    [H, 'НАПОМИНАНИЯ'],
    ['Когда', 'Каждый день в час из «Настроек». Если всё в порядке — бот молчит.'],
    ['Просрочено', 'Срок прошёл, а вопрос не закрыт.'],
    ['Зависло', 'Нет ни заметки, ни смены статуса столько дней, сколько указано в «Настройках».'],
    ['', ''],
    [H, 'КОМАНДЫ'],
    ['/open', 'Открытые вопросы.'],
    ['/find слово', 'Поиск по тексту, тегам и итогам.'],
    ['/note 7 текст', 'Заметка к вопросу №7.'],
    ['/status 7 в работе', 'Сменить статус.'],
    ['/close 7 итог', 'Закрыть с итогом.'],
    ['/check', 'Проверить просроченные прямо сейчас.'],
    ['/cancel', 'Сбросить ожидание «да/нет» или уточнения.'],
    ['', ''],
    [H, 'ВОЗМОЖНЫЕ ПРОБЛЕМЫ И ЧТО ДЕЛАТЬ'],
    ['Бот не ответил сразу', 'Норма: в тишине он проверяет сообщения раз в минуту.'],
    ['Бот молчит совсем', 'script.google.com → «Мои триггеры». Должен быть pollUpdates «каждую минуту». Если нет — запустите в редакторе функцию installPolling.'],
    ['Бот шлёт одно и то же', 'Снова включился вебхук. Запустите installPolling — он его отключит.'],
    ['Ответил, а в «Вопросах» пусто', 'Скорее всего это заметка — она в листе «Журнал».'],
    ['«Жду да или нет»', 'Ответьте «да» / «нет» или отправьте /cancel.'],
    ['«Модель не ответила»', 'Сбой или закончились деньги на OpenRouter. Проверьте баланс.'],
    ['Скриншот не прочитался', 'Пришлите крупнее или перешлите текстом.'],
    ['Неверное время', 'Файл → Настройки → Часовой пояс в таблице и в настройках проекта скрипта.'],
    ['', ''],
    [H, 'ПЕРЕД ТЕМ, КАК ДАТЬ ДОСТУП ДРУГИМ'],
    ['Секреты', 'В «Настройках» лежат токен бота и ключ ИИ. Скройте этот лист (правый клик по вкладке → «Скрыть») и выдавайте только право «Просмотр».'],
    ['', ''],
    [H, 'ОГРАНИЧЕНИЯ'],
    ['Кто пишет', 'Бот принимает сообщения только от владельца.'],
    ['Картинки в очереди', 'Если бот ждёт «да/нет», новую картинку он не запомнит — пришлите после ответа.'],
    ['Ответ на кнопку', 'Итог после нажатия «Ответить» принимается только текстом, не голосом.'],
    ['Лимит Google', 'Суточный лимит на работу скриптов. Быстрый режим включается только на время диалога.']
  ];

  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.setColumnWidth(1, 230);
  sh.setColumnWidth(2, 760);
  sh.getRange(1, 1, rows.length, 2).setWrap(true).setVerticalAlignment('top').setFontSize(11);
  sh.getRange(1, 1, rows.length, 1).setFontWeight('bold');

  // Заголовки разделов выделяем полосой на всю ширину, чтобы глаз
  // цеплялся за структуру, а не читал сплошной текст.
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] !== H) continue;
    sh.getRange(i + 1, 1, 1, 2).merge().setValue(rows[i][1]).setFontWeight('bold')
      .setBackground(i === 0 ? '#3c4043' : '#e8eaed')
      .setFontColor(i === 0 ? '#ffffff' : '#202124')
      .setFontSize(i === 0 ? 14 : 12);
  }
  sh.setHiddenGridlines(true);
  return 'Лист ИНСТРУКЦИИ обновлён';
}

// Ответ про ход работы разбирает модель: из живой фразы нужно вынуть
// две вещи — новый срок и что именно сказал человек. Срок пишем в таблицу,
// фразу в журнал, чтобы через месяц было видно не «просрочено трижды»,
// а почему именно.
function applyProgress_(num, text) {
  var row = findRow_(num);
  if (!row) return send_('Вопрос №' + num + ' не найден.');

  var sys = 'Сегодня ' + fmt_(new Date()) + '. Человек отвечает, как продвигается ' +
    'его рабочий вопрос. Верни ТОЛЬКО JSON, без markdown: ' +
    '{"due":"дд.мм.гггг или пусто","note":"краткая суть ответа для журнала"}. ' +
    'due заполняй, только если человек назвал срок — словами тоже ' +
    '(«до пятницы», «на следующей неделе», «завтра»): переведи в дату. ' +
    'Если срока нет — оставь пусто. note пиши от первого лица, коротко.';

  var res = ask_(sys, text);
  var note = (res && res.note) ? res.note : text;
  var due = res ? parseDue_(res.due) : null;

  sheet_('Журнал').appendRow([num, new Date(), note]);
  var out = 'Записал в журнал вопроса №' + num + '.';

  if (due) {
    sheet_('Вопросы').getRange(row, 6).setValue(due);
    // Новый срок обнуляет счётчик вопросов: бот вернётся к теме,
    // только когда и этот срок пройдёт.
    lateForget_(num);
    out += '\nСрок перенёс на ' + fmt_(due) + '.';
  }
  touch_(row);
  send_(out);
}

function lateForget_(num) {
  var props = PropertiesService.getScriptProperties();
  var log = JSON.parse(props.getProperty('late_asked') || '{}');
  if (log[num]) {
    delete log[num];
    props.setProperty('late_asked', JSON.stringify(log));
  }
}

// Чистая расшифровка без разбора: нужна, когда бот уже задал вопрос
// и ждёт ответ — смысл фразы разберёт та часть, которая этот вопрос задала.
function transcribeVoice_(fileId) {
  var blob = tgFileBlob_(fileId);
  if (!blob) return '';
  var res = askMulti_(
    'Расшифруй запись на русском языке дословно. ' +
    'Верни ТОЛЬКО JSON, без markdown: {"heard":"текст"}.',
    [
      { type: 'text', text: 'Расшифруй.' },
      { type: 'input_audio', input_audio: { data: Utilities.base64Encode(blob.getBytes()), format: 'ogg' } }
    ]);
  return (res && res.heard) ? String(res.heard) : '';
}

// Пересланное голосовое тоже несёт автора: без пометки в журнале
// останется поручение без следа, от кого оно пришло.
function voiceWithAuthor_(msg, heard) {
  var from = null;
  if (msg.forward_from) {
    from = [msg.forward_from.first_name, msg.forward_from.last_name].join(' ').trim();
  } else if (msg.forward_origin && msg.forward_origin.sender_user) {
    from = [msg.forward_origin.sender_user.first_name,
            msg.forward_origin.sender_user.last_name].join(' ').trim();
  } else if (msg.forward_sender_name) {
    from = msg.forward_sender_name;
  }
  return from ? ('Переслано от ' + from + ' (голосом): ' + heard) : heard;
}

/* ================== ЛИСТ «ПРОМПТ» ================== */

// Правила поведения бота живут в таблице, а не в коде: так их видно,
// и менять их можно словами — через бота или руками, без правки скрипта.
function createPromptSheet_(ss) {
  if (ss.getSheetByName('Промпт')) return;
  var sh = ss.insertSheet('Промпт');
  sh.getRange(1, 1, 1, 2).setValues([['Раздел', 'Текст']])
    .setFontWeight('bold').setBackground('#e8eaed');
  sh.getRange(2, 1, 4, 2).setValues([
    ['Роль', 'Ты помощник по рабочим вопросам: ведёшь список задач, отвечаешь на просьбы, помогаешь разобраться.'],
    ['Стиль ответов', 'Коротко и по делу, по-русски, без вводных фраз и извинений.'],
    ['Можно', 'Отвечать на вопросы по истории задач, писать промпты для других нейросетей, предлагать план действий.'],
    ['Нельзя', 'Менять структуру листов «Вопросы» и «Журнал», удалять строки и листы, выдумывать факты, которых нет в таблице.']
  ]);
  sh.setColumnWidth(1, 180);
  sh.setColumnWidth(2, 760);
  sh.getRange(1, 1, 200, 2).setWrap(true).setVerticalAlignment('top');
  sh.getRange(2, 1, 200, 1).setFontWeight('bold');
}

// Содержимое листа подмешиваем в каждое задание модели.
// Пустые строки пропускаем, чтобы случайный пробел не ломал правила.
function promptRules_() {
  var sh = sheet_('Промпт');
  if (!sh || sh.getLastRow() < 2) return '';
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues(), out = [];
  for (var i = 0; i < v.length; i++) {
    var k = String(v[i][0] || '').trim(), t = String(v[i][1] || '').trim();
    if (k && t) out.push(k + ': ' + t);
  }
  return out.length ? ('\n\nПРАВИЛА ИЗ ТАБЛИЦЫ (их задал владелец, они важнее общих):\n' + out.join('\n')) : '';
}

// Новое правило дописывает сам бот по просьбе владельца — это и есть
// «самообучение»: следующий разбор уже читает лист с новой строкой.
function addPromptRule_(section, text) {
  var ss = SpreadsheetApp.openById(SS_ID);
  createPromptSheet_(ss);
  ss.getSheetByName('Промпт').appendRow([section || 'Правило', text]);
  send_('Записал правило в лист «Промпт»:\n' + (section || 'Правило') + ' — ' + text);
}

/* ================== ПОМОЩЬ ПО ВОПРОСУ ================== */

// Второй заход к модели: первый понял, что человек просит помощь,
// а теперь ей нужна вся история вопроса, чтобы ответить по существу.
function answerStep_(act, original, props) {
  var num = Number(act.num) || 0;
  var rowsForContext = num ? [] : pickRows_(act.words || []);
  if (num) {
    var row = findRow_(num);
    if (row) rowsForContext = [sheet_('Вопросы').getRange(row, 1, 1, 8).getValues()[0]];
  }

  var nums = [], lines = [];
  for (var i = 0; i < rowsForContext.length; i++) {
    var r = rowsForContext[i];
    if (!r[0]) continue;
    nums.push(Number(r[0]));
    lines.push('№' + r[0] + ' [' + r[4] + '] ' + r[2] +
      (r[3] ? ' | теги: ' + r[3] : '') +
      ' | заведён ' + fmt_(r[1]) +
      ' | срок ' + (r[5] ? fmt_(r[5]) : 'нет') +
      (r[7] ? ' | итог: ' + r[7] : ' | итога нет'));
  }
  var notes = notesFor_(nums);

  var sys = 'Ты помощник владельца списка рабочих вопросов. Сегодня ' + fmt_(new Date()) + '.\n\n' +
    'ВОПРОСЫ:\n' + (lines.join('\n') || 'нет') +
    '\n\nЗАМЕТКИ ИЗ ЖУРНАЛА:\n' + (notes.join('\n') || 'нет') + '\n\n' +
    'Выполни просьбу человека, опираясь на эту историю. Отвечай по-русски, по делу, ' +
    'без вводных фраз. Если просят промпт для другой нейросети — напиши готовый текст, ' +
    'который можно скопировать целиком, и отдельной строкой перечисли, что к нему приложить. ' +
    'Если данных в истории не хватает — скажи, чего именно не хватает.\n' +
    'Верни ТОЛЬКО JSON, без markdown: {"reply":"твой ответ"}. ' +
    'Внутри reply разрешены переносы строк и теги b и i, другой разметки не используй.' +
    promptRules_();

  var res = ask_(sys, act.text || original);
  if (!res || !res.reply) return send_('Не смог собрать ответ. Переформулируйте просьбу.');

  // Ответ может пригодиться в деле, поэтому сразу предлагаем положить
  // его в журнал — но только по кнопке, чтобы не засорять историю.
  if (num) {
    props.setProperty('last_answer', JSON.stringify({ num: num, text: res.reply }));
    sendWithButton_(res.reply, 'Сохранить в журнал №' + num, 'keep:' + num);
  } else {
    send_(res.reply);
  }
}

function keepAnswer_(num, props) {
  var saved = props.getProperty('last_answer');
  if (!saved) return send_('Нечего сохранять.');
  var a = JSON.parse(saved);
  if (Number(a.num) !== Number(num)) return send_('Нечего сохранять.');
  props.deleteProperty('last_answer');
  addNote_(Number(num), String(a.text).replace(/<[^>]+>/g, ''));
}

/* ================== ОПЕРАЦИИ С ТАБЛИЦЕЙ ================== */

// Эти листы держат на себе весь скрипт: порядок колонок в них жёсткий,
// и вставка столбца в середину ломает систему целиком. Поэтому создавать
// и перестраивать их боту нельзя — только дописывать колонку в конец.
var SYSTEM_SHEETS = ['Вопросы', 'Журнал', 'Настройки', 'Промпт', 'ИНСТРУКЦИИ'];

function createUserSheet_(name, columns) {
  name = String(name || '').trim();
  if (!name) return send_('Не понял, как назвать лист.');
  if (SYSTEM_SHEETS.indexOf(name) !== -1) {
    return send_('Лист «' + name + '» рабочий, его трогать нельзя. Назовите новый иначе.');
  }
  var ss = SpreadsheetApp.openById(SS_ID);
  if (ss.getSheetByName(name)) return send_('Лист «' + name + '» уже есть.');

  var sh = ss.insertSheet(name);
  var cols = (columns || []).filter(function (c) { return String(c || '').trim(); });
  if (cols.length) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols])
      .setFontWeight('bold').setBackground('#e8eaed');
    sh.setFrozenRows(1);
    for (var i = 0; i < cols.length; i++) sh.setColumnWidth(i + 1, 200);
  }
  send_('Создал лист «' + name + '»' + (cols.length ? ' с колонками: ' + cols.join(', ') : '') + '.');
}

function addColumns_(name, columns) {
  name = String(name || '').trim();
  var sh = sheet_(name);
  if (!sh) return send_('Листа «' + name + '» нет.');
  var cols = (columns || []).filter(function (c) { return String(c || '').trim(); });
  if (!cols.length) return send_('Не понял, какую колонку добавить.');

  // Пишем строго за последней занятой колонкой: так существующие формулы
  // и привязки скрипта к номерам колонок остаются в силе.
  var start = sh.getLastColumn() + 1;
  sh.getRange(1, start, 1, cols.length).setValues([cols])
    .setFontWeight('bold').setBackground('#e8eaed');
  for (var i = 0; i < cols.length; i++) sh.setColumnWidth(start + i, 200);
  send_('Добавил в лист «' + name + '» колонки: ' + cols.join(', ') + '.');
}
