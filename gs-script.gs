// Отдаёт дэшборду ДВА листа: недельный и месячный.
// Остальные листы книги не читаются.
function doGet(e) {
  var WEEKLY_SHEET  = 'Недельный отчёт по трафику';
  var MONTHLY_SHEET = 'Месячный 2026';
  var MONTHLY_YEAR  = 2026;   // год листа: попадает в ключ периода

  var res = { weekly: [], monthly: [], errors: [] };

  try {
    res.weekly = readWeekly(WEEKLY_SHEET);
  } catch (err) {
    res.errors.push('Недельный лист: ' + err.message);
  }
  try {
    res.monthly = readMonthly(MONTHLY_SHEET, MONTHLY_YEAR);
  } catch (err) {
    res.errors.push('Месячный лист: ' + err.message);
  }

  res.count = res.weekly.length;
  res.countMonthly = res.monthly.length;
  res.sheet = WEEKLY_SHEET;
  res.sheetMonthly = MONTHLY_SHEET;
  return out(res);
}

// ---------- НЕДЕЛЬНЫЙ ЛИСТ ----------
// Первая строка — заголовки, данные идут со второй.
function readWeekly(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('лист не найден: ' + name);
  var v = sh.getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < v.length; i++) {
    var r = v[i];
    if (!r[0] || !r[2]) continue;           // нет даты или направления
    rows.push({
      period:        iso(r[0]),             // A · начало периода
      end:           iso(r[1]),             // B · конец периода
      dir:           str(r[2]),             // C · направление
      src:           str(r[3]),             // D · источник
      page:          str(r[4]),             // E · посадочная страница
      spend:         num(r[5]),             // F · расход
      leads:         num(r[6]),             // G · лиды
      kl:            num(r[8]),             // I · квал-лиды
      inwork:        num(r[9]),             // J · в работе
      badlead:       num(r[10]),            // K · не кач. лид
      spam:          num(r[11]),            // L · спам
      existing:      num(r[13]),            // N · существующие
      deals_created: num(r[17]),            // R · создано сделок
      pipeline:      num(r[18]),            // S · сумма созданных
      deals_lost:    num(r[19]),            // T · проиграно сделок
      revenue_lost:  num(r[20]),            // U · сумма проигранных
      deals_won:     num(r[21]),            // V · успешных сделок
      revenue_won:   num(r[22])             // W · сумма успешных
    });
  }
  return rows;
}

// ---------- МЕСЯЧНЫЙ ЛИСТ ----------
// Порядок колонок ДРУГОЙ, чем в недельном: сделки начинаются на Q,
// а не на R. Поэтому отдельная функция, а не общая с недельным.
// Над таблицей есть строка «ИТОГ:» — её нельзя брать в строки,
// иначе все суммы удвоятся. Ищем строку заголовков по слову «Месяц».
function readMonthly(name, year) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('лист не найден: ' + name);
  var v = sh.getDataRange().getValues();
  var start = -1;
  for (var i = 0; i < v.length && i < 40; i++) {
    if (String(v[i][1]).trim() === 'Месяц') { start = i + 1; break; }
  }
  if (start < 0) throw new Error('не найдена строка заголовков со словом «Месяц»');
  var rows = [];
  for (var j = start; j < v.length; j++) {
    var r = v[j];
    var mon = monthNo(r[1]);
    var dir = str(r[2]);
    if (!mon || !dir) continue;             // ИТОГ, пустые и служебные строки
    rows.push({
      period:        year + '-' + (mon < 10 ? '0' + mon : String(mon)),
      dir:           dir,                   // C · направление
      src:           str(r[3]),             // D · источник
      page:          str(r[4]),             // E · посадочная страница
      spend:         num(r[5]),             // F · расход с НДС
      leads:         num(r[6]),             // G · лиды всего
      kl:            num(r[8]),             // I · квал-лиды
      badlead:       num(r[9]),             // J · не кач. лид
      spam:          num(r[10]),            // K · спам
      existing:      num(r[12]),            // M · существующие
      deals_created: num(r[16]),            // Q · создано сделок
      pipeline:      num(r[17]),            // R · сумма созданных
      deals_lost:    num(r[18]),            // S · проиграно сделок
      revenue_lost:  num(r[19]),            // T · сумма проигранных
      deals_won:     num(r[20]),            // U · успешных сделок
      revenue_won:   num(r[21])             // V · сумма успешных
    });
  }
  return rows;
}

// Название месяца → номер. Пишут и «Январь», и «январь 2026».
var MONTHS = ['январь','февраль','март','апрель','май','июнь',
              'июль','август','сентябрь','октябрь','ноябрь','декабрь'];
function monthNo(x) {
  if (x === null || x === undefined) return 0;
  var s = String(x).replace(/\u00A0/g, ' ').trim().toLowerCase();
  for (var i = 0; i < MONTHS.length; i++) {
    if (s.indexOf(MONTHS[i]) === 0) return i + 1;
  }
  return 0;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Дата → YYYY-MM-DD. Дэшборд сортирует периоды как строки,
// поэтому формат обязателен именно такой.
function iso(d) {
  if (d instanceof Date) {
    return Utilities.formatDate(d, 'Asia/Vladivostok', 'yyyy-MM-dd');
  }
  return d ? String(d).slice(0, 10) : null;
}

// Числа приходят и текстом с пробелами-разделителями («11 328 914»),
// поэтому чистим пробелы и неразрывные пробелы, иначе получим 0.
function num(x) {
  if (x === '' || x === null || x === undefined) return 0;
  if (typeof x === 'number') return x;
  var s = String(x).replace(/\u00A0/g, '').replace(/\s/g, '').replace(',', '.');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function str(x) {
  if (x === null || x === undefined) return null;
  var s = String(x).replace(/\u00A0/g, ' ').trim();
  return (s === '' || s === '-' || s === '—') ? null : s;
}

// ============================================================
// ЗАМЕТКИ ДАШБОРДА
// Данные хранятся отдельно от отчётных листов.
// Для защиты операций задайте Script Property NOTES_ACCESS_KEY.
// ============================================================
var NOTES_SHEET_NAME = 'Заметки дашборда';
var NOTES_HEADERS = [
  'id', 'createdAt', 'updatedAt', 'period', 'level',
  'chartId', 'chartTitle', 'seriesLabel', 'value',
  'snapshotJson', 'filterJson', 'text'
];

/**
 * Принимает JSON POST (text/plain) и возвращает JSON через ContentService.
 */
function doPost(e) {
  var request = {};
  try {
    var raw = e && e.parameter && e.parameter.payload
      ? e.parameter.payload
      : (e && e.postData ? e.postData.contents : '{}');
    request = JSON.parse(raw || '{}');
    var requestId = String(request.requestId || '');
    if (request.action === 'wordstat.regions' || request.action === 'wordstat.dynamics') {
      return out(wordstatRequest_(request));
    }
    requireNotesAccess_(request.token);

    var result;
    switch (String(request.action || '')) {
      case 'list':
        var listLock = LockService.getScriptLock();
        listLock.waitLock(10000);
        try { result = { notes: listDashboardNotes_() }; } finally { listLock.releaseLock(); }
        break;
      case 'create':
        result = { note: createDashboardNote_(request.note || {}) };
        break;
      case 'update':
        result = { note: updateDashboardNote_(request.note || {}) };
        break;
      case 'delete':
        result = { deleted: deleteDashboardNote_(request.id) };
        break;
      default:
        throw new Error('Неизвестная операция заметок.');
    }
    return notesFrameResponse_({
      channel: 'alfakpd-notes', requestId: requestId,
      ok: true, result: result
    });
  } catch (err) {
    return notesFrameResponse_({
      channel: 'alfakpd-notes',
      requestId: String(request.requestId || ''),
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

// Вордстат: токен провайдера хранится только в свойствах скрипта.
function wordstatRequest_(request) {
  var properties = PropertiesService.getScriptProperties();
  var token = (properties.getProperty('WORDSTAT_API_TOKEN') || '').trim();
  var accessKey = (properties.getProperty('WORDSTAT_ACCESS_KEY') || '').trim();
  var response = { channel: 'alfakpd-wordstat', ok: false };
  function fail(code, message) {
    response.code = code;
    response.error = message;
    return response;
  }
  if (!token || accessKey.length < 24 || token === accessKey) {
    return fail('SETUP', 'Задайте WORDSTAT_API_TOKEN и отдельный WORDSTAT_ACCESS_KEY (от 24 символов) в свойствах Apps Script.');
  }
  if (typeof request.accessKey !== 'string' || request.accessKey !== accessKey) {
    return fail('ACCESS', 'Проверьте код доступа к Вордстату в «Обзоре».');
  }

  var regionsOnly = request.action === 'wordstat.regions';
  var options = {
    method: regionsOnly ? 'get' : 'post',
    headers: { authorization: token },
    muteHttpExceptions: true,
    followRedirects: false
  };
  if (!regionsOnly) {
    var body = request.query || {};
    var periods = ['PERIOD_DAILY', 'PERIOD_WEEKLY', 'PERIOD_MONTHLY'];
    var timestamp = /^\d{4}-\d{2}-\d{2}T00:00:00Z$/;
    if (typeof body.phrase !== 'string' || !body.phrase.trim() ||
        periods.indexOf(body.period) < 0 ||
        !timestamp.test(body.fromDate) || !timestamp.test(body.toDate) ||
        body.fromDate > body.toDate) {
      return fail('QUERY', 'Проверьте фразу, даты и период отчёта.');
    }
    var payload = { phrase: body.phrase, period: body.period, fromDate: body.fromDate, toDate: body.toDate };
    if (body.regions != null) {
      if (!Array.isArray(body.regions) || !body.regions.every(function (id) {
        return typeof id === 'string' && /^\d+$/.test(id);
      })) return fail('QUERY', 'Коды регионов должны быть строками с числами.');
      if (body.regions.length) payload.regions = body.regions;
    }
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }

  // Общий счётчик обоих маршрутов для всех открытых дашбордов.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return fail('BUSY', 'Вордстат занят. Повторите запрос через несколько секунд.');
  try {
    var now = Date.now();
    var starts = JSON.parse(properties.getProperty('WORDSTAT_REQUEST_TIMES') || '[]')
      .filter(function (time) { return time > now - 60000; });
    if (starts.length >= 60) return fail('RATE', 'Достигнут лимит Вордстата — 60 запросов в минуту. Повторите через минуту.');
    starts.push(now);
    properties.setProperty('WORDSTAT_REQUEST_TIMES', JSON.stringify(starts));
  } finally {
    lock.releaseLock();
  }

  var remote;
  try {
    remote = UrlFetchApp.fetch('https://api.join.su/wordstat/' + (regionsOnly ? 'regions' : 'dynamics'), options);
  } catch (err) {
    return fail('NETWORK', 'Apps Script не смог связаться с API Вордстата.');
  }
  var status = remote.getResponseCode();
  if (status === 401 || status === 403) return fail('TOKEN', 'API отклонил токен. Проверьте WORDSTAT_API_TOKEN в свойствах скрипта.');
  if (status === 429) return fail('RATE', 'Достигнут лимит Вордстата — 60 запросов в минуту. Повторите через минуту.');
  var data;
  try { data = JSON.parse(remote.getContentText()); } catch (err) {}
  if (status < 200 || status >= 300) {
    var message = status === 400 && data && typeof data.message === 'string'
      ? ' ' + data.message.split(token).join('[скрыто]').slice(0, 240) : '';
    return fail(status >= 500 ? 'NETWORK' : 'QUERY', 'API Вордстата вернул HTTP ' + status + '.' + message);
  }
  var rows = Array.isArray(data) ? data : data && data[regionsOnly ? 'regions' : 'results'];
  if (!Array.isArray(rows)) return fail('RESPONSE', 'API Вордстата вернул ответ неожиданного формата.');
  return { channel: 'alfakpd-wordstat', ok: true, data: rows };
}

/** Установите ключ в Project Settings → Script properties. */
function requireNotesAccess_(provided) {
  var expected = PropertiesService.getScriptProperties().getProperty('NOTES_ACCESS_KEY');
  if (!expected) {
    throw new Error('Не настроен ключ NOTES_ACCESS_KEY в свойствах скрипта.');
  }
  if (!provided || String(provided) !== expected) {
    throw new Error('Неверный код доступа к заметкам.');
  }
}

function getNotesSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(NOTES_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(NOTES_SHEET_NAME);
    sh.getRange(1, 1, 1, NOTES_HEADERS.length).setValues([NOTES_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, NOTES_HEADERS.length)
      .setFontWeight('bold').setBackground('#e8efc5');
    sh.setColumnWidth(1, 230);
    sh.setColumnWidth(2, 175);
    sh.setColumnWidth(3, 175);
    sh.setColumnWidth(12, 420);
  } else {
    var existing = sh.getRange(1, 1, 1, NOTES_HEADERS.length).getValues()[0];
    if (existing.some(function(v, i) { return String(v) !== NOTES_HEADERS[i]; })) {
      throw new Error('Лист «' + NOTES_SHEET_NAME + '» уже существует, но его структура отличается.');
    }
  }
  return sh;
}

function listDashboardNotes_() {
  var sh = getNotesSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, NOTES_HEADERS.length).getValues();
  var notes = values.filter(function(r) { return r[0]; }).map(function(r) {
    return {
      id: String(r[0]),
      createdAt: String(r[1] || ''),
      updatedAt: String(r[2] || ''),
      period: String(r[3] || ''),
      level: String(r[4] || ''),
      chartId: String(r[5] || ''),
      chartTitle: String(r[6] || ''),
      seriesLabel: String(r[7] || ''),
      value: r[8] === '' ? null : r[8],
      snapshotJson: String(r[9] || '{}'),
      filterJson: String(r[10] || '{}'),
      text: String(r[11] || '')
    };
  });
  notes.sort(function(a, b) { return b.createdAt.localeCompare(a.createdAt); });
  return notes;
}

function createDashboardNote_(note) {
  var text = cleanNoteText_(note.text);
  if (!text) throw new Error('Напишите текст заметки.');
  var period = String(note.period || '').trim();
  var level = String(note.level || '').trim();
  if (!(level === 'weekly' ? /^\d{4}-\d{2}-\d{2}$/ : /^\d{4}-\d{2}$/).test(period)) throw new Error('Некорректный период заметки.');
  if (level !== 'weekly' && level !== 'monthly') throw new Error('Неизвестный тип периода.');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getNotesSheet_();
    var now = new Date().toISOString();
    var id = Utilities.getUuid();
    var value = (note.value === null || note.value === undefined || note.value === '') ? '' : Number(note.value);
    if (value !== '' && !isFinite(value)) value = '';
    var snapshot = safeJsonString_(note.snapshot, 10000);
    var filters = safeJsonString_(note.filters, 5000);
    var row = [
      id, now, '', period, level,
      cleanShort_(note.chartId, 100), cleanShort_(note.chartTitle, 250),
      cleanShort_(note.seriesLabel, 250), value,
      snapshot, filters, text
    ];
    sh.appendRow(row.map(noteCell_));
    return {
      id: id, createdAt: now, updatedAt: '', period: period, level: level,
      chartId: row[5], chartTitle: row[6], seriesLabel: row[7],
      value: value === '' ? null : value,
      snapshotJson: snapshot, filterJson: filters, text: text
    };
  } finally {
    lock.releaseLock();
  }
}

function updateDashboardNote_(note) {
  var id = String(note.id || '').trim();
  if (!id) throw new Error('Не указан ID заметки.');
  var text = cleanNoteText_(note.text);
  if (!text) throw new Error('Текст заметки не может быть пустым.');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getNotesSheet_();
    var row = findNoteRow_(sh, id);
    if (!row) throw new Error('Заметка уже удалена или не найдена.');
    var now = new Date().toISOString();
    sh.getRange(row, 3).setValue(now);  // updatedAt
    sh.getRange(row, 12).setValue(noteCell_(text));
    var values = sh.getRange(row, 1, 1, NOTES_HEADERS.length).getValues()[0];
    values[2] = now;
    values[11] = text;
    return {
      id: String(values[0]), createdAt: String(values[1] || ''), updatedAt: now,
      period: String(values[3] || ''), level: String(values[4] || ''),
      chartId: String(values[5] || ''), chartTitle: String(values[6] || ''),
      seriesLabel: String(values[7] || ''), value: values[8] === '' ? null : values[8],
      snapshotJson: String(values[9] || '{}'), filterJson: String(values[10] || '{}'), text: text
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteDashboardNote_(id) {
  id = String(id || '').trim();
  if (!id) throw new Error('Не указан ID заметки.');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getNotesSheet_();
    var row = findNoteRow_(sh, id);
    if (!row) throw new Error('Заметка уже удалена или не найдена.');
    sh.deleteRow(row);
    return true;
  } finally {
    lock.releaseLock();
  }
}

function findNoteRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) return i + 2;
  }
  return 0;
}

function cleanNoteText_(value) {
  var text = String(value || '').trim();
  if (text.length > 10000) throw new Error('Заметка слишком длинная: максимум 10 000 символов.');
  return text;
}

function cleanShort_(value, max) {
  return String(value || '').trim().slice(0, max || 250);
}

function safeJsonString_(value, max) {
  var s;
  try { s = JSON.stringify(value === undefined ? {} : value); }
  catch (err) { s = '{}'; }
  if (s.length > max) throw new Error('Слишком большой контекст заметки.');
  return s;
}

function notesFrameResponse_(data) { return out(data); }

function noteCell_(value) { return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value; }
