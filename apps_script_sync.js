/**
 * Синхронизация данных из трекера adset.pro в листы баеров.
 *
 * Баер заполняет сам: A (Аккаунт), B (GTM часовой пояс: -3, +5 и т.д.)
 * Скрипт заполняет: C (ГЕО), D (Оффер), G (Клики), H (Instal), I (Реги), J (Депы), L (Доход)
 * Скрипт НЕ трогает: A, B, E, F
 *
 * Если GTM не заполнен — используется дефолтный (+5) и выдаётся предупреждение.
 *
 * УСТАНОВКА: Расширения → Apps Script → вставить → Ctrl+S → обновить страницу
 */

// ========== НАСТРОЙКИ ==========

var TRACKER_EMAIL = 'YOUR_EMAIL';
var TRACKER_PASSWORD = 'YOUR_PASSWORD';
var TRACKER_BASE = 'https://adset.pro/api';
var DEFAULT_GTM = 5; // UTC+5

var BUYER_MAP = {
  'Rustam':   'Рустам ОБЩ ',
  'RustamS':  'Рустам ОБЩ ',
  'Musliim':  'Муслимбек ОБЩ',
  'Raiymbek': 'Райымбек ОБЩ',
  'Nikita':   'Никита ОБЩ',
  'Valentina':'Валентина ОБЩ',
  'Aziza':    'Азиза ОБЩ',
  'Daria':    'Дарья ОБЩ',
  'DanilN':   'Данил ОБЩ',
  'Elif':     'Элиф ОБЩ',
  'Roman':    'Роман ОБЩ',
  'Kirill':   'Кирилл ОБЩ',
  'Timur':    'Тимур ОБЩ',
  'Kseniya':  'Ксения ОБЩ',
  'Viktoria': 'Виктория ОБЩ',
  'Victoria': 'Виктория ОБЩ',
  'Daniyar':  'Данияр ОБЩ'
};

// Маппинг офферов не используется — названия берутся прямо из трекера,
// т.к. выпадающий список в столбце D содержит трекерные названия.

// Обратный маппинг: лист → [имена в трекере]
var SHEET_TO_TRACKER = {};
for (var k in BUYER_MAP) {
  var s = BUYER_MAP[k];
  if (!SHEET_TO_TRACKER[s]) SHEET_TO_TRACKER[s] = [];
  SHEET_TO_TRACKER[s].push(k);
}

// Список баеров для выбора (имя → название листа)
var BUYER_LIST = {};
(function() {
  for (var k in BUYER_MAP) {
    var sheet = BUYER_MAP[k];
    var name = sheet.replace(/\s*ОБЩ\s*/, '').trim();
    BUYER_LIST[name] = sheet;
  }
})();

// ========== МЕНЮ ==========

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Трекер')
    .addItem('Синхронизировать за сегодня', 'syncToday')
    .addItem('Синхронизировать за вчера', 'syncYesterday')
    .addItem('Синхронизировать за дату...', 'syncCustomDate')
    .addToUi();
}

function syncToday() {
  var buyer = chooseBuyer_();
  if (buyer === null) return;
  syncForDate_(new Date(), buyer);
}

/** Тест: показывает сырой ответ API чтобы найти проблему */
function testTrackerAPI() {
  var ui = SpreadsheetApp.getUi();
  var token = trackerLogin_();
  if (!token) { ui.alert('Ошибка авторизации'); return; }

  var date = new Date();
  date.setDate(date.getDate() - 1); // вчера
  var dateStr = Utilities.formatDate(date, 'GMT+5', 'yyyy-MM-dd');
  var timezone = gtmToTZ_(DEFAULT_GTM); // Etc/GMT-5

  ui.alert('Тест', 'Дата: ' + dateStr + '\nTZ: ' + timezone + '\nТокен: ' + token.substring(0, 20) + '...', ui.ButtonSet.OK);

  var r = UrlFetchApp.fetch(TRACKER_BASE + '/stats/query', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'Authorization': 'Bearer ' + token },
    payload: JSON.stringify({
      groups: ['day', 'cmp_user_name', 'user_country', 'cmp_offer_name'],
      metrics: ['clicks', 'pwa_installs', 'cpa_hold', 'cpa_accept', 'revenue'],
      filters: [],
      time: {
        from: dateStr + ' 00:00:00',
        to: dateStr + ' 23:59:59',
        timezone: timezone,
        preset: null
      },
      pagination: { page: 1, limit: 10 },
      sort: { field: 'clicks', order: 'desc' }
    }),
    muteHttpExceptions: true
  });

  var code = r.getResponseCode();
  var body = r.getContentText();
  // Обрезаем если слишком длинный
  if (body.length > 1000) body = body.substring(0, 1000) + '...';

  ui.alert('Ответ API', 'Код: ' + code + '\n\n' + body, ui.ButtonSet.OK);
}

function syncYesterday() {
  var buyer = chooseBuyer_();
  if (buyer === null) return;
  var d = new Date();
  d.setDate(d.getDate() - 1);
  syncForDate_(d, buyer);
}

function syncCustomDate() {
  var buyer = chooseBuyer_();
  if (buyer === null) return;
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Введите дату', 'Формат: ДД.ММ.ГГГГ', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var p = r.getResponseText().trim().split('.');
  if (p.length !== 3) { ui.alert('Неверный формат'); return; }
  var date = new Date(parseInt(p[2]), parseInt(p[1]) - 1, parseInt(p[0]));
  if (isNaN(date.getTime())) { ui.alert('Неверная дата'); return; }
  syncForDate_(date, buyer);
}

/**
 * Показывает список баеров для выбора.
 * Возвращает название листа или 'ALL' для всех, null если отменил.
 */
function chooseBuyer_() {
  var ui = SpreadsheetApp.getUi();
  var names = Object.keys(BUYER_LIST).sort();

  var msg = 'Введите своё имя:\n\n' + names.join(', ') + '\n\nИли "все" для всех баеров';

  var r = ui.prompt('Выберите баера', msg, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return null;

  var input = r.getResponseText().trim();
  if (!input) return null;

  // "все" / "all" → все баеры
  if (input.toLowerCase() === 'все' || input.toLowerCase() === 'all') return 'ALL';

  // Ищем по имени (регистр не важен)
  for (var i = 0; i < names.length; i++) {
    if (names[i].toLowerCase() === input.toLowerCase()) {
      return BUYER_LIST[names[i]];
    }
  }

  ui.alert('Баер "' + input + '" не найден.\n\nДоступные: ' + names.join(', '));
  return null;
}

// ========== ГЛАВНАЯ ЛОГИКА ==========
//
// Поток:
//  1. Авторизация в трекере
//  2. Сканируем ВСЕ листы баеров → собираем уникальные GTM из столбца B
//  3. Запрашиваем трекер по дефолтному TZ (+5) + по всем найденным GTM
//  4. Для каждого баера: заполняем ГЕО, Оффер, метрики (по GTM строки)
//  5. Если GTM не заполнен — используем дефолтный, выдаём предупреждение
//

function syncForDate_(date, buyerFilter) {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();

  var dateApi = Utilities.formatDate(date, 'GMT+5', 'yyyy-MM-dd');
  var dateSheet = Utilities.formatDate(date, 'GMT+5', 'dd.MM.yyyy');

  // 1. Авторизация
  var token = trackerLogin_();
  if (!token) { ui.alert('Ошибка авторизации в трекере'); return; }

  // 2. Сканируем листы баеров → собираем уникальные GTM
  var allSheets = ss.getSheets();
  var buyerSheets = [];
  var uniqueGTMs = {};
  uniqueGTMs[DEFAULT_GTM] = true;

  for (var i = 0; i < allSheets.length; i++) {
    var ws = allSheets[i];
    var wsName = ws.getName();
    if (wsName.indexOf('ОБЩ') === -1) continue;

    // Фильтр по баеру: если выбран конкретный — берём только его лист
    if (buyerFilter !== 'ALL' && wsName !== buyerFilter) continue;

    buyerSheets.push(ws);

    // Считываем все значения GTM из столбца B
    var values = ws.getDataRange().getValues();
    for (var r = 2; r < values.length; r++) {
      var gtm = parseGTM_(values[r][1]);
      if (gtm !== null) uniqueGTMs[gtm] = true;
    }
  }

  // 4. Запрашиваем трекер по каждому уникальному GTM
  var tzData = {}; // {gtmVal: {trackerUser: {geo: {offer: metrics}}}}

  for (var gtm in uniqueGTMs) {
    var g = parseInt(gtm);
    var raw = trackerQuery_(token, dateApi, gtmToTZ_(g));
    tzData[g] = parseTrackerData_(raw);
  }

  // Проверяем есть ли вообще данные
  var hasAnyData = false;
  for (var g in tzData) {
    if (Object.keys(tzData[g]).length > 0) { hasAnyData = true; break; }
  }
  if (!hasAnyData) {
    ui.alert('Нет данных в трекере за ' + dateSheet);
    return;
  }

  // 5. Заполняем каждый лист
  var totalUpdated = 0;
  var log = [];
  var warnings = []; // листы с пустым GTM

  for (var i = 0; i < buyerSheets.length; i++) {
    var ws = buyerSheets[i];
    var sheetName = ws.getName();
    var trackerNames = SHEET_TO_TRACKER[sheetName];
    if (!trackerNames) continue;

    // Есть ли данные для этого баера хотя бы в одном TZ?
    var hasBuyerData = false;
    for (var g in tzData) {
      for (var t = 0; t < trackerNames.length; t++) {
        if (tzData[g][trackerNames[t]]) { hasBuyerData = true; break; }
      }
      if (hasBuyerData) break;
    }
    if (!hasBuyerData) continue;

    try {
      var res = fillSheet_(ws, trackerNames, tzData, dateSheet, date, tz);
      totalUpdated += res.filled;

      var parts = [];
      if (res.created) parts.push('день создан');
      if (res.added > 0) parts.push('+' + res.added + ' строк');
      if (res.removed > 0) parts.push('-' + res.removed + ' пустых');
      if (res.filled > 0) parts.push(res.filled + ' заполнено');
      if (parts.length > 0) log.push(sheetName + ': ' + parts.join(', '));

      if (res.emptyGTM > 0) {
        warnings.push(sheetName + ': ' + res.emptyGTM + ' строк без GTM (использован +' + DEFAULT_GTM + ')');
      }
    } catch (e) {
      log.push(sheetName + ': ОШИБКА — ' + e.message);
    }
  }

  // Итоговое сообщение
  var msg = 'Дата: ' + dateSheet + '\nОбновлено строк: ' + totalUpdated;
  if (log.length > 0) msg += '\n\n' + log.join('\n');
  if (warnings.length > 0) {
    msg += '\n\n--- ПРЕДУПРЕЖДЕНИЕ ---\nНе заполнен часовой пояс (GTM):\n' + warnings.join('\n');
  }
  ui.alert('Синхронизация завершена', msg, ui.ButtonSet.OK);
}

// ========== ТРЕКЕР API ==========

function trackerLogin_() {
  var r = UrlFetchApp.fetch(TRACKER_BASE + '/auth/login', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ email: TRACKER_EMAIL, password: TRACKER_PASSWORD }),
    muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) return null;
  return JSON.parse(r.getContentText()).data.accessToken;
}

function trackerQuery_(token, dateStr, timezone) {
  var allRows = [];
  var page = 1;
  while (true) {
    var r = UrlFetchApp.fetch(TRACKER_BASE + '/stats/query', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + token },
      payload: JSON.stringify({
        groups: ['day', 'cmp_user_name', 'user_country', 'cmp_offer_name'],
        metrics: ['clicks', 'pwa_installs', 'cpa_hold', 'cpa_accept', 'revenue'],
        filters: [],
        time: {
          from: dateStr + ' 00:00:00',
          to: dateStr + ' 23:59:59',
          timezone: timezone,
          preset: null
        },
        pagination: { page: page, limit: 500 },
        sort: { field: 'clicks', order: 'desc' }
      }),
      muteHttpExceptions: true
    });
    if (r.getResponseCode() !== 200) break;
    var data = JSON.parse(r.getContentText()).data.data;
    allRows = allRows.concat(data);
    if (data.length < 500) break;
    page++;
  }
  return allRows;
}

/** POSIX инверсия: +5 (UTC+5) → Etc/GMT-5 */
function gtmToTZ_(gtm) {
  var inv = -gtm;
  return inv >= 0 ? 'Etc/GMT+' + inv : 'Etc/GMT' + inv;
}

// ========== ПАРСИНГ ДАННЫХ ТРЕКЕРА ==========

/**
 * Извлекает название оффера из формата трекера "GEO | Offer | Network" → "Offer"
 * Название берётся как есть из трекера (без маппинга).
 */
function extractOffer_(trackerOfferName) {
  var parts = trackerOfferName.split('|');
  return parts.length >= 2 ? parts[1].trim() : trackerOfferName.trim();
}

/** Возвращает {trackerUserName: {geo: {offer: {clicks,installs,regs,deps,revenue}}}} */
function parseTrackerData_(rows) {
  var result = {};
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var buyer = (row.cmp_user_name || '').trim();
    var geo = (row.user_country || '').trim();
    var offerRaw = (row.cmp_offer_name || '').trim();
    if (!buyer || !geo || !offerRaw) continue;

    var offer = extractOffer_(offerRaw);
    var clicks = parseInt(row.clicks) || 0;
    var installs = parseInt(row.pwa_installs) || 0;
    var regs = parseInt(row.cpa_hold) || 0;
    var deps = parseInt(row.cpa_accept) || 0;
    var revenue = parseFloat(row.revenue) || 0;
    if (!clicks && !installs && !regs && !deps && !revenue) continue;

    if (!result[buyer]) result[buyer] = {};
    if (!result[buyer][geo]) result[buyer][geo] = {};
    if (!result[buyer][geo][offer]) {
      result[buyer][geo][offer] = { clicks: 0, installs: 0, regs: 0, deps: 0, revenue: 0 };
    }
    var m = result[buyer][geo][offer];
    m.clicks += clicks;
    m.installs += installs;
    m.regs += regs;
    m.deps += deps;
    m.revenue += revenue;
  }
  return result;
}

// ========== ВСПОМОГАТЕЛЬНЫЕ ==========

function isDate_(val) {
  if (val instanceof Date) return true;
  return /^\d{2}\.\d{2}\.\d{4}$/.test((val || '').toString().trim());
}

function toDateStr_(val, tz) {
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'dd.MM.yyyy');
  return (val || '').toString().trim();
}

function parseGTM_(val) {
  var s = (val || '').toString().trim();
  if (!s) return null;
  var n = parseInt(s);
  return isNaN(n) ? null : n;
}

function findDateRows_(values, tz) {
  var rows = [];
  for (var i = 2; i < values.length; i++) {
    if (isDate_(values[i][0])) {
      rows.push({ idx: i, dateStr: toDateStr_(values[i][0], tz) });
    }
  }
  return rows;
}

function countAccRows_(values, dateIdx) {
  var n = 0;
  for (var i = dateIdx + 1; i < values.length; i++) {
    if (isDate_(values[i][0])) break;
    n++;
  }
  return n;
}

/**
 * Собирает все ГЕО+Оффер для баера из ВСЕХ часовых поясов.
 * Метрики берутся из дефолтного TZ (потом перезаписываются по реальному GTM строки).
 */
function collectAllBuyerCombos_(trackerNames, tzData) {
  var combos = [];
  var seen = {};
  for (var g in tzData) {
    var parsed = tzData[g];
    for (var t = 0; t < trackerNames.length; t++) {
      var data = parsed[trackerNames[t]];
      if (!data) continue;
      for (var geo in data) {
        for (var offer in data[geo]) {
          var key = geo + '|' + offer;
          if (!seen[key]) {
            seen[key] = true;
            combos.push({ geo: geo, offer: offer });
          }
        }
      }
    }
  }
  combos.sort(function(a, b) {
    if (a.geo !== b.geo) return a.geo < b.geo ? -1 : 1;
    return a.offer < b.offer ? -1 : 1;
  });
  return combos;
}

/**
 * Получает метрики для баера+ГЕО+оффер из данных конкретного TZ.
 * Если в этом TZ нет — пробует дефолтный.
 */
function getMetrics_(trackerNames, tzData, gtm, geo, offer) {
  var tryGTMs = [gtm, DEFAULT_GTM];
  for (var g = 0; g < tryGTMs.length; g++) {
    var parsed = tzData[tryGTMs[g]];
    if (!parsed) continue;
    for (var t = 0; t < trackerNames.length; t++) {
      var d = parsed[trackerNames[t]];
      if (d && d[geo] && d[geo][offer]) return d[geo][offer];
    }
  }
  return null;
}

// ========== ФОРМУЛЫ ==========

function kFormula_(row) {
  return '=IF(A' + row + '="Агентский";E' + row + '*(1+0,08);E' + row + '*(1+0,04))';
}

/** Формулы M-Y для строки. roiKRow — номер строки чей K используется в ROI */
function myFormulas_(row, roiKRow) {
  return [
    '=IFERROR((E' + row + '/F' + row + ')*1000;0)',              // M: CPM
    '=IFERROR(E' + row + '/G' + row + ';0)',                      // N: CPC
    '=IFERROR(E' + row + '/H' + row + ';0)',                      // O
    '=IFERROR(E' + row + '/I' + row + ';0)',                      // P
    '=IFERROR(E' + row + '/J' + row + ';0)',                      // Q
    '=IFERROR((L' + row + '-K' + row + ')/K' + roiKRow + ';0)',  // R: ROI
    '=L' + row + '-K' + row,                                      // S: ВП
    '=IFERROR(H' + row + '/G' + row + ';0)',                      // T
    '=IFERROR(I' + row + '/G' + row + ';0)',                      // U
    '=IFERROR(J' + row + '/G' + row + ';0)',                      // V
    '=IFERROR(I' + row + '/H' + row + ';0)',                      // W
    '=IFERROR(J' + row + '/H' + row + ';0)',                      // X
    '=IFERROR(J' + row + '/I' + row + ';0)'                       // Y
  ];
}

/**
 * Формулы блока даты: строка даты + все аккаунты.
 * dateRow: 1-based, accCount: кол-во аккаунтов
 */
function setBlockFormulas_(ws, dateRow, accCount) {
  if (accCount <= 0) return;
  var firstAcc = dateRow + 1;
  var lastAcc = dateRow + accCount;

  // --- Строка даты: суммы E-J ---
  var sumF = [];
  ['E','F','G','H','I','J'].forEach(function(col) {
    sumF.push('=SUM(' + col + firstAcc + ':' + col + lastAcc + ')');
  });
  ws.getRange(dateRow, 5, 1, 6).setFormulas([sumF]);

  // K
  ws.getRange(dateRow, 11).setFormula(kFormula_(dateRow));
  // L: SUM доход
  ws.getRange(dateRow, 12).setFormula('=SUM(L' + firstAcc + ':L' + lastAcc + ')');
  // M-Y: ROI даты → свой K
  ws.getRange(dateRow, 13, 1, 13).setFormulas([myFormulas_(dateRow, dateRow)]);

  // --- Строки аккаунтов: ROI → K следующей строки ---
  for (var r = firstAcc; r <= lastAcc; r++) {
    ws.getRange(r, 11).setFormula(kFormula_(r));
    ws.getRange(r, 13, 1, 13).setFormulas([myFormulas_(r, r + 1)]);
  }
}

/** Месячная строка (строка 2): суммы всех дат */
function updateMonthRow_(ws, tz) {
  var values = ws.getDataRange().getValues();
  var dateRows = findDateRows_(values, tz);
  if (dateRows.length === 0) return;

  // E-J: сумма строк дат
  var formulas = [];
  ['E','F','G','H','I','J'].forEach(function(col) {
    var parts = [];
    for (var d = 0; d < dateRows.length; d++) parts.push(col + (dateRows[d].idx + 1));
    formulas.push('=' + parts.join('+'));
  });
  ws.getRange(2, 5, 1, 6).setFormulas([formulas]);

  // K
  ws.getRange(2, 11).setFormula(kFormula_(2));

  // L
  var lParts = [];
  for (var d = 0; d < dateRows.length; d++) lParts.push('L' + (dateRows[d].idx + 1));
  ws.getRange(2, 12).setFormula('=' + lParts.join('+'));

  // M-Y: ROI месяца → K3
  ws.getRange(2, 13, 1, 13).setFormulas([myFormulas_(2, 3)]);
}

// ========== ЗАПОЛНЕНИЕ ЛИСТА ==========

/**
 * Главная функция заполнения листа баера.
 * Скрипт НЕ пишет в A (Аккаунт) и B (GTM) — только читает.
 * Скрипт заполняет: C (ГЕО), D (Оффер), G-J (метрики), L (Доход).
 */
function fillSheet_(ws, trackerNames, tzData, dateSheetStr, dateObj, tz) {
  var result = { filled: 0, created: false, added: 0, removed: 0, emptyGTM: 0 };

  var values = ws.getDataRange().getValues();
  var dateRows = findDateRows_(values, tz);

  // Ищем строку с нужной датой
  var dateIdx = -1;
  for (var d = 0; d < dateRows.length; d++) {
    if (dateRows[d].dateStr === dateSheetStr) { dateIdx = dateRows[d].idx; break; }
  }

  // Все комбинации ГЕО+Оффер для этого баера
  var allCombos = collectAllBuyerCombos_(trackerNames, tzData);
  if (allCombos.length === 0) return result;

  if (dateIdx === -1) {
    // ===== СОЗДАЁМ НОВЫЙ БЛОК ДАТЫ =====
    return createDateBlock_(ws, trackerNames, tzData, allCombos, dateObj, tz);
  }

  // ===== ДАТА СУЩЕСТВУЕТ — ОБНОВЛЯЕМ =====
  return updateDateBlock_(ws, values, dateIdx, trackerNames, tzData, allCombos, tz, dateSheetStr);
}

/**
 * Создаёт новый блок даты. Не пишет A и B — только C, D, G-J, L.
 */
function createDateBlock_(ws, trackerNames, tzData, combos, dateObj, tz) {
  var result = { filled: 0, created: true, added: combos.length, removed: 0, emptyGTM: 0 };
  var totalRows = ws.getMaxRows();

  ws.insertRowsAfter(totalRows, 1 + combos.length);
  var dateRow = totalRows + 1;

  // Дата в A
  ws.getRange(dateRow, 1).setValue(dateObj);

  // Строки аккаунтов: C (ГЕО), D (Оффер), G-J, L
  // A и B — НЕ ТРОГАЕМ, баер заполнит сам
  for (var i = 0; i < combos.length; i++) {
    var accRow = dateRow + 1 + i;
    var c = combos[i];

    // C: ГЕО, D: Оффер
    ws.getRange(accRow, 3, 1, 2).setValues([[c.geo, c.offer]]);

    // Метрики по дефолтному TZ (GTM не заполнен, строка новая)
    var m = getMetrics_(trackerNames, tzData, DEFAULT_GTM, c.geo, c.offer);
    if (m) {
      ws.getRange(accRow, 7, 1, 4).setValues([[m.clicks, m.installs, m.regs, m.deps]]);
      ws.getRange(accRow, 12).setValue(m.revenue);
      result.filled++;
    }

    result.emptyGTM++; // новая строка — GTM пустой
  }

  setBlockFormulas_(ws, dateRow, combos.length);
  updateMonthRow_(ws, tz);
  return result;
}

/**
 * Обновляет существующий блок даты.
 * Читает GTM из столбца B каждой строки.
 * Если GTM пустой — использует дефолтный и считает предупреждение.
 */
function updateDateBlock_(ws, values, dateIdx, trackerNames, tzData, allCombos, tz, dateSheetStr) {
  var result = { filled: 0, created: false, added: 0, removed: 0, emptyGTM: 0 };
  var dateRow = dateIdx + 1;
  var accCount = countAccRows_(values, dateIdx);

  // Читаем существующие строки аккаунтов
  var existingAccs = [];
  for (var i = 0; i < accCount; i++) {
    var ri = dateIdx + 1 + i;
    existingAccs.push({
      rowIdx: ri,
      account: (values[ri][0] || '').toString().trim(), // A — только читаем
      gtm: parseGTM_(values[ri][1]),                     // B — только читаем
      geo: (values[ri][2] || '').toString().trim(),       // C
      offer: (values[ri][3] || '').toString().trim()      // D
    });
  }

  // 1. Обновляем существующие строки с совпадающим ГЕО+Оффер
  var comboUsed = {};
  var rowUsed = {};

  for (var c = 0; c < allCombos.length; c++) {
    for (var e = 0; e < existingAccs.length; e++) {
      if (rowUsed[e]) continue;
      if (existingAccs[e].geo === allCombos[c].geo && existingAccs[e].offer === allCombos[c].offer) {
        comboUsed[c] = true;
        rowUsed[e] = true;

        var rn = existingAccs[e].rowIdx + 1;
        var gtm = existingAccs[e].gtm;

        // Если GTM не заполнен — дефолтный + предупреждение
        if (gtm === null) {
          gtm = DEFAULT_GTM;
          result.emptyGTM++;
        }

        var m = getMetrics_(trackerNames, tzData, gtm, allCombos[c].geo, allCombos[c].offer);
        if (m) {
          ws.getRange(rn, 7, 1, 4).setValues([[m.clicks, m.installs, m.regs, m.deps]]);
          ws.getRange(rn, 12).setValue(m.revenue);
          result.filled++;
        }
        break;
      }
    }
  }

  // 2. Новые комбинации → пустые строки или вставка
  var newCombos = [];
  for (var c = 0; c < allCombos.length; c++) {
    if (!comboUsed[c]) newCombos.push(allCombos[c]);
  }

  // Пустые строки (не обновлены, нет ГЕО и Оффера)
  var emptyRowIdxs = [];
  for (var e = 0; e < existingAccs.length; e++) {
    if (!rowUsed[e] && !existingAccs[e].geo && !existingAccs[e].offer) {
      emptyRowIdxs.push(existingAccs[e].rowIdx);
    }
  }

  // Заполняем новые в пустые строки (пишем только C, D, G-J, L — НЕ A, B)
  var emptyUsed = 0;
  for (var n = 0; n < newCombos.length && emptyUsed < emptyRowIdxs.length; n++, emptyUsed++) {
    var rn = emptyRowIdxs[emptyUsed] + 1;
    var nc = newCombos[n];

    ws.getRange(rn, 3, 1, 2).setValues([[nc.geo, nc.offer]]); // C, D

    var gtm = parseGTM_(values[emptyRowIdxs[emptyUsed]][1]); // читаем B
    if (gtm === null) { gtm = DEFAULT_GTM; result.emptyGTM++; }

    var m = getMetrics_(trackerNames, tzData, gtm, nc.geo, nc.offer);
    if (m) {
      ws.getRange(rn, 7, 1, 4).setValues([[m.clicks, m.installs, m.regs, m.deps]]);
      ws.getRange(rn, 12).setValue(m.revenue);
      result.filled++;
    }
  }

  // Оставшиеся новые — вставляем строки (A и B оставляем пустыми)
  var unplaced = [];
  for (var n = emptyUsed; n < newCombos.length; n++) unplaced.push(newCombos[n]);

  if (unplaced.length > 0) {
    var insertAfterRow = dateRow + accCount;
    ws.insertRowsAfter(insertAfterRow, unplaced.length);
    result.added = unplaced.length;

    for (var i = 0; i < unplaced.length; i++) {
      var rn = insertAfterRow + 1 + i;
      var uc = unplaced[i];

      ws.getRange(rn, 3, 1, 2).setValues([[uc.geo, uc.offer]]); // C, D — только ГЕО и Оффер

      var m = getMetrics_(trackerNames, tzData, DEFAULT_GTM, uc.geo, uc.offer);
      if (m) {
        ws.getRange(rn, 7, 1, 4).setValues([[m.clicks, m.installs, m.regs, m.deps]]);
        ws.getRange(rn, 12).setValue(m.revenue);
        result.filled++;
      }
      result.emptyGTM++; // новая вставленная строка — GTM пустой
    }
  }

  // 3. Удаляем оставшиеся пустые строки
  var rowsToDelete = [];
  for (var i = emptyUsed; i < emptyRowIdxs.length; i++) {
    rowsToDelete.push(emptyRowIdxs[i] + 1);
  }
  rowsToDelete.sort(function(a, b) { return b - a; });
  for (var i = 0; i < rowsToDelete.length; i++) {
    ws.deleteRow(rowsToDelete[i]);
    result.removed++;
  }

  // 4. Пересчитываем формулы
  var newValues = ws.getDataRange().getValues();
  var newDateRows = findDateRows_(newValues, tz);
  for (var d = 0; d < newDateRows.length; d++) {
    if (newDateRows[d].dateStr === dateSheetStr) {
      var newDateRow = newDateRows[d].idx + 1;
      var newAccCount = countAccRows_(newValues, newDateRows[d].idx);
      setBlockFormulas_(ws, newDateRow, newAccCount);
      break;
    }
  }

  updateMonthRow_(ws, tz);
  return result;
}
