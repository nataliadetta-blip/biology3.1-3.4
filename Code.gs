/**
 * 2027 — MY YEAR, MY GROWTH, MY JOURNEY
 * Multi-tab Google Sheets database backend
 *
 * Compatible with the current index.html cloud module:
 * GET  ?userId=<id>
 * POST { userId: "...", payload: <complete planner state> }
 *
 * Run setupDatabase() once from the Apps Script editor.
 */

var PLANNER_DB = {
  NAME: '2027 Digital Life Planner DB',
  PROPERTY_KEY: 'SPREADSHEET_ID',
  LEGACY_SHEET: 'PlannerData',
  RECORD_HEADERS: ['userId', 'recordId', 'title', 'category', 'date', 'status', 'dataJson', 'updatedAt'],
  SETTINGS_HEADERS: ['userId', 'settingKey', 'valueJson', 'updatedAt'],
  SINGLETON_HEADERS: ['userId', 'dataJson', 'updatedAt']
};

// Every collection is stored in its own sheet. Object maps use their object key
// as recordId (for example, dailyData uses 2027-01-01).
var PLANNER_MODULES = [
  { stateKey: 'events', sheet: 'CalendarEvents', kind: 'collection' },
  { stateKey: 'dailyData', sheet: 'DailyPlanner', kind: 'map' },
  { stateKey: 'monthlyNotes', sheet: 'MonthlyPlanner', kind: 'map' },
  { stateKey: 'goals', sheet: 'Goals', kind: 'collection' },
  { stateKey: 'visionBoard', sheet: 'VisionBoard', kind: 'collection' },
  { stateKey: 'habits', sheet: 'Habits', kind: 'collection' },
  { stateKey: 'tasks', sheet: 'TaskManager', kind: 'collection' },
  { stateKey: 'projects', sheet: 'ProjectPlanner', kind: 'collection' },
  { stateKey: 'learning', sheet: 'LearningGrowth', kind: 'collection' },
  { stateKey: 'journal', sheet: 'JournalMemories', kind: 'collection' },
  { stateKey: 'books', sheet: 'BooksReading', kind: 'collection' },
  { stateKey: 'travel', sheet: 'TravelPlanner', kind: 'collection' },
  { stateKey: 'wishlist', sheet: 'Wishlist', kind: 'collection' }
];

var PLANNER_SINGLETONS = [
  { stateKey: 'profile', sheet: 'Profile' },
  { stateKey: 'weekly', sheet: 'WeeklyPlanner' },
  { stateKey: 'yearly', sheet: 'YearlyOverview' },
  { stateKey: 'wellness', sheet: 'HealthWellness' }
];

function doGet(e) {
  try {
    // Preserve HTML-service hosting if the script is also used to serve index.html.
    if (!e || !e.parameter || !e.parameter.userId) {
      return HtmlService.createHtmlOutputFromFile('index')
        .setTitle('2027 — My Year, My Growth, My Journey')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
    var userId = cleanUserId_(e.parameter.userId);
    var loaded = loadPlannerState_(userId);
    return jsonOutput_({ ok: true, found: loaded.found, payload: loaded.payload, updatedAt: loaded.updatedAt });
  } catch (err) {
    return jsonOutput_({ ok: false, error: errorMessage_(err) });
  }
}

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var request = JSON.parse(raw);
    var userId = cleanUserId_(request.userId);
    if (!request.payload || typeof request.payload !== 'object' || Array.isArray(request.payload)) {
      throw new Error('Planner payload is missing or invalid.');
    }
    var result = savePlannerState_(userId, request.payload);
    return jsonOutput_({ ok: true, userId: userId, updatedAt: result.updatedAt, message: 'Planner data saved.' });
  } catch (err) {
    return jsonOutput_({ ok: false, error: errorMessage_(err) });
  }
}

/** Creates/repairs all module tabs and migrates old PlannerData JSON rows. */
function setupDatabase() {
  var ss = getDatabase_();
  ensureSheet_(ss, 'PlannerSettings', PLANNER_DB.SETTINGS_HEADERS);
  PLANNER_SINGLETONS.forEach(function (m) { ensureSheet_(ss, m.sheet, PLANNER_DB.SINGLETON_HEADERS); });
  ensureSheet_(ss, 'FinanceSettings', PLANNER_DB.SINGLETON_HEADERS);
  PLANNER_MODULES.forEach(function (m) { ensureSheet_(ss, m.sheet, PLANNER_DB.RECORD_HEADERS); });
  ensureSheet_(ss, 'FinanceTransactions', PLANNER_DB.RECORD_HEADERS);
  ensureSheet_(ss, 'PlannerOtherData', PLANNER_DB.RECORD_HEADERS);
  migrateLegacyPlannerData_(ss);
  SpreadsheetApp.flush();
  return { ok: true, spreadsheetUrl: ss.getUrl(), tabs: ss.getSheets().map(function (s) { return s.getName(); }) };
}

function getDatabase_() {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(PLANNER_DB.PROPERTY_KEY);
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (err) {
      // Continue to active/create only if the saved ID is no longer accessible.
    }
  }
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    props.setProperty(PLANNER_DB.PROPERTY_KEY, active.getId());
    return active;
  }
  var created = SpreadsheetApp.create(PLANNER_DB.NAME);
  props.setProperty(PLANNER_DB.PROPERTY_KEY, created.getId());
  return created;
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    var existing = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length)).getValues()[0];
    var missing = headers.filter(function (h) { return existing.indexOf(h) === -1; });
    if (missing.length) {
      sh.getRange(1, sh.getLastColumn() + 1, 1, missing.length).setValues([missing]);
    }
  }
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#F8DDE5');
  return sh;
}

function cleanUserId_(value) {
  var id = String(value || 'default_user').trim();
  if (!id) id = 'default_user';
  if (id.length > 180) throw new Error('userId is too long.');
  return id;
}

function savePlannerState_(userId, state) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = getDatabase_();
    ensureAllSheets_(ss);
    var now = new Date();

    // Small scalar values are kept in PlannerSettings.
    upsertSettings_(ss.getSheetByName('PlannerSettings'), userId, {
      selectedDate: state.selectedDate,
      calendarMonth: state.calendarMonth,
      futureLetter: state.futureLetter
    }, now);

    PLANNER_SINGLETONS.forEach(function (m) {
      upsertSingleton_(ss.getSheetByName(m.sheet), userId, state[m.stateKey], now);
    });

    // Finance is split into preferences/settings and transaction records.
    var finance = state.finance && typeof state.finance === 'object' ? state.finance : {};
    var financeSettings = {};
    Object.keys(finance).forEach(function (key) {
      if (key !== 'transactions') financeSettings[key] = finance[key];
    });
    upsertSingleton_(ss.getSheetByName('FinanceSettings'), userId, financeSettings, now);
    replaceRecordsForUser_(ss.getSheetByName('FinanceTransactions'), userId,
      Array.isArray(finance.transactions) ? finance.transactions : [], now);

    var known = ['profile', 'selectedDate', 'calendarMonth', 'futureLetter', 'finance'];
    PLANNER_SINGLETONS.forEach(function (m) { known.push(m.stateKey); });
    PLANNER_MODULES.forEach(function (m) { known.push(m.stateKey); });

    PLANNER_MODULES.forEach(function (m) {
      var value = state[m.stateKey];
      if (m.kind === 'map') {
        replaceMapForUser_(ss.getSheetByName(m.sheet), userId, value && typeof value === 'object' ? value : {}, now);
      } else {
        replaceRecordsForUser_(ss.getSheetByName(m.sheet), userId, Array.isArray(value) ? value : [], now);
      }
    });

    // Preserve any future frontend state fields that this backend does not yet know.
    var other = {};
    Object.keys(state).forEach(function (key) { if (known.indexOf(key) === -1) other[key] = state[key]; });
    upsertOtherData_(ss.getSheetByName('PlannerOtherData'), userId, other, now);

    SpreadsheetApp.flush();
    return { updatedAt: now.toISOString() };
  } finally {
    lock.releaseLock();
  }
}

function loadPlannerState_(userId) {
  var ss = getDatabase_();
  ensureAllSheets_(ss);
  var payload = {};
  var found = false;
  var latest = '';

  var settings = readSettings_(ss.getSheetByName('PlannerSettings'), userId);
  Object.keys(settings.data).forEach(function (key) { payload[key] = settings.data[key]; });
  if (settings.found) found = true;
  if (settings.updatedAt) latest = settings.updatedAt;

  PLANNER_SINGLETONS.forEach(function (m) {
    var result = readSingleton_(ss.getSheetByName(m.sheet), userId);
    if (result.found) { payload[m.stateKey] = result.data; found = true; }
    if (result.updatedAt && result.updatedAt > latest) latest = result.updatedAt;
  });

  var finance = readSingleton_(ss.getSheetByName('FinanceSettings'), userId);
  var transactions = readRecords_(ss.getSheetByName('FinanceTransactions'), userId);
  if (finance.found || transactions.found) {
    payload.finance = finance.found && finance.data ? finance.data : {};
    payload.finance.transactions = transactions.records;
    found = true;
  }
  if (finance.updatedAt && finance.updatedAt > latest) latest = finance.updatedAt;
  if (transactions.updatedAt && transactions.updatedAt > latest) latest = transactions.updatedAt;

  PLANNER_MODULES.forEach(function (m) {
    var result = m.kind === 'map'
      ? readMap_(ss.getSheetByName(m.sheet), userId)
      : readRecords_(ss.getSheetByName(m.sheet), userId);
    if (result.found) {
      payload[m.stateKey] = m.kind === 'map' ? result.data : result.records;
      found = true;
    }
    if (result.updatedAt && result.updatedAt > latest) latest = result.updatedAt;
  });

  var other = readOtherData_(ss.getSheetByName('PlannerOtherData'), userId);
  if (other.found) {
    Object.keys(other.data).forEach(function (key) { payload[key] = other.data[key]; });
    found = true;
  }
  if (other.updatedAt && other.updatedAt > latest) latest = other.updatedAt;

  // Backward compatibility: if normalized tabs are empty, read the original JSON row.
  if (!found) {
    var legacy = readLegacyState_(ss, userId);
    if (legacy.found) {
      payload = legacy.payload;
      found = true;
      latest = legacy.updatedAt || latest;
    }
  }
  return { found: found, payload: found ? payload : null, updatedAt: latest || null };
}

function ensureAllSheets_(ss) {
  ensureSheet_(ss, 'PlannerSettings', PLANNER_DB.SETTINGS_HEADERS);
  PLANNER_SINGLETONS.forEach(function (m) { ensureSheet_(ss, m.sheet, PLANNER_DB.SINGLETON_HEADERS); });
  ensureSheet_(ss, 'FinanceSettings', PLANNER_DB.SINGLETON_HEADERS);
  PLANNER_MODULES.forEach(function (m) { ensureSheet_(ss, m.sheet, PLANNER_DB.RECORD_HEADERS); });
  ensureSheet_(ss, 'FinanceTransactions', PLANNER_DB.RECORD_HEADERS);
  ensureSheet_(ss, 'PlannerOtherData', PLANNER_DB.RECORD_HEADERS);
}

function upsertSettings_(sheet, userId, values, now) {
  Object.keys(values).forEach(function (key) {
    var rows = sheet.getDataRange().getValues();
    var row = -1;
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === userId && String(rows[i][1]) === key) { row = i + 1; break; }
    }
    var out = [userId, key, JSON.stringify(values[key] === undefined ? null : values[key]), now];
    if (row > 0) sheet.getRange(row, 1, 1, 4).setValues([out]); else sheet.appendRow(out);
  });
}

function readSettings_(sheet, userId) {
  var result = { data: {}, found: false, updatedAt: '' };
  if (sheet.getLastRow() < 2) return result;
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== userId) continue;
    result.data[String(rows[i][1])] = parseJson_(rows[i][2], null);
    result.found = true;
    result.updatedAt = laterDate_(result.updatedAt, rows[i][3]);
  }
  return result;
}

function upsertSingleton_(sheet, userId, value, now) {
  if (value === undefined) return;
  var rows = sheet.getDataRange().getValues();
  var json = JSON.stringify(value);
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userId) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([[userId, json, now]]);
      return;
    }
  }
  sheet.appendRow([userId, json, now]);
}

function readSingleton_(sheet, userId) {
  if (sheet.getLastRow() < 2) return { found: false, data: null, updatedAt: '' };
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userId) return { found: true, data: parseJson_(rows[i][1], null), updatedAt: dateString_(rows[i][2]) };
  }
  return { found: false, data: null, updatedAt: '' };
}

function replaceRecordsForUser_(sheet, userId, records, now) {
  deleteUserRows_(sheet, userId);
  if (!records.length) return;
  var rows = records.map(function (item, index) {
    var record = item && typeof item === 'object' ? item : { value: item };
    return [userId, recordId_(record, index), displayValue_(record.title || record.name || record.destination || record.text || record.desc), displayValue_(record.category || record.type), displayValue_(record.date || record.start || record.targetDate), displayValue_(record.status || (record.done ? 'Done' : '')), JSON.stringify(item), now];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, PLANNER_DB.RECORD_HEADERS.length).setValues(rows);
}

function replaceMapForUser_(sheet, userId, map, now) {
  deleteUserRows_(sheet, userId);
  var keys = Object.keys(map || {});
  if (!keys.length) return;
  var rows = keys.map(function (key) {
    var item = map[key];
    var record = item && typeof item === 'object' ? item : { value: item };
    return [userId, key, displayValue_(record.title || record.name || record.text), displayValue_(record.category || record.type), key, displayValue_(record.status || ''), JSON.stringify(item), now];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, PLANNER_DB.RECORD_HEADERS.length).setValues(rows);
}

function deleteUserRows_(sheet, userId) {
  if (sheet.getLastRow() < 2) return;
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (var i = values.length - 1; i >= 0; i--) {
    if (String(values[i][0]) === userId) sheet.deleteRow(i + 2);
  }
}

function readRecords_(sheet, userId) {
  var records = [];
  var latest = '';
  if (sheet.getLastRow() < 2) return { found: false, records: records, updatedAt: latest };
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== userId) continue;
    records.push(parseJson_(rows[i][6], {}));
    latest = laterDate_(latest, rows[i][7]);
  }
  return { found: records.length > 0, records: records, updatedAt: latest };
}

function readMap_(sheet, userId) {
  var data = {};
  var latest = '';
  if (sheet.getLastRow() < 2) return { found: false, data: data, updatedAt: latest };
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== userId) continue;
    data[String(rows[i][1])] = parseJson_(rows[i][6], null);
    latest = laterDate_(latest, rows[i][7]);
  }
  return { found: Object.keys(data).length > 0, data: data, updatedAt: latest };
}

function upsertOtherData_(sheet, userId, data, now) {
  deleteUserRows_(sheet, userId);
  Object.keys(data).forEach(function (key) {
    sheet.appendRow([userId, key, key, 'Other', '', '', JSON.stringify(data[key]), now]);
  });
}

function readOtherData_(sheet, userId) {
  var data = {};
  var latest = '';
  if (sheet.getLastRow() < 2) return { found: false, data: data, updatedAt: latest };
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== userId) continue;
    data[String(rows[i][1])] = parseJson_(rows[i][6], null);
    latest = laterDate_(latest, rows[i][7]);
  }
  return { found: Object.keys(data).length > 0, data: data, updatedAt: latest };
}

function recordId_(record, index) {
  return String(record.id || record.date || record.title || record.name || ('record_' + (index + 1)));
}
function displayValue_(value) { return value === undefined || value === null ? '' : String(value).slice(0, 500); }
function parseJson_(value, fallback) { try { return JSON.parse(String(value)); } catch (err) { return fallback; } }
function dateString_(value) { return value instanceof Date ? value.toISOString() : String(value || ''); }
function laterDate_(a, b) { var x = dateString_(a), y = dateString_(b); return y > x ? y : x; }
function errorMessage_(err) { return err && err.message ? err.message : String(err); }
function jsonOutput_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

/** Reads old PlannerData rows in the format userId | payload | updatedAt. */
function readLegacyState_(ss, userId) {
  var sh = ss.getSheetByName(PLANNER_DB.LEGACY_SHEET);
  if (!sh || sh.getLastRow() < 2) return { found: false, payload: null, updatedAt: '' };
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userId && rows[i][1]) {
      var parsed = parseJson_(rows[i][1], null);
      if (parsed && typeof parsed === 'object') return { found: true, payload: parsed, updatedAt: dateString_(rows[i][2]) };
    }
  }
  return { found: false, payload: null, updatedAt: '' };
}

/** One-time migration of legacy JSON rows into the new module tabs. Safe to rerun. */
function migrateLegacyPlannerData_(ss) {
  var legacy = ss.getSheetByName(PLANNER_DB.LEGACY_SHEET);
  if (!legacy || legacy.getLastRow() < 2) return;
  var rows = legacy.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var userId = String(rows[i][0] || '').trim();
    if (!userId || !rows[i][1]) continue;
    var current = loadPlannerState_(userId);
    // Do not overwrite data already present in the normalized tabs.
    if (current.found) continue;
    var payload = parseJson_(rows[i][1], null);
    if (payload && typeof payload === 'object') savePlannerState_(userId, payload);
  }
}

/** Utility: run this to see which spreadsheet and tabs the backend is using. */
function inspectDatabase() {
  var ss = getDatabase_();
  return { id: ss.getId(), name: ss.getName(), url: ss.getUrl(), tabs: ss.getSheets().map(function (s) { return { name: s.getName(), rows: s.getLastRow(), columns: s.getLastColumn() }; }) };
}
