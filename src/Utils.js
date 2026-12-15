function normalizeHeader(header) {
  return String(header || '').replace(/[\s\u3000\r\n]+/g, '').trim();
}

function normalizeCampName(name) {
  return String(name || '').replace(/[\s\u3000_＿\-–—]+/g, '').trim().toLowerCase();
}

function normalizeStatus(status) {
  const value = normalizeHeader(status);
  if (value === '候補') return STATUS.WAITLIST;
  if (value === '正取遞補' || value === '正取(遞補)' || value === '遞補錄取') return STATUS.PROMOTED;
  return String(status || '').trim();
}

function getColumnIndexByAliases(headers, aliases) {
  const normalizedHeaders = headers.map(normalizeHeader);
  const normalizedAliases = aliases.map(normalizeHeader);
  for (let i = 0; i < normalizedHeaders.length; i++) {
    if (normalizedAliases.indexOf(normalizedHeaders[i]) !== -1) return i + 1;
  }
  return 0;
}

function getIdLast5(value) {
  const raw = String(value == null ? '' : value).trim().replace(/\s+/g, '');
  if (!raw) return '';
  return raw.slice(-5).padStart(5, '0');
}

function cleanPhone(value) {
  let phone = String(value == null ? '' : value).replace(/[-\s\u3000]/g, '').trim();
  if (/^9\d{8}$/.test(phone)) phone = '0' + phone;
  return phone;
}

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function isSystemSheet(sheetName) {
  if (SYSTEM_SHEET_NAMES.indexOf(sheetName) !== -1) return true;
  if (/^公告用名單/.test(sheetName)) return true;
  if (/^學校用名單/.test(sheetName)) return true;
  if (/^匯入表/.test(sheetName)) return true;
  if (/^舊(取消報名|遞補確認)表單回應/.test(sheetName)) return true;
  if (sheetName === '表單連結' || sheetName === '自動測試紀錄' || sheetName === '報名表單回應') return true;
  return false;
}

function getSs() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet(name, headers) {
  const ss = getSs();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (headers && headers.length) ensureHeaders(sheet, headers);
  return sheet;
}

function getHeaders(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  return sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
}

function getHeaderMap(sheet) {
  const headers = getHeaders(sheet);
  const map = {};
  headers.forEach(function(header, index) {
    const normalized = normalizeHeader(header);
    if (normalized && !map[normalized]) map[normalized] = index + 1;
  });
  return map;
}

function ensureHeaders(sheet, headers) {
  if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).isBlank()) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return;
  }
  headers.forEach(function(header) {
    ensureColumn(sheet, header);
  });
}

function ensureColumn(sheet, columnName) {
  const headers = getHeaders(sheet);
  const index = getColumnIndexByAliases(headers, getAliasesForColumn_(columnName));
  if (index) return index;
  const newIndex = headers.length + 1;
  sheet.getRange(1, newIndex).setValue(columnName);
  return newIndex;
}

function getAliasesForColumn_(columnName) {
  const map = {
    '工作表名稱': HEADER_ALIASES.sheetName,
    '營隊名稱': HEADER_ALIASES.sheetName,
    '名稱': HEADER_ALIASES.courseName,
    '課程名稱': HEADER_ALIASES.courseName,
    '課程類別': HEADER_ALIASES.courseCategory,
    '時間': HEADER_ALIASES.date,
    '地點': HEADER_ALIASES.location,
    '學校所在區域': HEADER_ALIASES.schoolDistrict,
    '優先錄取區域': HEADER_ALIASES.priorityDistricts,
    '活動地點': HEADER_ALIASES.activityLocation,
    '上課教室': HEADER_ALIASES.classroom,
    '目前人數': HEADER_ALIASES.count,
    '正取名額': HEADER_ALIASES.acceptedQuota,
    '備取名額': HEADER_ALIASES.waitlistQuota,
    '是否開放報名': HEADER_ALIASES.open,
    '表單課程關鍵字': HEADER_ALIASES.keyword,
    '對象': HEADER_ALIASES.audience,
    '聯絡人': HEADER_ALIASES.contact,
    '承辦學校': HEADER_ALIASES.organizerSchool,
    '鄉鎮區': HEADER_ALIASES.studentDistrict,
    '學校': HEADER_ALIASES.studentSchool,
    '年級': HEADER_ALIASES.grade,
    '姓名': HEADER_ALIASES.studentName,
    '家長姓名': HEADER_ALIASES.parentName,
    '聯絡電話': HEADER_ALIASES.phone,
    '身分證號': HEADER_ALIASES.idNumber,
    '身份證號': HEADER_ALIASES.idNumber,
    '身分證後五碼': HEADER_ALIASES.idLast5,
    'Email': HEADER_ALIASES.email,
    'EMail': HEADER_ALIASES.email,
    '新增日期': HEADER_ALIASES.addedAt,
    '錄取狀態': HEADER_ALIASES.status,
    '通知狀態': HEADER_ALIASES.noticeStatus,
    '取消狀態': HEADER_ALIASES.cancelStatus,
    '取消時間': HEADER_ALIASES.cancelTime,
    '遞補來源': HEADER_ALIASES.promoteSource,
    '備註': HEADER_ALIASES.note,
    '已處理': HEADER_ALIASES.processed,
    '處理結果': HEADER_ALIASES.result,
    '是否確認參加': HEADER_ALIASES.confirmJoin,
    '葷素': ['葷素', '童素']
  };
  return [columnName].concat(map[columnName] || []);
}

function readRowsAsObjects(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).map(function(row, offset) {
    const obj = {_row: offset + 2, _values: row};
    headers.forEach(function(header, index) {
      obj[normalizeHeader(header)] = row[index];
    });
    return obj;
  });
}

function safeSheetName(name) {
  let safe = String(name || '營隊').replace(/[\\\/\?\*\[\]\:]/g, '').trim();
  if (!safe) safe = '營隊';
  return safe.substring(0, 99);
}

function uniqueSheetName(baseName) {
  const ss = getSs();
  let name = safeSheetName(baseName);
  let candidate = name;
  let counter = 2;
  while (ss.getSheetByName(candidate)) {
    const suffix = '_' + counter++;
    candidate = name.substring(0, 99 - suffix.length) + suffix;
  }
  return candidate;
}

function sanitizeFileName(name) {
  return String(name || '未命名').replace(/[\\\/\?\*\[\]\:<>|"]/g, '').substring(0, 120);
}

function timestampString(date) {
  return Utilities.formatDate(date || new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
}

function formatTaiwanDate(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy/M/d');
  }
  return String(value);
}

function appendRows(sheet, rows) {
  if (!rows.length) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function setColumnTextFormat(sheet, columnIndexes) {
  columnIndexes.forEach(function(columnIndex) {
    if (columnIndex > 0) sheet.getRange(1, columnIndex, Math.max(sheet.getMaxRows(), 1), 1).setNumberFormat('@');
  });
}

function getCellByAlias(rowObject, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const value = rowObject[normalizeHeader(aliases[i])];
    if (value !== undefined && value !== '') return value;
  }
  return '';
}

function maskName(name) {
  const value = String(name || '').trim();
  if (value.length <= 1) return value;
  if (value.length === 2) return value.charAt(0) + 'O';
  return value.charAt(0) + 'O'.repeat(value.length - 2) + value.charAt(value.length - 1);
}

function appendMailLog(log) {
  const sheet = getOrCreateSheet(SHEET_NAMES.MAIL_LOG, MAIL_LOG_HEADERS);
  sheet.appendRow([
    log.sentAt || new Date(),
    log.campName || '',
    log.studentName || '',
    log.email || '',
    log.type || '',
    log.status || '',
    log.error || ''
  ]);
}

function markFormRowHandled(sheet, rowIndex, result) {
  const processedCol = ensureColumn(sheet, '已處理');
  const resultCol = ensureColumn(sheet, '處理結果');
  sheet.getRange(rowIndex, processedCol).setValue(result === '已處理' ? '已處理' : '');
  sheet.getRange(rowIndex, resultCol).setValue(result || '已處理');
}

// 從選單執行時跳出對話框；從 Apps Script 編輯器直接執行時沒有試算表介面，
// getUi() 會拋出錯誤，改用試算表右下角提示並寫入執行紀錄，避免整個流程最後報錯。
function notifyUser_(title, message) {
  try {
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    Logger.log(title + '\n' + message);
    try {
      SpreadsheetApp.getActive().toast(String(message).slice(0, 200), title, 15);
    } catch (ignored) {}
  }
}
