function renameManagementFormResponseSheets() {
  const ss = getSs();
  const targets = {
    cancel: '\u53d6\u6d88\u5831\u540d\u8868\u55ae\u56de\u61c9',
    confirm: '\u905e\u88dc\u78ba\u8a8d\u8868\u55ae\u56de\u61c9'
  };
  const result = {cancel: '', confirm: ''};
  const camps = new Set(getCourseRecords_().map(function(course) { return course.sheetName; }));
  const active = {cancel: false, confirm: false};

  ss.getSheets().forEach(function(sheet) {
    if (camps.has(sheet.getName()) || sheet.getName() === SHEET_NAMES.CANCEL_LOG) return;
    if (isArchivedManagementResponseSheet_(sheet)) {
      hideSheetIfPossible_(sheet);
      return;
    }
    const kind = detectManagementResponseSheetKind_(sheet);
    if (!kind) return;
    const targetName = targets[kind];
    const existingTarget = ss.getSheetByName(targetName);
    if (active[kind] || (existingTarget && existingTarget.getSheetId() !== sheet.getSheetId())) {
      archiveManagementResponseSheet_(sheet, kind);
      return;
    }
    if (sheet.getName() !== targetName) {
      renameSheetPreservingExisting_(sheet, targetName);
    }
    ensureManagementResponseColumns_(sheet, kind);
    active[kind] = true;
    result[kind] = sheet.getName();
  });

  SpreadsheetApp.getActive().toast(
    '\u8868\u55ae\u56de\u61c9\u5206\u9801\u5df2\u6574\u7406\uff1a' +
    (result.cancel || '\u672a\u627e\u5230\u53d6\u6d88\u8868\u55ae') + ' / ' +
    (result.confirm || '\u672a\u627e\u5230\u905e\u88dc\u78ba\u8a8d\u8868\u55ae')
  );
  return result;
}

function detectManagementResponseSheetKind_(sheet) {
  if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return '';
  if (isArchivedManagementResponseSheet_(sheet)) return '';
  if (!isFormResponseSheetCandidate_(sheet)) return '';
  const name = normalizeResponseText_(sheet.getName());
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(normalizeResponseText_);
  const headerText = headers.join('|');
  // 報名表單（含年級欄）不是取消／遞補確認表單
  if (headerText.indexOf('\u5e74\u7d1a') !== -1) return '';

  if (name.indexOf('\u905e\u88dc') !== -1 || name.indexOf('\u78ba\u8a8d') !== -1) return 'confirm';
  if (name.indexOf('\u53d6\u6d88') !== -1) return 'cancel';
  if (headerText.indexOf('\u662f\u5426\u9858\u610f\u53c3\u52a0') !== -1) return 'confirm';
  if (headerText.indexOf('\u5bb6\u9577\u59d3\u540d') !== -1 || headerText.indexOf('\u5bb6\u9577\u96fb\u8a71') !== -1) return 'cancel';
  return '';
}

// 只把「真正的表單回應分頁」納入整理：
// 已是目標名稱、名稱為 Google 表單預設回應分頁（表單回覆 N／Form Responses N），或已連結表單者。
// 營隊工作表、取消紀錄、報名表單回應等分頁雖含「家長姓名」或「取消」字樣，也不可被改名或隱藏。
function isFormResponseSheetCandidate_(sheet) {
  const rawName = sheet.getName();
  if (rawName === '\u53d6\u6d88\u5831\u540d\u8868\u55ae\u56de\u61c9' || rawName === '\u905e\u88dc\u78ba\u8a8d\u8868\u55ae\u56de\u61c9') return true;
  if (isSystemSheet(rawName)) return false;
  const courseSheetNames = getCourseRecords_().map(function(course) { return course.sheetName; });
  if (courseSheetNames.indexOf(rawName) !== -1) return false;
  const name = normalizeResponseText_(rawName);
  if (/^(\u8868\u55ae\u56de\u8986|\u8868\u55ae\u56de\u61c9|FormResponses|Form_Responses)/i.test(name)) return true;
  try {
    return Boolean(sheet.getFormUrl());
  } catch (error) {
    return false;
  }
}

function renameSheetPreservingExisting_(sheet, targetName) {
  const ss = getSs();
  const existing = ss.getSheetByName(targetName);
  if (existing && existing.getSheetId() !== sheet.getSheetId()) {
    const kind = detectManagementResponseSheetKind_(existing);
    if (!kind || getCourseBySheetName_(targetName)) throw new Error('工作表名稱衝突：' + targetName);
    archiveManagementResponseSheet_(existing, kind);
  }
  sheet.setName(targetName);
}

function archiveManagementResponseSheet_(sheet, kind) {
  const prefix = kind === 'confirm'
    ? '\u820a\u905e\u88dc\u78ba\u8a8d\u8868\u55ae\u56de\u61c9'
    : '\u820a\u53d6\u6d88\u5831\u540d\u8868\u55ae\u56de\u61c9';
  sheet.setName(uniqueResponseArchiveName_(prefix));
  hideSheetIfPossible_(sheet);
}

function uniqueResponseArchiveName_(prefix) {
  const ss = getSs();
  let base = safeSheetName(prefix + '_' + timestampString());
  let name = base;
  let counter = 2;
  while (ss.getSheetByName(name)) {
    name = safeSheetName(base + '_' + counter++);
  }
  return name;
}

function isArchivedManagementResponseSheet_(sheet) {
  const name = sheet.getName();
  return /^舊(取消報名|遞補確認)表單回應_/.test(name);
}

function hideSheetIfPossible_(sheet) {
  try {
    if (getSs().getSheets().length > 1) sheet.hideSheet();
  } catch (error) {
    Logger.log('\u96b1\u85cf\u820a\u8868\u55ae\u56de\u61c9\u5206\u9801\u5931\u6557\uff1a' + error.message);
  }
}

function ensureManagementResponseColumns_(sheet, kind) {
  const cancelHeaders = [
    '\u6642\u9593\u6233\u8a18',
    '\u96fb\u5b50\u90f5\u4ef6\u5730\u5740',
    '\u71df\u968a\u540d\u7a31',
    '\u59d3\u540d',
    '\u8eab\u5206\u8b49\u5f8c\u4e94\u78bc',
    '\u5bb6\u9577\u59d3\u540d',
    '\u5bb6\u9577\u96fb\u8a71',
    '\u5df2\u8655\u7406',
    '\u8655\u7406\u7d50\u679c'
  ];
  const confirmHeaders = [
    '\u6642\u9593\u6233\u8a18',
    '\u96fb\u5b50\u90f5\u4ef6\u5730\u5740',
    '\u71df\u968a\u540d\u7a31',
    '\u59d3\u540d',
    '\u8eab\u5206\u8b49\u5f8c\u4e94\u78bc',
    '\u662f\u5426\u9858\u610f\u53c3\u52a0\uff1f',
    '\u5df2\u8655\u7406',
    '\u8655\u7406\u7d50\u679c'
  ];
  ensureHeaders(sheet, kind === 'confirm' ? confirmHeaders : cancelHeaders);
}

function normalizeResponseText_(value) {
  return String(value || '')
    .replace(/\s/g, '')
    .replace(/\u3000/g, '')
    .replace(/_/g, '')
    .trim();
}
