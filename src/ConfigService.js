function setupSystemSheets() {
  const settingsSheet = getOrCreateSheet(SHEET_NAMES.SETTINGS, ['設定鍵', '設定值', '說明']);
  const existing = readSettingsMap_();
  const rowsToAppend = [];
  REQUIRED_SETTINGS.forEach(function(row) {
    if (!Object.prototype.hasOwnProperty.call(existing, row[0])) rowsToAppend.push(row);
  });
  appendRows(settingsSheet, rowsToAppend);
  getOrCreateSheet(SHEET_NAMES.SUMMARY, SUMMARY_HEADERS);
  getOrCreateSheet(SHEET_NAMES.IMPORT, IMPORT_HEADERS);
  getOrCreateSheet(SHEET_NAMES.CANCEL_LOG, CANCEL_LOG_HEADERS);
  getOrCreateSheet(SHEET_NAMES.MAIL_LOG, MAIL_LOG_HEADERS);
  getOrCreateSheet(SHEET_NAMES.ADMISSION_MAIL_REVIEW, ADMISSION_MAIL_REVIEW_HEADERS);
  getOrCreateSheet(SHEET_NAMES.DUPLICATE_CHECK, ['檢查時間', '學生姓名', '身分證後五碼', '重複筆數', '營隊工作表', '列號', '鄉鎮區', '學校', '年級', '錄取狀態', 'Email']);
  return '系統工作表已建立或更新。';
}

function readSettingsMap_() {
  const ss = getSs();
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    if (!key) continue;
    const value = values[i][1];
    if (map[key] === undefined || value !== '') map[key] = value;
  }
  return map;
}

function getSetting(key, defaultValue) {
  const settings = readSettingsMap_();
  if (settings[key] !== undefined && settings[key] !== '') return settings[key];
  const found = REQUIRED_SETTINGS.find(function(row) { return row[0] === key; });
  const fallback = defaultValue !== undefined ? defaultValue : (found ? found[1] : '');
  Logger.log('找不到系統設定：' + key + '，使用預設值：' + fallback);
  return fallback;
}

function isEmailTestMode_() {
  return String(getSetting('emailTestMode', 'TRUE')).toUpperCase() !== 'FALSE';
}

function isActivityEnabled_() {
  return String(getSetting('activityEnabled', 'FALSE')).trim().toUpperCase() === 'TRUE';
}

function requireActivityEnabled_() {
  if (!isActivityEnabled_()) {
    throw new Error('活動已停用，停止取消、遞補與寄信。需要恢復時，請使用「重新啟用活動」。');
  }
}

function disableActivity() {
  setSetting_('activityEnabled', 'FALSE', '活動已結束：停止取消、遞補與所有寄信');
  SpreadsheetApp.flush();
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'handleManagementFormSubmit') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  SpreadsheetApp.getActive().toast('活動已停用，停止取消、遞補與所有寄信；歷史資料及名單匯出仍可使用。');
}

function enableActivity() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('重新啟用活動', '啟用後可再次處理取消、遞補與寄信。自動處理請另按「啟用取消/遞補自動處理」。確定啟用？', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  setSetting_('activityEnabled', 'TRUE', '活動開關：FALSE 停用，TRUE 啟用');
  SpreadsheetApp.getActive().toast('活動已重新啟用。');
}

function disableEmailTestMode() {
  setupSystemSheets();
  setSetting_('emailTestMode', 'FALSE', 'FALSE 時會正式寄送通知信');
  SpreadsheetApp.getActive().toast('已關閉測試發信模式，後續通知會正式寄出。');
}

function enableEmailTestMode() {
  setupSystemSheets();
  setSetting_('emailTestMode', 'TRUE', 'TRUE 時僅記錄不實際寄信');
  SpreadsheetApp.getActive().toast('已開啟測試發信模式，後續通知只會記錄不寄出。');
}
