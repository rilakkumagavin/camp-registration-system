function processCancellationFormResponses() {
  requireActivityEnabled_();
  const sheet = findCancellationSheet_();
  if (!sheet) throw new Error('找不到取消報名表單回應，請確認是否有「表單回覆 4」或「取消報名表單回應」。');
  const headers = getHeaders(sheet);
  const processedCol = ensureColumn(sheet, '已處理');
  const values = sheet.getDataRange().getValues();
  let handled = 0;
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][processedCol - 1] || '').trim() === '已處理') continue;
    processCancellationResponseRow_(sheet, r + 1);
    handled++;
  }
  SpreadsheetApp.getActive().toast('取消表單處理完成：' + handled + ' 筆。');
}

function processCancellationResponseRow_(sheet, rowIndex) {
  requireActivityEnabled_();
  const headers = getHeaders(sheet);
  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (String(row[ensureColumn(sheet, '已處理') - 1] || '').trim() === '已處理') return {ok: true, result: '已處理'};
  const indexes = getCancellationResponseIndexes_(headers);
  const campName = indexes.campName ? row[indexes.campName - 1] : '';
  const name = indexes.studentName ? row[indexes.studentName - 1] : '';
  const idValue = indexes.idNumber ? row[indexes.idNumber - 1] : (indexes.idLast5 ? row[indexes.idLast5 - 1] : '');
  const parentName = indexes.parentName ? row[indexes.parentName - 1] : '';
  const missing = [];
  if (!campName) missing.push('營隊名稱');
  if (!name) missing.push('學生姓名');
  if (!idValue) missing.push('身分證字號');
  if (!parentName) missing.push('家長姓名');
  if (missing.length) {
    markFormRowHandled(sheet, rowIndex, '資料不足：缺少 ' + missing.join('、'));
    return {ok: false, result: '資料不足'};
  }
  const result = cancelRegistration(campName, name, idValue, '家長取消', parentName);
  markFormRowHandled(sheet, rowIndex, result.ok ? '已處理' : result.result);
  return result;
}

function getCancellationResponseIndexes_(headers) {
  return {
    campName: getColumnIndexByAliases(headers, HEADER_ALIASES.sheetName),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    idNumber: getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber),
    idLast5: getColumnIndexByAliases(headers, HEADER_ALIASES.idLast5),
    parentName: getColumnIndexByAliases(headers, HEADER_ALIASES.parentName),
    email: getColumnIndexByAliases(headers, HEADER_ALIASES.email)
  };
}

function findCancellationSheet_() {
  const ss = getSs();
  const candidates = ['表單回覆 4', SHEET_NAMES.CANCEL_FORM_RESPONSES, '取消報名表單回應', 'Form_Responses4', 'Form Responses 4', '表單回應 4', 'Form_Responses1'];
  for (let i = 0; i < candidates.length; i++) {
    const sheet = ss.getSheetByName(candidates[i]);
    if (sheet) return sheet;
  }
  return ss.getSheets().find(function(sheet) {
    const headers = getHeaders(sheet);
    return getColumnIndexByAliases(headers, HEADER_ALIASES.idLast5) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.processed) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.sheetName);
  }) || null;
}

function processConfirmationResponses() {
  requireActivityEnabled_();
  const sheet = findConfirmationSheet_();
  if (!sheet) throw new Error('找不到遞補確認表單回應，請確認是否有「表單回覆 5」或「遞補確認表單回應」。');
  const headers = getHeaders(sheet);
  const processedCol = ensureColumn(sheet, '已處理');
  const values = sheet.getDataRange().getValues();
  const indexes = {
    campName: getColumnIndexByAliases(headers, HEADER_ALIASES.sheetName),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    idNumber: getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber),
    idLast5: getColumnIndexByAliases(headers, HEADER_ALIASES.idLast5),
    willingness: getColumnIndexByAliases(headers, HEADER_ALIASES.willingness)
  };
  let handled = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[processedCol - 1] || '').trim() === '已處理') continue;
    const campSheet = findCampSheetByName_(indexes.campName ? row[indexes.campName - 1] : '');
    if (!campSheet) {
      markFormRowHandled(sheet, r + 1, '找不到營隊');
      continue;
    }
    const idValue = indexes.idNumber ? row[indexes.idNumber - 1] : (indexes.idLast5 ? row[indexes.idLast5 - 1] : '');
    const match = findStudentInCamp_(campSheet, indexes.studentName ? row[indexes.studentName - 1] : '', idValue);
    if (!match) {
      markFormRowHandled(sheet, r + 1, '找不到學生');
      continue;
    }
    const answer = String(indexes.willingness ? row[indexes.willingness - 1] : '').trim();
    const campHeaders = getHeaders(campSheet);
    const confirmCol = ensureColumn(campSheet, '是否確認參加');
    const noteCol = ensureColumn(campSheet, '備註');
    const isYes = /^是|願意|參加$/i.test(answer);
    if (isYes) {
      campSheet.getRange(match.rowIndex, confirmCol).setValue('已回覆：願意');
      sendOneEmail_(campSheet.getName(), match.rowIndex, '報到通知');
      markFormRowHandled(sheet, r + 1, '已處理');
    } else {
      campSheet.getRange(match.rowIndex, noteCol).setValue('家長放棄遞補');
      cancelRegistration(campSheet.getName(), match.studentName, match.idLast5, '家長放棄遞補');
      markFormRowHandled(sheet, r + 1, '已處理');
    }
    handled++;
  }
  SpreadsheetApp.getActive().toast('遞補確認處理完成：' + handled + ' 筆。');
}

function findConfirmationSheet_() {
  const ss = getSs();
  return ss.getSheetByName('表單回覆 5') ||
    ss.getSheetByName(SHEET_NAMES.CONFIRM_FORM_RESPONSES) ||
    ss.getSheetByName('Form_Responses5') ||
    ss.getSheetByName('Form Responses 5') ||
    ss.getSheetByName('表單回應 5') ||
    ss.getSheetByName('Form_Responses2') ||
    ss.getSheetByName('Confirm_Responses');
}

function handleManagementFormSubmit(e) {
  if (!isActivityEnabled_()) return;
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (!sheet || e.range.getRow() < 2) return;
  const name = sheet.getName();
  if (name === '表單回覆 4' || name === SHEET_NAMES.CANCEL_FORM_RESPONSES || name === '取消報名表單回應') {
    processCancellationResponseRow_(sheet, e.range.getRow());
    return;
  }
  if (name === '表單回覆 5' || name === SHEET_NAMES.CONFIRM_FORM_RESPONSES || name === '遞補確認表單回應') {
    processConfirmationResponses();
  }
}

function setupManagementFormSubmitTriggers() {
  requireActivityEnabled_();
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction && trigger.getHandlerFunction() === 'handleManagementFormSubmit') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger('handleManagementFormSubmit')
    .forSpreadsheet(getSs())
    .onFormSubmit()
    .create();
  SpreadsheetApp.getActive().toast('已啟用取消報名與遞補確認自動處理。');
}
