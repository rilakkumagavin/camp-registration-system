function findRegistrationSourceSheet_() {
  const ss = getSs();
  const candidates = ['報名表單回應', '表單回應 1', 'Form Responses 1', '報名總資料表', '報名資料'];
  for (let i = 0; i < candidates.length; i++) {
    const sheet = ss.getSheetByName(candidates[i]);
    if (sheet) return sheet;
  }
  return ss.getSheets().find(function(sheet) {
    if (isSystemSheet(sheet.getName())) return false;
    const headers = getHeaders(sheet);
    return getColumnIndexByAliases(headers, HEADER_ALIASES.courseName) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.studentName) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.email);
  }) || null;
}

function importFormResponses() {
  setupSystemSheets();
  createCampSheets();
  const source = findRegistrationSourceSheet_();
  if (!source) throw new Error('找不到報名表單回應工作表。請建立「報名表單回應」或含課程名稱、姓名、Email 欄位的資料表。');
  const processedCol = ensureColumn(source, '已匯入');
  const resultCol = ensureColumn(source, '匯入結果');
  const headers = getHeaders(source);
  const values = source.getDataRange().getValues();
  const indexes = {
    courseName: getColumnIndexByAliases(headers, HEADER_ALIASES.courseName),
    serial: getColumnIndexByAliases(headers, HEADER_ALIASES.serial),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    parentName: getColumnIndexByAliases(headers, HEADER_ALIASES.parentName),
    phone: getColumnIndexByAliases(headers, HEADER_ALIASES.phone),
    idNumber: getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber),
    email: getColumnIndexByAliases(headers, HEADER_ALIASES.email),
    addedAt: getColumnIndexByAliases(headers, HEADER_ALIASES.addedAt)
  };
  let imported = 0;
  let unmatched = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[processedCol - 1] || '').trim() === '已匯入') continue;
    const courseName = indexes.courseName ? row[indexes.courseName - 1] : '';
    const course = matchCourseToSheet(courseName);
    if (!course) {
      source.getRange(r + 1, resultCol).setValue('找不到對應課程');
      unmatched++;
      continue;
    }
    const campSheet = getOrCreateSheet(course.sheetName, CAMP_HEADERS);
    const campHeaders = getHeaders(campSheet);
    const nextSerial = Math.max(campSheet.getLastRow(), 1);
    const phone = cleanPhone(indexes.phone ? row[indexes.phone - 1] : '');
    const idNumber = String(indexes.idNumber ? row[indexes.idNumber - 1] : '').trim();
    const email = String(indexes.email ? row[indexes.email - 1] : '').trim();
    const output = CAMP_HEADERS.map(function(header) {
      switch (header) {
        case '序號': return nextSerial;
        case '梯次': return course.serial || '';
        case '葷素': return getValueByHeader_(row, headers, ['葷素', '童素']);
        case '鄉鎮區': return getValueByHeader_(row, headers, ['鄉鎮區', '區域']);
        case '學校': return getValueByHeader_(row, headers, ['學校', '就讀學校']);
        case '姓名': return indexes.studentName ? row[indexes.studentName - 1] : '';
        case '年級': return getValueByHeader_(row, headers, ['年級']);
        case '家長姓名': return indexes.parentName ? row[indexes.parentName - 1] : '';
        case '聯絡電話': return phone;
        case '身分證號': return idNumber;
        case '出生年月日': return getValueByHeader_(row, headers, ['出生年月日', '生日']);
        case 'Email': return email;
        case '新增日期': return indexes.addedAt ? row[indexes.addedAt - 1] : new Date();
        case '備註': return isValidEmail(email) ? '' : 'Email 格式異常';
        default: return '';
      }
    });
    campSheet.appendRow(output);
    setColumnTextFormat(campSheet, [
      getColumnIndexByAliases(campHeaders, HEADER_ALIASES.phone),
      getColumnIndexByAliases(campHeaders, HEADER_ALIASES.idNumber)
    ]);
    source.getRange(r + 1, processedCol).setValue('已匯入');
    source.getRange(r + 1, resultCol).setValue('已匯入 ' + course.sheetName);
    imported++;
  }
  sortAndRenumberCampSheets_();
  assignAdmissionStatus();
  updateCampCounts();
  SpreadsheetApp.getActive().toast('匯入完成：' + imported + ' 筆，未對應：' + unmatched + ' 筆。');
  return {imported: imported, unmatched: unmatched};
}

function getValueByHeader_(row, headers, aliases) {
  const index = getColumnIndexByAliases(headers, aliases);
  return index ? row[index - 1] : '';
}

function sortAndRenumberCampSheets_() {
  getCampSheets_().forEach(function(sheet) {
    ensureHeaders(sheet, CAMP_HEADERS);
    if (sheet.getLastRow() < 3) return;
    const headers = getHeaders(sheet);
    const dateCol = getColumnIndexByAliases(headers, HEADER_ALIASES.addedAt);
    if (dateCol) sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).sort({column: dateCol, ascending: true});
    const serialCol = getColumnIndexByAliases(headers, HEADER_ALIASES.serial);
    if (serialCol) {
      const serials = [];
      for (let i = 1; i <= sheet.getLastRow() - 1; i++) serials.push([i]);
      sheet.getRange(2, serialCol, serials.length, 1).setValues(serials);
    }
  });
}
