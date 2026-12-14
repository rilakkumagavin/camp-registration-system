function generatePublicList() {
  return generatePublicListFiles_();
}

function generateSchoolList() {
  return generateSchoolListFiles_();
}

function generateAttendanceList() {
  return generateAttendanceListFiles_();
}

function generateListWorkbook_(mode) {
  setupSystemSheets();
  const ss = getSs();
  const titlePrefix = mode === 'public' ? '公告用名單' : '學校用名單';
  const output = SpreadsheetApp.create(titlePrefix + '_' + timestampString());
  getCampSheets_().forEach(function(sheet) {
    const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
    const outSheet = output.insertSheet(safeSheetName(sheet.getName()));
    writeTitleRows_(outSheet, course);
    const headers = getHeaders(sheet);
    const values = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues() : [];
    const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
    if (mode === 'public') {
      const publicHeaders = ['鄉鎮區', '學校', '姓名', '年級', '錄取狀態'];
      outSheet.getRange(6, 1, 1, publicHeaders.length).setValues([publicHeaders]);
      const idx = {
        district: getColumnIndexByAliases(headers, HEADER_ALIASES.studentDistrict),
        school: getColumnIndexByAliases(headers, ['學校']),
        studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
        grade: getColumnIndexByAliases(headers, ['年級']),
        status: statusCol,
        note: getColumnIndexByAliases(headers, HEADER_ALIASES.note)
      };
      const publicRows = values.filter(function(row) {
        return shouldIncludeInPublicList_(row, idx);
      }).map(function(row) {
        return [
          idx.district ? row[idx.district - 1] : '',
          idx.school ? row[idx.school - 1] : '',
          maskName(idx.studentName ? row[idx.studentName - 1] : ''),
          idx.grade ? row[idx.grade - 1] : '',
          formatPublicAdmissionStatus_(row, idx)
        ];
      });
      appendRows(outSheet, publicRows);
    } else {
      outSheet.getRange(6, 1, 1, headers.length).setValues([headers]);
      appendRows(outSheet, values);
      setColumnTextFormat(outSheet, [
        getColumnIndexByAliases(headers, HEADER_ALIASES.phone),
        getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber)
      ]);
      formatSchoolListSheet_(outSheet, headers);
    }
    if (mode === 'public') outSheet.autoResizeColumns(1, Math.max(outSheet.getLastColumn(), 1));
  });
  const defaultSheet = output.getSheets()[0];
  if (defaultSheet && defaultSheet.getLastRow() === 0 && output.getSheets().length > 1) output.deleteSheet(defaultSheet);
  const folderName = mode === 'school' ? '公告用名單' : titlePrefix;
  const folder = getOrCreateDriveFolder_(folderName);
  DriveApp.getFileById(output.getId()).moveTo(folder);
  exportSpreadsheetFiles_(output.getId(), folder, sanitizeFileName(titlePrefix + '_' + timestampString()), mode === 'school' ? {paperSize: 'A3'} : null);
  SpreadsheetApp.getActive().toast(titlePrefix + '已產生：' + output.getUrl());
  return output.getUrl();
}

function generatePublicListFiles_() {
  setupSystemSheets();
  const titlePrefix = '公告用名單';
  const folder = getOrCreateDriveFolder_(titlePrefix);
  const urls = [];
  getCampSheets_().forEach(function(sheet) {
    const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
    const fileBaseName = sanitizeFileName(titlePrefix + '_' + sheet.getName() + '_' + (course.courseName || '') + '_' + timestampString());
    const output = SpreadsheetApp.create(fileBaseName);
    const outSheet = output.getSheets()[0];
    outSheet.setName(safeSheetName(sheet.getName()));
    writeTitleRows_(outSheet, course);
    writePublicListRows_(outSheet, sheet);
    formatPublicListSheet_(outSheet);
    DriveApp.getFileById(output.getId()).moveTo(folder);
    exportSpreadsheetFiles_(output.getId(), folder, fileBaseName);
    urls.push(output.getUrl());
  });
  SpreadsheetApp.getActive().toast('公告用名單已產生：' + urls.length + ' 個獨立檔案。');
  return urls.join('\n');
}

function generateSchoolListFiles_() {
  setupSystemSheets();
  const titlePrefix = '學校用名單';
  const folder = getOrCreateDriveFolder_('公告用名單');
  const urls = [];
  getCampSheets_().forEach(function(sheet) {
    const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
    const fileBaseName = sanitizeFileName(titlePrefix + '_' + sheet.getName() + '_' + (course.courseName || '') + '_' + timestampString());
    const output = SpreadsheetApp.create(fileBaseName);
    const outSheet = output.getSheets()[0];
    outSheet.setName(safeSheetName(sheet.getName()));
    writeTitleRows_(outSheet, course);
    writeSchoolListRows_(outSheet, sheet);
    DriveApp.getFileById(output.getId()).moveTo(folder);
    exportSpreadsheetFiles_(output.getId(), folder, fileBaseName, {paperSize: 'A3'});
    urls.push(output.getUrl());
  });
  SpreadsheetApp.getActive().toast('學校用名單已產生：' + urls.length + ' 個獨立檔案。');
  return urls.join('\n');
}

function generateAttendanceListFiles_() {
  setupSystemSheets();
  const titlePrefix = '營隊點名表';
  const folder = getOrCreateDriveFolder_(titlePrefix);
  const urls = [];
  getCampSheets_().forEach(function(sheet) {
    const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
    const fileBaseName = sanitizeFileName(titlePrefix + '_' + sheet.getName() + '_' + (course.courseName || '') + '_' + timestampString());
    const output = SpreadsheetApp.create(fileBaseName);
    const outSheet = output.getSheets()[0];
    outSheet.setName(safeSheetName(sheet.getName()));
    writeTitleRows_(outSheet, course);
    writeAttendanceListRows_(outSheet, sheet);
    formatAttendanceListSheet_(outSheet);
    DriveApp.getFileById(output.getId()).moveTo(folder);
    exportSpreadsheetFiles_(output.getId(), folder, fileBaseName);
    urls.push(output.getUrl());
  });
  SpreadsheetApp.getActive().toast('營隊點名表已產生：' + urls.length + ' 個獨立檔案。');
  return urls.join('\n');
}

function writePublicListRows_(outSheet, sourceSheet) {
  const headers = getHeaders(sourceSheet);
  const values = sourceSheet.getLastRow() > 1 ? sourceSheet.getRange(2, 1, sourceSheet.getLastRow() - 1, sourceSheet.getLastColumn()).getValues() : [];
  const publicHeaders = ['鄉鎮區', '學校', '姓名', '年級', '錄取狀態'];
  outSheet.getRange(6, 1, 1, publicHeaders.length).setValues([publicHeaders]);
  const idx = {
    district: getColumnIndexByAliases(headers, HEADER_ALIASES.studentDistrict),
    school: getColumnIndexByAliases(headers, ['學校']),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    grade: getColumnIndexByAliases(headers, ['年級']),
    status: getColumnIndexByAliases(headers, HEADER_ALIASES.status),
    note: getColumnIndexByAliases(headers, HEADER_ALIASES.note)
  };
  const publicRows = values.filter(function(row) {
    return shouldIncludeInPublicList_(row, idx);
  }).map(function(row) {
    return [
      idx.district ? row[idx.district - 1] : '',
      idx.school ? row[idx.school - 1] : '',
      maskName(idx.studentName ? row[idx.studentName - 1] : ''),
      idx.grade ? row[idx.grade - 1] : '',
      formatPublicAdmissionStatus_(row, idx)
    ];
  });
  appendRows(outSheet, publicRows);
}

function writeSchoolListRows_(outSheet, sourceSheet) {
  const headers = getHeaders(sourceSheet);
  const values = sourceSheet.getLastRow() > 1 ? sourceSheet.getRange(2, 1, sourceSheet.getLastRow() - 1, sourceSheet.getLastColumn()).getValues() : [];
  outSheet.getRange(6, 1, 1, headers.length).setValues([headers]);
  appendRows(outSheet, values);
  setColumnTextFormat(outSheet, [
    getColumnIndexByAliases(headers, HEADER_ALIASES.phone),
    getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber)
  ]);
  formatSchoolListSheet_(outSheet, headers);
}

function writeAttendanceListRows_(outSheet, sourceSheet) {
  const headers = getHeaders(sourceSheet);
  const values = sourceSheet.getLastRow() > 1 ? sourceSheet.getRange(2, 1, sourceSheet.getLastRow() - 1, sourceSheet.getLastColumn()).getValues() : [];
  const listHeaders = ['葷素', '鄉鎮區', '學校', '姓名', '年級', '家長姓名', '聯絡電話', '錄取狀態', '取消狀態', '備註', '是否確認參加'];
  outSheet.getRange(6, 1, 1, listHeaders.length).setValues([listHeaders]);
  setColumnTextFormat(outSheet, [7]);
  const idx = {
    meal: getColumnIndexByAliases(headers, ['葷素', '童素']),
    district: getColumnIndexByAliases(headers, HEADER_ALIASES.studentDistrict),
    school: getColumnIndexByAliases(headers, HEADER_ALIASES.studentSchool),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    grade: getColumnIndexByAliases(headers, HEADER_ALIASES.grade),
    parentName: getColumnIndexByAliases(headers, HEADER_ALIASES.parentName),
    phone: getColumnIndexByAliases(headers, HEADER_ALIASES.phone),
    status: getColumnIndexByAliases(headers, HEADER_ALIASES.status),
    cancelStatus: getColumnIndexByAliases(headers, HEADER_ALIASES.cancelStatus),
    note: getColumnIndexByAliases(headers, HEADER_ALIASES.note),
    confirmJoin: getColumnIndexByAliases(headers, HEADER_ALIASES.confirmJoin)
  };
  const rows = values.map(function(row) {
    return [
      idx.meal ? row[idx.meal - 1] : '',
      idx.district ? row[idx.district - 1] : '',
      idx.school ? row[idx.school - 1] : '',
      idx.studentName ? row[idx.studentName - 1] : '',
      idx.grade ? row[idx.grade - 1] : '',
      idx.parentName ? row[idx.parentName - 1] : '',
      idx.phone ? cleanPhone(row[idx.phone - 1]) : '',
      idx.status ? row[idx.status - 1] : '',
      idx.cancelStatus ? row[idx.cancelStatus - 1] : '',
      idx.note ? row[idx.note - 1] : '',
      idx.confirmJoin ? row[idx.confirmJoin - 1] : ''
    ];
  });
  appendRows(outSheet, rows);
}

function formatPublicListSheet_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 6);
  const lastColumn = 5;
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(6);
  sheet.getRange(1, 1, 4, lastColumn).mergeAcross();
  sheet.getRange(1, 1, 4, 1)
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeights(1, 4, 28);
  sheet.setRowHeight(5, 14);

  const headerRange = sheet.getRange(6, 1, 1, lastColumn);
  headerRange
    .setFontSize(13)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true);

  if (lastRow > 6) {
    const bodyRange = sheet.getRange(7, 1, lastRow - 6, lastColumn);
    bodyRange
      .setFontSize(12)
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true)
      .setWrap(false);
    sheet.getRange(7, 1, lastRow - 6, 1).setHorizontalAlignment('center');
    sheet.getRange(7, 4, lastRow - 6, 2).setHorizontalAlignment('center');
  }

  sheet.setColumnWidth(1, 110);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 160);
  sheet.setRowHeights(6, Math.max(lastRow - 5, 1), 26);
  sheet.getRange(1, 1, lastRow, lastColumn).setFontFamily('Microsoft JhengHei');

  const maxColumns = sheet.getMaxColumns();
  if (maxColumns > lastColumn) sheet.deleteColumns(lastColumn + 1, maxColumns - lastColumn);
  const minRows = Math.max(lastRow + 2, 30);
  if (sheet.getMaxRows() > minRows) sheet.deleteRows(minRows + 1, sheet.getMaxRows() - minRows);
}

function formatAttendanceListSheet_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 6);
  const lastColumn = 11;
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(6);
  sheet.getRange(1, 1, 4, lastColumn).mergeAcross();
  sheet.getRange(1, 1, 4, 1)
    .setFontFamily('Microsoft JhengHei')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeights(1, 4, 28);
  sheet.setRowHeight(5, 14);

  const headerRange = sheet.getRange(6, 1, 1, lastColumn);
  headerRange
    .setFontFamily('Microsoft JhengHei')
    .setFontSize(13)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true);

  if (lastRow > 6) {
    const bodyRange = sheet.getRange(7, 1, lastRow - 6, lastColumn);
    bodyRange
      .setFontFamily('Microsoft JhengHei')
      .setFontSize(12)
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true)
      .setWrap(false);
    sheet.getRange(7, 1, lastRow - 6, 2).setHorizontalAlignment('center');
    sheet.getRange(7, 5, lastRow - 6, 1).setHorizontalAlignment('center');
    sheet.getRange(7, 8, lastRow - 6, 2).setHorizontalAlignment('center');
    sheet.getRange(7, 11, lastRow - 6, 1).setHorizontalAlignment('center');
  }

  sheet.setColumnWidth(1, 70);
  sheet.setColumnWidth(2, 95);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 105);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 130);
  sheet.setColumnWidth(8, 95);
  sheet.setColumnWidth(9, 95);
  sheet.setColumnWidth(10, 170);
  sheet.setColumnWidth(11, 120);
  sheet.setRowHeights(6, Math.max(lastRow - 5, 1), 28);

  const maxColumns = sheet.getMaxColumns();
  if (maxColumns > lastColumn) sheet.deleteColumns(lastColumn + 1, maxColumns - lastColumn);
  const minRows = Math.max(lastRow + 2, 35);
  if (sheet.getMaxRows() > minRows) sheet.deleteRows(minRows + 1, sheet.getMaxRows() - minRows);
}

function formatSchoolListSheet_(sheet, headers) {
  const lastRow = Math.max(sheet.getLastRow(), 6);
  const lastColumn = Math.max(headers.length, 1);
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(6);
  sheet.getRange(1, 1, 4, lastColumn).mergeAcross();
  sheet.getRange(1, 1, 4, 1)
    .setFontFamily('Microsoft JhengHei')
    .setFontSize(13)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeights(1, 4, 26);
  sheet.setRowHeight(5, 12);

  const headerRange = sheet.getRange(6, 1, 1, lastColumn);
  headerRange
    .setFontFamily('Microsoft JhengHei')
    .setFontSize(10)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true)
    .setWrap(true);

  if (lastRow > 6) {
    const bodyRange = sheet.getRange(7, 1, lastRow - 6, lastColumn);
    bodyRange
      .setFontFamily('Microsoft JhengHei')
      .setFontSize(9)
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true)
      .setWrap(false);
    bodyRange.setHorizontalAlignment('left');
    setSchoolListColumnAlignment_(sheet, headers, lastRow);
  }

  setSchoolListColumnWidths_(sheet, headers);
  sheet.setRowHeights(6, Math.max(lastRow - 5, 1), 22);

  const maxColumns = sheet.getMaxColumns();
  if (maxColumns > lastColumn) sheet.deleteColumns(lastColumn + 1, maxColumns - lastColumn);
  const minRows = Math.max(lastRow + 2, 40);
  if (sheet.getMaxRows() > minRows) sheet.deleteRows(minRows + 1, sheet.getMaxRows() - minRows);
}

function setSchoolListColumnWidths_(sheet, headers) {
  const widthMap = {
    '序號': 45,
    '梯次': 45,
    '葷素': 45,
    '鄉鎮區': 75,
    '學校': 100,
    '姓名': 80,
    '年級': 80,
    '家長姓名': 90,
    '聯絡電話': 110,
    '身分證號': 105,
    '出生年月日': 90,
    'Email': 190,
    '新增日期': 135,
    '錄取狀態': 75,
    '通知狀態': 80,
    '取消狀態': 80,
    '取消時間': 135,
    '遞補來源': 90,
    '備註': 130,
    '是否確認參加': 95,
    '活動通知': 80
  };
  headers.forEach(function(header, index) {
    sheet.setColumnWidth(index + 1, widthMap[normalizeHeader(header)] || 90);
  });
}

function setSchoolListColumnAlignment_(sheet, headers, lastRow) {
  const centerHeaders = ['序號', '梯次', '葷素', '鄉鎮區', '年級', '出生年月日', '錄取狀態', '通知狀態', '取消狀態', '是否確認參加', '活動通知'];
  headers.forEach(function(header, index) {
    if (centerHeaders.indexOf(normalizeHeader(header)) !== -1) {
      sheet.getRange(7, index + 1, lastRow - 6, 1).setHorizontalAlignment('center');
    }
  });
}

function shouldIncludeInPublicList_(row, idx) {
  const status = normalizeStatus(idx.status ? row[idx.status - 1] : '');
  if (status === STATUS.ACCEPTED || status === STATUS.WAITLIST || status === STATUS.PROMOTED || status === STATUS.LEGACY_PROMOTED) return true;
  if (status !== STATUS.REJECTED) return false;
  return String(idx.note ? row[idx.note - 1] : '').indexOf('年級不符') !== -1;
}

function formatPublicAdmissionStatus_(row, idx) {
  const status = normalizeStatus(idx.status ? row[idx.status - 1] : '');
  const note = String(idx.note ? row[idx.note - 1] : '');
  if (status === STATUS.REJECTED && note.indexOf('年級不符') !== -1) return STATUS.REJECTED + '（年級不符）';
  return status;
}

function writeTitleRows_(sheet, course) {
  const lines = buildCourseTitleLines_(course);
  const keyword = String(getSetting('lunchFeeKeyword', '') || '');
  if (shouldShowLunchFee_(course, keyword)) lines.push(getSetting('lunchFeeText', ''));
  sheet.getRange(1, 1, lines.length, 1).setValues(lines.map(function(line) { return [line]; }));
  sheet.getRange(1, 1, lines.length, 1).setFontWeight('bold');
}

function shouldShowLunchFee_(course, keyword) {
  const excluded = String(getSetting('lunchFeeExcludedCategories', '創客下鄉') || '')
    .split(',')
    .map(function(item) { return item.trim(); })
    .filter(String);
  if (excluded.indexOf(String(course.courseCategory || '').trim()) !== -1) return false;
  return !!keyword && String(course.courseName || '').indexOf(keyword) !== -1;
}

function generateImportSheets() {
  setupSystemSheets();
  const importSheet = getOrCreateSheet(SHEET_NAMES.IMPORT, IMPORT_HEADERS);
  importSheet.clear();
  ensureHeaders(importSheet, IMPORT_HEADERS);
  const output = SpreadsheetApp.create('營隊名單整合_' + timestampString());
  const first = output.getSheets()[0];
  first.setName(SHEET_NAMES.IMPORT);
  ensureHeaders(first, IMPORT_HEADERS);
  const allRows = [];
  getCampSheets_().forEach(function(sheet) {
    const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName()};
    const rows = buildImportRowsForCamp_(sheet, course);
    allRows.push.apply(allRows, rows);
    const outName = safeSheetName(sheet.getName() + '_' + course.courseName);
    const outSheet = output.insertSheet(outName);
    ensureHeaders(outSheet, IMPORT_HEADERS);
    appendRows(outSheet, rows);
    outSheet.getRange(1, 4, Math.max(outSheet.getMaxRows(), 1), 1).setNumberFormat('@');
  });
  appendRows(importSheet, allRows);
  appendRows(first, allRows);
  first.getRange(1, 4, Math.max(first.getMaxRows(), 1), 1).setNumberFormat('@');
  const folder = getOrCreateDriveFolder_('匯入格式');
  DriveApp.getFileById(output.getId()).moveTo(folder);
  exportSpreadsheetFiles_(output.getId(), folder, '營隊名單整合_' + timestampString());
  SpreadsheetApp.getActive().toast('Google 匯入格式已產生：' + output.getUrl());
  return output.getUrl();
}

function buildImportRowsForCamp_(sheet, course) {
  if (sheet.getLastRow() < 2) return [];
  const headers = getHeaders(sheet);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const idx = {
    serial: getColumnIndexByAliases(headers, HEADER_ALIASES.serial),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    idNumber: getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber),
    email: getColumnIndexByAliases(headers, HEADER_ALIASES.email),
    status: getColumnIndexByAliases(headers, HEADER_ALIASES.status),
    noticeStatus: getColumnIndexByAliases(headers, HEADER_ALIASES.noticeStatus),
    note: getColumnIndexByAliases(headers, HEADER_ALIASES.note),
    confirmJoin: getColumnIndexByAliases(headers, HEADER_ALIASES.confirmJoin)
  };
  const campName = sheet.getName() + '_' + course.courseName;
  return values.map(function(row) {
    const status = normalizeStatus(idx.status ? row[idx.status - 1] : '');
    return [
      campName,
      idx.serial ? row[idx.serial - 1] : '',
      idx.studentName ? row[idx.studentName - 1] : '',
      idx.idNumber ? getIdLast5(row[idx.idNumber - 1]) : '',
      idx.email ? row[idx.email - 1] : '',
      status,
      idx.noticeStatus ? row[idx.noticeStatus - 1] : '',
      idx.note ? row[idx.note - 1] : '',
      idx.noticeStatus ? row[idx.noticeStatus - 1] : '',
      idx.confirmJoin ? row[idx.confirmJoin - 1] : '',
      ''
    ];
  });
}

function getOrCreateDriveFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}

function exportSpreadsheetFiles_(spreadsheetId, folder, baseName, options) {
  const token = ScriptApp.getOAuthToken();
  const paperSize = options && options.paperSize ? options.paperSize : 'A4';
  const excelUrl = 'https://docs.google.com/spreadsheets/d/' + spreadsheetId + '/export?format=xlsx';
  const pdfUrl = 'https://docs.google.com/spreadsheets/d/' + spreadsheetId + '/export?format=pdf&portrait=false&size=' + paperSize + '&fitw=true&sheetnames=false&printtitle=false&pagenumbers=true&gridlines=false&fzr=false';
  [
    {url: excelUrl, name: baseName + '.xlsx'},
    {url: pdfUrl, name: baseName + '.pdf'}
  ].forEach(function(item) {
    try {
      const response = UrlFetchApp.fetch(item.url, {headers: {Authorization: 'Bearer ' + token}, muteHttpExceptions: true});
      if (response.getResponseCode() >= 200 && response.getResponseCode() < 300) {
        folder.createFile(response.getBlob().setName(item.name));
      } else {
        Logger.log('匯出失敗：' + item.name + ' / ' + response.getContentText());
      }
    } catch (error) {
      Logger.log('匯出失敗：' + item.name + ' / ' + error.message);
    }
  });
}
