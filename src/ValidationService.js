function systemCheck() {
  setupSystemSheets();
  const issues = [];
  checkRequiredSheets_(issues);
  checkSummaryHeaders_(issues);
  checkCampSheets_(issues);
  checkDuplicateRegistrations_(issues);
  checkUnmatched_(issues);
  writeSystemCheck_(issues);
  SpreadsheetApp.getActive().toast('系統檢查完成：' + issues.length + ' 項提醒。');
  return issues;
}

function checkRequiredSheets_(issues) {
  [SHEET_NAMES.SETTINGS, SHEET_NAMES.SUMMARY, SHEET_NAMES.IMPORT, SHEET_NAMES.CANCEL_LOG, SHEET_NAMES.MAIL_LOG].forEach(function(name) {
    if (!getSs().getSheetByName(name)) issues.push(['必要工作表', name, '缺少工作表']);
  });
}

function checkSummaryHeaders_(issues) {
  const sheet = getSummarySheet_();
  const headers = getHeaders(sheet);
  SUMMARY_HEADERS.forEach(function(header) {
    if (!getColumnIndexByAliases(headers, getAliasesForColumn_(header))) issues.push(['總表欄位', header, '缺少欄位']);
  });
}

function checkCampSheets_(issues) {
  const seen = {};
  getCampSheets_().forEach(function(sheet) {
    const headers = getHeaders(sheet);
    CAMP_HEADERS.slice(0, 15).forEach(function(header) {
      if (!getColumnIndexByAliases(headers, getAliasesForColumn_(header))) {
        if (header === '葷素' && getColumnIndexByAliases(headers, ['童素'])) return;
        issues.push(['子表欄位', sheet.getName(), '缺少「' + header + '」欄']);
      }
    });
    const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
    const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
    const idCol = getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber);
    const phoneCol = getColumnIndexByAliases(headers, HEADER_ALIASES.phone);
    if (sheet.getLastRow() < 2) return;
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    rows.forEach(function(row, index) {
      const rowNumber = index + 2;
      const name = nameCol ? row[nameCol - 1] : '';
      const email = emailCol ? row[emailCol - 1] : '';
      const id = idCol ? row[idCol - 1] : '';
      const phone = phoneCol ? cleanPhone(row[phoneCol - 1]) : '';
      if (!email) issues.push(['Email 空白', sheet.getName() + '!' + rowNumber, name]);
      if (email && !isValidEmail(email)) issues.push(['Email 格式異常', sheet.getName() + '!' + rowNumber, email]);
      if (id && getIdLast5(id).length !== 5) issues.push(['身分證格式異常', sheet.getName() + '!' + rowNumber, id]);
      if (phone && !/^0\d{8,9}$/.test(phone)) issues.push(['電話格式提醒', sheet.getName() + '!' + rowNumber, phone]);
      const duplicateKey = normalizeCampName(sheet.getName()) + '|' + normalizeHeader(name) + '|' + getIdLast5(id);
      if (name && id) {
        if (seen[duplicateKey]) issues.push(['重複報名', sheet.getName() + '!' + rowNumber, '與 ' + seen[duplicateKey] + ' 重複']);
        seen[duplicateKey] = sheet.getName() + '!' + rowNumber;
      }
    });
  });
}

function checkUnmatched_(issues) {
  const sheet = getSs().getSheetByName(SHEET_NAMES.UNMATCHED);
  if (sheet && sheet.getLastRow() > 1) issues.push(['未對應課程', SHEET_NAMES.UNMATCHED, '共 ' + (sheet.getLastRow() - 1) + ' 筆']);
}

function checkDuplicateRegistrations_(issues) {
  const duplicates = collectDuplicateRegistrations_();
  duplicates.forEach(function(item) {
    issues.push([
      '跨營隊重複報名',
      item.studentName + ' / ' + item.idLast5,
      item.entries.map(function(entry) {
        return entry.sheetName + '!' + entry.rowIndex;
      }).join('、')
    ]);
  });
}

function checkDuplicateRegistrations() {
  setupSystemSheets();
  const duplicates = collectDuplicateRegistrations_();
  writeDuplicateCheck_(duplicates);
  SpreadsheetApp.getActive().toast('重複報名檢查完成：' + duplicates.length + ' 組。');
  return duplicates;
}

function collectDuplicateRegistrations_() {
  const groups = {};
  getCampSheets_().forEach(function(sheet) {
    const headers = getHeaders(sheet);
    const idx = {
      district: getColumnIndexByAliases(headers, HEADER_ALIASES.studentDistrict),
      school: getColumnIndexByAliases(headers, HEADER_ALIASES.studentSchool),
      grade: getColumnIndexByAliases(headers, HEADER_ALIASES.grade),
      studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
      idNumber: getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber),
      email: getColumnIndexByAliases(headers, HEADER_ALIASES.email),
      status: getColumnIndexByAliases(headers, HEADER_ALIASES.status)
    };
    if (!idx.studentName || !idx.idNumber || sheet.getLastRow() < 2) return;
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    values.forEach(function(row, offset) {
      const studentName = String(row[idx.studentName - 1] || '').trim();
      const idLast5 = getIdLast5(row[idx.idNumber - 1]);
      if (!studentName || !idLast5) return;
      const key = normalizeHeader(studentName) + '|' + idLast5;
      if (!groups[key]) groups[key] = {
        studentName: studentName,
        idLast5: idLast5,
        entries: []
      };
      groups[key].entries.push({
        sheetName: sheet.getName(),
        rowIndex: offset + 2,
        district: idx.district ? row[idx.district - 1] : '',
        school: idx.school ? row[idx.school - 1] : '',
        grade: idx.grade ? row[idx.grade - 1] : '',
        status: idx.status ? row[idx.status - 1] : '',
        email: idx.email ? row[idx.email - 1] : ''
      });
    });
  });
  return Object.keys(groups).map(function(key) {
    return groups[key];
  }).filter(function(group) {
    return group.entries.length > 1;
  }).sort(function(a, b) {
    return b.entries.length - a.entries.length || a.studentName.localeCompare(b.studentName);
  });
}

function writeDuplicateCheck_(duplicates) {
  const headers = ['檢查時間', '學生姓名', '身分證後五碼', '重複筆數', '營隊工作表', '列號', '鄉鎮區', '學校', '年級', '錄取狀態', 'Email'];
  const sheet = getOrCreateSheet(SHEET_NAMES.DUPLICATE_CHECK, headers);
  sheet.clear();
  ensureHeaders(sheet, headers);
  const now = new Date();
  const rows = [];
  duplicates.forEach(function(group) {
    group.entries.forEach(function(entry) {
      rows.push([
        now,
        group.studentName,
        group.idLast5,
        group.entries.length,
        entry.sheetName,
        entry.rowIndex,
        entry.district,
        entry.school,
        entry.grade,
        entry.status,
        entry.email
      ]);
    });
  });
  appendRows(sheet, rows.length ? rows : [[now, '完成', '', 0, '未發現重複報名', '', '', '', '', '', '']]);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

function writeSystemCheck_(issues) {
  const sheet = getOrCreateSheet(SHEET_NAMES.CHECK, ['檢查時間', '類型', '位置', '訊息']);
  sheet.clear();
  ensureHeaders(sheet, ['檢查時間', '類型', '位置', '訊息']);
  const now = new Date();
  const rows = issues.length ? issues.map(function(issue) {
    return [now, issue[0], issue[1], issue[2]];
  }) : [[now, '完成', '全系統', '未發現明顯問題']];
  appendRows(sheet, rows);
  sheet.autoResizeColumns(1, 4);
}
