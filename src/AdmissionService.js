function updateCampCounts() {
  const summary = getSummarySheet_();
  const index = getSummaryHeaderIndexes_();
  if (!index.count) index.count = ensureColumn(summary, '目前人數');
  const courses = getCourseRecords_();
  courses.forEach(function(course) {
    const sheet = getSs().getSheetByName(course.sheetName);
    let count = 0;
    if (sheet && sheet.getLastRow() > 1) {
      const headers = getHeaders(sheet);
      const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
      count = rows.filter(function(row) {
        return normalizeStatus(statusCol ? row[statusCol - 1] : '') !== STATUS.CANCELLED;
      }).length;
    }
    summary.getRange(course.rowIndex, index.count).setValue(count);
  });
  SpreadsheetApp.getActive().toast('報名人數已更新。');
}

function assignAdmissionStatus() {
  sortAndRenumberCampSheets_();
  const courses = getCourseRecords_();
  courses.forEach(function(course) {
    const sheet = getSs().getSheetByName(course.sheetName);
    if (!sheet || sheet.getLastRow() < 2) return;
    assignAdmissionStatusForSheet_(sheet, course);
  });
  updateCampCounts();
  SpreadsheetApp.getActive().toast('正取、備取、未錄取已分配。');
}

function assignAdmissionStatusForSheet_(sheet, course) {
  ensureHeaders(sheet, CAMP_HEADERS);
  const headers = getHeaders(sheet);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  const dateCol = getColumnIndexByAliases(headers, HEADER_ALIASES.addedAt);
  const districtCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentDistrict);
  const schoolCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentSchool);
  const gradeCol = getColumnIndexByAliases(headers, HEADER_ALIASES.grade);
  const noteCol = ensureColumn(sheet, '備註');
  const rowCount = sheet.getLastRow() - 1;
  if (!statusCol || rowCount < 1) return;
  const range = sheet.getRange(2, 1, rowCount, sheet.getLastColumn());
  const priorityDistricts = parseDistrictList_(course.priorityDistricts);
  const values = range.getValues().map(function(row, index) {
    return {
      row: row,
      order: index,
      priorityRank: getAdmissionPriorityRank_(row, course, schoolCol, districtCol, priorityDistricts),
      dateValue: dateCol ? getSortDateValue_(row[dateCol - 1]) : 0
    };
  });
  values.sort(function(a, b) {
    if (a.priorityRank !== b.priorityRank) return a.priorityRank - b.priorityRank;
    if (a.dateValue !== b.dateValue) return a.dateValue - b.dateValue;
    return a.order - b.order;
  });
  const sortedRows = values.map(function(item) { return item.row; });
  range.setValues(sortedRows);

  let activeIndex = 0;
  const statuses = sortedRows.map(function(row) {
    const current = normalizeStatus(row[statusCol - 1]);
    if (current === STATUS.CANCELLED) return [STATUS.CANCELLED];
    if (!isEligibleGradeForCamp_(gradeCol ? row[gradeCol - 1] : '')) {
      row[statusCol - 1] = STATUS.REJECTED;
      if (!String(row[noteCol - 1] || '').trim()) row[noteCol - 1] = '年級不符';
      return [STATUS.REJECTED];
    }
    activeIndex++;
    if (activeIndex <= course.acceptedQuota) {
      return [current === STATUS.PROMOTED || row[headers.indexOf('遞補來源')] ? STATUS.PROMOTED : STATUS.ACCEPTED];
    }
    return [STATUS.WAITLIST];
  });
  range.setValues(sortedRows);
  sheet.getRange(2, statusCol, statuses.length, 1).setValues(statuses);
}

function isEligibleGradeForCamp_(gradeValue) {
  const text = normalizeHeader(gradeValue);
  if (!text) return true;
  const targetGrade = parseTargetGrade_(text);
  if (targetGrade) return targetGrade >= 4;
  const currentGrade = parseCurrentGrade_(text);
  if (!currentGrade) return true;
  return currentGrade >= 3;
}

function parseCurrentGrade_(text) {
  const normalized = normalizeGradeText_(text);
  const gradeMatch = normalized.match(/([1-6])(?:年級|年|級)/);
  if (gradeMatch) return Number(gradeMatch[1]);
  const firstNumber = normalized.match(/[1-6]/);
  return firstNumber ? Number(firstNumber[0]) : 0;
}

function parseTargetGrade_(text) {
  const normalized = normalizeGradeText_(text);
  const targetMatch = normalized.match(/升([1-6])/);
  return targetMatch ? Number(targetMatch[1]) : 0;
}

function normalizeGradeText_(value) {
  return String(value || '')
    .replace(/一/g, '1')
    .replace(/二/g, '2')
    .replace(/三/g, '3')
    .replace(/四/g, '4')
    .replace(/五/g, '5')
    .replace(/六/g, '6');
}

function getAdmissionPriorityRank_(row, course, schoolCol, districtCol, priorityDistricts) {
  if (schoolCol && isActivityLocationSchool_(row[schoolCol - 1], course)) return 0;
  if (priorityDistricts.length && districtCol && isPriorityDistrict_(row[districtCol - 1], priorityDistricts)) return 1;
  return 2;
}

function getSortDateValue_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) return value.getTime();
  const parsed = Date.parse(value);
  return isNaN(parsed) ? Number.MAX_SAFE_INTEGER : parsed;
}

function cancelRegistration(campSheetName, studentName, idLast5, reason, parentName) {
  requireActivityEnabled_();
  const sheet = findCampSheetByName_(campSheetName);
  if (!sheet) return {ok: false, result: '找不到營隊'};
  const match = findStudentInCamp_(sheet, studentName, idLast5, parentName);
  if (!match) return {ok: false, result: parentName ? '找不到學生，或姓名/身分證/家長姓名不符' : '找不到學生或身分證後五碼不符'};
  const headers = getHeaders(sheet);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  const cancelStatusCol = ensureColumn(sheet, '取消狀態');
  const cancelTimeCol = ensureColumn(sheet, '取消時間');
  const noteCol = ensureColumn(sheet, '備註');
  const originalStatus = normalizeStatus(sheet.getRange(match.rowIndex, statusCol).getValue());
  if (originalStatus === STATUS.CANCELLED) return {ok: false, result: '已取消過'};
  sheet.getRange(match.rowIndex, statusCol).setValue(STATUS.CANCELLED);
  sheet.getRange(match.rowIndex, cancelStatusCol).setValue('已取消');
  sheet.getRange(match.rowIndex, cancelTimeCol).setValue(new Date());
  sheet.getRange(match.rowIndex, noteCol).setValue(reason || '家長取消');
  const promoted = (originalStatus === STATUS.ACCEPTED || originalStatus === STATUS.PROMOTED || originalStatus === STATUS.LEGACY_PROMOTED)
    ? promoteWaitlist(sheet.getName(), match.studentName)
    : null;
  logCancellation_(sheet.getName(), match.studentName, match.idLast5, match.email, originalStatus, '已取消', promoted, reason || '家長取消');
  updateCampCounts();
  return {ok: true, result: '已取消', promoted: promoted};
}

function promoteWaitlist(campSheetName, cancelledStudentName) {
  requireActivityEnabled_();
  const sheet = findCampSheetByName_(campSheetName);
  if (!sheet || sheet.getLastRow() < 2) return null;
  const headers = getHeaders(sheet);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  const noteCol = ensureColumn(sheet, '備註');
  const promoteSourceCol = ensureColumn(sheet, '遞補來源');
  const confirmCol = ensureColumn(sheet, '是否確認參加');
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  for (let i = 0; i < values.length; i++) {
    if (normalizeStatus(values[i][statusCol - 1]) === STATUS.WAITLIST) {
      const rowIndex = i + 2;
      sheet.getRange(rowIndex, statusCol).setValue(STATUS.PROMOTED);
      sheet.getRange(rowIndex, noteCol).setValue('由 ' + (cancelledStudentName || '') + ' 取消後遞補');
      sheet.getRange(rowIndex, promoteSourceCol).setValue(cancelledStudentName || '');
      sheet.getRange(rowIndex, confirmCol).setValue('待確認');
      const promoted = getStudentInfoFromRow_(sheet, rowIndex);
      sendWaitlistSuccessNotificationForRow_(sheet.getName(), rowIndex);
      updateCampCounts();
      return promoted;
    }
  }
  return null;
}

function findCampSheetByName_(campSheetName) {
  const ss = getSs();
  const normalized = normalizeCampName(campSheetName);
  if (!normalized) return null;
  const course = getCourseRecords_().find(function(record) {
    return courseMatchesNormalizedName_(record, normalized);
  });
  if (course) {
    const exactSheet = ss.getSheetByName(course.sheetName);
    if (exactSheet) return exactSheet;
  }
  return ss.getSheets().find(function(sheet) {
    return !isSystemSheet(sheet.getName()) &&
      (normalizeCampName(sheet.getName()) === normalized ||
       normalizeCampName(sheet.getName()).indexOf(normalized) !== -1 ||
       normalized.indexOf(normalizeCampName(sheet.getName())) !== -1);
  }) || null;
}

function findStudentInCamp_(sheet, studentName, idLast5, parentName) {
  const headers = getHeaders(sheet);
  const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
  const idCol = getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber);
  const parentCol = getColumnIndexByAliases(headers, HEADER_ALIASES.parentName);
  const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
  const targetName = normalizeHeader(studentName);
  const targetLast5 = getIdLast5(idLast5);
  const targetParentName = normalizeHeader(parentName);
  if (!nameCol || !idCol || !targetName || !targetLast5 || sheet.getLastRow() < 2) return null;
  if (targetParentName && !parentCol) return null;
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const parentMatches = !targetParentName || normalizeHeader(row[parentCol - 1]) === targetParentName;
    if (normalizeHeader(row[nameCol - 1]) === targetName && getIdLast5(row[idCol - 1]) === targetLast5 && parentMatches) {
      return {
        rowIndex: i + 2,
        studentName: row[nameCol - 1],
        idLast5: targetLast5,
        email: emailCol ? row[emailCol - 1] : ''
      };
    }
  }
  return null;
}

function getStudentInfoFromRow_(sheet, rowIndex) {
  const headers = getHeaders(sheet);
  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  return {
    rowIndex: rowIndex,
    studentName: row[getColumnIndexByAliases(headers, HEADER_ALIASES.studentName) - 1],
    email: row[getColumnIndexByAliases(headers, HEADER_ALIASES.email) - 1],
    idLast5: getIdLast5(row[getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber) - 1])
  };
}

function logCancellation_(campName, studentName, idLast5, email, originalStatus, result, promoted, note) {
  const sheet = getOrCreateSheet(SHEET_NAMES.CANCEL_LOG, CANCEL_LOG_HEADERS);
  sheet.appendRow([
    new Date(),
    campName,
    studentName,
    idLast5,
    email,
    originalStatus,
    result,
    promoted ? promoted.studentName : '',
    promoted ? promoted.email : '',
    note || ''
  ]);
}
