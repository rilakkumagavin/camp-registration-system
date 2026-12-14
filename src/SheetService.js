function getSummarySheet_() {
  return getOrCreateSheet(SHEET_NAMES.SUMMARY, SUMMARY_HEADERS);
}

function getSummaryHeaderIndexes_() {
  const sheet = getSummarySheet_();
  const headers = getHeaders(sheet);
  return {
    serial: getColumnIndexByAliases(headers, HEADER_ALIASES.serial),
    sheetName: getColumnIndexByAliases(headers, HEADER_ALIASES.sheetName),
    date: getColumnIndexByAliases(headers, HEADER_ALIASES.date),
    courseName: getColumnIndexByAliases(headers, HEADER_ALIASES.courseName),
    courseCategory: getColumnIndexByAliases(headers, HEADER_ALIASES.courseCategory),
    location: getColumnIndexByAliases(headers, HEADER_ALIASES.location),
    schoolDistrict: getColumnIndexByAliases(headers, HEADER_ALIASES.schoolDistrict),
    priorityDistricts: getColumnIndexByAliases(headers, HEADER_ALIASES.priorityDistricts),
    activityLocation: getColumnIndexByAliases(headers, HEADER_ALIASES.activityLocation),
    count: getColumnIndexByAliases(headers, HEADER_ALIASES.count),
    classroom: getColumnIndexByAliases(headers, HEADER_ALIASES.classroom),
    acceptedQuota: getColumnIndexByAliases(headers, HEADER_ALIASES.acceptedQuota),
    waitlistQuota: getColumnIndexByAliases(headers, HEADER_ALIASES.waitlistQuota),
    open: getColumnIndexByAliases(headers, HEADER_ALIASES.open),
    keyword: getColumnIndexByAliases(headers, HEADER_ALIASES.keyword),
    note: getColumnIndexByAliases(headers, HEADER_ALIASES.note)
  };
}

function getCourseRecords_() {
  const sheet = getSummarySheet_();
  const index = getSummaryHeaderIndexes_();
  const values = sheet.getDataRange().getValues();
  const records = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const sheetName = index.sheetName ? row[index.sheetName - 1] : '';
    const courseName = index.courseName ? row[index.courseName - 1] : '';
    if (!sheetName && !courseName) continue;
    records.push({
      rowIndex: r + 1,
      serial: index.serial ? row[index.serial - 1] : '',
      sheetName: safeSheetName(sheetName || courseName),
      courseName: String(courseName || '').trim(),
      courseCategory: index.courseCategory ? String(row[index.courseCategory - 1] || '').trim() : '',
      date: index.date ? row[index.date - 1] : '',
      location: index.location ? row[index.location - 1] : '',
      schoolDistrict: index.schoolDistrict ? String(row[index.schoolDistrict - 1] || '').trim() : '',
      priorityDistricts: index.priorityDistricts ? String(row[index.priorityDistricts - 1] || '').trim() : '',
      activityLocation: index.activityLocation ? row[index.activityLocation - 1] : '',
      classroom: index.classroom ? row[index.classroom - 1] : '',
      acceptedQuota: Number(index.acceptedQuota ? row[index.acceptedQuota - 1] : '') || DEFAULT_ACCEPTED_QUOTA,
      waitlistQuota: Number(index.waitlistQuota ? row[index.waitlistQuota - 1] : '') || DEFAULT_WAITLIST_QUOTA,
      isOpen: index.open ? row[index.open - 1] !== false : true,
      keyword: index.keyword ? String(row[index.keyword - 1] || '').trim() : '',
      note: index.note ? row[index.note - 1] : ''
    });
  }
  return records;
}

function getCourseBySheetName_(sheetName) {
  const normalized = normalizeCampName(sheetName);
  return getCourseRecords_().find(function(course) {
    return courseMatchesNormalizedName_(course, normalized);
  }) || null;
}

function getCourseMatchKeys_(course) {
  const values = [
    course.sheetName,
    course.courseName,
    course.location,
    course.activityLocation,
    course.sheetName + '_' + course.courseName,
    course.courseName + '_' + course.sheetName,
    course.courseName + '_' + course.location,
    course.location + '_' + course.courseName,
    course.courseName + '_' + course.activityLocation,
    course.activityLocation + '_' + course.courseName
  ];
  const keys = [];
  values.forEach(function(value) {
    const key = normalizeCampName(value);
    if (key && keys.indexOf(key) === -1) keys.push(key);
  });
  return keys;
}

function courseMatchesNormalizedName_(course, normalizedName) {
  if (!normalizedName) return false;
  return getCourseMatchKeys_(course).some(function(key) {
    if (!key) return false;
    if (key === normalizedName) return true;
    return key.length >= 4 &&
      (normalizedName.indexOf(key) !== -1 || key.indexOf(normalizedName) !== -1);
  });
}

function createCampSheets() {
  setupSystemSheets();
  updateSummaryPriorityDistricts();
  const ss = getSs();
  const summary = getSummarySheet_();
  const index = getSummaryHeaderIndexes_();
  if (!index.sheetName) throw new Error('總表缺少「工作表名稱」欄位。');
  const values = summary.getDataRange().getValues();
  const used = {};
  let created = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    let sheetName = safeSheetName(row[index.sheetName - 1]);
    if (!sheetName) continue;
    if (used[sheetName]) sheetName = uniqueSheetName(sheetName);
    used[sheetName] = true;
    if (!ss.getSheetByName(sheetName)) {
      ss.insertSheet(sheetName);
      created++;
    }
    const sheet = ss.getSheetByName(sheetName);
    ensureHeaders(sheet, CAMP_HEADERS);
    setColumnTextFormat(sheet, [
      getColumnIndexByAliases(getHeaders(sheet), HEADER_ALIASES.phone),
      getColumnIndexByAliases(getHeaders(sheet), HEADER_ALIASES.idNumber)
    ]);
  }
  SpreadsheetApp.getActive().toast('已建立/更新營隊工作表，新增 ' + created + ' 張。');
  return created;
}

function matchCourseToSheet(courseName) {
  const target = String(courseName || '').trim();
  const normalizedTarget = normalizeCampName(target);
  if (!normalizedTarget) {
    const unmatched = getOrCreateSheet(SHEET_NAMES.UNMATCHED, ['時間戳記', '課程名稱', '原因']);
    unmatched.appendRow([new Date(), target, '課程名稱空白']);
    return null;
  }
  const courses = getCourseRecords_().filter(function(course) { return course.isOpen; });
  let match = courses.find(function(course) {
    return courseMatchesNormalizedName_(course, normalizedTarget);
  });
  if (match) return match;
  match = courses.find(function(course) {
    return course.keyword && normalizedTarget.indexOf(normalizeCampName(course.keyword)) !== -1;
  });
  if (match) return match;
  match = courses.find(function(course) {
    return normalizedTarget.indexOf(normalizeCampName(course.courseName)) !== -1 ||
      normalizeCampName(course.courseName).indexOf(normalizedTarget) !== -1;
  });
  if (match) return match;
  const unmatched = getOrCreateSheet(SHEET_NAMES.UNMATCHED, ['時間戳記', '課程名稱', '原因']);
  unmatched.appendRow([new Date(), target, '找不到對應營隊']);
  return null;
}

function getCampSheets_() {
  const ss = getSs();
  const knownNames = getCourseRecords_().map(function(course) { return course.sheetName; });
  return ss.getSheets().filter(function(sheet) {
    if (isSystemSheet(sheet.getName())) return false;
    if (knownNames.indexOf(sheet.getName()) !== -1) return true;
    const headers = getHeaders(sheet);
    return getColumnIndexByAliases(headers, HEADER_ALIASES.studentName) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.idNumber) &&
      getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  });
}

function buildCourseTitleLines_(course) {
  const activityTitle = getSetting('activityTitle');
  return [
    activityTitle,
    '時間：' + formatTaiwanDate(course.date),
    '課程名稱：' + course.courseName,
    '地點：' + String(course.activityLocation || course.location || '') + String(course.classroom || '')
  ];
}
