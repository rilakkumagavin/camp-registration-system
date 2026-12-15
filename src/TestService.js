function autoFixSystemIssues() {
  const fixed = [];
  setupSystemSheets();
  fixed.push('\u5df2\u6aa2\u67e5\u7cfb\u7d71\u5fc5\u8981\u5de5\u4f5c\u8868');

  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  fixed.push('\u5df2\u6aa2\u67e5\u7e3d\u8868\u6a19\u984c\u6b04');

  try {
    renameManagementFormResponseSheets();
    fixed.push('\u5df2\u6574\u7406\u8868\u55ae\u56de\u61c9\u5206\u9801');
  } catch (error) {
    fixed.push('\u8868\u55ae\u56de\u61c9\u5206\u9801\u6574\u7406\u7565\u904e\uff1a' + error.message);
  }

  createCampSheets();
  fixed.push('\u5df2\u6aa2\u67e5\u71df\u968a\u5de5\u4f5c\u8868');

  updateCampCounts();
  fixed.push('\u5df2\u66f4\u65b0\u5831\u540d\u4eba\u6578');

  const issues = systemCheck();
  fixed.push('\u7cfb\u7d71\u6aa2\u67e5\u5b8c\u6210\uff0c\u63d0\u9192\u9805\u76ee\uff1a' + issues.length);
  writeAutomatedTestLog_('\u81ea\u52d5\u4fee\u6b63', fixed.map(function(item) {
    return ['PASS', item, ''];
  }));
  SpreadsheetApp.getActive().toast('\u81ea\u52d5\u4fee\u6b63\u5b8c\u6210\uff1a' + fixed.length + ' \u9805');
  return fixed;
}

function runAutomatedSystemTest() {
  const results = [];
  const originalEmailTestMode = getSetting('emailTestMode', 'TRUE');
  const originalActivityEnabled = getSetting('activityEnabled', 'FALSE');
  setSetting_('emailTestMode', 'TRUE', '\u81ea\u52d5\u6e2c\u8a66\u671f\u9593\u907f\u514d\u5be6\u969b\u5bc4\u4fe1');
  setSetting_('activityEnabled', 'TRUE', '\u81ea\u52d5\u6e2c\u8a66\u671f\u9593\u66ab\u6642\u555f\u7528\u6d3b\u52d5\u6d41\u7a0b');

  try {
    autoFixSystemIssues();
    results.push(['PASS', '\u81ea\u52d5\u4fee\u6b63\u6d41\u7a0b', '\u5b8c\u6210']);
  } catch (error) {
    results.push(['FAIL', '\u81ea\u52d5\u4fee\u6b63\u6d41\u7a0b', error.message]);
  }

  try {
    testAdmissionCancellationPromotion_(results);
  } catch (error) {
    results.push(['FAIL', '\u6b63\u5099\u53d6/\u53d6\u6d88/\u905e\u88dc\u6d41\u7a0b', error.stack || error.message]);
  }

  try {
    testActivityLocationSchoolPriority_(results);
  } catch (error) {
    results.push(['FAIL', '活動地點學校優先錄取', error.stack || error.message]);
  }

  try {
    testGradeEligibility_(results);
  } catch (error) {
    results.push(['FAIL', '年級資格判斷', error.stack || error.message]);
  }

  try {
    testAllEligibleStudentsBecomeWaitlist_(results);
  } catch (error) {
    results.push(['FAIL', '合格學生全部列備取', error.stack || error.message]);
  }

  try {
    testCancellationFormAutomation_(results);
  } catch (error) {
    results.push(['FAIL', '取消表單自動遞補', error.stack || error.message]);
  } finally {
    cleanupAutomatedTestArtifacts_();
    cleanupCancellationFormAutomationTestArtifacts_();
    setSetting_('emailTestMode', originalEmailTestMode, '\u5df2\u9084\u539f\u81ea\u52d5\u6e2c\u8a66\u524d\u8a2d\u5b9a');
    setSetting_('activityEnabled', originalActivityEnabled, '\u5df2\u9084\u539f\u81ea\u52d5\u6e2c\u8a66\u524d\u8a2d\u5b9a');
  }

  try {
    const issues = systemCheck();
    results.push([issues.length ? 'WARN' : 'PASS', '\u7cfb\u7d71\u6aa2\u67e5', '\u63d0\u9192\u9805\u76ee\uff1a' + issues.length]);
  } catch (error) {
    results.push(['FAIL', '\u7cfb\u7d71\u6aa2\u67e5', error.message]);
  }

  writeAutomatedTestLog_('\u81ea\u52d5\u6e2c\u8a66', results);
  const failed = results.filter(function(row) { return row[0] === 'FAIL'; }).length;
  const warnings = results.filter(function(row) { return row[0] === 'WARN'; }).length;
  SpreadsheetApp.getActive().toast('自動測試完成：' + (results.length - failed - warnings) + ' 通過 / ' + warnings + ' 提醒 / ' + failed + ' 失敗');
  return results;
}

function runCancellationPromotionTestAndRestore() {
  const results = [];
  const originalEmailTestMode = getSetting('emailTestMode', 'TRUE');
  const originalActivityEnabled = getSetting('activityEnabled', 'FALSE');
  setSetting_('emailTestMode', 'TRUE', '取消遞補自動測試期間避免實際寄信');
  setSetting_('activityEnabled', 'TRUE', '取消遞補自動測試期間暫時啟用活動流程');
  try {
    testCancellationFormAutomation_(results);
  } catch (error) {
    results.push(['FAIL', '取消表單自動遞補', error.stack || error.message]);
  } finally {
    cleanupAutomatedTestArtifacts_();
    cleanupCancellationFormAutomationTestArtifacts_();
    setSetting_('emailTestMode', originalEmailTestMode, '已還原取消遞補自動測試前設定');
    setSetting_('activityEnabled', originalActivityEnabled, '已還原取消遞補自動測試前設定');
  }
  writeAutomatedTestLog_('取消遞補自動測試', results);
  const failed = results.filter(function(row) { return row[0] === 'FAIL'; }).length;
  SpreadsheetApp.getActive().toast('取消遞補自動測試完成：' + (results.length - failed) + ' 通過 / ' + failed + ' 失敗，測試資料已還原。');
  return results;
}

function testAdmissionCancellationPromotion_(results) {
  const ss = getSs();
  const testSheetName = '__AUTO_TEST_CAMP__';
  cleanupAutomatedTestArtifacts_();

  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const summaryHeaders = getHeaders(summary);
  const testCourse = {
    serial: 9999,
    sheetName: testSheetName,
    date: '2099/1/1',
    courseName: '\u81ea\u52d5\u6e2c\u8a66\u8ab2\u7a0b',
    location: '\u6e2c\u8a66\u5b78\u6821',
    activityLocation: '\u6e2c\u8a66\u5b78\u6821',
    classroom: '\u6e2c\u8a66\u6559\u5ba4',
    acceptedQuota: 1,
    waitlistQuota: 2,
    isOpen: true,
    keyword: '\u81ea\u52d5\u6e2c\u8a66',
    audience: '\u6e2c\u8a66\u5c0d\u8c61',
    contact: 'test@example.com',
    organizerSchool: '\u6e2c\u8a66\u627f\u8fa6',
    courseCategory: '\u81ea\u52d5\u6e2c\u8a66'
  };
  summary.appendRow(buildAutomatedTestSummaryRow_(summaryHeaders, testCourse));

  const campSheet = getOrCreateSheet(testSheetName, CAMP_HEADERS);
  campSheet.clear();
  ensureHeaders(campSheet, CAMP_HEADERS);
  appendRows(campSheet, buildAutomatedTestCampRows_());
  assignAdmissionStatusForSingleSheet_(campSheet, testCourse);

  const statusCol = getColumnIndexByAliases(getHeaders(campSheet), HEADER_ALIASES.status);
  const firstStatus = normalizeStatus(campSheet.getRange(2, statusCol).getValue());
  const secondStatus = normalizeStatus(campSheet.getRange(3, statusCol).getValue());
  if (firstStatus !== STATUS.ACCEPTED || secondStatus !== STATUS.WAITLIST) {
    throw new Error('\u6b63\u5099\u53d6\u5206\u914d\u7d50\u679c\u4e0d\u7b26\u9810\u671f');
  }
  results.push(['PASS', '\u6b63\u5099\u53d6\u5206\u914d', '\u6b63\u53d61\u540d\uff0c\u5099\u53d62\u540d']);

  const cancelResult = cancelRegistration(testSheetName, '\u6e2c\u8a66\u5b78\u751f\u4e00', getIdLast5(campSheet.getRange(2, getColumnIndexByAliases(getHeaders(campSheet), HEADER_ALIASES.idNumber)).getValue()), '\u81ea\u52d5\u6e2c\u8a66\u53d6\u6d88');
  if (!cancelResult.ok) throw new Error('\u53d6\u6d88\u6d41\u7a0b\u5931\u6557\uff1a' + cancelResult.result);

  const promotedStatus = normalizeStatus(campSheet.getRange(3, statusCol).getValue());
  if (promotedStatus !== STATUS.PROMOTED) {
    throw new Error('\u5099\u53d6\u905e\u88dc\u6c92\u6709\u6539\u6210\u905e\u88dc\u6b63\u53d6');
  }
  results.push(['PASS', '\u53d6\u6d88\u8207\u81ea\u52d5\u905e\u88dc', '\u5099\u53d6\u5df2\u905e\u88dc\u6b63\u53d6']);
}

function testActivityLocationSchoolPriority_(results) {
  const testSheetName = '__AUTO_TEST_CAMP__';
  cleanupAutomatedTestArtifacts_();

  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const summaryHeaders = getHeaders(summary);
  const testCourse = {
    serial: 9999,
    sheetName: testSheetName,
    date: '2099/1/1',
    courseName: '活動地點學校優先測試',
    location: '蚵間國小',
    activityLocation: '蚵間國小',
    classroom: '測試教室',
    acceptedQuota: 1,
    waitlistQuota: 2,
    isOpen: true,
    keyword: '活動地點學校優先測試',
    audience: '測試對象',
    contact: 'test@example.com',
    organizerSchool: '測試承辦',
    courseCategory: '自動測試',
    schoolDistrict: '新屋區',
    priorityDistricts: '新屋區、觀音區'
  };
  summary.appendRow(buildAutomatedTestSummaryRow_(summaryHeaders, testCourse));

  const campSheet = getOrCreateSheet(testSheetName, CAMP_HEADERS);
  campSheet.clear();
  ensureHeaders(campSheet, CAMP_HEADERS);
  appendRows(campSheet, buildActivityLocationSchoolPriorityRows_());
  assignAdmissionStatusForSingleSheet_(campSheet, testCourse);

  const headers = getHeaders(campSheet);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  const schoolCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentSchool);
  const firstStatus = normalizeStatus(campSheet.getRange(2, statusCol).getValue());
  const firstSchool = campSheet.getRange(2, schoolCol).getValue();
  if (firstStatus !== STATUS.ACCEPTED || normalizeSchoolName_(firstSchool) !== normalizeSchoolName_('蚵間國小')) {
    throw new Error('活動地點學校學生未排入第一順位正取');
  }
  results.push(['PASS', '活動地點學校優先錄取', '活動地點學校學生優先於同區較早報名學生']);
}

function testGradeEligibility_(results) {
  if (!isEligibleGradeForCamp_('3升四')) throw new Error('3升四應可錄取');
  if (!isEligibleGradeForCamp_('三升四')) throw new Error('三升四應可錄取');
  if (!isEligibleGradeForCamp_('5年6班')) throw new Error('5年級應可錄取');
  if (isEligibleGradeForCamp_('2升三')) throw new Error('2升三不應錄取');
  if (isEligibleGradeForCamp_('1年7班')) throw new Error('1年級不應錄取');
  results.push(['PASS', '年級資格判斷', '3升四可錄取，1、2年級不錄取']);
}

function testAllEligibleStudentsBecomeWaitlist_(results) {
  const testSheetName = '__AUTO_TEST_CAMP__';
  cleanupAutomatedTestArtifacts_();

  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const summaryHeaders = getHeaders(summary);
  const testCourse = {
    serial: 9999,
    sheetName: testSheetName,
    date: '2099/1/1',
    courseName: '合格學生全部列備取測試',
    location: '測試學校',
    activityLocation: '測試學校',
    classroom: '測試教室',
    acceptedQuota: 1,
    waitlistQuota: 1,
    isOpen: true,
    keyword: '合格學生全部列備取測試',
    audience: '測試對象',
    contact: 'test@example.com',
    organizerSchool: '測試承辦',
    courseCategory: '自動測試'
  };
  summary.appendRow(buildAutomatedTestSummaryRow_(summaryHeaders, testCourse));

  const campSheet = getOrCreateSheet(testSheetName, CAMP_HEADERS);
  campSheet.clear();
  ensureHeaders(campSheet, CAMP_HEADERS);
  appendRows(campSheet, buildAllEligibleWaitlistRows_());
  assignAdmissionStatusForSingleSheet_(campSheet, testCourse);

  const statusCol = getColumnIndexByAliases(getHeaders(campSheet), HEADER_ALIASES.status);
  const statuses = campSheet.getRange(2, statusCol, 4, 1).getValues().map(function(row) {
    return normalizeStatus(row[0]);
  });
  if (statuses[0] !== STATUS.ACCEPTED || statuses[1] !== STATUS.WAITLIST || statuses[2] !== STATUS.WAITLIST || statuses[3] !== STATUS.REJECTED) {
    throw new Error('正取後所有年級合格學生應為備取，年級不符才未錄取：' + statuses.join(','));
  }
  results.push(['PASS', '合格學生全部列備取', '正取額滿後不受備取名額限制，合格者皆列備取']);
}

function testCancellationFormAutomation_(results) {
  const ss = getSs();
  const testSheetName = '__AUTO_TEST_CAMP__';
  const formSheetName = '__AUTO_TEST_CANCEL_FORM__';
  cleanupAutomatedTestArtifacts_();
  cleanupCancellationFormAutomationTestArtifacts_();

  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const summaryHeaders = getHeaders(summary);
  const testCourse = {
    serial: 9999,
    sheetName: testSheetName,
    date: '2099/1/1',
    courseName: '取消表單自動遞補測試',
    location: '測試學校',
    activityLocation: '測試學校',
    classroom: '測試教室',
    acceptedQuota: 1,
    waitlistQuota: 10,
    isOpen: true,
    keyword: '取消表單自動遞補測試',
    audience: '測試對象',
    contact: 'test@example.com',
    organizerSchool: '測試承辦',
    courseCategory: '自動測試'
  };
  summary.appendRow(buildAutomatedTestSummaryRow_(summaryHeaders, testCourse));

  const campSheet = getOrCreateSheet(testSheetName, CAMP_HEADERS);
  campSheet.clear();
  ensureHeaders(campSheet, CAMP_HEADERS);
  appendRows(campSheet, buildCancellationFormAutomationCampRows_());
  assignAdmissionStatusForSingleSheet_(campSheet, testCourse);

  const formSheet = getOrCreateSheet(formSheetName, ['時間戳記', '營隊名稱', '學生姓名', '身分證字號', '家長姓名']);
  formSheet.clear();
  formSheet.getRange(1, 1, 1, 5).setValues([['時間戳記', '營隊名稱', '學生姓名', '身分證字號', '家長姓名']]);
  formSheet.appendRow([new Date(), '取消表單自動遞補測試_測試學校', '測試取消學生', 'A123450001', '測試取消家長']);

  const result = processCancellationResponseRow_(formSheet, 2);
  if (!result.ok) throw new Error('取消表單列處理失敗：' + result.result);

  const headers = getHeaders(campSheet);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  const confirmCol = getColumnIndexByAliases(headers, HEADER_ALIASES.confirmJoin);
  const firstStatus = normalizeStatus(campSheet.getRange(2, statusCol).getValue());
  const secondStatus = normalizeStatus(campSheet.getRange(3, statusCol).getValue());
  const secondConfirm = confirmCol ? String(campSheet.getRange(3, confirmCol).getValue() || '') : '';
  if (firstStatus !== STATUS.CANCELLED) throw new Error('原正取學生未改為取消');
  if (secondStatus !== STATUS.PROMOTED) throw new Error('下一位備取學生未改為遞補正取');
  if (secondConfirm !== '待確認') throw new Error('遞補學生未標記待確認');

  const processedCol = getColumnIndexByAliases(getHeaders(formSheet), HEADER_ALIASES.processed);
  if (!processedCol || String(formSheet.getRange(2, processedCol).getValue() || '') !== '已處理') {
    throw new Error('測試表單列未標記已處理');
  }
  results.push(['PASS', '取消表單自動遞補', '課程名稱_學校比對成功，取消後已自動遞補下一位']);

  cleanupAutomatedTestArtifacts_();
  cleanupCancellationFormAutomationTestArtifacts_();
}

function assignAdmissionStatusForSingleSheet_(sheet, course) {
  assignAdmissionStatusForSheet_(sheet, course);
}

function buildAutomatedTestCampRows_() {
  const students = [
    ['\u6e2c\u8a66\u5b78\u751f\u4e00', 'A123450001', 'test1@example.com', new Date(2099, 0, 1, 8, 0, 0)],
    ['\u6e2c\u8a66\u5b78\u751f\u4e8c', 'B123450002', 'test2@example.com', new Date(2099, 0, 1, 8, 1, 0)],
    ['\u6e2c\u8a66\u5b78\u751f\u4e09', 'C123450003', 'test3@example.com', new Date(2099, 0, 1, 8, 2, 0)]
  ];
  return students.map(function(student, index) {
    return CAMP_HEADERS.map(function(header) {
      const normalized = normalizeHeader(header);
      if (normalized === normalizeHeader('\u5e8f\u865f')) return index + 1;
      if (normalized === normalizeHeader('\u68af\u6b21')) return 9999;
      if (normalized === normalizeHeader('\u8477\u7d20') || normalized === normalizeHeader('\u7d20\u98df')) return '\u8477';
      if (normalized === normalizeHeader('\u9109\u93ae\u5340')) return '\u6e2c\u8a66\u5340';
      if (normalized === normalizeHeader('\u5b78\u6821')) return '\u6e2c\u8a66\u5b78\u6821';
      if (normalized === normalizeHeader('\u59d3\u540d')) return student[0];
      if (normalized === normalizeHeader('\u5e74\u7d1a')) return '4';
      if (normalized === normalizeHeader('\u5bb6\u9577\u59d3\u540d')) return '\u6e2c\u8a66\u5bb6\u9577';
      if (normalized === normalizeHeader('\u806f\u7d61\u96fb\u8a71')) return '0912345678';
      if (normalized === normalizeHeader('\u8eab\u5206\u8b49\u865f') || normalized === normalizeHeader('\u8eab\u4efd\u8b49\u865f')) return student[1];
      if (normalized === normalizeHeader('\u51fa\u751f\u5e74\u6708\u65e5')) return new Date(2015, 0, 1);
      if (normalized === normalizeHeader('Email')) return student[2];
      if (normalized === normalizeHeader('\u65b0\u589e\u65e5\u671f')) return student[3];
      return '';
    });
  });
}

function buildActivityLocationSchoolPriorityRows_() {
  const students = [
    ['同區較早報名', 'A123450001', 'early@example.com', new Date(2099, 0, 1, 8, 0, 0), '新屋區', '永安國小'],
    ['活動學校較晚報名', 'B123450002', 'venue@example.com', new Date(2099, 0, 1, 8, 5, 0), '新屋區', '蚵間國小'],
    ['外區學生', 'C123450003', 'other@example.com', new Date(2099, 0, 1, 7, 55, 0), '桃園區', '青溪國小']
  ];
  return students.map(function(student, index) {
    return CAMP_HEADERS.map(function(header) {
      const normalized = normalizeHeader(header);
      if (normalized === normalizeHeader('序號')) return index + 1;
      if (normalized === normalizeHeader('梯次')) return 9999;
      if (normalized === normalizeHeader('葷素') || normalized === normalizeHeader('素食')) return '葷';
      if (normalized === normalizeHeader('鄉鎮區')) return student[4];
      if (normalized === normalizeHeader('學校')) return student[5];
      if (normalized === normalizeHeader('姓名')) return student[0];
      if (normalized === normalizeHeader('年級')) return '4';
      if (normalized === normalizeHeader('家長姓名')) return '測試家長';
      if (normalized === normalizeHeader('聯絡電話')) return '0912345678';
      if (normalized === normalizeHeader('身分證號') || normalized === normalizeHeader('身份證號')) return student[1];
      if (normalized === normalizeHeader('出生年月日')) return new Date(2015, 0, 1);
      if (normalized === normalizeHeader('Email')) return student[2];
      if (normalized === normalizeHeader('新增日期')) return student[3];
      return '';
    });
  });
}

function buildAllEligibleWaitlistRows_() {
  const students = [
    ['正取學生', 'A123450001', 'accepted@example.com', new Date(2099, 0, 1, 8, 0, 0), '4年級'],
    ['備取學生一', 'B123450002', 'wait1@example.com', new Date(2099, 0, 1, 8, 1, 0), '5年級'],
    ['備取學生二', 'C123450003', 'wait2@example.com', new Date(2099, 0, 1, 8, 2, 0), '3升四'],
    ['年級不符學生', 'D123450004', 'badgrade@example.com', new Date(2099, 0, 1, 8, 3, 0), '2年級']
  ];
  return students.map(function(student, index) {
    return CAMP_HEADERS.map(function(header) {
      const normalized = normalizeHeader(header);
      if (normalized === normalizeHeader('序號')) return index + 1;
      if (normalized === normalizeHeader('梯次')) return 9999;
      if (normalized === normalizeHeader('葷素') || normalized === normalizeHeader('素食')) return '葷';
      if (normalized === normalizeHeader('鄉鎮區')) return '測試區';
      if (normalized === normalizeHeader('學校')) return '測試學校';
      if (normalized === normalizeHeader('姓名')) return student[0];
      if (normalized === normalizeHeader('年級')) return student[4];
      if (normalized === normalizeHeader('家長姓名')) return '測試家長';
      if (normalized === normalizeHeader('聯絡電話')) return '0912345678';
      if (normalized === normalizeHeader('身分證號') || normalized === normalizeHeader('身份證號')) return student[1];
      if (normalized === normalizeHeader('出生年月日')) return new Date(2015, 0, 1);
      if (normalized === normalizeHeader('Email')) return student[2];
      if (normalized === normalizeHeader('新增日期')) return student[3];
      return '';
    });
  });
}

function buildCancellationFormAutomationCampRows_() {
  const students = [
    ['測試取消學生', 'A123450001', 'cancel@example.com', new Date(2099, 0, 1, 8, 0, 0), '測試取消家長'],
    ['測試遞補學生', 'B123450002', 'promote@example.com', new Date(2099, 0, 1, 8, 1, 0), '測試遞補家長']
  ];
  return students.map(function(student, index) {
    return CAMP_HEADERS.map(function(header) {
      const normalized = normalizeHeader(header);
      if (normalized === normalizeHeader('序號')) return index + 1;
      if (normalized === normalizeHeader('梯次')) return 9999;
      if (normalized === normalizeHeader('葷素') || normalized === normalizeHeader('素食')) return '葷';
      if (normalized === normalizeHeader('鄉鎮區')) return '測試區';
      if (normalized === normalizeHeader('學校')) return '測試學校';
      if (normalized === normalizeHeader('姓名')) return student[0];
      if (normalized === normalizeHeader('年級')) return '4年級';
      if (normalized === normalizeHeader('家長姓名')) return student[4];
      if (normalized === normalizeHeader('聯絡電話')) return '0912345678';
      if (normalized === normalizeHeader('身分證號') || normalized === normalizeHeader('身份證號')) return student[1];
      if (normalized === normalizeHeader('出生年月日')) return new Date(2015, 0, 1);
      if (normalized === normalizeHeader('Email')) return student[2];
      if (normalized === normalizeHeader('新增日期')) return student[3];
      return '';
    });
  });
}

function buildAutomatedTestSummaryRow_(headers, course) {
  return headers.map(function(header) {
    const normalized = normalizeHeader(header);
    if (normalized === normalizeHeader('\u5e8f\u865f')) return course.serial;
    if (normalized === normalizeHeader('\u5de5\u4f5c\u8868\u540d\u7a31')) return course.sheetName;
    if (normalized === normalizeHeader('\u6642\u9593')) return course.date;
    if (normalized === normalizeHeader('\u540d\u7a31') || normalized === normalizeHeader('\u8ab2\u7a0b\u540d\u7a31')) return course.courseName;
    if (normalized === normalizeHeader('\u5730\u9ede')) return course.location;
    if (normalized === normalizeHeader('\u5b78\u6821\u6240\u5728\u5340\u57df')) return course.schoolDistrict || detectSchoolDistrict_(course.location);
    if (normalized === normalizeHeader('\u512a\u5148\u9304\u53d6\u5340\u57df')) {
      const schoolDistrict = course.schoolDistrict || detectSchoolDistrict_(course.location);
      return course.priorityDistricts || formatDistrictList_(defaultPriorityDistricts_(schoolDistrict));
    }
    if (normalized === normalizeHeader('\u76ee\u524d\u4eba\u6578')) return '';
    if (normalized === normalizeHeader('\u6b63\u53d6\u540d\u984d')) return course.acceptedQuota;
    if (normalized === normalizeHeader('\u5099\u53d6\u540d\u984d')) return course.waitlistQuota;
    if (normalized === normalizeHeader('\u662f\u5426\u958b\u653e\u5831\u540d')) return course.isOpen;
    if (normalized === normalizeHeader('\u8868\u55ae\u8ab2\u7a0b\u95dc\u9375\u5b57')) return course.keyword;
    if (normalized === normalizeHeader('\u6d3b\u52d5\u5730\u9ede')) return course.activityLocation;
    if (normalized === normalizeHeader('\u4e0a\u8ab2\u6559\u5ba4')) return course.classroom;
    if (normalized === normalizeHeader('\u5c0d\u8c61')) return course.audience;
    if (normalized === normalizeHeader('\u806f\u7d61\u4eba')) return course.contact;
    if (normalized === normalizeHeader('\u627f\u8fa6\u5b78\u6821')) return course.organizerSchool;
    if (normalized === normalizeHeader('\u8ab2\u7a0b\u985e\u5225')) return course.courseCategory;
    return '';
  });
}

function cleanupAutomatedTestArtifacts_() {
  const ss = getSs();
  const testSheet = ss.getSheetByName('__AUTO_TEST_CAMP__');
  if (testSheet) ss.deleteSheet(testSheet);
  removeRowsContainingValue_(getSummarySheet_(), '__AUTO_TEST_CAMP__');
  const cancelLog = ss.getSheetByName(SHEET_NAMES.CANCEL_LOG);
  if (cancelLog) removeRowsContainingValue_(cancelLog, '__AUTO_TEST_CAMP__');
  const mailLog = ss.getSheetByName(SHEET_NAMES.MAIL_LOG);
  if (mailLog) removeRowsContainingValue_(mailLog, '__AUTO_TEST_CAMP__');
}

function cleanupCancellationFormAutomationTestArtifacts_() {
  const ss = getSs();
  const formSheet = ss.getSheetByName('__AUTO_TEST_CANCEL_FORM__');
  if (formSheet) ss.deleteSheet(formSheet);
}

function removeRowsContainingValue_(sheet, value) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const values = sheet.getDataRange().getValues();
  for (let r = values.length - 1; r >= 1; r--) {
    if (values[r].join('|').indexOf(value) !== -1) sheet.deleteRow(r + 1);
  }
}

function writeAutomatedTestLog_(type, rows) {
  const sheet = getOrCreateSheet('\u81ea\u52d5\u6e2c\u8a66\u7d00\u9304', ['\u6642\u9593', '\u985e\u578b', '\u7d50\u679c', '\u9805\u76ee', '\u8a0a\u606f']);
  ensureHeaders(sheet, ['\u6642\u9593', '\u985e\u578b', '\u7d50\u679c', '\u9805\u76ee', '\u8a0a\u606f']);
  const now = new Date();
  appendRows(sheet, rows.map(function(row) {
    return [now, type, row[0], row[1], row[2]];
  }));
  sheet.autoResizeColumns(1, 5);
}
