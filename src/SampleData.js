function createSampleData() {
  setupSystemSheets();
  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const headers = getHeaders(summary);
  if (summary.getLastRow() < 2) {
    appendRows(summary, [
      buildSummaryRow_(headers, {
        serial: 1,
        sheetName: '1富岡國小',
        date: new Date('2026-07-01'),
        courseName: '創客夏令營-木作課程(動手玩創意)',
        courseCategory: '測試資料',
        location: '富岡國小',
        activityLocation: '富岡國小',
        classroom: '自然教室',
        acceptedQuota: 2,
        waitlistQuota: 1,
        isOpen: true,
        keyword: '木作',
        audience: '國小3-6年級學生',
        contact: '承辦學校聯絡電話',
        organizerSchool: '富岡國小',
        note: '測試資料'
      }),
      buildSummaryRow_(headers, {
        serial: 2,
        sheetName: '2蚵間國小',
        date: new Date('2026-07-02'),
        courseName: '創客夏令營-Microbit 與初階遊戲設計',
        courseCategory: '測試資料',
        location: '蚵間國小',
        activityLocation: '蚵間國小',
        classroom: '電腦教室',
        acceptedQuota: 2,
        waitlistQuota: 1,
        isOpen: true,
        keyword: 'Microbit',
        audience: '國小3-6年級學生',
        contact: '承辦學校聯絡電話',
        organizerSchool: '蚵間國小',
        note: '測試資料'
      })
    ]);
  }
  createCampSheets();
  const camp = getOrCreateSheet('1富岡國小', CAMP_HEADERS);
  if (camp.getLastRow() < 2) {
    appendRows(camp, [
      [1, 1, '葷', '桃園區', '青溪國小', '王小明', '四年級', '王爸爸', '0912345678', 'A123450001', new Date('2015-01-01'), 'parent1@example.com', new Date('2026-05-01T08:00:00'), '', '', '', '', '', '', '', ''],
      [2, 1, '素', '桃園區', '青溪國小', '李小華', '五年級', '李媽媽', '0912345679', 'B223450002', new Date('2014-02-02'), 'parent2@example.com', new Date('2026-05-01T08:05:00'), '', '', '', '', '', '', '', ''],
      [3, 1, '葷', '中壢區', '中壢國小', '陳小安', '三年級', '陳爸爸', '0912345680', 'C323450003', new Date('2016-03-03'), 'parent3@example.com', new Date('2026-05-01T08:10:00'), '', '', '', '', '', '', '', '']
    ]);
  }
  assignAdmissionStatus();
  SpreadsheetApp.getActive().toast('測試資料已建立。');
}

function populateMakerOutreachCourses() {
  setupSystemSheets();
  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const headers = getHeaders(summary);
  const index = getSummaryHeaderIndexes_();
  const existing = getCourseRecords_().map(function(course) {
    return normalizeCampName(course.sheetName + '_' + course.courseName);
  });
  const rows = [
    ['7月1日', '創意玩木作', '國小4-6年級學生', '青溪國小', '蚵間國小', 30, '承辦學校聯絡電話'],
    ['7月1日', 'AI 學程式・小車玩科技', '國小4-6年級學生', '青溪國小', '永安國小', 30, '承辦學校聯絡電話'],
    ['7月3日', 'Micro:bit與初階遊戲設計', '國小4-6年級學生', '青溪國小', '笨港國小', 30, '承辦學校聯絡電話'],
    ['7月3日', '木作-學習基本木工工具操作，製作簡易陀螺及發射器', '國小4-6年級學生', '青溪國小', '中興國小', 20, '承辦學校聯絡電話'],
    ['7月6日', '我是機關王積木變變變', '國小4-6年級學生', '青溪國小', '美華國小', 30, '承辦學校聯絡電話']
  ];
  const startSerial = Math.max(0, summary.getLastRow() - 1);
  const output = [];
  rows.forEach(function(item, offset) {
    const serial = startSerial + output.length + 1;
    const sheetName = serial + item[4];
    const key = normalizeCampName(sheetName + '_' + item[1]);
    if (existing.indexOf(key) !== -1) return;
    output.push(buildSummaryRow_(headers, {
      serial: serial,
      sheetName: sheetName,
      date: item[0],
      courseName: item[1],
      courseCategory: '創客下鄉',
      location: item[4],
      activityLocation: item[4],
      classroom: item[4] === '永安國小' || item[4] === '笨港國小' ? '電腦教室' : '美勞教室',
      acceptedQuota: item[5],
      waitlistQuota: DEFAULT_WAITLIST_QUOTA,
      isOpen: true,
      keyword: item[1],
      audience: item[2],
      contact: item[6],
      organizerSchool: item[3],
      note: ''
    }));
  });
  appendRows(summary, output);
  createCampSheets();
  SpreadsheetApp.getActive().toast('創客下鄉課程資料已匯入：' + output.length + ' 筆。');
  return output.length;
}

function buildSummaryRow_(headers, course) {
  return headers.map(function(header) {
    const normalized = normalizeHeader(header);
    if (normalized === normalizeHeader('序號')) return course.serial;
    if (normalized === normalizeHeader('工作表名稱')) return course.sheetName;
    if (normalized === normalizeHeader('時間')) return course.date;
    if (normalized === normalizeHeader('名稱') || normalized === normalizeHeader('課程名稱')) return course.courseName;
    if (normalized === normalizeHeader('課程類別')) return course.courseCategory;
    if (normalized === normalizeHeader('地點')) return course.location;
    if (normalized === normalizeHeader('學校所在區域')) return course.schoolDistrict || detectSchoolDistrict_(course.location);
    if (normalized === normalizeHeader('優先錄取區域')) {
      const schoolDistrict = course.schoolDistrict || detectSchoolDistrict_(course.location);
      return course.priorityDistricts || formatDistrictList_(defaultPriorityDistricts_(schoolDistrict));
    }
    if (normalized === normalizeHeader('活動地點')) return course.activityLocation || course.location;
    if (normalized === normalizeHeader('目前人數')) return '';
    if (normalized === normalizeHeader('上課教室')) return course.classroom;
    if (normalized === normalizeHeader('正取名額')) return course.acceptedQuota;
    if (normalized === normalizeHeader('備取名額')) return course.waitlistQuota;
    if (normalized === normalizeHeader('是否開放報名')) return course.isOpen;
    if (normalized === normalizeHeader('表單課程關鍵字')) return course.keyword;
    if (normalized === normalizeHeader('對象')) return course.audience || '';
    if (normalized === normalizeHeader('聯絡人')) return course.contact || '';
    if (normalized === normalizeHeader('承辦學校')) return course.organizerSchool || '';
    if (normalized === normalizeHeader('備註')) return course.note;
    return '';
  });
}
