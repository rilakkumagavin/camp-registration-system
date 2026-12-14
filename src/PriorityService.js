const SCHOOL_DISTRICT_MAP = {
  '蚵間國小': '新屋區',
  '永安國小': '新屋區',
  '笨港國小': '觀音區',
  '中興國小': '大溪區',
  '美華國小': '大溪區',
  '富岡國小': '楊梅區',
  '青溪國小': '桃園區'
};

const DISTRICT_PRIORITY_GROUPS = {
  '新屋區': ['新屋區', '觀音區'],
  '觀音區': ['觀音區', '新屋區'],
  '大溪區': ['大溪區', '復興區'],
  '復興區': ['復興區', '大溪區']
};

const TAOYUAN_DISTRICTS = [
  '桃園區', '中壢區', '平鎮區', '八德區', '楊梅區', '蘆竹區', '大溪區',
  '龍潭區', '龜山區', '大園區', '觀音區', '新屋區', '復興區'
];

function parseDistrictList_(value) {
  if (Array.isArray(value)) return value.map(normalizeHeader).filter(String);
  return String(value || '')
    .split(/[,\u3001、，;；\/\s]+/)
    .map(normalizeHeader)
    .filter(String);
}

function formatDistrictList_(districts) {
  return parseDistrictList_(districts).join('、');
}

function detectSchoolDistrict_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  const normalizedText = normalizeCampName(text);
  for (let i = 0; i < TAOYUAN_DISTRICTS.length; i++) {
    if (normalizedText.indexOf(normalizeCampName(TAOYUAN_DISTRICTS[i])) !== -1) return TAOYUAN_DISTRICTS[i];
  }
  const schoolNames = Object.keys(SCHOOL_DISTRICT_MAP);
  for (let j = 0; j < schoolNames.length; j++) {
    if (normalizedText.indexOf(normalizeCampName(schoolNames[j])) !== -1) return SCHOOL_DISTRICT_MAP[schoolNames[j]];
  }
  return '';
}

function defaultPriorityDistricts_(schoolDistrict) {
  const district = normalizeHeader(schoolDistrict);
  return DISTRICT_PRIORITY_GROUPS[district] || (district ? [district] : []);
}

function isPriorityDistrict_(district, priorityDistricts) {
  const normalizedDistrict = normalizeHeader(district);
  if (!normalizedDistrict) return false;
  return parseDistrictList_(priorityDistricts).indexOf(normalizedDistrict) !== -1;
}

function normalizeSchoolName_(value) {
  return normalizeCampName(String(value || '').replace(/國民小學/g, '國小'));
}

function isActivityLocationSchool_(studentSchool, course) {
  const normalizedStudentSchool = normalizeSchoolName_(studentSchool);
  if (!normalizedStudentSchool) return false;
  const courseSchools = [
    course.location,
    course.activityLocation,
    course.sheetName
  ].map(normalizeSchoolName_).filter(String);
  return courseSchools.some(function(courseSchool) {
    return courseSchool === normalizedStudentSchool ||
      courseSchool.indexOf(normalizedStudentSchool) !== -1 ||
      normalizedStudentSchool.indexOf(courseSchool) !== -1;
  });
}

function updateSummaryPriorityDistricts() {
  const summary = getSummarySheet_();
  ensureHeaders(summary, SUMMARY_HEADERS);
  const index = getSummaryHeaderIndexes_();
  if (!index.location || !index.schoolDistrict || !index.priorityDistricts || summary.getLastRow() < 2) return 0;
  const values = summary.getRange(2, 1, summary.getLastRow() - 1, summary.getLastColumn()).getValues();
  let updated = 0;
  values.forEach(function(row, offset) {
    const rowIndex = offset + 2;
    const location = row[index.location - 1];
    let schoolDistrict = String(row[index.schoolDistrict - 1] || '').trim();
    let priorityDistricts = String(row[index.priorityDistricts - 1] || '').trim();
    if (!schoolDistrict) {
      schoolDistrict = detectSchoolDistrict_(location);
      if (schoolDistrict) {
        summary.getRange(rowIndex, index.schoolDistrict).setValue(schoolDistrict);
        updated++;
      }
    }
    if (!priorityDistricts && schoolDistrict) {
      priorityDistricts = formatDistrictList_(defaultPriorityDistricts_(schoolDistrict));
      if (priorityDistricts) {
        summary.getRange(rowIndex, index.priorityDistricts).setValue(priorityDistricts);
        updated++;
      }
    }
  });
  SpreadsheetApp.getActive().toast('已更新總表優先錄取區域：' + updated + ' 格。');
  return updated;
}
