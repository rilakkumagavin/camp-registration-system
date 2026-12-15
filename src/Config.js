const PROJECT_VERSION = '0.2.9';
const PROJECT_RELEASE_DATE = '2026-12-15';
const PROJECT_VERSION_NOTE = '修正：建立取消/遞補表單時誤把營隊工作表改名隱藏；測試發信模式下自動遞補與正式寄信一律不外寄；自動測試暫時啟用活動並還原；取消測試身分證後五碼；建立測試資料欄位對齊；重跑分配保留遞補身分；寄信前核對學生姓名、狀態與通知類型；從編輯器執行建立表單不再因對話框報錯。';

const SHEET_NAMES = {
  SETTINGS: '系統設定',
  SUMMARY: '總表',
  SUMMARY_NOTICE: '總表通知用',
  IMPORT: '匯入表',
  UNMATCHED: '未對應資料',
  CANCEL_LOG: '取消紀錄',
  MAIL_LOG: '通知紀錄',
  ADMISSION_MAIL_REVIEW: '錄取通知測試發送區',
  LEGACY_MAIL_LOG: '寄信紀錄總表',
  CANCEL_FORM_RESPONSES: '取消報名表單回應',
  CONFIRM_FORM_RESPONSES: '遞補確認表單回應',
  FORM_LINKS: '表單連結',
  AUTO_TEST_LOG: '自動測試紀錄',
  PUBLIC_LIST: '公告用名單',
  SCHOOL_LIST: '學校用名單',
  CHECK: '系統檢查'
  ,
  DUPLICATE_CHECK: '重複報名檢查'
};

const SYSTEM_SHEET_NAMES = [
  SHEET_NAMES.SETTINGS,
  SHEET_NAMES.SUMMARY,
  SHEET_NAMES.SUMMARY_NOTICE,
  SHEET_NAMES.IMPORT,
  SHEET_NAMES.UNMATCHED,
  SHEET_NAMES.CANCEL_LOG,
  SHEET_NAMES.MAIL_LOG,
  SHEET_NAMES.ADMISSION_MAIL_REVIEW,
  SHEET_NAMES.LEGACY_MAIL_LOG,
  SHEET_NAMES.PUBLIC_LIST,
  SHEET_NAMES.SCHOOL_LIST,
  SHEET_NAMES.CHECK,
  SHEET_NAMES.DUPLICATE_CHECK,
  'Form_Responses1',
  'Form_Responses2',
  'Confirm_Responses',
  '取消報名表單回應',
  '遞補確認表單回應',
  '對帳測試日誌'
];

const REQUIRED_SETTINGS = [
  ['activityEnabled', 'FALSE', '活動開關：FALSE 已結束，停止取消、遞補與所有寄信；TRUE 啟用'],
  ['activityYear', '115', '年度，可自由修改'],
  ['activityTitle', '桃園市115年度推動科學教育-「創客教室」(創客夏令營)活動', '公告與通知主標題'],
  ['organizerName', '', '通知信聯絡人'],
  ['organizerPhone', '', '通知信聯絡電話'],
  ['organizerEmail', '', '通知信聯絡 Email'],
  ['senderEmailAlias', '', '寄件別名 Email，需先在 Gmail 設定為可用寄件別名；空白則使用執行者帳號'],
  ['admissionMailTestRecipient', '', '錄取通知測試信收件人，正式寄送前會先寄到此信箱檢查'],
  ['cancelFormUrl', '', '取消報名用 Google 表單連結'],
  ['confirmFormUrl', '', '備取遞補確認用 Google 表單連結'],
  ['publicListUrl', '', '錄取名單公告連結'],
  ['reportTime', '活動當日上午 8:50', '報到時間'],
  ['bringItems', '水壺、環保餐具、筆袋', '攜帶物品'],
  ['lunchFeeKeyword', '創客教室', '課程名稱包含此關鍵字時顯示午餐費提示'],
  ['lunchFeeText', '自付午餐費100元(當日報到時收費)', '午餐費提示文字'],
  ['lunchFeeExcludedCategories', '創客下鄉', '這些課程類別不顯示午餐費，多個類別可用逗號分隔'],
  ['emailTestMode', 'TRUE', 'TRUE 時僅記錄不實際寄信'],
  ['maxEmailsPerRun', '80', '單次最多寄送通知數'],
  ['announcementEmailDelaySeconds', '3', '錄取名單公告通知每封信間隔秒數，避免短時間大量寄送'],
  ['reminderDays', '7,1', '課前通知天數']
];

const SUMMARY_HEADERS = ['序號', '工作表名稱', '時間', '名稱', '地點', '學校所在區域', '優先錄取區域', '目前人數', '正取名額', '備取名額', '是否開放報名', '表單課程關鍵字', '活動地點', '上課教室', '對象', '聯絡人', '承辦學校', '課程類別'];
const CAMP_HEADERS = ['序號', '梯次', '葷素', '鄉鎮區', '學校', '姓名', '年級', '家長姓名', '聯絡電話', '身分證號', '出生年月日', 'Email', '新增日期', '錄取狀態', '通知狀態', '取消狀態', '取消時間', '遞補來源', '備註', '是否確認參加', '活動通知'];
const IMPORT_HEADERS = ['營隊名稱', '序號', '姓名', '身分證後五碼', 'Email', '狀態（正取 / 備取 / 未錄取 / 取消）', '通知狀態（已通知 / 空白）', '備註', '通知狀態', '是否確認參加', '活動通知'];
const CANCEL_LOG_HEADERS = ['時間戳記', '營隊名稱', '學生姓名', '身分證後五碼', 'Email', '原狀態', '處理結果', '遞補學生姓名', '遞補學生 Email', '備註'];
const MAIL_LOG_HEADERS = ['寄送時間', '營隊名稱', '學生姓名', 'Email', '通知類型', '寄送狀態', '錯誤訊息'];
const ADMISSION_MAIL_REVIEW_HEADERS = ['建立時間', '營隊工作表', '列號', '學生姓名', 'Email', '通知類型', '錄取狀態', '測試寄送狀態', '正式寄送狀態', '主旨', '內容'];

const HEADER_ALIASES = {
  sheetName: ['工作表名稱', '營隊名稱', '營隊', '活動名稱'],
  courseName: ['名稱', '課程名稱', '活動名稱', '營隊名稱'],
  courseCategory: ['課程類別', '類別', '活動類別'],
  date: ['時間', '活動日期', '日期'],
  time2: ['時間2', '活動時間', '上課時間'],
  location: ['地點', '學校', '上課地點'],
  schoolDistrict: ['學校所在區域', '所在區域', '學校區域'],
  priorityDistricts: ['優先錄取區域', '優先區域', '優先鄉鎮區'],
  activityLocation: ['活動地點', '活動場地'],
  classroom: ['上課教室', '教室'],
  count: ['目前人數', '報名人數'],
  acceptedQuota: ['正取名額', '錄取名額', '名額'],
  waitlistQuota: ['備取名額', '候補名額'],
  open: ['是否開放報名', '開放報名'],
  keyword: ['表單課程關鍵字', '課程關鍵字', '關鍵字'],
  audience: ['對象', '參加對象', '適合對象'],
  contact: ['聯絡人', '聯絡資訊', '承辦聯絡人'],
  organizerSchool: ['承辦學校', '承辦單位'],
  serial: ['序號'],
  studentDistrict: ['鄉鎮區', '區域', '居住區域'],
  studentSchool: ['學校', '就讀學校', '就讀學校名稱'],
  grade: ['年級', '就讀年級', '升年級'],
  studentName: ['姓名', '學生姓名'],
  parentName: ['家長姓名'],
  phone: ['聯絡電話', '家長電話', '電話', '手機'],
  idNumber: ['身分證號', '身份證號', '身分證字號', '身份證字號', '學生身分證號', '學生身份證號', '學生身分證字號', '學生身份證字號'],
  idLast5: ['身分證後五碼', '身份證後五碼', '學生身分證後五碼', '學生身份證後五碼'],
  email: ['Email', 'EMail', '電子郵件', '電子郵件地址', '信箱'],
  addedAt: ['新增日期', '時間戳記', '報名時間'],
  status: ['錄取狀態', '狀態', '狀態（正取 / 備取 / 未錄取 / 取消）', '狀態（正取 / 候補 / 取消）'],
  noticeStatus: ['通知狀態', '通知狀態（已通知 / 空白）'],
  cancelStatus: ['取消狀態'],
  cancelTime: ['取消時間'],
  promoteSource: ['遞補來源'],
  note: ['備註'],
  processed: ['已處理', '處理狀態'],
  result: ['處理結果'],
  willingness: ['是否願意參加？', '是否願意參加', '願意參加'],
  confirmJoin: ['是否確認參加']
};

const STATUS = {
  ACCEPTED: '正取',
  WAITLIST: '備取',
  REJECTED: '未錄取',
  CANCELLED: '取消',
  PROMOTED: '遞補正取',
  LEGACY_PROMOTED: '正取(遞補)'
};

const DEFAULT_ACCEPTED_QUOTA = 30;
const DEFAULT_WAITLIST_QUOTA = 10;
