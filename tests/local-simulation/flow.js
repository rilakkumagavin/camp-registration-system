function CONFIRM_ROW(cfm, hh, camp, p, h) {
  const map = { '時間戳記': new Date(), '電子郵件地址': 'x@example.com', '營隊名稱': camp.getName(), '姓名': p[h.indexOf('姓名')], '身分證後五碼': String(p[h.indexOf('身分證號')]).slice(-5) };
  cfm.appendRow(hh.map(x => map[x] !== undefined ? map[x] : (/願意|參加|確認/.test(x) && !/已處理|結果/.test(x) ? '願意參加' : '')));
}
module.exports = function () {
  console.log('=== A. 全新試算表：初始化 → 建課 → 自動測試（activityEnabled 預設 FALSE）');
  run('initializeCampRegistrationSystem', 'initializeCampRegistrationSystem()');
  run('activityEnabled 預設值', "getSetting('activityEnabled','?')");
  run('populateMakerOutreachCourses（5 門課）', 'populateMakerOutreachCourses()');
  run('⑪ runAutomatedSystemTest', 'runAutomatedSystemTest()');
  run('activityEnabled 測後值', "getSetting('activityEnabled','?')");
  run('⑪-2 runCancellationPromotionTestAndRestore', 'runCancellationPromotionTestAndRestore()');
  console.log('自動測試紀錄（最後 10 列）:'); const log = table('自動測試紀錄'); if (log) log.slice(-10).forEach(r => console.log('   ', r.slice(0, 5).map(x => String(x).slice(0, 60)).join(' | ')));

  console.log('\n=== B. 正式操作流程（虛構報名 9 筆）');
  run('啟用活動', 'enableActivity()');
  const s = M.ACTIVE.getSheetByName('報名表單回應') || M.ACTIVE.insertSheet('報名表單回應');
  s.clear();
  s.appendRow(['時間戳記', '課程名稱', '葷素', '鄉鎮區', '學校', '姓名', '年級', '家長姓名', '聯絡電話', '身分證號', '出生年月日', 'Email']);
  const rows = [
    ['2027-05-01 08:00', '創意玩木作', '葷', '新屋區', '青溪國小', '甲同學', '五年級', '甲家長', '0911000001', 'T100000001', '2016-01-01', 'p1@example.com'],
    ['2027-05-01 08:01', '創意玩木作', '素', '新屋區', '蚵間國小', '乙同學', '四年級', '乙家長', '0911000002', 'T100000002', '2017-01-01', 'p2@example.com'],
    ['2027-05-01 08:02', '創意玩木作', '葷', '桃園區', '其他國小', '丙同學', '六年級', '丙家長', '911000003', 'T100000003', '2015-01-01', 'p3@example.com'],
    ['2027-05-01 08:03', '創意玩木作', '葷', '桃園區', '其他國小', '丁同學', '二年級', '丁家長', '0911000004', 'T100000004', '2019-01-01', 'p4@example.com'],
    ['2027-05-01 08:04', '創意玩木作', '葷', '桃園區', '其他國小', '戊同學', '四年級', '戊家長', '0911000005', 'T100000005', '2017-01-01', 'p5@example.com'],
    ['2027-05-01 08:05', 'AI 學程式・小車玩科技', '葷', '桃園區', '永安國小', '己同學', '五年級', '己家長', '0911000006', 'T100000006', '2016-01-01', 'p6@example.com'],
    ['2027-05-01 08:06', '不存在的課', '葷', '桃園區', '其他國小', '庚同學', '五年級', '庚家長', '0911000007', 'T100000007', '2016-01-01', 'p7@example.com'],
  ];
  rows.forEach(r => s.appendRow(r));
  run('系統設定填寫', "setSetting_('organizerName','承辦老師','');setSetting_('organizerEmail','admin@example.org','');setSetting_('admissionMailTestRecipient','admin@example.org','');'ok'");
  // 把第一門課正取改 2、備取 1
  run('總表正取 2 名', "(function(){const s=getSummarySheet_();const h=getHeaders(s);const v=s.getDataRange().getValues();const q=h.indexOf('正取名額')+1,w=h.indexOf('備取名額')+1;s.getRange(2,q).setValue(2);s.getRange(2,w).setValue(2);return [v[1][1],v[1][3]];})()");
  run('② importFormResponses', 'importFormResponses()');
  console.log('   匯入結果:', JSON.stringify(col('報名表單回應', '匯入結果')));
  run('③ updateCampCounts', 'updateCampCounts()');
  run('④ assignAdmissionStatus', 'assignAdmissionStatus()');
  const camp = M.ACTIVE.getSheets().find(x => /蚵間國小$/.test(x.getName()) && x.getLastRow() > 1);
  if (!camp) { console.log('   找不到蚵間國小課程分頁，停止 B 流程'); return; }
  const show = (title) => { const t = camp.getDataRange().getValues(); const h = t[0]; console.log('   ' + title + '：' + t.slice(1).map(r => `${r[h.indexOf('姓名')]}/${r[h.indexOf('錄取狀態')]}${r[h.indexOf('聯絡電話')] ? '' : ''}`).join('、')); return { t, h }; };
  const { t, h } = show(camp.getName() + ' 分配結果');
  console.log('   電話欄:', t.slice(1).map(r => r[h.indexOf('聯絡電話')]).join(','));
  run('⑩-1 checkDuplicateRegistrations', 'checkDuplicateRegistrations()');
  run('⑤-2 createManagementForms', 'createManagementForms()');
  run('⑤-3 renameManagementFormResponseSheets', 'renameManagementFormResponseSheets()');
  run('⑤-4 setupManagementFormSubmitTriggers', 'setupManagementFormSubmitTriggers()');
  run('⑥-1 generateAdmissionMailReview', 'generateAdmissionMailReview()');
  run('⑥-2 sendAdmissionMailReviewTests', 'sendAdmissionMailReviewTests()');
  console.log('   測試信收件人:', [...new Set(M.LOG.mails.map(m => (typeof m.a[0] === 'object' ? m.a[0].to : m.a[0])))].join(','));
  // 取消：正取者經表單取消
  const cf = M.ACTIVE.getSheetByName('取消報名表單回應');
  if (cf) {
    const ch = cf.getDataRange().getValues()[0]; console.log('   取消表單欄位:', ch.join('|'));
    const admitted = t.slice(1).find(r => r[h.indexOf('錄取狀態')] === '正取');
    const val = { '時間戳記': new Date(), '電子郵件地址': 'p2@example.com', '營隊名稱': camp.getName(), '姓名': admitted[h.indexOf('姓名')], '身分證後五碼': String(admitted[h.indexOf('身分證號')]).slice(-5), '家長姓名': admitted[h.indexOf('家長姓名')] };
    console.log('   取消對象:', val['姓名']);
    cf.appendRow(ch.map(x => val[x] !== undefined ? val[x] : ''));
    run('⑤ processCancellationFormResponses', 'processCancellationFormResponses()');
    show('取消後'); console.log('   取消表單處理結果:', JSON.stringify(cf.getDataRange().getValues().slice(1).map(r=>r.slice(-2))));
    const cfm = M.ACTIVE.getSheetByName('遞補確認表單回應');
    const t2 = camp.getDataRange().getValues(); const promoted = t2.slice(1).find(r => String(r[h.indexOf('錄取狀態')]).includes('遞補'));
    if (cfm && promoted) {
      const hh = cfm.getDataRange().getValues()[0]; console.log('   確認表單欄位:', hh.join('|'));
      console.log('   遞補對象:', promoted[h.indexOf('姓名')]);
      CONFIRM_ROW(cfm, hh, camp, promoted, h);
      run('⑤-1 processConfirmationResponses', 'processConfirmationResponses()');
      show('確認後'); const t3 = camp.getDataRange().getValues(); console.log('   是否確認參加:', t3.slice(1).map(r => r[h.indexOf('是否確認參加')]).join(','));
    } else console.log('   （無遞補或無確認表單分頁）');
  }
  run('⑦ generatePublicList', 'generatePublicList()');
  console.log('   公告用名單前 4 列:', JSON.stringify((table('公告用名單') || []).slice(0, 4)));
  run('⑧ generateSchoolList', 'generateSchoolList()');
  run('⑧-1 generateAttendanceList', 'generateAttendanceList()');
  run('⑨ generateImportSheets', 'generateImportSheets()');
  run('⑩ systemCheck', 'systemCheck()');
  run('⑪-1 autoFixSystemIssues', 'autoFixSystemIssues()');
  run('⑥-0 disableEmailTestMode', 'disableEmailTestMode()');
  const before = M.LOG.mails.length;
  run('⑥-3 sendAdmissionMailReviewOfficial', 'sendAdmissionMailReviewOfficial()');
  console.log('   正式信收件人:', M.LOG.mails.slice(before).map(m => (typeof m.a[0] === 'object' ? m.a[0].to : m.a[0])).join(','));
  run('⑥-4 sendWaitlistSuccessNotificationsOfficial', 'sendWaitlistSuccessNotificationsOfficial()');
  run('版本資訊', 'showProjectVersion()');
  run('活動結束 disableActivity', 'disableActivity()');

  const pubs = Object.values(M.SPREADSHEETS).filter(x => /公告/.test(x.getName()));
  console.log('   公告檔數:', pubs.length, '｜第一份:', pubs[0] && pubs[0].getName(), JSON.stringify(pubs[0] && pubs[0].getSheets()[0].getDataRange().getValues().slice(0, 6)));
  console.log('\n=== C. 另開全新試算表：建立測試資料（總表欄位對齊）');
  M.reset();
  run('createSampleData', 'createSampleData()');
  const st = table('總表'); const hh = st[0]; const r1 = st.find(r => r[hh.indexOf('工作表名稱')] === '1富岡國小');
  if (r1) console.log('   1富岡國小 →', hh.map((x, i) => `${x}=${r1[i] instanceof Date ? 'Date' : r1[i]}`).join('；'));
};
