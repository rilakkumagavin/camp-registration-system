function sendAdmissionEmails(notificationType) {
  generateAdmissionMailReview(notificationType);
  SpreadsheetApp.getActive().toast('已產生錄取通知測試發送區，請確認後再正式發送。');
}

function generateAdmissionMailReview(notificationType) {
  setupSystemSheets();
  const reviewSheet = getOrCreateSheet(SHEET_NAMES.ADMISSION_MAIL_REVIEW, ADMISSION_MAIL_REVIEW_HEADERS);
  reviewSheet.clear();
  ensureHeaders(reviewSheet, ADMISSION_MAIL_REVIEW_HEADERS);
  const rows = buildAdmissionMailReviewRows_(notificationType);
  appendRows(reviewSheet, rows);
  reviewSheet.autoResizeColumns(1, ADMISSION_MAIL_REVIEW_HEADERS.length);
  SpreadsheetApp.getActive().toast('錄取通知測試發送區已產生：' + rows.length + ' 筆。');
  return rows.length;
}

function buildAdmissionMailReviewRows_(notificationType) {
  const maxEmails = Number(getSetting('maxEmailsPerRun', '80')) || 80;
  const targetType = notificationType || '';
  const output = [];
  getCampSheets_().forEach(function(sheet) {
    if (output.length >= maxEmails) return;
    const headers = getHeaders(sheet);
    const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
    const noticeCol = getColumnIndexByAliases(headers, HEADER_ALIASES.noticeStatus);
    const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
    const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
    if (!statusCol || !noticeCol || !nameCol || !emailCol || sheet.getLastRow() < 2) return;
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    for (let i = 0; i < rows.length && output.length < maxEmails; i++) {
      const status = normalizeStatus(rows[i][statusCol - 1]);
      const noticeStatus = String(rows[i][noticeCol - 1] || '').trim();
      if (noticeStatus === '已通知') continue;
      const type = getNotificationTypeByStatus_(status);
      if (!type || (targetType && targetType !== type)) continue;
      const studentName = rows[i][nameCol - 1];
      const email = String(rows[i][emailCol - 1] || '').trim();
      const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
      const message = buildEmailMessage_(type, studentName, course, status);
      output.push([
        new Date(),
        sheet.getName(),
        i + 2,
        studentName,
        email,
        type,
        status,
        '',
        '待發送',
        message.subject,
        message.body
      ]);
    }
  });
  return output;
}

function sendAdmissionMailReviewTests() {
  requireActivityEnabled_();
  const sheet = getOrCreateSheet(SHEET_NAMES.ADMISSION_MAIL_REVIEW, ADMISSION_MAIL_REVIEW_HEADERS);
  if (sheet.getLastRow() < 2) {
    SpreadsheetApp.getActive().toast('測試發送區沒有資料，請先產生錄取通知測試發送區。');
    return 0;
  }
  const testRecipient = String(getSetting('admissionMailTestRecipient', getSetting('organizerEmail')) || '').trim();
  if (!isValidEmail(testRecipient)) throw new Error('測試信收件人格式錯誤，請到系統設定調整 admissionMailTestRecipient。');
  const headers = getHeaders(sheet);
  const indexes = getMailReviewIndexes_(headers);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  let sent = 0;
  rows.forEach(function(row, index) {
    const originalEmail = row[indexes.email - 1];
    const subject = '[測試] ' + row[indexes.subject - 1];
    const body = [
      '這是測試信，正式寄送時會寄給：' + originalEmail,
      '營隊工作表：' + row[indexes.campSheetName - 1],
      '學生姓名：' + row[indexes.studentName - 1],
      '',
      '--- 正式信件內容如下 ---',
      row[indexes.body - 1]
    ].join('\n');
    const result = sendEmailViaConfiguredSender_(testRecipient, subject, body, true);
    sheet.getRange(index + 2, indexes.testStatus).setValue(result.ok ? '已寄測試' : '測試失敗：' + result.error);
    sent++;
  });
  SpreadsheetApp.getActive().toast('錄取通知測試信已寄出：' + sent + ' 筆。');
  return sent;
}

function sendAdmissionMailReviewOfficial() {
  requireActivityEnabled_();
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    '正式發送錄取通知',
    '即將依「錄取通知測試發送區」內容正式寄給家長，並標記各營隊工作表的通知狀態。確定要發送嗎？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return 0;

  const sheet = getOrCreateSheet(SHEET_NAMES.ADMISSION_MAIL_REVIEW, ADMISSION_MAIL_REVIEW_HEADERS);
  if (sheet.getLastRow() < 2) {
    SpreadsheetApp.getActive().toast('測試發送區沒有資料，請先產生錄取通知測試發送區。');
    return 0;
  }
  const headers = getHeaders(sheet);
  const indexes = getMailReviewIndexes_(headers);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  let sent = 0;
  rows.forEach(function(row, index) {
    const officialStatus = String(row[indexes.officialStatus - 1] || '').trim();
    if (officialStatus === '已正式寄送') return;
    const email = String(row[indexes.email - 1] || '').trim();
    const subject = row[indexes.subject - 1];
    const body = row[indexes.body - 1];
    const campSheetName = row[indexes.campSheetName - 1];
    const rowIndex = Number(row[indexes.rowIndex - 1]);
    // 產生測試發送區後若學生狀態已改變（例如家長取消、遞補），不可再寄出舊內容
    const statusChange = getAdmissionStatusChange_(campSheetName, rowIndex, email, row[indexes.admissionStatus - 1], row[indexes.notificationType - 1], row[indexes.studentName - 1]);
    if (statusChange) {
      sheet.getRange(index + 2, indexes.officialStatus).setValue('未寄出：' + statusChange + '，請重新產生測試發送區');
      appendMailLog({sentAt: new Date(), campName: campSheetName, studentName: row[indexes.studentName - 1], email: email, type: row[indexes.notificationType - 1], status: '略過', error: statusChange});
      return;
    }
    const result = isValidEmail(email)
      ? sendEmailViaConfiguredSender_(email, subject, body)
      : {ok: false, error: 'Email 空白或格式錯誤'};
    if (result.ok) {
      sheet.getRange(index + 2, indexes.officialStatus).setValue('已正式寄送');
      markAdmissionNoticeSent_(campSheetName, rowIndex);
      appendMailLog({sentAt: new Date(), campName: campSheetName, studentName: row[indexes.studentName - 1], email: email, type: row[indexes.notificationType - 1], status: '成功'});
      sent++;
    } else {
      sheet.getRange(index + 2, indexes.officialStatus).setValue('正式寄送失敗：' + result.error);
      appendMailLog({sentAt: new Date(), campName: campSheetName, studentName: row[indexes.studentName - 1], email: email, type: row[indexes.notificationType - 1], status: '失敗', error: result.error});
    }
  });
  SpreadsheetApp.getActive().toast('正式錄取通知已寄出：' + sent + ' 筆。');
  return sent;
}

function getMailReviewIndexes_(headers) {
  return {
    campSheetName: getColumnIndexByAliases(headers, ['營隊工作表']),
    rowIndex: getColumnIndexByAliases(headers, ['列號']),
    studentName: getColumnIndexByAliases(headers, HEADER_ALIASES.studentName),
    email: getColumnIndexByAliases(headers, HEADER_ALIASES.email),
    notificationType: getColumnIndexByAliases(headers, ['通知類型']),
    admissionStatus: getColumnIndexByAliases(headers, ['錄取狀態']),
    testStatus: getColumnIndexByAliases(headers, ['測試寄送狀態']),
    officialStatus: getColumnIndexByAliases(headers, ['正式寄送狀態']),
    subject: getColumnIndexByAliases(headers, ['主旨']),
    body: getColumnIndexByAliases(headers, ['內容'])
  };
}

function getAdmissionStatusChange_(campSheetName, rowIndex, email, reviewStatus, reviewType, reviewName) {
  const campSheet = getSs().getSheetByName(campSheetName);
  if (!campSheet || !rowIndex || rowIndex < 2 || rowIndex > campSheet.getLastRow()) return '找不到原報名資料列';
  const headers = getHeaders(campSheet);
  const row = campSheet.getRange(rowIndex, 1, 1, campSheet.getLastColumn()).getValues()[0];
  const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  if (emailCol && String(row[emailCol - 1] || '').trim() !== String(email || '').trim()) return '資料列已變動';
  const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
  if (!statusCol || !reviewStatus || !emailCol || !nameCol || !reviewName || !reviewType) return '缺少核對資料';
  if (String(row[nameCol - 1]).trim() !== String(reviewName).trim()) return '學生已變動';
  const current = normalizeStatus(row[statusCol - 1]);
  if (reviewType !== getNotificationTypeByStatus_(current)) return '通知類型與目前狀態不符';
  if (current !== normalizeStatus(reviewStatus)) return '目前狀態為「' + current + '」';
  return '';
}

function markAdmissionNoticeSent_(campSheetName, rowIndex) {
  const campSheet = getSs().getSheetByName(campSheetName);
  if (!campSheet || !rowIndex) return;
  const noticeCol = ensureColumn(campSheet, '通知狀態');
  campSheet.getRange(rowIndex, noticeCol).setValue('已通知');
}

function sendEmailViaConfiguredSender_(to, subject, body, isPreview) {
  requireActivityEnabled_();
  if (!isPreview && isEmailTestMode_()) return {ok: false, error: '測試模式禁止正式寄信'};
  const senderAlias = String(getSetting('senderEmailAlias', '') || '').trim();
  const options = {
    name: getSetting('organizerName'),
    replyTo: getSetting('organizerEmail')
  };
  try {
    if (senderAlias) {
      GmailApp.sendEmail(to, subject, body, Object.assign({}, options, {from: senderAlias}));
    } else {
      MailApp.sendEmail(Object.assign({to: to, subject: subject, body: body}, options));
    }
    return {ok: true};
  } catch (error) {
    Logger.log(error.stack || error.message);
    return {ok: false, error: error.message};
  }
}

function getNotificationTypeByStatus_(status) {
  if (status === STATUS.ACCEPTED) return '正取通知';
  if (status === STATUS.WAITLIST) return '備取通知';
  if (status === STATUS.REJECTED) return '未錄取通知';
  if (status === STATUS.PROMOTED || status === STATUS.LEGACY_PROMOTED) return '遞補正取通知';
  return '';
}

function sendOneEmail_(campSheetName, rowIndex, notificationType) {
  requireActivityEnabled_();
  const sheet = getSs().getSheetByName(campSheetName);
  if (!sheet) return false;
  const headers = getHeaders(sheet);
  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
  const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
  const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
  if (notificationType === '正取通知' && (!statusCol || normalizeStatus(row[statusCol - 1]) !== STATUS.ACCEPTED)) return false;
  const shouldMarkAdmissionNotice = notificationType !== '報到通知';
  const noticeCol = shouldMarkAdmissionNotice ? ensureColumn(sheet, '通知狀態') : 0;
  const studentName = nameCol ? row[nameCol - 1] : '';
  const email = emailCol ? String(row[emailCol - 1] || '').trim() : '';
  const course = getCourseBySheetName_(campSheetName) || {sheetName: campSheetName, courseName: campSheetName, date: '', location: '', classroom: ''};
  const message = buildEmailMessage_(notificationType, studentName, course, statusCol ? row[statusCol - 1] : '');
  try {
    if (!isValidEmail(email)) throw new Error('Email 空白或格式錯誤');
    if (isEmailTestMode_()) {
      Logger.log('[測試模式不寄送] ' + email + ' / ' + message.subject + '\n' + message.body);
    } else {
      const result = sendEmailViaConfiguredSender_(email, message.subject, message.body);
      if (!result.ok) throw new Error(result.error);
    }
    if (shouldMarkAdmissionNotice) sheet.getRange(rowIndex, noticeCol).setValue('已通知');
    appendMailLog({sentAt: new Date(), campName: campSheetName, studentName: studentName, email: email, type: notificationType, status: isEmailTestMode_() ? '測試模式' : '成功'});
    return true;
  } catch (error) {
    if (shouldMarkAdmissionNotice) sheet.getRange(rowIndex, noticeCol).setValue('通知失敗');
    appendMailLog({sentAt: new Date(), campName: campSheetName, studentName: studentName, email: email, type: notificationType, status: '失敗', error: error.message});
    Logger.log(error.stack || error.message);
    return false;
  }
}

function sendWaitlistSuccessNotificationForRow_(campSheetName, rowIndex, forceSend) {
  requireActivityEnabled_();
  const sheet = getSs().getSheetByName(campSheetName);
  if (!sheet || !rowIndex) return false;
  const headers = getHeaders(sheet);
  const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
  const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
  const successNoticeCol = ensureColumn(sheet, '備取成功通知狀態');
  const noticeCol = ensureColumn(sheet, '通知狀態');
  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  const studentName = nameCol ? row[nameCol - 1] : '';
  const email = emailCol ? String(row[emailCol - 1] || '').trim() : '';
  const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
  const message = buildEmailMessage_('備取成功通知', studentName, course, STATUS.PROMOTED);
  // 自動遞補（取消表單觸發、自動測試）在測試發信模式下只記錄不寄出，
  // 待承辦人關閉測試模式後以「⑥-4 正式發送備取成功通知」補寄。
  if (!forceSend && isEmailTestMode_()) {
    Logger.log('[測試模式不寄送] ' + email + ' / ' + message.subject);
    sheet.getRange(rowIndex, successNoticeCol).setValue('測試模式未寄出');
    appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '備取成功通知', status: '測試模式'});
    return true;
  }
  const result = isValidEmail(email)
    ? sendEmailViaConfiguredSender_(email, message.subject, message.body)
    : {ok: false, error: 'Email 空白或格式錯誤'};

  if (result.ok) {
    sheet.getRange(rowIndex, successNoticeCol).setValue('已寄出');
    sheet.getRange(rowIndex, noticeCol).setValue('已通知');
    appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '備取成功通知', status: '成功'});
    return true;
  }
  sheet.getRange(rowIndex, successNoticeCol).setValue('寄送失敗：' + result.error);
  appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '備取成功通知', status: '失敗', error: result.error});
  return false;
}

function sendWaitlistSuccessNotificationsOfficial() {
  requireActivityEnabled_();
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    '正式發送備取成功通知',
    '即將寄送給所有「遞補正取」且尚未寄出備取成功通知的學生。信件會包含備取遞補確認表單連結。確定要發送嗎？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return 0;

  let sent = 0;
  getCampSheets_().forEach(function(sheet) {
    const headers = getHeaders(sheet);
    const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
    const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
    const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
    const successNoticeCol = ensureColumn(sheet, '備取成功通知狀態');
    if (!statusCol || !nameCol || !emailCol || sheet.getLastRow() < 2) return;

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    rows.forEach(function(row, index) {
      const status = normalizeStatus(row[statusCol - 1]);
      if (status !== STATUS.PROMOTED && status !== STATUS.LEGACY_PROMOTED) return;
      if (String(row[successNoticeCol - 1] || '').trim() === '已寄出') return;

      const rowIndex = index + 2;
      if (sendWaitlistSuccessNotificationForRow_(sheet.getName(), rowIndex, true)) sent++;
    });
  });
  SpreadsheetApp.getActive().toast('備取成功通知已寄出：' + sent + ' 筆。');
  return sent;
}

function sendPublicListAnnouncementEmailsOfficial() {
  requireActivityEnabled_();
  setupSystemSheets();
  const maxEmails = Number(getSetting('maxEmailsPerRun', '80')) || 80;
  const delaySeconds = Math.max(0, Number(getSetting('announcementEmailDelaySeconds', '3')) || 0);
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    '正式發送錄取名單公告通知',
    '即將寄送錄取名單已公告通知給全部家長。本次最多寄送 ' + maxEmails + ' 封，每封間隔 ' + delaySeconds + ' 秒。確定要發送嗎？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return 0;

  let sent = 0;
  let skipped = 0;
  const notifiedEmails = getAlreadyNotifiedAnnouncementEmails_();
  getCampSheets_().forEach(function(sheet) {
    if (sent >= maxEmails) return;
    const headers = getHeaders(sheet);
    const nameCol = getColumnIndexByAliases(headers, HEADER_ALIASES.studentName);
    const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
    const announcementCol = ensureColumn(sheet, '公告通知狀態');
    if (!nameCol || !emailCol || sheet.getLastRow() < 2) return;

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    for (let i = 0; i < rows.length && sent < maxEmails; i++) {
      const row = rows[i];
      const rowIndex = i + 2;
      const currentStatus = String(row[announcementCol - 1] || '').trim();
      if (currentStatus === '已通知') continue;

      const studentName = row[nameCol - 1];
      const email = String(row[emailCol - 1] || '').trim();
      if (!isValidEmail(email)) {
        sheet.getRange(rowIndex, announcementCol).setValue('寄送失敗：Email 空白或格式錯誤');
        appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '錄取名單公告通知', status: '失敗', error: 'Email 空白或格式錯誤'});
        skipped++;
        continue;
      }
      if (notifiedEmails[email]) {
        sheet.getRange(rowIndex, announcementCol).setValue('已通知');
        skipped++;
        continue;
      }

      const course = getCourseBySheetName_(sheet.getName()) || {sheetName: sheet.getName(), courseName: sheet.getName(), date: '', location: '', classroom: ''};
      const message = buildEmailMessage_('錄取名單公告通知', studentName, course, '');
      const result = sendEmailViaConfiguredSender_(email, message.subject, message.body);
      if (result.ok) {
        sheet.getRange(rowIndex, announcementCol).setValue('已通知');
        appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '錄取名單公告通知', status: '成功'});
        notifiedEmails[email] = true;
        sent++;
        if (delaySeconds > 0 && sent < maxEmails) Utilities.sleep(delaySeconds * 1000);
      } else {
        sheet.getRange(rowIndex, announcementCol).setValue('寄送失敗：' + result.error);
        appendMailLog({sentAt: new Date(), campName: sheet.getName(), studentName: studentName, email: email, type: '錄取名單公告通知', status: '失敗', error: result.error});
        skipped++;
      }
    }
  });
  SpreadsheetApp.getActive().toast('錄取名單公告通知已寄出：' + sent + ' 封；略過/失敗：' + skipped + ' 筆。');
  return sent;
}

function getAlreadyNotifiedAnnouncementEmails_() {
  const emails = {};
  getCampSheets_().forEach(function(sheet) {
    const headers = getHeaders(sheet);
    const emailCol = getColumnIndexByAliases(headers, HEADER_ALIASES.email);
    const announcementCol = ensureColumn(sheet, '公告通知狀態');
    if (!emailCol || sheet.getLastRow() < 2) return;
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    rows.forEach(function(row) {
      const email = String(row[emailCol - 1] || '').trim();
      const status = String(row[announcementCol - 1] || '').trim();
      if (status === '已通知' && isValidEmail(email)) emails[email] = true;
    });
  });
  return emails;
}

function buildEmailMessage_(type, studentName, course, status) {
  const courseName = course.courseName || course.sheetName;
  const place = String(course.activityLocation || course.location || '') + String(course.classroom || '');
  const activityTitle = getSetting('activityTitle');
  const common = [
    activityTitle,
    '時間：' + formatTaiwanDate(course.date),
    '課程名稱：' + courseName,
    '地點：' + place
  ].join('\n');
  const contact = [
    '',
    '若有任何疑問，請洽 ' + getSetting('organizerName'),
    '電話：' + getSetting('organizerPhone'),
    'Email：' + getSetting('organizerEmail')
  ].join('\n');
  if (type === '正取通知') {
    return {
      subject: '【錄取通知】' + courseName + ' - ' + studentName,
      body: [
        '家長您好：',
        '',
        '您的孩子 ' + studentName + ' 已錄取以下活動：',
        '',
        common,
        '錄取狀態：正取',
        '',
        '報到時間：' + getSetting('reportTime'),
        '請攜帶：' + getSetting('bringItems'),
        '',
        '若您錄取本活動，但無法參加，請使用以下連結取消報名：',
        getSetting('cancelFormUrl'),
        '',
        '錄取名單公告：',
        getSetting('publicListUrl'),
        contact
      ].join('\n')
    };
  }
  if (type === '備取通知') {
    return {
      subject: '【備取通知】' + courseName + ' - ' + studentName,
      body: ['家長您好：', '', '您的孩子 ' + studentName + ' 目前為備取。', '若有正取學生取消，系統將依序遞補並另行通知。', '', common, contact].join('\n')
    };
  }
  if (type === '遞補正取通知' || type === '備取成功通知') {
    return {
      subject: '【備取成功通知】' + courseName + ' - ' + studentName,
      body: [
        '家長您好：',
        '',
        '您的孩子 ' + studentName + ' 已由備取遞補為正取。',
        '',
        common,
        '',
        '請使用以下連結回覆是否願意參加：',
        getSetting('confirmFormUrl'),
        '',
        '若回覆不願意參加，系統將依序通知下一位備取學生。',
        contact
      ].join('\n')
    };
  }
  if (type === '取消確認通知') {
    return {
      subject: '【取消報名確認】' + courseName + ' - ' + studentName,
      body: ['家長您好：', '', '已收到您取消 ' + studentName + ' 報名以下活動：', '', common, contact].join('\n')
    };
  }
  if (type === '報到通知') {
    return {
      subject: '【報到通知】' + courseName + ' - ' + studentName,
      body: ['家長您好：', '', '已收到您願意參加遞補錄取的回覆，請依以下資訊準時報到。', '', common, '報到時間：' + getSetting('reportTime'), '請攜帶：' + getSetting('bringItems'), contact].join('\n')
    };
  }
  if (type === '錄取名單公告通知') {
    const publicListUrl = String(getSetting('publicListUrl', '') || '').trim();
    const lines = [
      '家長您好：',
      '',
      activityTitle + '錄取名單已公告，請至公告頁面查詢錄取結果。'
    ];
    if (publicListUrl) {
      lines.push('', '錄取名單公告：', publicListUrl);
    }
    lines.push(contact);
    return {
      subject: '【錄取名單公告】' + activityTitle,
      body: lines.join('\n')
    };
  }
  return {
    subject: '【未錄取通知】' + courseName + ' - ' + studentName,
    body: ['家長您好：', '', '您的孩子 ' + studentName + ' 本次未錄取以下活動：', '', common, contact].join('\n')
  };
}

function sendAttendanceNotice() {
  return sendBulkCourseNotice();
}

function sendCourseReminderEmails() {
  sendBulkCourseNotice();
}

function sendBulkCourseNotice() {
  requireActivityEnabled_();
  getCampSheets_().forEach(function(sheet) {
    const headers = getHeaders(sheet);
    const statusCol = getColumnIndexByAliases(headers, HEADER_ALIASES.status);
    const noticeCol = ensureColumn(sheet, '活動通知');
    if (!statusCol || sheet.getLastRow() < 2) return;
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    values.forEach(function(row, index) {
      const status = normalizeStatus(row[statusCol - 1]);
      if ((status === STATUS.ACCEPTED || status === STATUS.PROMOTED) && String(row[noticeCol - 1] || '') !== '已通知') {
        if (sendOneEmail_(sheet.getName(), index + 2, '報到通知')) sheet.getRange(index + 2, noticeCol).setValue('已通知');
      }
    });
  });
}
