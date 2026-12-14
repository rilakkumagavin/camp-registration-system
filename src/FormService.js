function createManagementForms() {
  setupSystemSheets();
  const ss = getSs();
  const activityTitle = getSetting('activityTitle');
  const cancelForm = createCancellationForm_(activityTitle, ss);
  const confirmForm = createConfirmationForm_(activityTitle, ss);

  setSetting_('cancelFormUrl', cancelForm.getPublishedUrl(), '\u53d6\u6d88\u5831\u540d\u7528 Google \u8868\u55ae\u9023\u7d50');
  setSetting_('confirmFormUrl', confirmForm.getPublishedUrl(), '\u5099\u53d6\u905e\u88dc\u78ba\u8a8d\u7528 Google \u8868\u55ae\u9023\u7d50');
  writeFormLinksSheet_(cancelForm, confirmForm);
  renameManagementFormResponseSheets();

  SpreadsheetApp.getUi().alert(
    '\u8868\u55ae\u5df2\u5efa\u7acb',
    [
      '\u53d6\u6d88\u5831\u540d\u8868\u55ae\uff1a',
      cancelForm.getPublishedUrl(),
      '',
      '\u905e\u88dc\u78ba\u8a8d\u8868\u55ae\uff1a',
      confirmForm.getPublishedUrl(),
      '',
      '\u5df2\u5efa\u7acb\u300c\u8868\u55ae\u9023\u7d50\u300d\u5de5\u4f5c\u8868\uff0c\u4e26\u5beb\u5165\u7cfb\u7d71\u8a2d\u5b9a\u3002'
    ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return {
    cancelFormUrl: cancelForm.getPublishedUrl(),
    confirmFormUrl: confirmForm.getPublishedUrl()
  };
}

function createCancellationForm_(activityTitle, ss) {
  const form = FormApp.create(activityTitle + ' \u53d6\u6d88\u5831\u540d\u8868\u55ae');
  form.setDescription('\u8acb\u586b\u5beb\u5b78\u751f\u8cc7\u6599\u4ee5\u53d6\u6d88\u5831\u540d\u3002\u7cfb\u7d71\u6703\u4f9d\u59d3\u540d\u8207\u8eab\u5206\u8b49\u5f8c\u4e94\u78bc\u6bd4\u5c0d\u539f\u59cb\u5831\u540d\u8cc7\u6599\u3002');
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setLimitOneResponsePerUser(false);
  addCampListItem_(form, '\u71df\u968a\u540d\u7a31');
  form.addTextItem().setTitle('\u59d3\u540d').setRequired(true);
  form.addTextItem().setTitle('\u8eab\u5206\u8b49\u5f8c\u4e94\u78bc').setRequired(true).setHelpText('\u8acb\u8f38\u5165\u5b78\u751f\u8eab\u5206\u8b49\u5b57\u865f\u5f8c\u4e94\u78bc\uff0c\u82e5\u524d\u9762\u6709 0 \u4e5f\u8acb\u586b\u5165\u3002');
  form.addTextItem().setTitle('\u5bb6\u9577\u59d3\u540d').setRequired(false);
  form.addTextItem().setTitle('\u5bb6\u9577\u96fb\u8a71').setRequired(false);
  setFormDestinationAndRename_(form, ss, '\u53d6\u6d88\u5831\u540d\u8868\u55ae\u56de\u61c9', 'cancel');
  moveFormToSpreadsheetFolder_(form, ss);
  return form;
}

function createConfirmationForm_(activityTitle, ss) {
  const form = FormApp.create(activityTitle + ' \u905e\u88dc\u78ba\u8a8d\u8868\u55ae');
  form.setDescription('\u6536\u5230\u905e\u88dc\u901a\u77e5\u5f8c\uff0c\u8acb\u56de\u8986\u662f\u5426\u9858\u610f\u53c3\u52a0\u3002\u82e5\u56de\u8986\u4e0d\u9858\u610f\uff0c\u7cfb\u7d71\u6703\u901a\u77e5\u4e0b\u4e00\u4f4d\u5099\u53d6\u5b78\u751f\u3002');
  form.setCollectEmail(true);
  form.setAllowResponseEdits(false);
  form.setLimitOneResponsePerUser(false);
  addCampListItem_(form, '\u71df\u968a\u540d\u7a31');
  form.addTextItem().setTitle('\u59d3\u540d').setRequired(true);
  form.addTextItem().setTitle('\u8eab\u5206\u8b49\u5f8c\u4e94\u78bc').setRequired(true).setHelpText('\u8acb\u8f38\u5165\u5b78\u751f\u8eab\u5206\u8b49\u5b57\u865f\u5f8c\u4e94\u78bc\uff0c\u82e5\u524d\u9762\u6709 0 \u4e5f\u8acb\u586b\u5165\u3002');
  form.addMultipleChoiceItem()
    .setTitle('\u662f\u5426\u9858\u610f\u53c3\u52a0\uff1f')
    .setChoiceValues(['\u662f\uff0c\u9858\u610f\u53c3\u52a0', '\u5426\uff0c\u653e\u68c4\u905e\u88dc'])
    .setRequired(true);
  setFormDestinationAndRename_(form, ss, '\u905e\u88dc\u78ba\u8a8d\u8868\u55ae\u56de\u61c9', 'confirm');
  moveFormToSpreadsheetFolder_(form, ss);
  return form;
}

function setFormDestinationAndRename_(form, ss, targetSheetName, kind) {
  const beforeIds = {};
  ss.getSheets().forEach(function(sheet) {
    beforeIds[sheet.getSheetId()] = true;
  });
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(1000);
  const responseSheet = findNewFormResponseSheet_(beforeIds) || findLatestUnclaimedFormResponseSheet_();
  if (responseSheet) {
    renameSheetPreservingExisting_(responseSheet, targetSheetName);
    ensureManagementResponseColumns_(responseSheet, kind);
  }
}

function findNewFormResponseSheet_(beforeIds) {
  const sheets = getSs().getSheets();
  for (let i = sheets.length - 1; i >= 0; i--) {
    if (!beforeIds[sheets[i].getSheetId()]) return sheets[i];
  }
  return null;
}

function findLatestUnclaimedFormResponseSheet_() {
  const sheets = getSs().getSheets();
  for (let i = sheets.length - 1; i >= 0; i--) {
    const name = normalizeResponseText_(sheets[i].getName());
    if (/^(\u8868\u55ae\u56de\u8986|\u8868\u55ae\u56de\u61c9|FormResponses|Form_Responses)/i.test(name)) {
      return sheets[i];
    }
  }
  return null;
}

function addCampListItem_(form, title) {
  const courses = getCourseRecords_();
  const choices = courses.map(function(course) {
    return course.sheetName + '_' + course.courseName;
  }).filter(String);
  if (choices.length) {
    form.addListItem().setTitle(title).setChoiceValues(choices).setRequired(true);
  } else {
    form.addTextItem().setTitle(title).setRequired(true).setHelpText('\u8acb\u586b\u5beb\u71df\u968a\u540d\u7a31\u3002');
  }
}

function writeFormLinksSheet_(cancelForm, confirmForm) {
  const sheet = getOrCreateSheet('\u8868\u55ae\u9023\u7d50', ['\u985e\u578b', '\u586b\u5beb\u7db2\u5740', '\u7de8\u8f2f\u7db2\u5740', '\u8868\u55aeID', '\u66f4\u65b0\u6642\u9593']);
  sheet.clear();
  sheet.getRange(1, 1, 1, 5).setValues([['\u985e\u578b', '\u586b\u5beb\u7db2\u5740', '\u7de8\u8f2f\u7db2\u5740', '\u8868\u55aeID', '\u66f4\u65b0\u6642\u9593']]);
  sheet.getRange(2, 1, 2, 5).setValues([
    ['\u53d6\u6d88\u5831\u540d\u8868\u55ae', cancelForm.getPublishedUrl(), cancelForm.getEditUrl(), cancelForm.getId(), new Date()],
    ['\u905e\u88dc\u78ba\u8a8d\u8868\u55ae', confirmForm.getPublishedUrl(), confirmForm.getEditUrl(), confirmForm.getId(), new Date()]
  ]);
  sheet.autoResizeColumns(1, 5);
}

function setSetting_(key, value, note) {
  const sheet = getOrCreateSheet(SHEET_NAMES.SETTINGS, ['\u8a2d\u5b9a\u9375', '\u8a2d\u5b9a\u503c', '\u8aaa\u660e']);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0] || '').trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      if (note) sheet.getRange(i + 1, 3).setValue(note);
      return;
    }
  }
  sheet.appendRow([key, value, note || '']);
}

function moveFormToSpreadsheetFolder_(form, ss) {
  try {
    const ssFile = DriveApp.getFileById(ss.getId());
    const parents = ssFile.getParents();
    if (!parents.hasNext()) return;
    const folder = parents.next();
    DriveApp.getFileById(form.getId()).moveTo(folder);
  } catch (error) {
    Logger.log('\u8868\u55ae\u79fb\u52d5\u5230\u8a66\u7b97\u8868\u8cc7\u6599\u593e\u5931\u6557\uff1a' + error.message);
  }
}
