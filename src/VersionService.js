function getProjectVersion() {
  return {
    version: PROJECT_VERSION,
    releaseDate: PROJECT_RELEASE_DATE,
    note: PROJECT_VERSION_NOTE,
    spreadsheetId: SpreadsheetApp.getActiveSpreadsheet() ? SpreadsheetApp.getActiveSpreadsheet().getId() : '',
    checkedAt: new Date()
  };
}

function getVersionText() {
  const info = getProjectVersion();
  return [
    'version=' + info.version,
    'releaseDate=' + info.releaseDate,
    'note=' + info.note
  ].join('\n');
}

function assertProjectVersion(expectedVersion) {
  if (!expectedVersion) throw new Error('請提供 expectedVersion。');
  if (String(expectedVersion) !== PROJECT_VERSION) {
    throw new Error('版本不符：目前 GAS 版本 ' + PROJECT_VERSION + '，預期版本 ' + expectedVersion);
  }
  return '版本檢查通過：' + PROJECT_VERSION;
}

function showProjectVersion() {
  SpreadsheetApp.getUi().alert('營隊報名管理系統版本', getVersionText(), SpreadsheetApp.getUi().ButtonSet.OK);
}
