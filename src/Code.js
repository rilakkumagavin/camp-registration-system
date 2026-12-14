function initializeCampRegistrationSystem() {
  setupSystemSheets();
  createCampSheets();
  systemCheck();
}

function processCancellationAndNotify() {
  return processCancellationFormResponses();
}

function sendCampResultEmailsToAllSheets() {
  return sendAdmissionEmails();
}

function processConfirmationForm() {
  return processConfirmationResponses();
}

function sendConfirmationSuccessEmail() {
  return sendAttendanceNotice();
}

function sendCampSummaryNotification() {
  return sendCourseReminderEmails();
}

function sendCampBulkNotification() {
  return sendBulkCourseNotice();
}
