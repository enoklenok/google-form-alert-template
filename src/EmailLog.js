/** Persistent email delivery claims. All automatic calls occur under the script lock. */
const FORM_ALERT_EMAIL_LOG_HEADERS_ = [
  'Event Key','Response Sheet','Response Row','Recipient Masked','Status',
  'Attempts','Template Version','Claimed At','Sent At','Last Error Code'
];

function ensureFormAlertEmailLogSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(FORM_ALERT.EMAIL_LOG_SHEET);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(FORM_ALERT.EMAIL_LOG_SHEET);
    sheet.getRange(1, 1, 1, 10).setValues([FORM_ALERT_EMAIL_LOG_HEADERS_]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 10).setFontWeight('bold');
  }
  return sheet;
}

function nowFormAlertEmail_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
}

function createFormAlertEmailEventKey_(sheet, row, submission, config, testMode, manual, legacy) {
  const base = legacy ? createLegacyDedupKey_(sheet, row, submission, config) :
    createDedupKey_(sheet, row, submission, config);
  const marker = manual ? 'MANUAL_TEST|' + Utilities.getUuid() : (testMode ? 'TEST' : 'LIVE');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, base + '|' + marker);
  return 'FORM_ALERT_EMAIL_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
}

function getFormAlertEmailTemplateVersion_(template) {
  const source = [template.EMAIL_SUBJECT, template.EMAIL_BODY, template.EMAIL_SIGNATURE,
    template.EMAIL_BRAND_TITLE, template.EMAIL_ACCENT_HEX].join('\u241e');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, source);
  return Utilities.base64EncodeWebSafe(digest).slice(0, 12);
}

function findFormAlertEmailLogRow_(spreadsheet, key) {
  const sheet = ensureFormAlertEmailLogSheet_(spreadsheet);
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const values = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
  const index = values.findIndex(row => String(row[0]) === String(key));
  return index < 0 ? 0 : index + 2;
}

function appendFormAlertEmailLog_(spreadsheet, data) {
  const sheet = ensureFormAlertEmailLogSheet_(spreadsheet);
  sheet.appendRow(data);
  SpreadsheetApp.flush(); // Persist claim before MailApp is invoked.
  return sheet.getLastRow();
}

function updateFormAlertEmailLogStatus_(spreadsheet, row, status, sentAt, errorCode) {
  const sheet = ensureFormAlertEmailLogSheet_(spreadsheet);
  sheet.getRange(row, 5).setValue(status);
  if (sentAt) sheet.getRange(row, 9).setValue(sentAt);
  sheet.getRange(row, 10).setValue(errorCode || '');
  SpreadsheetApp.flush();
}
