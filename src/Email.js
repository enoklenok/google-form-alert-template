/**
 * GOOGLE FORM ALERT TEMPLATE — OPTIONAL EMAIL CHANNEL
 * The email channel is isolated from Telegram. No credentials are stored here.
 */

function loadFormAlertEmailTemplate_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(FORM_ALERT.EMAIL_SHEET);
  if (!sheet) throw new Error('Email template sheet is missing.');
  const valueColumn = getFormAlertValueColumn_(sheet);
  const values = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), valueColumn)
    .getDisplayValues();
  const config = {};
  values.forEach(row => {
    const key = row[0];
    const value = row[valueColumn - 1];
    const cleanKey = String(key || '').trim();
    if (cleanKey) config[cleanKey] = String(value || '');
  });
  return config;
}

function isValidFormAlertEmailAddress_(address) {
  const value = String(address || '').trim();
  return value.length <= 254 && /^[^\s@,;<>\r\n]+@[^\s@,;<>\r\n]+\.[A-Za-z]{2,}$/.test(value);
}

function isFormAlertEmailTestMode_(config) {
  return String(config.EMAIL_TEST_MODE ?? '').trim().toLowerCase() !== 'false';
}

function validateFormAlertEmailConfig_(spreadsheet, config) {
  const template = loadFormAlertEmailTemplate_(spreadsheet);
  if (!config.EMAIL_RECIPIENT_HEADER) throw new Error('EMAIL_RECIPIENT_HEADER is missing.');
  if (!template.EMAIL_SUBJECT || !String(template.EMAIL_BODY || '').trim()) {
    throw new Error('Email subject/body is missing.');
  }
  if (isFormAlertEmailTestMode_(config) && !isValidFormAlertEmailAddress_(config.EMAIL_TEST_RECIPIENT)) {
    throw new Error('EMAIL_TEST_RECIPIENT must be a valid email address in test mode.');
  }
  if (config.EMAIL_REPLY_TO && !isValidFormAlertEmailAddress_(config.EMAIL_REPLY_TO)) {
    throw new Error('EMAIL_REPLY_TO must be a valid email address.');
  }
  return template;
}

function escapeFormAlertEmailHtml_(value) {
  return String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function interpolateFormAlertEmail_(text, submission) {
  return String(text || '').replace(/{{\s*([^{}]+?)\s*}}/g, (_, token) => {
    const header = String(token).trim();
    if (!Object.prototype.hasOwnProperty.call(submission.data, header)) {
      throw new Error('Unknown email placeholder; check Email sheet against response headers.');
    }
    return String(submission.data[header].displayValue ?? '');
  });
}

function buildFormAlertEmail_(config, template, submission) {
  const subject = interpolateFormAlertEmail_(template.EMAIL_SUBJECT, submission)
    .replace(/[\r\n\u0000-\u001f\u007f]/g, ' ').trim();
  if (!subject || subject.length > 200) throw new Error('Email subject must be 1–200 characters.');
  const body = interpolateFormAlertEmail_(template.EMAIL_BODY, submission);
  const signature = interpolateFormAlertEmail_(template.EMAIL_SIGNATURE || '', submission);
  const brand = String(template.EMAIL_BRAND_TITLE || config.EMAIL_SENDER_NAME || 'FormAlert').slice(0, 120);
  const color = /^#[0-9a-fA-F]{6}$/.test(String(template.EMAIL_ACCENT_HEX || ''))
    ? template.EMAIL_ACCENT_HEX : '#183A5A';
  const plainBody = signature ? body + '\n\n' + signature : body;
  const toMarkup = text => escapeFormAlertEmailHtml_(text).replace(/\r?\n/g, '<br>');
  const htmlBody = '<div style="margin:0;padding:24px;background:#f4f6f9;font-family:Arial,sans-serif">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:620px;margin:auto;background:#ffffff;border-collapse:collapse">' +
    '<tr><td style="padding:24px;background:' + color + ';color:#ffffff;font-size:21px;font-weight:bold">' +
    escapeFormAlertEmailHtml_(brand) + '</td></tr>' +
    '<tr><td style="padding:30px 24px;font-size:15px;line-height:1.8;color:#202b3a">' +
    toMarkup(body) + (signature ? '<div style="padding-top:22px;color:#526273">' + toMarkup(signature) + '</div>' : '') +
    '</td></tr></table></div>';
  return {subject, body:plainBody, htmlBody};
}

function maskFormAlertEmailRecipient_(recipient) {
  const parts = String(recipient || '').split('@');
  if (parts.length !== 2) return '[masked]';
  return (parts[0].slice(0, 1) || '*') + '***@' + parts[1];
}

function processFormAlertEmailSubmission_(spreadsheet, config, responseSheet, responseRow, submission, options) {
  const settings = options || {};
  const testMode = settings.forceTest || isFormAlertEmailTestMode_(config);
  const eventKey = createFormAlertEmailEventKey_(responseSheet, responseRow, submission, config, testMode, !!settings.manual);
  if (!settings.manual) {
    const existingRow = findFormAlertEmailLogRow_(spreadsheet, eventKey);
    const legacyKey = createFormAlertEmailEventKey_(responseSheet, responseRow, submission, config, testMode, false, true);
    if ((existingRow && existingRow !== settings.retryLogRow) ||
        findFormAlertEmailLogRow_(spreadsheet, legacyKey)) return {status:'SKIPPED_DUPLICATE'};
  }

  // A renamed/missing response column must not silently skip every applicant.
  if (!submission.headers.includes(config.EMAIL_RECIPIENT_HEADER)) {
    if (!settings.retryLogRow) appendFormAlertEmailLog_(spreadsheet, [eventKey, responseSheet.getName(), responseRow,
      '', 'FAILED_CONFIG', 0, '', nowFormAlertEmail_(), '', 'RECIPIENT_HEADER_MISSING']);
    return {status:'FAILED_CONFIG'};
  }
  const addressSource = submission.data[config.EMAIL_RECIPIENT_HEADER];
  const submittedRecipient = String(addressSource ? addressSource.displayValue : '').trim();
  const recipient = testMode ? String(config.EMAIL_TEST_RECIPIENT || '').trim() : submittedRecipient;

  if (!testMode && !submittedRecipient) {
    if (!settings.retryLogRow) appendFormAlertEmailLog_(spreadsheet, [eventKey, responseSheet.getName(), responseRow,
      '', 'SKIPPED_NO_EMAIL', 0, '', nowFormAlertEmail_(), '', '']);
    return {status:'SKIPPED_NO_EMAIL'};
  }

  let email;
  let version = '';
  try {
    const template = validateFormAlertEmailConfig_(spreadsheet, config);
    if (!isValidFormAlertEmailAddress_(recipient)) throw new Error('Invalid recipient address.');
    if (!testMode && !Object.prototype.hasOwnProperty.call(submission.data, config.EMAIL_RECIPIENT_HEADER)) {
      throw new Error('Recipient header does not exist in response sheet.');
    }
    email = buildFormAlertEmail_(config, template, submission);
    version = getFormAlertEmailTemplateVersion_(template);
  } catch (error) {
    if (!settings.retryLogRow) appendFormAlertEmailLog_(spreadsheet, [eventKey, responseSheet.getName(), responseRow,
      maskFormAlertEmailRecipient_(recipient), 'FAILED_CONFIG', 0, version, nowFormAlertEmail_(), '', 'CONFIG_OR_TEMPLATE']);
    console.error('Form Alert Email configuration invalid. Row=' + responseRow);
    return {status:'FAILED_CONFIG'};
  }
  let logRow = settings.retryLogRow;
  if (logRow) {
    const log = ensureFormAlertEmailLogSheet_(spreadsheet);
    const attempts = Number(log.getRange(logRow, 6).getDisplayValue()) || 0;
    log.getRange(logRow, 4, 1, 7).setValues([[
      maskFormAlertEmailRecipient_(recipient), 'CLAIMED', attempts + 1, version, nowFormAlertEmail_(), '', ''
    ]]);
    SpreadsheetApp.flush();
  } else {
    logRow = appendFormAlertEmailLog_(spreadsheet, [eventKey, responseSheet.getName(), responseRow,
      maskFormAlertEmailRecipient_(recipient), 'CLAIMED', 1, version, nowFormAlertEmail_(), '', '']);
  }
  try {
    const options = {
      to: recipient,
      subject: testMode ? '[TEST] ' + email.subject : email.subject,
      body: email.body,
      htmlBody: email.htmlBody,
      name: String(config.EMAIL_SENDER_NAME || 'Google Form Alert Template').replace(/[\r\n\u0000-\u001f]/g, ' ').slice(0, 100)
    };
    if (config.EMAIL_REPLY_TO) options.replyTo = String(config.EMAIL_REPLY_TO);
    MailApp.sendEmail(options);
    updateFormAlertEmailLogStatus_(spreadsheet, logRow, 'SENT', nowFormAlertEmail_(), '');
    console.log('Form Alert Email delivered: mode=' + (testMode ? 'TEST' : 'LIVE') + ', row=' + responseRow);
    return {status:'SENT'};
  } catch (error) {
    // MailApp may have accepted delivery before an error occurs. Do not retry automatically.
    try { updateFormAlertEmailLogStatus_(spreadsheet, logRow, 'FAILED_REVIEW', '', 'SEND_OUTCOME_UNCERTAIN'); }
    catch (_) { console.error('Form Alert Email Log update failed; manual verification required.'); }
    console.error('Form Alert Email outcome uncertain. Row=' + responseRow + '; check mail account before retry.');
    return {status:'FAILED_REVIEW'};
  }
}

function previewLatestFormAlertEmail() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadFormAlertConfig_(ss);
    const sheet = ss.getSheetByName(config.RESPONSE_SHEET);
    if (!sheet || sheet.getLastRow() < 2) throw new Error('There is no response to preview.');
    const template = loadFormAlertEmailTemplate_(ss);
    const email = buildFormAlertEmail_(config, template, readSubmission_(sheet, sheet.getLastRow()));
    SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(email.htmlBody).setWidth(680).setHeight(600), 'Form Alert Email — Preview (not sent)');
  } catch (error) {
    SpreadsheetApp.getUi().alert('이메일 미리보기 실패: 설정 또는 변수 구성을 확인하세요.');
  }
}

function testFormAlertEmail() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadFormAlertConfig_(ss);
    config.EMAIL_TEST_MODE = 'TRUE'; // Explicitly force a test-only recipient.
    if (!isValidFormAlertEmailAddress_(config.EMAIL_TEST_RECIPIENT)) {
      throw new Error('Set EMAIL_TEST_RECIPIENT to your own test mailbox first.');
    }
    const sheet = ss.getSheetByName(config.RESPONSE_SHEET);
    if (!sheet || sheet.getLastRow() < 2) throw new Error('A sample form submission is required for test.');
    const answer = ui.alert('이메일 테스트',
      '설정된 테스트 수신자에게 가장 최근 응답을 사용한 테스트 메일을 보낼까요?', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
    lock.waitLock(30000); locked = true;
    const row = sheet.getLastRow();
    const result = processFormAlertEmailSubmission_(ss, config, sheet, row, readSubmission_(sheet, row),
      {forceTest:true, manual:true});
    lock.releaseLock(); locked = false;
    ui.alert(result.status === 'SENT' ? '테스트 메일 발송 요청 완료. 테스트 메일함에서 확인하세요.' :
      '테스트 메일을 보내지 못했습니다. Email Log 상태: ' + result.status);
  } catch (error) {
    ui.alert('이메일 테스트 오류: 설정과 샘플 응답을 확인하세요.');
  } finally { if (locked) lock.releaseLock(); }
}

function findFormAlertPriorAutomaticSentRow_(spreadsheet, config, responseSheet, responseRow) {
  const submission = readSubmission_(responseSheet, responseRow);
  const testMode = isFormAlertEmailTestMode_(config);
  const key = createFormAlertEmailEventKey_(
    responseSheet, responseRow, submission, config, testMode, false
  );
  const logRow = findFormAlertEmailLogRow_(spreadsheet, key) || findFormAlertEmailLogRow_(spreadsheet,
    createFormAlertEmailEventKey_(responseSheet, responseRow, submission, config, testMode, false, true));
  if (!logRow) return 0;
  const logSheet = ensureFormAlertEmailLogSheet_(spreadsheet);
  const status = String(logSheet.getRange(logRow, 5).getDisplayValue() || '').trim();
  return status === 'SENT' ? logRow : 0;
}

function retrySelectedFormAlertEmailLog() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getActiveSheet();
  const logRow = log.getActiveRange()?.getRow();
  const lock = LockService.getScriptLock();
  let locked = false;
  let message;
  try {
    if (log.getName() !== FORM_ALERT.EMAIL_LOG_SHEET || !(logRow >= 2)) {
      throw new Error('Email Log에서 재시도할 행을 선택하세요.');
    }
    const readRecord = () => log.getRange(logRow, 1, 1, 10).getDisplayValues()[0];
    const record = readRecord();
    if (!['FAILED_CONFIG', 'SKIPPED_NO_EMAIL'].includes(record[4])) {
      throw new Error('설정 문제로 발송 전 중단된 응답만 재시도할 수 있습니다.');
    }
    if (ui.alert('이메일 재시도', '선택 기록과 같은 모드로 원본 응답을 발송할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    lock.waitLock(30000);
    locked = true;
    if (JSON.stringify(record) !== JSON.stringify(readRecord())) throw new Error('선택한 이메일 기록이 변경되었습니다.');
    const config = loadFormAlertConfig_(ss);
    if (!isTrue_(config.EMAIL_ENABLED)) throw new Error('Email 자동발송이 꺼져 있습니다.');
    const sheet = ss.getSheetByName(record[1]);
    const row = Number(record[2]);
    const submission = readFormAlertRetryResponse_(sheet, row, config, record[1]);
    const key = createFormAlertEmailEventKey_(sheet, row, submission, config, isFormAlertEmailTestMode_(config), false);
    if (record[0] !== key || findFormAlertEmailLogRow_(ss, key) !== logRow) {
      throw new Error('원본 응답, 발송 모드 또는 로그를 확인할 수 없습니다.');
    }
    if (findFormAlertPriorAutomaticSentRow_(ss, config, sheet, row)) throw new Error('이미 발송된 응답입니다.');
    const result = processFormAlertEmailSubmission_(ss, config, sheet, row, submission, {retryLogRow:logRow});
    message = '이메일 발송 상태 ' + result.status;
  } catch (error) {
    message = safeErrorMessage_(error);
  } finally {
    if (locked) lock.releaseLock();
  }
  ui.alert(message);
}
