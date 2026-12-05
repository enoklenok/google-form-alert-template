/*************************************************
 * VALIDATION / HEALTH CHECK
 *************************************************/

function validateFormAlert() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadFormAlertConfig_(spreadsheet);
    const telegramEnabled = isFormAlertTelegramEnabled_(config);
    const emailEnabled = isTrue_(config.EMAIL_ENABLED);
    if (!telegramEnabled && !emailEnabled) throw new Error('Telegram과 Email이 모두 비활성화되어 있습니다.');
    const fields = telegramEnabled ? loadFieldConfig_(spreadsheet) : [];

    if (!config.RESPONSE_SHEET) {
      throw new Error('RESPONSE_SHEET is missing.');
    }

    const responseSheet = spreadsheet.getSheetByName(config.RESPONSE_SHEET);

    if (!responseSheet) {
      throw new Error(`Response sheet not found: ${config.RESPONSE_SHEET}`);
    }

    if (telegramEnabled) {
      if (!config.TELEGRAM_CHAT_ID) throw new Error('TELEGRAM_CHAT_ID is missing.');
      const threadId = String(config.TELEGRAM_THREAD_ID || '').trim();
      if (threadId && !Number.isInteger(Number(threadId))) {
        throw new Error('TELEGRAM_THREAD_ID must be an integer.');
      }
      getBotToken_(); // Check existence only, never log the value.
    }
    if (emailEnabled) validateFormAlertEmailConfig_(spreadsheet, config);

    validateTimezone_(config.TIMEZONE || FORM_ALERT.DEFAULT_TIMEZONE);

    if (telegramEnabled && !fields.length) {
      throw new Error('No enabled fields found.');
    }

    const headers = responseSheet
      .getRange(1, 1, 1, responseSheet.getLastColumn())
      .getDisplayValues()[0]
      .map(value => String(value || '').trim());

    if (telegramEnabled) validateFieldHeaders_(headers, fields);

    if (emailEnabled && !headers.includes(config.EMAIL_RECIPIENT_HEADER)) {
      throw new Error('EMAIL_RECIPIENT_HEADER does not match any response column.');
    }
    const timestampHeader = getTimestampHeader_(config, headers);

    if (!headers.includes(timestampHeader)) {
      throw new Error(`Timestamp header not found: ${timestampHeader}`);
    }

    const warnings = telegramEnabled ? [
      ...getPrivacyWarnings_(fields), ...getDuplicateFieldWarnings_(fields)
    ] : [];

    const triggerCount =
  ScriptApp
    .getProjectTriggers()
    .filter(
      trigger =>
        trigger.getHandlerFunction() ===
        'formAlertOnSubmit'
    )
    .length;


if (triggerCount === 0) {

  warnings.push(
    '• 제출 트리거가 설치되어 있지 않습니다.'
  );

} else if (triggerCount > 1) {

  warnings.push(
    `• 제출 트리거가 ${triggerCount}개 설치되어 있습니다. 중복 알림 위험이 있습니다.`
  );
}

    if (warnings.length) {
      SpreadsheetApp
        .getUi()
        .alert(
          '⚠️ Google Form Alert Template 설정은 정상입니다.\n\n' +
          '다만 개인정보 설정을 확인하세요.\n\n' +
          warnings.join('\n')
        );
      return;
    }

    SpreadsheetApp
      .getUi()
      .alert('✅ Google Form Alert Template 설정이 정상입니다.');

  } catch (error) {
    SpreadsheetApp
      .getUi()
      .alert(`❌ 설정 오류\n\n${safeErrorMessage_(error)}`);
  }
}

function validateFieldHeaders_(headers, fields) {
  const normalizedHeaders = headers
    .map(value => String(value || '').trim());

  fields.forEach(field => {
    if (!normalizedHeaders.includes(field.sourceHeader)) {
      throw new Error(`Form header not found: ${field.sourceHeader}`);
    }
  });
}

function validateTimezone_(timezone) {
  try {
    Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd HH:mm');
  } catch (error) {
    throw new Error(`Invalid TIMEZONE: ${timezone}`);
  }
}

function getPrivacyWarnings_(fields) {
  const warnings = [];

  fields.forEach(field => {
    if (field.sensitive === true && field.privacy === 'Full') {
      warnings.push(`• 민감정보 "${field.label}"이(가) Full로 전송됩니다.`);
    }
  });

  return warnings;
}


function previewLatestFormAlert() {

  try {

    const spreadsheet =
      SpreadsheetApp.getActiveSpreadsheet();

    const config =
      loadFormAlertConfig_(spreadsheet);

    const fields =
      loadFieldConfig_(spreadsheet);


    /*************************************************
     * RESPONSE SHEET
     *************************************************/

    if (!config.RESPONSE_SHEET) {
      throw new Error(
        'RESPONSE_SHEET is missing.'
      );
    }

    const responseSheet =
      spreadsheet.getSheetByName(
        config.RESPONSE_SHEET
      );

    if (!responseSheet) {
      throw new Error(
        `Response sheet not found: ${config.RESPONSE_SHEET}`
      );
    }


    /*************************************************
     * LATEST RESPONSE
     *************************************************/

    const lastRow =
      responseSheet.getLastRow();

    if (lastRow < 2) {

      throw new Error(
        '아직 Google Form 응답이 없습니다.'
      );
    }

    const submission =
      readSubmission_(
        responseSheet,
        lastRow
      );

    validateFieldHeaders_(
      submission.headers,
      fields
    );


    /*************************************************
     * BUILD MESSAGE
     *************************************************/

    const message =
      buildFormAlertMessage_(
        config,
        fields,
        submission,
        responseSheet
      );


    /*************************************************
     * PREVIEW
     *************************************************/

    const html =
  HtmlService
    .createHtmlOutput(
      `
      <div
        style="
          font-family: Arial, sans-serif;
          font-size: 16px;
          line-height: 1.6;
          padding: 18px;
          white-space: pre-wrap;
          color: #202124;
        "
      >${message}</div>
      `
    )
    .setWidth(650)
    .setHeight(600);


SpreadsheetApp
  .getUi()
  .showModalDialog(
    html,
    'Google Form Alert Template — 최근 응답 미리보기'
  );


  } catch (error) {

    SpreadsheetApp
      .getUi()
      .alert(
        `❌ 미리보기 실패\n\n${safeErrorMessage_(error)}`
      );
  }
}

function getDuplicateFieldWarnings_(fields) {

  const warnings = [];
  const counts = {};

  fields.forEach(field => {

    const key =
      field.sourceHeader;

    counts[key] =
      (counts[key] || 0) + 1;
  });


  Object.keys(counts)
    .forEach(key => {

      if (counts[key] > 1) {

        warnings.push(
          `• Form 항목 "${key}"이(가) Fields에 ${counts[key]}번 등록되어 있습니다.`
        );
      }
    });


  return warnings;
}