/*************************************************
 * FORM SUBMIT ENGINE
 *************************************************/

function formAlertOnSubmit(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  let spreadsheet = null;
  let responseName = '';
  let row = '';
  let stage = 'INIT';
  try {
    stage = 'LOCK';
    lock.waitLock(30000);
    locked = true;
    stage = 'EVENT_VALIDATION';
    if (!e || !e.source || !e.range) throw new Error('Form submit event object is missing.');
    spreadsheet = e.source;
    const sheet = e.range.getSheet();
    responseName = sheet.getName();
    row = e.range.getRow();
    stage = 'LOAD_CONFIG';
    const config = loadFormAlertConfig_(spreadsheet);
    if (responseName !== config.RESPONSE_SHEET) return;
    stage = 'READ_RESPONSE';
    const submission = readSubmission_(sheet, row);

    if (isFormAlertTelegramEnabled_(config)) {
      deliverFormAlertTelegram_(spreadsheet, config, sheet, row, submission, false);
    }

    if (isTrue_(config.EMAIL_ENABLED)) {
      stage = 'EMAIL';
      processFormAlertEmailSubmission_(spreadsheet, config, sheet, row, submission);
    }
    stage = 'DONE';
  } catch (error) {
    logFormAlertError_(spreadsheet, {
      stage, sheetName: responseName, row,
      error: new Error('FormAlert submission processing error at ' + stage)
    });
    console.error('Form Alert submit failed. Stage=' + stage + ', Row=' + row);
    throw error;
  } finally {
    if (locked) lock.releaseLock();
  }
}

function isFormAlertTelegramEnabled_(config) {
  // Public template: a missing switch must not enable delivery.
  return isTrue_(config.TELEGRAM_ENABLED);
}

function readSubmission_(sheet, row) {
  const lastColumn = sheet.getLastColumn();

  const headers = sheet
    .getRange(1, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(header => String(header || '').trim());

  const displayValues = sheet
    .getRange(row, 1, 1, lastColumn)
    .getDisplayValues()[0];

  const rawValues = sheet
    .getRange(row, 1, 1, lastColumn)
    .getValues()[0];

  const data = {};

  headers.forEach((header, index) => {
    if (!header) {
      return;
    }

    data[header] = {
      displayValue: displayValues[index],
      rawValue: rawValues[index]
    };
  });

  return {
    headers,
    data
  };
}

function buildFormAlertMessage_(
  config,
  fields,
  submission,
  sheet
) {

  const lines = [];


  /*************************************************
   * TITLE
   *************************************************/

  const plainTitle =
    cleanValue_(
      config.MESSAGE_TITLE
    );


  if (plainTitle !== '-') {

    lines.push(
      config.MESSAGE_TITLE_HTML ||
      escapeTelegramHtml_(
        plainTitle
      )
    );
  }


  /*************************************************
   * META
   *************************************************/

  const metadata = [];


  if (
    isTrue_(
      config.SHOW_COUNT
    )
  ) {

    const count =
      getSubmissionCount_(
        sheet,
        config
      );

    const label =
      escapeTelegramHtml_(
        config.COUNT_LABEL ||
        '🔹누적 신청'
      );


    metadata.push(
      `${label}: ${count}명`
    );
  }


  if (
    isTrue_(
      config.SHOW_SUBMITTED_TIME
    )
  ) {

    const submittedAt =
      getSubmittedTime_(
        submission,
        config
      );

    const label =
      escapeTelegramHtml_(
        config.TIME_LABEL ||
        '🔸제출일시'
      );


    metadata.push(
      `${label}: ${escapeTelegramHtml_(submittedAt)}`
    );
  }


  if (metadata.length) {

    lines.push('');
    lines.push(
      ...metadata
    );
  }


  /*************************************************
   * SECTIONS
   *************************************************/

  const sections = [];

  const sectionMap =
    new Map();


  fields.forEach(
    field => {

      if (
        field.privacy ===
        'Hidden'
      ) {
        return;
      }


      const source =
        submission.data[
          field.sourceHeader
        ];


      let value =
        formatFieldValue_(
          source,
          field.type,
          config.TIMEZONE
        );


      if (
        field.privacy ===
        'Mask'
      ) {

        value =
          maskFieldValue_(
            value,
            field.type
          );
      }


      /*************************************************
       * Form 입력값은 반드시 Escape
       *************************************************/

      value =
        escapeTelegramHtml_(
          value
        );


      const sectionName =
        field.section || '';


      if (
        !sectionMap.has(
          sectionName
        )
      ) {

        const section = {

          name:
            sectionName,

          html:
            sectionName
              ? `<b>${escapeTelegramHtml_(sectionName)}</b>`
              : '',

          items: []
        };


        sectionMap.set(
          sectionName,
          section
        );

        sections.push(
          section
        );
      }


      sectionMap
        .get(sectionName)
        .items
        .push({

          label:
            escapeTelegramHtml_(
              field.label
            ),

          value
        });
    }
  );


  sections
    .filter(
      section =>
        section.items.length > 0
    )
    .forEach(
      section => {

        lines.push('');


        if (
          section.name
        ) {

          lines.push(
            section.html
          );
        }


        section.items
          .forEach(
            item => {

              lines.push(
                `▪️${item.label}: ${item.value}`
              );
            }
          );
      }
    );


  /*************************************************
   * HASHTAGS
   *************************************************/

  const hashtags =
    String(
      config.HASHTAGS || ''
    )
      .trim();


  if (hashtags) {

    lines.push('');

    lines.push(
      escapeTelegramHtml_(
        hashtags
      )
    );
  }


  const message =
    lines
      .join('\n')
      .trim();


  if (!message) {

    throw new Error(
      'Telegram message is empty.'
    );
  }


  if (
    message.length >
    FORM_ALERT
      .TELEGRAM_MAX_MESSAGE_LENGTH
  ) {

    throw new Error(
      `Telegram message is too long (${message.length}/${FORM_ALERT.TELEGRAM_MAX_MESSAGE_LENGTH}).`
    );
  }


  return message;
}

function getSubmissionCount_(sheet, config) {
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return 0;
  }

  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0]
    .map(value => String(value || '').trim());

  const timestampHeader = getTimestampHeader_(config, headers);
  const timestampIndex = headers.indexOf(timestampHeader);

  if (timestampIndex === -1) {
    return Math.max(lastRow - 1, 0);
  }

  const values = sheet
    .getRange(2, timestampIndex + 1, lastRow - 1, 1)
    .getDisplayValues()
    .flat();

  return values.filter(value => String(value || '').trim() !== '').length;
}

function getSubmittedTime_(submission, config) {
  const timezone = config.TIMEZONE || FORM_ALERT.DEFAULT_TIMEZONE;
  const timestampHeader = getTimestampHeader_(config, submission.headers);
  const timestamp = submission.data[timestampHeader];

  if (
    timestamp &&
    timestamp.rawValue instanceof Date &&
    !isNaN(timestamp.rawValue.getTime())
  ) {
    return Utilities.formatDate(
      timestamp.rawValue,
      timezone,
      'yyyy-MM-dd HH:mm'
    );
  }

  if (timestamp && timestamp.displayValue) {
    const parsed = new Date(timestamp.displayValue);

    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, timezone, 'yyyy-MM-dd HH:mm');
    }
  }

  // Timestamp를 읽지 못한 경우에만 실행 시각을 fallback으로 사용한다.
  return Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd HH:mm');
}

function createLegacyDedupKey_(sheet, row, submission, config) {
  const timestampHeader = getTimestampHeader_(config, submission.headers);
  const timestamp = submission.data[timestampHeader];

  let marker = '';

  if (timestamp) {
    if (timestamp.rawValue instanceof Date && !isNaN(timestamp.rawValue.getTime())) {
      marker = String(timestamp.rawValue.getTime());
    } else {
      marker = String(timestamp.displayValue || '');
    }
  }

  const source = `${sheet.getSheetId()}|${row}|${marker}`;
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    source
  );

  const hash = Utilities.base64EncodeWebSafe(digest).slice(0, 32);
  return `${FORM_ALERT.DEDUP_PREFIX}${hash}`;
}

// Raw values and headers keep the same identity when a response moves to another row.
function createDedupKey_(sheet, row, submission, config) {
  const identity = submission.headers.map(header => [header, submission.data[header]?.rawValue]);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify([sheet.getSheetId(), identity]));
  return FORM_ALERT.DEDUP_PREFIX + 'V2_' + Utilities.base64EncodeWebSafe(digest).slice(0, 32);
}

// Call under the script lock. An incomplete claim blocks delivery until reviewed.
function deliverFormAlertTelegram_(ss, config, sheet, row, submission, retry) {
  let key = '';
  let properties;
  let claimed = false;
  let status = 'OPEN';
  let stage = 'TELEGRAM_PREPARE';
  try {
    key = createDedupKey_(sheet, row, submission, config);
    properties = PropertiesService.getScriptProperties();
    const state = properties.getProperty(key);
    const legacy = createLegacyDedupKey_(sheet, row, submission, config);
    if ((retry ? state !== 'REJECTED' : !!state) ||
        CacheService.getScriptCache().get(legacy) === '1') return 'SKIPPED';
    const fields = loadFieldConfig_(ss);
    validateFieldHeaders_(submission.headers, fields);
    const message = buildFormAlertMessage_(config, fields, submission, sheet);
    properties.setProperty(key, 'CLAIMED');
    claimed = true;
    sendTelegramMessage_(message, config);
    properties.setProperty(key, 'SENT');
    return 'SENT';
  } catch (error) {
    if (claimed) {
      status = 'REVIEW';
      stage = 'TELEGRAM_UNCERTAIN';
      if (error.telegramRejected === true) {
        try {
          properties.setProperty(key, 'REJECTED');
          status = 'OPEN';
          stage = 'SEND_TELEGRAM';
        } catch (_) {
          // Keep the claim if saving the rejection fails.
        }
      }
    }
    logFormAlertError_(ss, {stage, sheetName: sheet.getName(), row, status,
      responseKey: key, error: new Error(stage === 'TELEGRAM_UNCERTAIN'
        ? 'Telegram 발송 결과를 확인할 수 없습니다. 수신 그룹을 직접 확인하세요.'
        : 'Telegram 발송에 실패했습니다. 설정과 메시지를 확인하세요.')});
    return 'FAILED';
  }
}
