/** Value column is B in legacy templates and C in the friendly new layout. */
function getFormAlertValueColumn_(sheet) {
  const header = sheet.getRange(1, 1, 1, Math.min(sheet.getMaxColumns(), 3))
    .getDisplayValues()[0].map(v => String(v || '').trim().toLowerCase());
  if (['value', '설정', '설정값'].includes(header[2]) &&
      ['description', '설명', '디스크립션'].includes(header[1])) return 3;
  return 2;
}

/*************************************************
 * CONFIG LOADERS
 *************************************************/

function loadFormAlertConfig_(spreadsheet) {

  const ss =
    spreadsheet ||
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getSheetByName(
      FORM_ALERT.SETUP_SHEET
    );


  if (!sheet) {

    throw new Error(
      `${FORM_ALERT.SETUP_SHEET} sheet not found.`
    );
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {

    throw new Error(
      'Google Form Alert Template Setup is empty.'
    );
  }


  const valueColumn = getFormAlertValueColumn_(sheet);
  const values = sheet.getRange(2, 1, lastRow - 1, valueColumn)
    .getDisplayValues();


  const config = {};


  values.forEach(
    (row, index) => {
      const key = row[0];
      const value = row[valueColumn - 1];

      const normalizedKey =
        String(key || '')
          .trim();

      if (!normalizedKey) {
        return;
      }


      config[normalizedKey] =
        String(value || '')
          .trim();


      /*************************************************
       * MESSAGE TITLE RICH TEXT
       *************************************************/

      if (
        normalizedKey ===
        'MESSAGE_TITLE'
      ) {

        const valueCell =
          sheet.getRange(
            index + 2,
            valueColumn
          );


        config.MESSAGE_TITLE_HTML =
          sheetCellToTelegramHtml_(
            valueCell
          );
      }
    }
  );


  return config;
}

function loadFieldConfig_(spreadsheet) {

  const ss =
    spreadsheet ||
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getSheetByName(
      FORM_ALERT.FIELDS_SHEET
    );


  if (!sheet) {

    throw new Error(
      `${FORM_ALERT.FIELDS_SHEET} sheet not found.`
    );
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  const values =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        7
      )
      .getDisplayValues();


  return values
    .map(
      (row, index) => {

        const section =
          String(
            row[1] || ''
          )
            .trim();


        const sectionCell =
          sheet.getRange(
            index + 2,
            2
          );


        return {

          enabled:
            isTrue_(row[0]),

          section,

          sectionHtml:
            section
              ? sheetCellToTelegramHtml_(
                  sectionCell
                )
              : '',

          sourceHeader:
            String(
              row[2] || ''
            )
              .trim(),

          label:
            String(
              row[3] || ''
            )
              .trim(),

          type:
            normalizeFieldType_(
              row[4]
            ),

          sensitive:
            isTrue_(
              row[5]
            ),

          privacy:
            normalizePrivacy_(
              row[6]
            )
        };
      }
    )
    .filter(
      field =>
        field.enabled &&
        field.sourceHeader &&
        field.label
    );
}

/*************************************************
 * FIELD FORMATTERS
 *************************************************/

function formatFieldValue_(source, type, timezone) {
  if (!source) {
    return '-';
  }

  const displayValue = String(source.displayValue ?? '').trim();
  const rawValue = source.rawValue;
  const normalizedType = normalizeFieldType_(type).toLowerCase();

  switch (normalizedType) {
    case 'date':
      return formatDateValue_(rawValue, displayValue, timezone);

    case 'yesno':
      return formatYesNo_(displayValue);

    case 'email':
    case 'phone':
    case 'multiline':
    case 'text':
    default:
      return cleanValue_(displayValue);
  }
}

function formatDateValue_(rawValue, displayValue, timezone) {
  if (
    rawValue instanceof Date &&
    !isNaN(rawValue.getTime())
  ) {
    return Utilities.formatDate(
      rawValue,
      timezone || FORM_ALERT.DEFAULT_TIMEZONE,
      'yyyy-MM-dd'
    );
  }

  return cleanValue_(displayValue);
}

function formatYesNo_(value) {
  const normalized = String(value || '').trim().toLowerCase();

  const trueValues = [
    'yes', 'y', 'true', 'o',
    '예', '네', '동의', 'agree'
  ];

  const falseValues = [
    'no', 'n', 'false', 'x',
    '아니오', '아니요', '비동의', 'disagree'
  ];

  if (trueValues.includes(normalized)) {
    return '✅';
  }

  if (falseValues.includes(normalized)) {
    return '❌';
  }

  return cleanValue_(value);
}

/*************************************************
 * PRIVACY / MASKING
 *************************************************/

function maskFieldValue_(value, type) {
  const text = cleanValue_(value);

  if (text === '-') {
    return '-';
  }

  const normalizedType = normalizeFieldType_(type).toLowerCase();

  switch (normalizedType) {
    case 'email':
      return maskEmail_(text);

    case 'phone':
      return maskPhone_(text);

    case 'date':
      return maskDate_(text);

    case 'text':
    case 'multiline':
    default:
      return maskText_(text);
  }
}

function maskText_(value) {
  const text = String(value || '').trim();

  if (!text) {
    return '-';
  }

  // 공백이 포함된 이름/문장도 각 단어를 보수적으로 마스킹한다.
  return text
    .split(/(\s+)/)
    .map(part => {
      if (/^\s+$/.test(part)) {
        return part;
      }

      if (part.length === 1) {
        return '*';
      }

      if (part.length === 2) {
        return `${part[0]}*`;
      }

      return `${part[0]}${'*'.repeat(part.length - 2)}${part[part.length - 1]}`;
    })
    .join('');
}

function maskEmail_(value) {

  const text =
    String(value || '')
      .trim();

  if (!text) {
    return '-';
  }


  const atIndex =
    text.indexOf('@');


  /*************************************************
   * EMAIL FORMAT이 아닌 경우
   * 없는 domain을 만들지 않는다.
   *************************************************/

  if (
    atIndex <= 0 ||
    atIndex === text.length - 1
  ) {

    return maskText_(text);
  }


  const local =
    text.substring(
      0,
      atIndex
    );

  const domain =
    text.substring(
      atIndex + 1
    );


  let maskedLocal;


  /*************************************************
   * 실제 local-part 길이만큼만 마스킹
   *************************************************/

  if (local.length === 1) {

    maskedLocal = '*';

  } else if (local.length <= 3) {

    maskedLocal =
      local[0] +
      '*'.repeat(
        local.length - 1
      );

  } else {

    const visibleLength =
      Math.min(
        3,
        local.length - 1
      );

    maskedLocal =
      local.substring(
        0,
        visibleLength
      ) +
      '*'.repeat(
        local.length -
        visibleLength
      );
  }


  return (
    maskedLocal +
    '@' +
    domain
  );
}

function maskPhone_(value) {

  const text =
    String(value || '')
      .trim();

  if (!text) {
    return '-';
  }


  const digits =
    text.replace(
      /\D/g,
      ''
    );


  if (!digits) {
    return '-';
  }


  /*************************************************
   * 4자리 이하
   * 전체 마스킹
   *************************************************/

  if (digits.length <= 4) {

    return '*'.repeat(
      digits.length
    );
  }


  const last4 =
    digits.slice(-4);

  const beforeLast4 =
    digits.slice(
      0,
      -4
    );


  /*************************************************
   * 앞부분이 3자리 이하인 경우
   *
   * 예:
   * 1111123 (7자리)
   * → ***-1123
   *
   * 존재하지 않는 가운데 번호를 만들지 않는다.
   *************************************************/

  if (
    beforeLast4.length <= 3
  ) {

    return (
      '*'.repeat(
        beforeLast4.length
      ) +
      '-' +
      last4
    );
  }


  /*************************************************
   * 일반 전화번호
   *
   * 앞 3자리 유지
   * 실제 존재하는 가운데 숫자만 마스킹
   *************************************************/

  const prefix =
    beforeLast4.substring(
      0,
      3
    );

  const middleLength =
    beforeLast4.length - 3;

  const maskedMiddle =
    '*'.repeat(
      middleLength
    );


  return (
    prefix +
    '-' +
    maskedMiddle +
    '-' +
    last4
  );
}

function maskDate_(value) {

  const text =
    String(value || '')
      .trim();

  if (!text) {
    return '-';
  }


  const match =
    text.match(
      /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/
    );


  if (!match) {

    // 잘못된 값을 날짜 형태로 새로 만들지 않음
    return maskText_(text);
  }


  return (
    match[1] +
    '-**-**'
  );
}

/*************************************************
 * AUTO INFERENCE
 *************************************************/

function inferFieldType_(header) {
  const text = String(header || '').toLowerCase();

  if (
    text.includes('birth') ||
    /\bdate\b/.test(text) ||
    text.includes('생년월일')
  ) {
    return 'Date';
  }

  if (
    text.includes('email') ||
    text.includes('e-mail') ||
    text.includes('이메일')
  ) {
    return 'Email';
  }

  if (
    text.includes('phone') ||
    text.includes('mobile') ||
    text.includes('contact number') ||
    text.includes('연락처') ||
    text.includes('전화번호')
  ) {
    return 'Phone';
  }

  if (
    text.includes('yes/no') ||
    text.includes('yes or no') ||
    text.includes('동의 여부') ||
    text.includes('참여 여부')
  ) {
    return 'YesNo';
  }

  return 'Text';
}

function inferSensitiveField_(header) {
  const text = String(header || '').toLowerCase();

  const sensitiveKeywords = [
    'name', '이름',
    'birth', '생년월일',
    'email', 'e-mail', '이메일',
    'phone', 'mobile', '전화', '연락처',
    'address', '주소'
  ];

  return sensitiveKeywords.some(keyword => text.includes(keyword));
}

/*************************************************
 * NORMALIZERS / HELPERS
 *************************************************/

function normalizePrivacy_(value) {
  const privacy = String(value || '').trim().toLowerCase();

  switch (privacy) {
    case 'mask':
      return 'Mask';
    case 'hidden':
      return 'Hidden';
    case 'full':
    default:
      return 'Full';
  }
}

function normalizeFieldType_(value) {
  const input = String(value || '').trim().toLowerCase();
  const match = FORM_ALERT_FIELD_TYPES.find(
    type => type.toLowerCase() === input
  );

  return match || 'Text';
}

function getTimestampHeader_(config, headers) {
  const configured = String(config.TIMESTAMP_HEADER || '').trim();

  if (configured) {
    return configured;
  }

  const normalizedHeaders = (headers || [])
    .map(value => String(value || '').trim())
    .filter(Boolean);

  return normalizedHeaders[0] || 'Timestamp';
}

function cleanValue_(value) {
  const text = String(value ?? '').trim();
  return text || '-';
}

function isTrue_(value) {
  if (value === true) {
    return true;
  }

  return String(value ?? '').trim().toLowerCase() === 'true';
}

function safeErrorMessage_(error) {
  if (!error) {
    return 'Unknown error';
  }

  return String(error.message || error).replace(/\d+:[A-Za-z0-9_-]{20,}/g, '[BOT_TOKEN_REDACTED]').slice(0, 500);
}


/*************************************************
 * TELEGRAM HTML
 *************************************************/

function escapeTelegramHtml_(value) {

  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}


/*************************************************
 * GOOGLE SHEET CELL → TELEGRAM HTML
 *
 * Sheet에서 Bold한 부분을 <b>...</b>로 변환한다.
 * 일반 텍스트는 Telegram HTML용으로 escape한다.
 *************************************************/

function sheetCellToTelegramHtml_(cell) {

  const text =
    String(
      cell.getDisplayValue() || ''
    );

  if (!text) {
    return '';
  }


  const richText =
    cell.getRichTextValue();


  if (richText) {

    const runs =
      richText.getRuns();


    if (
      runs &&
      runs.length > 1
    ) {

      return runs
        .map(run => {

          const runText =
            escapeTelegramHtml_(
              run.getText()
            );

          const style =
            run.getTextStyle();

          const isBold =
            style &&
            style.isBold() === true;


          return isBold
            ? `<b>${runText}</b>`
            : runText;
        })
        .join('');
    }


    if (
      runs &&
      runs.length === 1
    ) {

      const style =
        runs[0].getTextStyle();

      if (
        style &&
        style.isBold() === true
      ) {

        return (
          '<b>' +
          escapeTelegramHtml_(text) +
          '</b>'
        );
      }
    }
  }

  /*************************************************
   * 셀 전체 Bold fallback
   *************************************************/

  const cellStyle =
    cell.getTextStyle();

  if (
    cellStyle &&
    cellStyle.isBold() === true
  ) {

    return (
      '<b>' +
      escapeTelegramHtml_(text) +
      '</b>'
    );
  }


  return escapeTelegramHtml_(
    text
  );
}