/*************************************************
 * SETUP / CONFIG UI
 *************************************************/

function setupFormAlert() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  createSetupSheet_(spreadsheet);
  createFieldsSheet_(spreadsheet);
  ensureFormAlertEmailSheet_(spreadsheet);
  ensureFormAlertEmailLogSheet_(spreadsheet);

  applySetupSheetUI_();
  applyFieldsSheetUI_();
  applyFormAlertEmailSheetUI_(spreadsheet);

  SpreadsheetApp
    .getUi()
    .alert(
      '✅ Google Form Alert Template 설정이 준비되었습니다.\n\n' +
      '다음 단계:\n' +
      '1. ⚙️ Setup 확인\n' +
      '2. Google Form Alert Template → Bot Token 설정\n' +
      '3. Google Form Alert Template → 응답 항목 불러오기\n' +
      '4. 🧩 Fields의 Label / Section / Privacy 확인\n' +
      '5. 테스트 대상 확인 → 테스트 발송 → 채널 활성화 → 설정 검사 → 트리거 설치'
    );
}

function createSetupSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(FORM_ALERT.SETUP_SHEET);
  const responseSheetName = detectResponseSheetName_(spreadsheet);

  const requiredRows = [
    ['RESPONSE_SHEET', responseSheetName, 'Google Form 응답 시트 이름'],
    ['TELEGRAM_CHAT_ID', '', 'Telegram 그룹 Chat ID'],
    ['TELEGRAM_THREAD_ID', '', 'Telegram Topic ID. Topic 미사용 시 비워도 됨'],
    ['TIMEZONE', FORM_ALERT.DEFAULT_TIMEZONE, '예: Asia/Seoul'],
    ['MESSAGE_TITLE', '📝 신규 신청자 업데이트', 'Telegram 메시지 제목'],
    ['SHOW_COUNT', true, '누적 제출 수 표시'],
    ['COUNT_LABEL', '🔹누적 신청', '누적 개수 표시명'],
    ['SHOW_SUBMITTED_TIME', true, '제출일시 표시'],
    ['TIME_LABEL', '🔸제출일시', '제출일시 표시명'],
    ['HASHTAGS', '#신규신청', '메시지 하단 해시태그'],
    ['PROTECT_CONTENT', true, 'Telegram 전달/저장 보호 기능'],
    ['TIMESTAMP_HEADER', '', 'Google Form 제출시간 열 이름. 비우면 첫 번째 열 자동 사용'],
    ['TELEGRAM_ENABLED', false, 'Telegram 관리자 알림 ON/OFF'],
    ['EMAIL_ENABLED', false, '폼 제출 이메일 자동 발송 ON/OFF (기본 OFF)'],
    ['EMAIL_RECIPIENT_HEADER', 'Email', '신청자 이메일 응답 열 제목'],
    ['EMAIL_SENDER_NAME', 'Workshop Team', '이메일 표시 발신자 (발신 주소 아님)'],
    ['EMAIL_REPLY_TO', '', '선택 사항: 회신 수신 주소'],
    ['EMAIL_TEST_MODE', true, 'TRUE일 때 모든 자동 이메일을 테스트 주소로만 발송'],
    ['EMAIL_TEST_RECIPIENT', '', '테스트 모드의 수신 이메일 주소']
  ];

  if (!sheet) {
    sheet = spreadsheet.insertSheet(FORM_ALERT.SETUP_SHEET);
    sheet.getRange(1, 1, 1, 3).setValues([['Setting', 'Description', 'Value']]);
    sheet.getRange(2, 1, requiredRows.length, 3).setValues(
      requiredRows.map(([key, value, desc]) => [key, desc, value])
    );
    return;
  }

  ensureSetupSchema_(sheet, requiredRows);
}

function ensureSetupSchema_(sheet, requiredRows) {
  if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, 3).setValues([['Setting', 'Description', 'Value']]);
  }

  const lastRow = Math.max(sheet.getLastRow(), 1);
  const existing = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 3).getDisplayValues()
    : [];

  // 초기 개발 버전에서 생겼던 IMESTAMP_HEADER 오타를 자동 보정한다.
  existing.forEach((row, index) => {
    if (String(row[0] || '').trim() === 'IMESTAMP_HEADER') {
      sheet.getRange(index + 2, 1).setValue('TIMESTAMP_HEADER');
      row[0] = 'TIMESTAMP_HEADER';
    }
  });

  const existingKeys = new Set(
    existing.map(row => String(row[0] || '').trim()).filter(Boolean)
  );

  const missingRows = requiredRows.filter(row => !existingKeys.has(row[0]));
  const valueColumn = getFormAlertValueColumn_(sheet);

  if (missingRows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, missingRows.length, 3)
      .setValues(missingRows.map(([key, value, desc]) =>
        valueColumn === 3 ? [key, desc, value] : [key, value, desc]
      ));
  }
}

function createFieldsSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(FORM_ALERT.FIELDS_SHEET);

  if (sheet) {
    return;
  }

  sheet = spreadsheet.insertSheet(FORM_ALERT.FIELDS_SHEET);

  sheet
    .getRange(1, 1, 1, 7)
    .setValues([[
      'Enabled',
      'Section',
      'Source Header',
      'Telegram Label',
      'Type',
      'Sensitive',
      'Privacy'
    ]]);
}

function applySetupSheetUI_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(FORM_ALERT.SETUP_SHEET);

  if (!sheet) {
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return;
  }

  const settings = sheet
    .getRange(2, 1, lastRow - 1, 1)
    .getDisplayValues()
    .flat();

  const checkboxSettings = [
    'SHOW_COUNT',
    'SHOW_SUBMITTED_TIME',
    'PROTECT_CONTENT',
    'TELEGRAM_ENABLED',
    'EMAIL_ENABLED',
    'EMAIL_TEST_MODE'
  ];

  settings.forEach((setting, index) => {
    const normalized = String(setting || '').trim();
    if (!checkboxSettings.includes(normalized)) {
      return;
    }

    const cell = sheet.getRange(index + 2, getFormAlertValueColumn_(sheet));
    const currentValue = String(cell.getDisplayValue() || '').trim().toLowerCase();
    const checked = normalized === 'EMAIL_TEST_MODE' ? currentValue !== 'false' : currentValue === 'true';

    cell.insertCheckboxes();
    cell.setValue(checked);
  });

  sheet.getRange('A1:C1').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 218);
  if (getFormAlertValueColumn_(sheet) === 3) {
    sheet.setColumnWidth(2, 420); // Readable Korean instructions
    sheet.setColumnWidth(3, 280); // User-editable setting
    sheet.getRange('B2:B' + lastRow).setWrap(true);
    sheet.getRange('C2:C' + lastRow).setBackground('#E8F3FC');
  } else {
    sheet.setColumnWidth(2, 300);
    sheet.setColumnWidth(3, 360);
  }
}

function applyFieldsSheetUI_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(FORM_ALERT.FIELDS_SHEET);

  if (!sheet) {
    return;
  }

  sheet
    .getRange(1, 1, 1, 7)
    .setValues([[
      'Enabled',
      'Section',
      'Source Header',
      'Telegram Label',
      'Type',
      'Sensitive',
      'Privacy'
    ]]);

  // The distribution template has fewer rows than the original default.
  if (sheet.getMaxRows() < FORM_ALERT.MAX_CONFIG_ROWS) {
    sheet.insertRowsAfter(sheet.getMaxRows(), FORM_ALERT.MAX_CONFIG_ROWS - sheet.getMaxRows());
  }
  // Applying validation must not reset existing checked values.
  const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sheet.getRange(`A2:A${FORM_ALERT.MAX_CONFIG_ROWS}`).setDataValidation(checkboxRule);
  sheet.getRange(`F2:F${FORM_ALERT.MAX_CONFIG_ROWS}`).setDataValidation(checkboxRule);

  ensureFieldsPrivacyDefaults_(sheet);

  const typeRule = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(FORM_ALERT_FIELD_TYPES, true)
    .setAllowInvalid(false)
    .build();

  sheet
    .getRange(`E2:E${FORM_ALERT.MAX_CONFIG_ROWS}`)
    .setDataValidation(typeRule);

  const privacyRule = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(FORM_ALERT_PRIVACY_MODES, true)
    .setAllowInvalid(false)
    .build();

  sheet
    .getRange(`G2:G${FORM_ALERT.MAX_CONFIG_ROWS}`)
    .setDataValidation(privacyRule);

  applySourceHeaderDropdown_();

  sheet.getRange('A1:G1').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 85);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 280);
  sheet.setColumnWidth(4, 180);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 110);
}

function ensureFieldsPrivacyDefaults_(sheet) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return;
  }

  const values = sheet
    .getRange(2, 1, lastRow - 1, 7)
    .getDisplayValues();

  values.forEach((row, index) => {
    const sourceHeader = String(row[2] || '').trim();
    const privacy = String(row[6] || '').trim();

    if (!sourceHeader || privacy) {
      return;
    }

    const sensitive = isTrue_(row[5]);
    sheet.getRange(index + 2, 7).setValue(sensitive ? 'Mask' : 'Full');
  });
}

function applySourceHeaderDropdown_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const config = loadFormAlertConfig_(spreadsheet);

  if (!config.RESPONSE_SHEET) {
    return;
  }

  const responseSheet = spreadsheet.getSheetByName(config.RESPONSE_SHEET);
  const fieldsSheet = spreadsheet.getSheetByName(FORM_ALERT.FIELDS_SHEET);

  if (!responseSheet || !fieldsSheet || responseSheet.getLastColumn() < 1) {
    return;
  }

  const headers = responseSheet
    .getRange(1, 1, 1, responseSheet.getLastColumn())
    .getDisplayValues()[0]
    .map(value => String(value || '').trim())
    .filter(Boolean);

  if (!headers.length) {
    return;
  }

  const timestampHeader = getTimestampHeader_(config, headers);
  const selectableHeaders = headers.filter(header => header !== timestampHeader);

  if (!selectableHeaders.length) {
    return;
  }

  const rule = SpreadsheetApp
    .newDataValidation()
    .requireValueInList(selectableHeaders, true)
    .setAllowInvalid(false)
    .build();

  if (fieldsSheet.getMaxRows() < FORM_ALERT.MAX_CONFIG_ROWS) {
    fieldsSheet.insertRowsAfter(fieldsSheet.getMaxRows(), FORM_ALERT.MAX_CONFIG_ROWS - fieldsSheet.getMaxRows());
  }
  fieldsSheet
    .getRange(`C2:C${FORM_ALERT.MAX_CONFIG_ROWS}`)
    .setDataValidation(rule);
}

function syncFieldsFromResponseSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadFormAlertConfig_(spreadsheet);

    if (!config.RESPONSE_SHEET) {
      throw new Error('RESPONSE_SHEET가 설정되지 않았습니다.');
    }

    const responseSheet = spreadsheet.getSheetByName(config.RESPONSE_SHEET);
    const fieldsSheet = spreadsheet.getSheetByName(FORM_ALERT.FIELDS_SHEET);

    if (!responseSheet) {
      throw new Error(`응답 시트를 찾을 수 없습니다: ${config.RESPONSE_SHEET}`);
    }

    if (!fieldsSheet) {
      throw new Error(`${FORM_ALERT.FIELDS_SHEET} 시트를 찾을 수 없습니다.`);
    }

    const headers = responseSheet
      .getRange(1, 1, 1, responseSheet.getLastColumn())
      .getDisplayValues()[0]
      .map(header => String(header || '').trim())
      .filter(Boolean);

    if (!headers.length) {
      throw new Error('응답 시트에 헤더가 없습니다.');
    }

    const timestampHeader = getTimestampHeader_(config, headers);
    setTimestampHeaderIfBlank_(spreadsheet, timestampHeader);

    const formHeaders = headers.filter(header => header !== timestampHeader);

    const lastRow = fieldsSheet.getLastRow();
    let existingHeaders = [];

    if (lastRow >= 2) {
      existingHeaders = fieldsSheet
        .getRange(2, 3, lastRow - 1, 1)
        .getDisplayValues()
        .flat()
        .map(value => String(value || '').trim())
        .filter(Boolean);
    }

    const newHeaders = formHeaders.filter(
      header => !existingHeaders.includes(header)
    );

    if (!newHeaders.length) {
      applyFieldsSheetUI_();
      SpreadsheetApp.getUi().alert('✅ 새로 추가할 Form 항목이 없습니다.');
      return;
    }

    const rows = newHeaders.map(header => {
      const sensitive = inferSensitiveField_(header);

      return [
        true,
        '기본 정보',
        header,
        header,
        inferFieldType_(header),
        sensitive,
        sensitive ? 'Mask' : 'Full'
      ];
    });

    const startRow = Math.max(fieldsSheet.getLastRow() + 1, 2);

    const requiredLastRow = startRow + rows.length - 1;
    if (fieldsSheet.getMaxRows() < requiredLastRow) {
      fieldsSheet.insertRowsAfter(fieldsSheet.getMaxRows(), requiredLastRow - fieldsSheet.getMaxRows());
    }
    fieldsSheet
      .getRange(startRow, 1, rows.length, 7)
      .setValues(rows);

    applyFieldsSheetUI_();

    SpreadsheetApp
      .getUi()
      .alert(`✅ ${newHeaders.length}개의 Form 항목을 불러왔습니다.`);

  } catch (error) {
    SpreadsheetApp
      .getUi()
      .alert(`❌ 항목 불러오기 실패\n\n${safeErrorMessage_(error)}`);
  }
}

function detectResponseSheetName_(spreadsheet) {
  const excluded = new Set([
    FORM_ALERT.SETUP_SHEET, FORM_ALERT.FIELDS_SHEET,
    FORM_ALERT.EMAIL_SHEET, FORM_ALERT.EMAIL_LOG_SHEET,
    FORM_ALERT_ERROR_LOG_SHEET, 'Start Here'
  ]);
  const current = spreadsheet.getSheetByName(FORM_ALERT.SETUP_SHEET);
  if (current && current.getLastRow() > 1) {
    const col = getFormAlertValueColumn_(current);
    const configs = current.getRange(2, 1, current.getLastRow() - 1, col).getDisplayValues();
    const saved = configs.find(row => String(row[0]).trim() === 'RESPONSE_SHEET');
    const value = saved && saved[col - 1];
    if (value && spreadsheet.getSheetByName(String(value).trim())) {
      return String(value).trim();
    }
  }
  const active = spreadsheet.getActiveSheet();
  if (active && !excluded.has(active.getName())) return active.getName();
  const candidate = spreadsheet.getSheets().find(sheet => !excluded.has(sheet.getName()));
  return candidate ? candidate.getName() : '';
}

function setTimestampHeaderIfBlank_(spreadsheet, timestampHeader) {
  if (!timestampHeader) {
    return;
  }

  const sheet = spreadsheet.getSheetByName(FORM_ALERT.SETUP_SHEET);
  if (!sheet) {
    return;
  }

  const lastRow = sheet.getLastRow();
  const col = getFormAlertValueColumn_(sheet);
  const values = sheet.getRange(2, 1, Math.max(lastRow - 1, 1), col)
    .getDisplayValues();

  for (let i = 0; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    const value = String(values[i][col - 1] || '').trim();

    if (key === 'TIMESTAMP_HEADER' && !value) {
      sheet.getRange(i + 2, col).setValue(timestampHeader);
      return;
    }
  }
}
