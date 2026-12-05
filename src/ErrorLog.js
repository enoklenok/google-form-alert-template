/*************************************************
 * GOOGLE FORM ALERT TEMPLATE
 * ERROR LOG
 *************************************************/

const FORM_ALERT_ERROR_LOG_SHEET = '⚠️ Error Log';


function ensureErrorLogSheet_(spreadsheet) {

  const ss =
    spreadsheet ||
    SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error(
      'Spreadsheet context is unavailable.'
    );
  }

  let sheet =
    ss.getSheetByName(
      FORM_ALERT_ERROR_LOG_SHEET
    );

  if (sheet) {
    return sheet;
  }

  sheet =
    ss.insertSheet(
      FORM_ALERT_ERROR_LOG_SHEET
    );

  sheet
    .getRange(1, 1, 1, 7)
    .setValues([[
      'Occurred At',
      'Stage',
      'Sheet',
      'Row',
      'Error',
      'Status',
      'Response Key'
    ]]);

  sheet
    .getRange('A1:F1')
    .setFontWeight('bold');

  sheet.setFrozenRows(1);

  sheet.setColumnWidth(1, 170);
  sheet.setColumnWidth(2, 170);
  sheet.setColumnWidth(3, 180);
  sheet.setColumnWidth(4, 80);
  sheet.setColumnWidth(5, 420);
  sheet.setColumnWidth(6, 100);

  return sheet;
}


function logFormAlertError_(
  spreadsheet,
  {
    stage = 'UNKNOWN',
    sheetName = '',
    row = '',
    error = null,
    status = 'OPEN',
    responseKey = ''
  } = {}
) {

  try {

    const sheet =
      ensureErrorLogSheet_(
        spreadsheet
      );

    if (responseKey && !sheet.getRange(1, 7).getDisplayValue()) {
      sheet.getRange(1, 7).setValue('Response Key');
    }

    const message =
      sanitizeFormAlertErrorMessage_(
        error
      );

    sheet.appendRow([
      Utilities.formatDate(
        new Date(),
        Session.getScriptTimeZone() ||
          'Asia/Seoul',
        'yyyy-MM-dd HH:mm:ss'
      ),

      stage,
      sheetName,
      row,
      message,
      status,
      responseKey
    ]);

  } catch (loggingError) {

    // 로그 기록 실패가 원래 오류를 덮어쓰지 않도록 한다.
    console.error(
      'FormAlert Error Log failed.'
    );
  }
}


function sanitizeFormAlertErrorMessage_(error) {

  let text =
    error && error.message
      ? String(error.message)
      : String(error || 'Unknown error');

  // 혹시 Error 안에 Telegram Bot Token이 포함될 경우 제거
  text =
    text.replace(
      /\b\d{6,12}:[A-Za-z0-9_-]{20,}\b/g,
      '[BOT_TOKEN_REDACTED]'
    );

  const MAX_LENGTH = 500;

  if (text.length > MAX_LENGTH) {

    text =
      text.substring(
        0,
        MAX_LENGTH
      ) + '…';
  }

  return text;
}


/*************************************************
 * ERROR LOG 자체 테스트
 *************************************************/

function testFormAlertErrorLog() {

  const spreadsheet =
    SpreadsheetApp.getActiveSpreadsheet();

  logFormAlertError_(
    spreadsheet,
    {
      stage: 'TEST',
      sheetName: 'TEST',
      row: 0,
      error: new Error(
        'Google Form Alert Template Error Log Test'
      )
    }
  );

  SpreadsheetApp
    .getUi()
    .alert(
      '✅ Error Log 테스트를 실행했습니다.'
    );
}