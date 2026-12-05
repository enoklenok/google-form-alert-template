/**
 * @OnlyCurrentDoc
 *
 * Google Form Alert Template — Public Edition
 * Google Form → Google Sheet → Telegram Topic 알림 엔진
 */

const FORM_ALERT = Object.freeze({
  VERSION: '0.3.1',

  SETUP_SHEET: '⚙️ Setup',
  FIELDS_SHEET: '🧩 Fields',
  EMAIL_SHEET: '✉️ Email',
  EMAIL_LOG_SHEET: '📨 Email Log',

  BOT_TOKEN_PROPERTY: 'BOT_TOKEN',
  DEFAULT_TIMEZONE: 'Asia/Seoul',

  DEDUP_PREFIX: 'FORM_ALERT_SENT_',
  MAX_CONFIG_ROWS: 500,
  TELEGRAM_MAX_MESSAGE_LENGTH: 4096
});

const FORM_ALERT_FIELD_TYPES = Object.freeze([
  'Text',
  'Date',
  'Email',
  'Phone',
  'YesNo',
  'MultiLine'
]);

const FORM_ALERT_PRIVACY_MODES = Object.freeze([
  'Full',
  'Mask',
  'Hidden'
]);

function onOpen() {

  SpreadsheetApp
    .getUi()
    .createMenu(
      'Google Form Alert Template'
    )

    .addItem(
      '초기 설정 / UI 적용',
      'setupFormAlert'
    )

    .addItem(
      'Bot Token 설정',
      'showBotTokenDialog'
    )

    .addItem(
      'Bot Token 상태 확인',
      'checkBotTokenStatus'
    )

    .addItem(
      '응답 항목 불러오기',
      'syncFieldsFromResponseSheet'
    )

    .addSeparator()

    .addItem(
      '설정 검사',
      'validateFormAlert'
    )

    .addItem(
      '최근 응답 미리보기',
      'previewLatestFormAlert'
    )

    .addItem(
      'Telegram 테스트',
      'testTelegram'
    )

    .addItem('이메일 미리보기', 'previewLatestFormAlertEmail')
    .addItem('이메일 테스트 (테스트 주소만)', 'testFormAlertEmail')
    .addItem('Email Log 선택 행 재전송', 'retrySelectedFormAlertEmailLog')

    .addSeparator()

    .addItem(
      'Telegram 오류 재전송',
      'retrySelectedFormAlertError'
    )

    .addSeparator()

    .addItem(
      '제출 트리거 설치',
      'installFormAlertTrigger'
    )

    .addItem(
      '트리거 상태 확인',
      'checkFormAlertTrigger'
    )

    .addItem(
      '제출 트리거 제거',
      'removeFormAlertTrigger'
    )

    .addSeparator()

    .addItem(
    '선택 응답 Telegram 전송',
    'sendSelectedExistingResponses'
)

    .addToUi();
}
