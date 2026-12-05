/*************************************************
 * TELEGRAM CLIENT
 *************************************************/

function sendTelegramMessage_(message, config) {
  const botToken = getBotToken_();
  const chatId = String(config.TELEGRAM_CHAT_ID || '').trim();

  if (!chatId) {
    throw telegramRejectedError_('TELEGRAM_CHAT_ID is missing.');
  }

  const payload = {
    chat_id: chatId,
    text: message,
    parse_mode:'HTML',
    disable_web_page_preview: true,
    protect_content: isTrue_(config.PROTECT_CONTENT)
  };

  const threadId = String(config.TELEGRAM_THREAD_ID || '').trim();

  if (threadId) {
    const parsedThreadId = Number(threadId);

    if (!Number.isInteger(parsedThreadId)) {
      throw telegramRejectedError_('TELEGRAM_THREAD_ID must be an integer.');
    }

    payload.message_thread_id = parsedThreadId;
  }

  const url = `https://api.telegram.org/bot${botToken}/sendMessage`;

  let response;
  let result;
  try {
    response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    result = JSON.parse(response.getContentText());
  } catch (_) {
    throw new Error('Telegram 발송 결과를 확인할 수 없습니다.');
  }

  const responseCode = response.getResponseCode();

  if (responseCode >= 200 && responseCode < 300 && result?.ok === true) return result;
  if (responseCode < 500 && result?.ok === false) {
    throw telegramRejectedError_('Telegram API가 요청을 거절했습니다. HTTP ' + responseCode);
  }
  throw new Error('Telegram 발송 결과를 확인할 수 없습니다. HTTP ' + responseCode);
}

function telegramRejectedError_(message) {
  const error = new Error(message);
  error.telegramRejected = true;
  return error;
}

function getBotToken_() {
  const botToken = PropertiesService
    .getScriptProperties()
    .getProperty(FORM_ALERT.BOT_TOKEN_PROPERTY);

  if (!botToken) {
    throw telegramRejectedError_('BOT_TOKEN is not configured in Script Properties.');
  }

  return botToken;
}

function testTelegram() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadFormAlertConfig_(spreadsheet);

    sendTelegramMessage_(
      `✅ Google Form Alert Template Telegram 연결 테스트\n\nVersion: ${FORM_ALERT.VERSION}\n\n#FormAlertTest`,
      config
    );

    SpreadsheetApp
      .getUi()
      .alert('✅ Telegram 테스트 메시지를 전송했습니다.');

  } catch (error) {
    SpreadsheetApp
      .getUi()
      .alert(`❌ Telegram 테스트 실패\n\n${safeErrorMessage_(error)}`);
  }
}
