/*************************************************
 * GOOGLE FORM ALERT TEMPLATE
 * SECRET / BOT TOKEN SETUP
 *************************************************/


function showBotTokenDialog() {

  const html =
    HtmlService
      .createHtmlOutputFromFile(
        'BotTokenDialog'
      )
      .setWidth(440)
      .setHeight(300);

  SpreadsheetApp
    .getUi()
    .showModalDialog(
      html,
      'Google Form Alert Template — Bot Token 설정'
    );
}


/*************************************************
 * SAVE + VERIFY
 *************************************************/

function saveAndVerifyBotToken(token) {

  try {

    const normalizedToken =
      String(token || '')
        .trim();


    if (!normalizedToken) {

      return {
        ok: false,
        message:
          'Bot Token을 입력하세요.'
      };
    }


    if (
      !/^\d+:[A-Za-z0-9_-]{20,}$/
        .test(normalizedToken)
    ) {

      return {
        ok: false,
        message:
          'Telegram Bot Token 형식이 올바르지 않습니다.'
      };
    }


    /*************************************************
     * VERIFY FIRST
     *************************************************/

    const bot =
      verifyTelegramBotToken_(
        normalizedToken
      );


    /*************************************************
     * SAVE ONLY AFTER SUCCESS
     *************************************************/

    PropertiesService
      .getScriptProperties()
      .setProperty(
        FORM_ALERT.BOT_TOKEN_PROPERTY,
        normalizedToken
      );


    return {
      ok: true,

      botName:
        bot.first_name || '',

      botUsername:
        bot.username || ''
    };


  } catch (error) {

    return {
      ok: false,
      message:
        safeErrorMessage_(error)
    };
  }
}


/*************************************************
 * TELEGRAM GET ME
 *************************************************/

function verifyTelegramBotToken_(token) {

  const url =
    `https://api.telegram.org/bot${token}/getMe`;


  const response =
    UrlFetchApp.fetch(
      url,
      {
        method: 'get',
        muteHttpExceptions: true
      }
    );


  const responseCode =
    response.getResponseCode();


  if (
    responseCode < 200 ||
    responseCode >= 300
  ) {

    throw new Error(
      `Telegram Bot 인증 실패 (${responseCode})`
    );
  }


  let body;

  try {

    body =
      JSON.parse(
        response.getContentText()
      );

  } catch (error) {

    throw new Error(
      'Telegram 응답을 확인할 수 없습니다.'
    );
  }


  if (
    !body.ok ||
    !body.result
  ) {

    throw new Error(
      '유효한 Telegram Bot Token이 아닙니다.'
    );
  }


  return body.result;
}


/*************************************************
 * TOKEN STATUS
 *************************************************/

function checkBotTokenStatus() {

  const ui =
    SpreadsheetApp.getUi();


  try {

    const token =
      PropertiesService
        .getScriptProperties()
        .getProperty(
          FORM_ALERT.BOT_TOKEN_PROPERTY
        );


    if (!token) {

      ui.alert(
        '❌ BOT_TOKEN이 설정되어 있지 않습니다.'
      );

      return;
    }


    const bot =
      verifyTelegramBotToken_(
        token
      );


    const username =
      bot.username
        ? `@${bot.username}`
        : '-';


    ui.alert(
      '✅ Telegram Bot 연결 정상\n\n' +
      `Bot: ${bot.first_name || '-'}\n` +
      `Username: ${username}\n\n` +
      'Token 값은 표시하지 않습니다.'
    );


  } catch (error) {

    ui.alert(
      '❌ Telegram Bot 연결 확인 실패\n\n' +
      safeErrorMessage_(error)
    );
  }
}