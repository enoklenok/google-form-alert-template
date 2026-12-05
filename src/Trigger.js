/*************************************************
 * TRIGGER MANAGEMENT
 *************************************************/

function installFormAlertTrigger() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    const alreadyExists = ScriptApp
      .getProjectTriggers()
      .some(trigger =>
        trigger.getHandlerFunction() === 'formAlertOnSubmit'
      );

    if (alreadyExists) {
      SpreadsheetApp
        .getUi()
        .alert('Google Form Alert Template 제출 트리거가 이미 설치되어 있습니다.');
      return;
    }

    ScriptApp
      .newTrigger('formAlertOnSubmit')
      .forSpreadsheet(spreadsheet)
      .onFormSubmit()
      .create();

    SpreadsheetApp
      .getUi()
      .alert('✅ Google Form Alert Template 제출 트리거가 설치되었습니다.');

  } catch (error) {
    SpreadsheetApp
      .getUi()
      .alert(`❌ 트리거 설치 실패\n\n${safeErrorMessage_(error)}`);
  }
}

function checkFormAlertTrigger() {
  const count = ScriptApp
    .getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() === 'formAlertOnSubmit'
    )
    .length;

  let message;

  if (count === 0) {
    message = '❌ Google Form Alert Template 제출 트리거가 없습니다.';
  } else if (count === 1) {
    message = '✅ Google Form Alert Template 제출 트리거가 정상적으로 1개 설치되어 있습니다.';
  } else {
    message = `⚠️ Google Form Alert Template 제출 트리거가 ${count}개 있습니다. 중복 전송 위험이 있으므로 하나만 남기세요.`;
  }

  SpreadsheetApp.getUi().alert(message);
}

function removeFormAlertTrigger() {
  const ui = SpreadsheetApp.getUi();

  const answer = ui.alert(
    'Google Form Alert Template 트리거 제거',
    'formAlertOnSubmit 제출 트리거를 모두 제거할까요?',
    ui.ButtonSet.YES_NO
  );

  if (answer !== ui.Button.YES) {
    return;
  }

  const triggers = ScriptApp
    .getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() === 'formAlertOnSubmit'
    );

  triggers.forEach(trigger => ScriptApp.deleteTrigger(trigger));

  ui.alert(`✅ ${triggers.length}개의 Google Form Alert Template 제출 트리거를 제거했습니다.`);
}
