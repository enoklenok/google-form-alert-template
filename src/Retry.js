function retrySelectedFormAlertError() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const log = ss.getActiveSheet();
  const logRow = log.getActiveRange()?.getRow();
  const lock = LockService.getScriptLock();
  let locked = false;
  let message;
  try {
    if (log.getName() !== FORM_ALERT_ERROR_LOG_SHEET || !(logRow >= 2)) {
      throw new Error('Error Log에서 Telegram 오류 행을 선택하세요.');
    }
    const readRecord = () => log.getRange(logRow, 1, 1, 7).getDisplayValues()[0];
    const record = readRecord();
    if (record[1] !== 'SEND_TELEGRAM' || record[5] !== 'OPEN' || !record[6]) {
      throw new Error('재전송 가능한 Telegram 오류가 아닙니다.');
    }
    if (ui.alert('Telegram 오류 재전송', '선택한 응답을 다시 전송할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    lock.waitLock(30000);
    locked = true;
    if (JSON.stringify(record) !== JSON.stringify(readRecord())) throw new Error('선택한 오류 기록이 변경되었습니다.');
    const config = loadFormAlertConfig_(ss);
    const sheet = ss.getSheetByName(record[2]);
    const row = Number(record[3]);
    const submission = readFormAlertRetryResponse_(sheet, row, config, record[2]);
    if (createDedupKey_(sheet, row, submission, config) !== record[6]) {
      throw new Error('원본 응답 행이 이동했거나 변경되었습니다.');
    }
    const result = deliverFormAlertTelegram_(ss, config, sheet, row, submission, true);
    if (result === 'SENT') log.getRange(logRow, 6).setValue('RESOLVED');
    message = result === 'SENT' ? '재전송 완료' : '재전송되지 않았습니다. 오류 기록을 확인하세요.';
  } catch (error) {
    message = safeErrorMessage_(error);
  } finally {
    if (locked) lock.releaseLock();
  }
  ui.alert(message);
}

function readFormAlertRetryResponse_(sheet, row, config, sheetName) {
  if (!sheet || sheetName !== config.RESPONSE_SHEET ||
      !Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    throw new Error('원본 응답 시트와 행을 확인할 수 없습니다.');
  }
  return readSubmission_(sheet, row);
}
