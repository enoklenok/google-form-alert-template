function sendSelectedExistingResponses() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const sheet = ss.getActiveSheet();
  const range = sheet.getActiveRange();
  const lock = LockService.getScriptLock();
  let locked = false;
  let message;
  try {
    const config = loadFormAlertConfig_(ss);
    if (sheet.getName() !== config.RESPONSE_SHEET || !range) {
      throw new Error('응답 시트에서 전송할 행을 선택하세요.');
    }
    const start = Math.max(2, range.getRow());
    const end = Math.min(range.getLastRow(), sheet.getLastRow());
    if (start > end) throw new Error('전송할 응답이 없습니다.');
    const keys = [];
    for (let row = start; row <= end; row++) {
      keys.push(createDedupKey_(sheet, row, readSubmission_(sheet, row), config));
    }
    if (ui.alert('선택 응답 Telegram 전송', keys.length + '건을 전송할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    lock.waitLock(30000);
    locked = true;
    const currentConfig = loadFormAlertConfig_(ss);
    const counts = {SENT: 0, FAILED: 0, SKIPPED: 0};
    for (let row = start; row <= end; row++) {
      if (row > sheet.getLastRow() || sheet.getName() !== currentConfig.RESPONSE_SHEET) {
        counts.SKIPPED++;
        continue;
      }
      const submission = readSubmission_(sheet, row);
      if (createDedupKey_(sheet, row, submission, currentConfig) !== keys[row - start]) {
        counts.SKIPPED++;
        continue;
      }
      const result = deliverFormAlertTelegram_(ss, currentConfig, sheet, row, submission, false);
      counts[result]++;
      if (result === 'SENT') Utilities.sleep(800);
    }
    message = '성공 ' + counts.SENT + '건, 실패 ' + counts.FAILED + '건, 건너뜀 ' + counts.SKIPPED + '건';
  } catch (error) {
    message = safeErrorMessage_(error);
  } finally {
    if (locked) lock.releaseLock();
  }
  ui.alert(message);
}
