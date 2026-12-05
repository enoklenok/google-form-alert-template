/** Safe bootstrap: preserves existing Email sheet content. */
function ensureFormAlertEmailSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(FORM_ALERT.EMAIL_SHEET);
  if (sheet) return sheet;
  sheet = spreadsheet.insertSheet(FORM_ALERT.EMAIL_SHEET);
  const rows = [
    ['Setting', 'Description', 'Value'],
    ['EMAIL_SUBJECT', '메일 제목 (예: {{Full Name}})', 'Registration Received'],
    ['EMAIL_BODY', '메일 본문 ({{열 제목}}으로 응답값 삽입)', 'Dear {{Full Name}},\n\nThank you for your registration. We have received your submission.'],
    ['EMAIL_SIGNATURE', '인사말 및 서명', 'Kind regards,\nWorkshop Team'],
    ['EMAIL_BRAND_TITLE', '메일 상단 행사명', 'Workshop Team'],
    ['EMAIL_ACCENT_HEX', '포인트 색상 (예: #183A5A)', '#183A5A']
  ];
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  return sheet;
}

function applyFormAlertEmailSheetUI_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(FORM_ALERT.EMAIL_SHEET);
  if (!sheet) return;
  sheet.setFrozenRows(1);
  const valueColumn = getFormAlertValueColumn_(sheet);
  sheet.getRange('A1:C1').setFontWeight('bold');
  sheet.getRange('A2:C6').setWrap(true);
  sheet.setColumnWidth(1, 190);
  if (valueColumn === 3) {
    sheet.setColumnWidth(2, 320);
    sheet.setColumnWidth(3, 560);
    sheet.getRange('C2:C6').setBackground('#E8F3FC');
  } else {
    sheet.setColumnWidth(2, 470);
    sheet.setColumnWidth(3, 410);
    sheet.setColumnWidth(4, 260);
  }
  sheet.setRowHeight(3, 200);
}
