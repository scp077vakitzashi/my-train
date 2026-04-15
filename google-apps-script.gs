const SHEET_NAMES = ['СРЕДА', 'ЧЕТВЕРГ', 'ПЯТНИЦА', 'СУББОТА', 'ВОСКРЕСЕНЬЕ'];
const HEADERS = ['Дата', 'Название', 'Подходы', 'Повторения', 'Вес'];

function doGet() {
  ensureSheets_();
  return jsonOutput_({ ok: true, message: 'Google Apps Script is ready.' });
}

function doPost(e) {
  ensureSheets_();

  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheetName = payload.sheetName;
    const rows = Array.isArray(payload.rows) ? payload.rows : [];

    if (!SHEET_NAMES.includes(sheetName)) {
      throw new Error('Unsupported sheet name: ' + sheetName);
    }

    if (!rows.length) {
      return jsonOutput_({ ok: true, message: 'No rows to append.' });
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const values = rows.map((row) => [
      row.date || '',
      row.name || '',
      row.sets || '',
      row.reps || '',
      row.weight || ''
    ]);

    sheet.getRange(sheet.getLastRow() + 1, 1, values.length, HEADERS.length).setValues(values);

    return jsonOutput_({ ok: true, appended: values.length, sheetName: sheetName });
  } catch (error) {
    return jsonOutput_({ ok: false, error: String(error) });
  }
}

function ensureSheets_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  SHEET_NAMES.forEach((sheetName) => {
    let sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(sheetName);
    }

    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    const currentHeaders = headerRange.getValues()[0];
    const headersDiffer = HEADERS.some((header, index) => currentHeaders[index] !== header);

    if (headersDiffer) {
      headerRange.setValues([HEADERS]);
      headerRange.setFontWeight('bold');
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, HEADERS.length);
    }
  });
}

function jsonOutput_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
