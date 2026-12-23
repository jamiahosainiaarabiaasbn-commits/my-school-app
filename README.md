const SHEET_NAME = 'Records';

function getSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
}

function jsonOut(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  const list = rows.slice(1).map(r => ({
    id: String(r[0]),
    name: r[1],
    roleOrClass: r[2],
    phone: String(r[3]),
    feeStatus: r[4]
  }));
  return jsonOut({ ok: true, data: list });
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const sheet = getSheet();

  if (body.action === 'add') {
    const id = 'ID-' + Date.now();
    sheet.appendRow([id, body.name, body.roleOrClass, body.phone, body.feeStatus]);
    return jsonOut({ ok: true, id });
  }

  const rows = sheet.getDataRange().getValues();
  const rowIndex = rows.findIndex((r, idx) => idx > 0 && String(r[0]) === String(body.id));
  if (rowIndex === -1) return jsonOut({ ok: false, error: 'তথ্য পাওয়া যায়নি' });

  if (body.action === 'update') {
    sheet.getRange(rowIndex + 1, 2, 1, 4).setValues([
      [body.name, body.roleOrClass, body.phone, body.feeStatus]
    ]);
    return jsonOut({ ok: true });
  }

  if (body.action === 'delete') {
    sheet.deleteRow(rowIndex + 1);
    return jsonOut({ ok: true });
  }

  return jsonOut({ ok: false, error: 'অবৈধ অ্যাকশন' });
}
