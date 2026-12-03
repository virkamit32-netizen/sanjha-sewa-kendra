/**
 * Sanjha Sewa Kendra - Google Sheets receiver
 * Deploy as a Web App: Execute as "Me"; access "Anyone".
 * Receives JSON POSTs from the billing app and upserts by Application No.
 */
const SHEET_NAME = 'Receipts';
const HEADERS = ['Application No', 'Customer Name', 'Mobile No', 'Service Name', 'Date of Service', 'Amount (INR)', 'Last Updated'];

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const appNo = String(data.appNo || '').trim();
    if (!appNo) throw new Error('Application No. is required');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }
    const lastRow = sheet.getLastRow();
    const existing = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat()
      : [];
    const row = [
      appNo,
      String(data.customer || ''),
      String(data.mobile || ''),
      String(data.service || ''),
      String(data.serviceDate || ''),
      Number(data.amount) || 0,
      new Date()
    ];
    const index = existing.indexOf(appNo);
    if (index >= 0) sheet.getRange(index + 2, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService.createTextOutput('Sanjha Sewa Kendra Sheets connection is ready.');
}
