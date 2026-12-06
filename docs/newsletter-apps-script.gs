// Paste this into Extensions > Apps Script in the Google Sheet used for signups.
// Then: Deploy > New deployment > type "Web app" > Execute as "Me" > Who has access "Anyone".
// Copy the resulting /exec URL and send it back - it replaces ENDPOINT in index.html.

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Signups') || ss.insertSheet('Signups');

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Timestamp', 'Email', 'Consent', 'Source']);
  }

  sheet.appendRow([
    new Date(),
    e.parameter.email,
    e.parameter.consent,
    e.parameter.source || ''
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}
