// Paste this into Extensions > Apps Script in the Google Sheet used for signups.
// Then: Deploy > New deployment > type "Web app" > Execute as "Me" > Who has access "Anyone".
// Copy the resulting /exec URL and send it back - it replaces ENDPOINT in index.html.

var EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function doPost(e) {
  var email = (e.parameter.email || '').trim();
  var consent = e.parameter.consent === 'yes';
  var source = (e.parameter.source || '').slice(0, 100);
  var honeypot = e.parameter.company || '';

  // Bot filled the hidden field the real form never shows - silently accept
  // without writing anything, in case someone bypasses the page's own JS check.
  if (honeypot) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (!email || email.length > 254 || !EMAIL_PATTERN.test(email) || !consent) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'invalid submission' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // basic rate limit: same email can't resubmit within 60s (crude anti-spam, not a full defense)
  var cache = CacheService.getScriptCache();
  var cacheKey = 'nl_' + email;
  if (cache.get(cacheKey)) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' })) // pretend success, don't reveal rate-limit to a potential abuser
      .setMimeType(ContentService.MimeType.JSON);
  }
  cache.put(cacheKey, '1', 60);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Signups') || ss.insertSheet('Signups');

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Timestamp', 'Email', 'Consent', 'Source']);
  }

  // Guard against spreadsheet formula injection: a cell starting with
  // =, +, -, or @ can be interpreted as a formula when the sheet is opened.
  sheet.appendRow([
    new Date(),
    sanitizeForSheet(email),
    'yes',
    sanitizeForSheet(source)
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function sanitizeForSheet(value) {
  if (/^[=+\-@]/.test(value)) {
    return "'" + value;
  }
  return value;
}
