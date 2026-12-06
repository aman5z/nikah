// Google Apps Script: receives RSVPs from the invitation and appends them to the Sheet.
// Setup: Sheet > Extensions > Apps Script > paste this > Deploy > New deployment >
// Type "Web app", Execute as "Me", Who has access "Anyone" > copy the Web app URL
// into RSVP_URL in index.html.
function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(['Time', 'Name', 'Phone', 'Response']);
  var d = JSON.parse(e.postData.contents);
  var clean = function (v) { v = String(v || '').slice(0, 100); return /^[=+\-@]/.test(v) ? "'" + v : v; };
  var phone = String(d.phone || '').replace(/[^\d+\s()-]/g, '').slice(0, 25);
  var row = sheet.getLastRow() + 1;
  sheet.getRange(row, 3).setNumberFormat('@');
  sheet.getRange(row, 1, 1, 4).setValues([[new Date(), clean(d.name), phone, clean(d.attending)]]);
  return ContentService.createTextOutput('ok');
}
