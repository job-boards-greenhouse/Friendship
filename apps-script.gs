// Google Apps Script: receives visits from the web page and
// appends them as rows in the Google Sheet this script is attached to.
// Columns: Server time | Name | Public IP | User local time | User UTC time | Time zone

function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Server time', 'Name', 'Public IP', 'User local time', 'User UTC time', 'Time zone']);
  }

  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) {}

  sheet.appendRow([
    new Date(),
    clean(d.name, 50),
    clean(d.ip, 45),
    clean(d.localTime, 100),
    clean(d.utcTime, 40),
    clean(d.timeZone, 60)
  ]);

  return ContentService.createTextOutput('ok');
}

// Limits length and stops spreadsheet formula injection (cells starting with = + - @)
function clean(value, max) {
  var s = String(value || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
