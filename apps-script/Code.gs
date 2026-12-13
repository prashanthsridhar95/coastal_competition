// Google Apps Script web app that appends each registration to the sheet.
// Setup: see apps-script/README.md
var SHEET_ID = '1NALkhEk94vGIDIHoYzYIifDWXYa_9MncEqWJf4IQGkk';
var HEADERS = ['Submitted At','Registration ID','Entry Type','Event','Team Name','Squad Size',
  'Full Name','Gender','Age','Age Category','Phone','Cluster','District','Village','Emergency Contact'];

function doPost(e){
  var d = JSON.parse(e.postData.contents);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    if(sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
    sheet.appendRow([d.submittedAt, d.id, d.type, d.event, d.teamName || '', d.squadSize || '',
      d.fullName, d.gender, d.age, d.category, "'" + d.phone, d.cluster, d.district || '', d.village, d.emergency || '']);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify({ok:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

// ONE-TIME FIX for the first 9 registrations (rows 2-10), which were saved
// before the District column was in place: they have Village in column M and
// Emergency Contact in column N. This moves them to N and O and leaves the
// District cell (M) blank. Run it ONCE from the Apps Script editor
// (select fixOldRows -> Run), then you can delete this function.
function fixOldRows(){
  var FIRST_ROW = 2, LAST_ROW = 10;
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  var n = LAST_ROW - FIRST_ROW + 1;
  var range = sheet.getRange(FIRST_ROW, 13, n, 2);          // M:N
  var values = range.getValues();
  // Safety: do nothing if already fixed (column M empty in every row) or if column O already has data.
  var already = values.every(function(r){ return r[0] === '' ; });
  var oHasData = sheet.getRange(FIRST_ROW, 15, n, 1).getValues().some(function(r){ return r[0] !== ''; });
  if(already || oHasData){ Logger.log('Nothing changed: rows look already fixed.'); return; }
  sheet.getRange(FIRST_ROW, 14, n, 2).setValues(values);    // write to N:O
  sheet.getRange(FIRST_ROW, 13, n, 1).clearContent();       // blank District (M)
  Logger.log('Moved Village/Emergency for rows ' + FIRST_ROW + '-' + LAST_ROW + '.');
}

// One-time fix for row 11 (a registration saved by the old deployed version).
function fixRow11(){
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  var r = 11;
  var v = sheet.getRange(r, 13, 1, 2).getValues();           // M:N  (village, emergency)
  if(sheet.getRange(r, 15).getValue() !== ''){ Logger.log('Row 11 already has data in O - not changed.'); return; }
  sheet.getRange(r, 14, 1, 2).setValues(v);
  sheet.getRange(r, 13).clearContent();
  Logger.log('Row 11 fixed.');
}

// Open the web app URL in a browser to confirm which version is live.
function doGet(){
  return ContentService.createTextOutput('CSC registration endpoint - columns v2: Cluster, District, Village, Emergency');
}
