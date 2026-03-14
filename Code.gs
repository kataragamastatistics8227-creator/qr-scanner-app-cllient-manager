function doGet() {
return HtmlService.createHtmlOutputFromFile('index')
.setTitle("Client Management System");
}

/* Save response from Apps Script HTML page */
function saveResponse(qr, response) {

var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REPORTS");
var lastRow = sheet.getLastRow() + 1;

sheet.getRange(lastRow, 1).setValue(lastRow - 1);   // Serial Number
sheet.getRange(lastRow, 2).setValue(qr);            // QR Code
sheet.getRange(lastRow, 3).setValue(new Date());    // Date & Time
sheet.getRange(lastRow, 4).setValue(response);      // Response

}

/* Accept POST request from external scanner (GitHub page / mobile app) */
function doPost(e) {

var data = JSON.parse(e.postData.contents);

var qr = data.qr;
var response = data.response;

var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REPORTS");
var lastRow = sheet.getLastRow() + 1;

sheet.getRange(lastRow, 1).setValue(lastRow - 1);
sheet.getRange(lastRow, 2).setValue(qr);
sheet.getRange(lastRow, 3).setValue(new Date());
sheet.getRange(lastRow, 4).setValue(response);

return ContentService
.createTextOutput(JSON.stringify({status:"success"}))
.setMimeType(ContentService.MimeType.JSON);

}

