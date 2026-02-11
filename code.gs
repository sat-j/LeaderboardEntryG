const SHEET_ID = "1abc123yourGoogleSheetIDhere456xyz";   // ← CHANGE THIS

function doGet(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName("PlayersList");
  const values = sheet.getDataRange().getValues();
  
  // Assumes names are in column A, starting from row 2 (row 1 = header)
  const players = values.slice(1)
    .map(row => row[0])
    .filter(name => name && name.toString().trim() !== "");

  return ContentService
    .createTextOutput(JSON.stringify({ players: players }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName("LatestScore");
  
  const data = JSON.parse(e.postData.contents);
  const email = Session.getActiveUser().getEmail() || "anonymous";

  sheet.appendRow([
    new Date(),
    data.player1,
    data.player2,
    data.player3,
    data.player4,
    data.score1,
    data.score2,
    email
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}