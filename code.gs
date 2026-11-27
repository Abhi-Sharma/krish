
function doPost(e) {
  try {
    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName("Responses") ||
      SpreadsheetApp.getActiveSpreadsheet()
        .insertSheet("Responses");

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp",
        "Response",
        "Stage",
        "Session ID"
      ]);
    }

    const data = JSON.parse(e.postData.contents);

    sheet.appendRow([
      new Date(),
      data.response,
      data.stage,
      data.sessionId
    ]);

    return ContentService.createTextOutput("Saved");

  } catch (error) {
    return ContentService.createTextOutput("Error: " + error);
  }
}
