function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Gravity Point School Admission Survey')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function submitMultipleEntries(commonData, entries) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dbSheet = ss.getSheetByName('Database');
  
  if (!dbSheet) {
    throw new Error("Database sheet nahi mili! Kripya sheet ka naam 'Database' check karein.");
  }

  var timestamp = new Date();
  var rows = [];

  for (var i = 0; i < entries.length; i++) {
    rows.push([
      timestamp,
      commonData.teamName,
      commonData.visitDate,
      commonData.panchayatName,
      commonData.villageName,
      entries[i].guardianName,
      entries[i].mobile,
      entries[i].interestedStatus,
      entries[i].noOfAdmission
    ]);
  }

  if (rows.length > 0) {
    var lastRow = dbSheet.getLastRow();
    var targetRange = dbSheet.getRange(lastRow + 1, 1, rows.length, 9);
    targetRange.setValues(rows);
    dbSheet.getRange(lastRow + 1, 3, rows.length, 1).setNumberFormat('@');
  }

  return "Success";
}
