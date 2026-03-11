function updateStatusBlacklist(e) {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    return;
  }

  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName("ЧС Гетто");

  if (!sheet || sheet.getName() !== "ЧС Гетто") {
    return;
  }

  var range = sheet.getRange("B2:H1000");
  var data = range.getValues();

  var today = new Date();
  today.setHours(0, 0, 0, 0);

  for (var i = 0; i < data.length; i++) {
    var color = data[i][0];
    var date = new Date(data[i][6]);
    var timeDiff = today - date;
    var dayDiff = timeDiff / (1000 * 3600 * 24);

    // Через 30 дней желтый статус переводится в "Вынесен".
    if (color === "Желтый" && dayDiff >= 30) {
      data[i][0] = "Вынесен";
    }
  }

  range.setValues(data);
}
