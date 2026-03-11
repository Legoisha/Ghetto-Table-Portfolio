function logOfTerritories(sheet, range) {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    return;
  }

  var lastRowB = sheet.getLastRow();
  var dataRange = sheet.getRange("B3:G" + lastRowB);

  // Строка B3:G3 используется как форма ввода новой записи.
  var sourceRange = sheet.getRange("B3:G3");
  if (lastRowB >= 4) {
    var rowsToShift = lastRowB - 3;
    var targetRange = sheet.getRange(5, 2, rowsToShift, 6);
    var rangeToCopy = sheet.getRange(4, 2, rowsToShift, 6);
    rangeToCopy.copyTo(targetRange);
  }

  sourceRange.copyTo(sheet.getRange("B4:G4"));
  sheet.getRange("F4").setValue("Нет");
  sourceRange.clearContent();

  // Проставляем метку времени для только что добавленной записи.
  sheet.getRange("G4").setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss"));
}
