function editorsAccessIssueWithdrawal(sheet, range) {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    return;
  }

  var email = sheet.getRange("J50").getValue();
  var action = sheet.getRange("F50").getValue();

  var fileId = SpreadsheetApp.getActiveSpreadsheet().getId();
  var file = DriveApp.getFileById(fileId);

  try {
    if (action == "Выдать") {
      file.addEditor(email);
    } else if (action == "Снять") {
      file.removeEditor(email);
    }

    sheet.getRange("L50").setValue("Успешно");
  } catch (e) {
    sheet.getRange("L50").setValue("Ошибка: " + e.message);
  }

  sheet.getRange("F50:J50").clearContent();

  // Показываем статус операции в L50 с обратным отсчетом 15 секунд.
  var timer = 15;
  while (timer >= 0) {
    var value = sheet.getRange("L50").getValue().replace(/\s\(\d+\)/, "");
    sheet.getRange("L50").setValue(value + " (" + timer + ")");
    Utilities.sleep(1000);
    timer--;
  }

  sheet.getRange("L50").clearContent();
}
