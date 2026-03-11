function onEdit(e) {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    return;
  }

  var range = e.range;
  var sheet = range.getSheet();
  var editedRow = range.getRow();
  var editedCol = range.getColumn();

  var groups = getGroups();
  runFunctionsBasedOnConditions(groups, sheet, editedRow, editedCol, range, e);
}

function getGroups() {
  return {
    'Vagos': { nicknameCell: 'K5', inactiveCell: 'M7', limitCell: 'P7' },
    'Rifa': { nicknameCell: 'W5', inactiveCell: 'Y7', limitCell: 'AB7' },
    'Grove': { nicknameCell: 'AI5', inactiveCell: 'AK7', limitCell: 'AN7' },
    'Ballas': { nicknameCell: 'AU5', inactiveCell: 'AW7', limitCell: 'AZ7' }
  };
}

function runFunctionsBasedOnConditions(groups, sheet, editedRow, editedCol, range, e) {
  if (sheet.getName() === "Информация об организациях") {
    if (editedRow === 5 && (editedCol === 9 || editedCol === 21 || editedCol === 33 || editedCol === 45)) {
      leaderKick(sheet, editedRow, editedCol, range);
    }

    if (editedRow === 7 && editedCol >= 13 && editedCol <= 52) {
      handleGroupChanges(groups, sheet, editedRow, editedCol, range, e);
    }

    if (editedRow === 7 && (editedCol === 16 || editedCol === 28 || editedCol === 39 || editedCol === 52)) {
      handleLimitCellChanges(groups, sheet, editedRow, editedCol, range, e);
    }

    setNumberFormatToLimitCells(groups, sheet);

    if (editedRow === 50 && editedCol === 10) {
      editorsAccessIssueWithdrawal(sheet, range);
    }
  }
  if (sheet.getName() === "Лог территорий" && editedCol == 2 && editedRow == 3) {
    logOfTerritories(sheet, range);
  }
}

function handleGroupChanges(groups, sheet, editedRow, editedCol, range, e) {
  Object.keys(groups).forEach(function(group) {
    var groupInfo = groups[group];
    var inactiveCellColumn = sheet.getRange(groupInfo.inactiveCell).getColumn();

    if (editedRow === 7 && editedCol === inactiveCellColumn) {
      processGroupInactivity(groupInfo, sheet, range, e);
    }
  });
}

function processGroupInactivity(groupInfo, sheet, range, e) {
  var nicknameCell = sheet.getRange(groupInfo.nicknameCell).getValue();
  var daysInactive = range.getValue();

  if (nicknameCell.includes('_')) {
    var inactiveLimitCell = sheet.getRange(groupInfo.limitCell);
    var inactiveLimitValue = inactiveLimitCell.getValue().toString();
    updateInactiveLimit(daysInactive, inactiveLimitValue, inactiveLimitCell, range, e);
  }
}

function updateInactiveLimit(daysInactive, inactiveLimitValue, inactiveLimitCell, range, e) {
  if (daysInactive === "" || daysInactive === null) {
    return;
  } else if (daysInactive === 0) {
    inactiveLimitCell.setValue('0/4');
  } else {
    if (inactiveLimitValue === "") {
      inactiveLimitCell.setValue('1/4');
    } else {
      var parts = inactiveLimitValue.split('/');
      var currentInactive = parseInt(parts[0]);
      var maxInactive = parseInt(parts[1]);

      if (currentInactive >= maxInactive) {
        var oldValue = parseInt(e.oldValue);
        range.setValue(oldValue);
        var ui = SpreadsheetApp.getUi();
        ui.alert('Ошибка', 'Лимит неактивов за этот срок был превышен', ui.ButtonSet.OK);
      } else {
        inactiveLimitCell.setValue((currentInactive + 1) + '/' + maxInactive);
      }
    }
  }
}

function handleLimitCellChanges(groups, sheet, editedRow, editedCol, range, e) {
  Object.keys(groups).forEach(function(group) {
    var groupInfo = groups[group];
    var limitCellColumn = sheet.getRange(groupInfo.limitCell).getColumn();

    if (editedRow === 7 && editedCol === limitCellColumn) {
      var newValue = e.value;
      if (!newValue.includes('/')) {
        validateAndCorrectLimitInput(newValue, range, e);
      }
    }
  });
}

function validateAndCorrectLimitInput(newValue, range, e) {
  var manualInactive = parseInt(newValue);
  if (!isNaN(manualInactive) && manualInactive >= 0 && manualInactive <= 4) {
    range.setValue(manualInactive + '/4');
  } else {
    range.setValue(e.oldValue);
    var ui = SpreadsheetApp.getUi();
    ui.alert('Ошибка', 'Введите корректное значение от 0 до 4', ui.ButtonSet.OK);
  }
}

function setNumberFormatToLimitCells(groups, sheet) {
  Object.keys(groups).forEach(function(group) {
    var groupInfo = groups[group];
    var limitCellRange = sheet.getRange(groupInfo.limitCell);
    limitCellRange.setNumberFormat('@');
  });
  
  sheet.getRange('P7').setNumberFormat('@');
  sheet.getRange('AB7').setNumberFormat('@');
  sheet.getRange('AN7').setNumberFormat('@');
  sheet.getRange('AZ7').setNumberFormat('@');
}

function leaderKick(sheet, editedRow, editedCol, range) {
  var cell = range.getA1Notation();
  var value = range.getValue();
  
  try {
    // Обработка блока Vagos
    if (cell === 'I5' && value === true) {
      sheet.getRange('I5').setValue(false);
      ['K5', 'K6', 'K10', 'I23:P23', 'I24:P24', 'K19:P21'].forEach(function(cellRange) {
        sheet.getRange(cellRange).clearContent();
      });
      ['F14:P14', 'G17:O17', 'H9'].forEach(function(cellRange) {
        sheet.getRange(cellRange).setValue(false);
      });
      sheet.getRange('M7').setValue(0);
      sheet.getRange('P7').setValue('0/4');
    }
    
    // Обработка блока Rifa
    if (cell === 'U5' && value === true) {
      sheet.getRange('U5').setValue(false);
      ['W5', 'W6', 'W10', 'U23:AB23', 'U24:AB24', 'W19:AB21'].forEach(function(cellRange) {
        sheet.getRange(cellRange).clearContent();
      });
      ['R14:AB14', 'S17:AA17', 'T9'].forEach(function(cellRange) {
        sheet.getRange(cellRange).setValue(false);
      });
      sheet.getRange('Y7').setValue(0);
      sheet.getRange('AB7').setValue('0/4');
    }

    // Обработка блока Grove
    if (cell === 'AG5' && value === true) {
      sheet.getRange('AG5').setValue(false);
      ['AI5', 'AI6', 'AI10', 'AG23:AN23', 'AG24:AN24', 'AI19:AN21'].forEach(function(cellRange) {
        sheet.getRange(cellRange).clearContent();
      });
      ['AD14:AN14', 'AE17:AM17', 'AF9'].forEach(function(cellRange) {
        sheet.getRange(cellRange).setValue(false);
      });
      sheet.getRange('AK7').setValue(0);
      sheet.getRange('AN7').setValue('0/4');
    }

    // Обработка блока Ballas
    if (cell === 'AS5' && value === true) {
      sheet.getRange('AS5').setValue(false);
      ['AU5', 'AU6', 'AU10', 'AS23:AZ23', 'AS24:AZ24', 'AU19:AZ21'].forEach(function(cellRange) {
        sheet.getRange(cellRange).clearContent();
      });
      ['AP14:AZ14', 'AQ17:AY17', 'AR9'].forEach(function(cellRange) {
        sheet.getRange(cellRange).setValue(false);
      });
      sheet.getRange('AW7').setValue(0);
      sheet.getRange('AZ7').setValue('0/4');
    }
  } catch (err) {
    Logger.log('Ошибка при обработке диапазона: ' + err.toString());
  }
}
