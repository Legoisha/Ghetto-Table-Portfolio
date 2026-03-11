function updateFormOptions() {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    return;
  }

  try {
    var spreadsheetId = "REPLACE_WITH_SPREADSHEET_ID";
    var sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName("Информация об организациях");

    if (!sheet) {
      throw new Error('Лист "Информация об организациях" не найден');
    }

    var nickname1 = sheet.getRange("K5").getValue();
    var nickname2 = sheet.getRange("W5").getValue();
    var nickname3 = sheet.getRange("AJ5").getValue();
    var nickname4 = sheet.getRange("AU5").getValue();
    var nickname5 = sheet.getRange("W30").getValue();
    var nickname6 = sheet.getRange("AI30").getValue();

    console.log("Никнеймы:", nickname1, nickname2, nickname3, nickname4, nickname5, nickname6);

    var nicknames = [nickname1, nickname2, nickname3, nickname4, nickname5, nickname6];

    var form = FormApp.getActiveForm();
    var items = form.getItems();
    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      console.log("Вопрос:", item.getTitle());
    }

    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      if (item.getTitle() === "Ник-нейм") {
        item.asListItem().setChoiceValues(nicknames);
        console.log('Обновлены варианты ответа для вопроса "Ник-нейм"');
        break;
      }
    }
  } catch (e) {
    console.error("Ошибка при обновлении вариантов ответа:", e);
  }
}

function onFormSubmit(e) {
  // Проверяем, что обработчик вызван именно триггером отправки формы.
  if (!e || !e.response) {
    console.error("Событие не содержит ответа формы.");
    return;
  }

  var webhookUrl =
    "https://discord.com/api/webhooks/REPLACE_WITH_WEBHOOK_ID/REPLACE_WITH_WEBHOOK_TOKEN";
  var roleId = "REPLACE_WITH_ROLE_ID";

  var responses = e.response.getItemResponses();
  var nickname, gang, actionDescription;

  for (var i = 0; i < responses.length; i++) {
    var response = responses[i];
    var question = response.getItem().getTitle();
    var answer = response.getResponse();

    if (question === "Ник-нейм") {
      nickname = answer;
    } else if (question === "Ваша банда") {
      gang = answer;
    } else if (question === "Описание действия") {
      actionDescription = answer;
    }
  }

  var now = new Date();
  var formattedDate = Utilities.formatDate(now, "GMT+3", "dd.MM.yyyy | HH:mm");

  var message = {
    content: `<@&${roleId}>`,
    embeds: [
      {
        title: ":crossed_swords: Новое действие от лидера",
        color: 5814783,
        fields: [
          {
            name: ":bust_in_silhouette: Ник-нейм",
            value: nickname,
            inline: true
          },
          {
            name: ":shield: Банда",
            value: gang,
            inline: true
          },
          {
            name: ":scroll: Описание действия",
            value: actionDescription,
            inline: false
          },
          {
            name: ":clock1: Время действия",
            value: formattedDate,
            inline: false
          }
        ],
        footer: {
          text: "Сообщение от автоматизированной системы",
          icon_url: "https://cdn-icons-png.freepik.com/512/3052/3052474.png?ga=GA1.1.718170082.1713775172"
        }
      }
    ]
  };

  var options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(message)
  };

  UrlFetchApp.fetch(webhookUrl, options);
}

function createTrigger() {
  // Перед созданием нового триггера очищаем старые, чтобы не было дублей.
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }

  var form = FormApp.getActiveForm();
  ScriptApp.newTrigger("onFormSubmit")
    .forForm(form)
    .onFormSubmit()
    .create();
}
