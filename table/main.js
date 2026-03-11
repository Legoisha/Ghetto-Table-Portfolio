function onEditFunction(e) {
  // Диагностическая обертка: логируем доступные методы библиотеки перед вызовом onEdit.
  let proto = Object.getPrototypeOf(GhettoTable);
  while (proto) {
    console.log("Прототип toString:", proto.toString());
    proto = Object.getPrototypeOf(proto);
  }

  try {
    console.log("GhettoTable.onEdit:", GhettoTable.onEdit.toString());
  } catch (err) {
    console.log("GhettoTable.onEdit не является функцией или не доступен.");
  }

  const methods = [
    "generateDocumentHash",
    "verifyDocumentHash",
    "getGroups",
    "runFunctionsBasedOnConditions"
  ];

  methods.forEach(function(method) {
    try {
      console.log(`GhettoTable.${method}:`, GhettoTable[method].toString());
    } catch (err) {
      console.log(`Метод ${method} отсутствует в объекте GhettoTable.`);
    }
  });

  GhettoTable.onEdit(e);
}

function updateStatusBlacklist(e) {
  GhettoTable.updateStatusBlacklist(e);
}
