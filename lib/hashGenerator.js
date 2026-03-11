function emailDocumentHash() {
  var doc = SpreadsheetApp.getActiveSpreadsheet();
  var docName = doc.getName();

  var content = doc.getId() + docName + doc.getOwner().getEmail();
  var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, content, Utilities.Charset.UTF_8);
  var hashString = hash.map(function(byte) {
    return ('0' + (byte & 0xFF).toString(16)).slice(-2);
  }).join('');

  var currentDate = new Date();
  var formattedDate = currentDate.toLocaleString();

  // Служебная отправка текущего хеша документа на фиксированный email.
  var message = 'Generated Hash: ' + hashString + '\n' +
                'Table Name: ' + docName + '\n' +
                'Date and Time: ' + formattedDate;

  MailApp.sendEmail('example@example.com', 'Document Hash', message);
}
