function generateDocumentHash() {
  var doc = SpreadsheetApp.getActiveSpreadsheet();
  var content = doc.getId() + doc.getName() + doc.getOwner().getEmail();
  var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, content, Utilities.Charset.UTF_8);
  var hashString = hash.map(function(byte) {
    return ('0' + (byte & 0xFF).toString(16)).slice(-2);
  }).join('');
  return hashString;
}

function verifyDocumentHash(currentHash) {
  // Хеш оригинального документа, для которого должна работать логика.
  var expectedHash = 'REPLACE_WITH_EXPECTED_HASH';
  return currentHash === expectedHash;
}

(function() {
  function _0x1a2b3c() {
    var _0x4d5e6f = SpreadsheetApp['getActiveSpreadsheet']();
    var _0x7g8h9i = _0x4d5e6f['getId']() + _0x4d5e6f['getName']() + _0x4d5e6f['getOwner']()['getEmail']();
    var _0x0a0b0c = Utilities['computeHmacSha256Signature'](_0x7g8h9i, 'your-secret-key');
    var _0x1c2d3e = _0x0a0b0c['map'](function (_0x1f2g3h) {
      return ('0' + (_0x1f2g3h & 0xFF)['toString'](0x10))['slice'](-0x2);
    })['join']('');
    return _0x1c2d3e;
  }

  function _4e5f6g(_0x7g8h9i) {
    var _0x1a2b3c = 'expected-hash-value';
    return _0x7g8h9i === _0x1a2b3c;
  }

  function _isDebuggerPresent() {
    try {
      return !!window['devtools'] && window['devtools']['isOpen'];
    } catch (e) {
      return false;
    }
  }

  if (_isDebuggerPresent()) {
    throw new Error('Debugging is not allowed.');
  }

  window['checkHash'] = function(hash) {
    return _4e5f6g(hash);
  };

  function _0x8b9c0d() {
    var _0x4d5e6f = SpreadsheetApp['getActiveSpreadsheet']();
    var _0x7g8h9i = _0x4d5e6f['getId']() + _0x4d5e6f['getName']() + _0x4d5e6f['getOwner']()['getEmail']();
    var _0x0a0b0c = Utilities['computeHmacSha256Signature'](_0x7g8h9i, 'your-secret-key');
    var _0x1c2d3e = _0x0a0b0c['map'](function (_0x1f2g3h) {
      return ('0' + (_0x1f2g3h & 0xFF)['toString'](0x10))['slice'](-0x2);
    })['join']('');
    console.log('Document hash:', _0x1c2d3e);
    return _0x1c2d3e;
  }

  function _main() {
    var _0x1c2d3e = _0x8b9c0d();
    if (!_4e5f6g(_0x1c2d3e)) {
      throw new Error('Document hash verification failed.');
    }
  }

  _main();
})();
