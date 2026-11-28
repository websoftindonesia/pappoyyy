// Tempel di Google Sheets: Extensions > Apps Script. Lalu Deploy > New deployment > Web app
// Execute as: Me | Who has access: Anyone. Salin URL-nya ke SCRIPT_URL di index.html.

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  var data = body.data || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Responses') || ss.insertSheet('Responses');

  // Simpan file upload ke Google Drive
  if (body.files && body.files.length) {
    var it = DriveApp.getFoldersByName('Kuesioner Portofolio Uploads');
    var root = it.hasNext() ? it.next() : DriveApp.createFolder('Kuesioner Portofolio Uploads');
    var folder = root.createFolder((data.a1 || 'anon') + '_' + Date.now());
    body.files.forEach(function (f) {
      var blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.type, f.field + '_' + f.name);
      folder.createFile(blob);
    });
    data.folder_upload = folder.getUrl();
  }
  data.timestamp = new Date();

  // Buat kolom otomatis sesuai key
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var headers = sh.getLastRow() ? sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(String) : [];
  Object.keys(data).forEach(function (k) { if (headers.indexOf(k) < 0) headers.push(k); });
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.appendRow(headers.map(function (h) { return data[h] !== undefined ? data[h] : ''; }));

  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
