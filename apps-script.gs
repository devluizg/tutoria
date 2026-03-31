/* ============================================================
 * VOTAÇÃO DE TUTORES — Google Apps Script
 * doPost : recebe votos e salva na planilha
 * doGet  : retorna todos os votos em JSON (usado por admin.html)
 * ============================================================ */

var HEADERS = [
  "Timestamp", "Nome", "Turma",
  "1ª Área",  "1º Tutor",
  "2ª Área",  "2º Tutor",
  "3ª Área",  "3º Tutor",
  "4ª Área",  "4º Tutor",
];

/* ---------- Salvar voto ---------- */
function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    var hRange = sheet.getRange(1, 1, 1, HEADERS.length);
    hRange.setFontWeight("bold");
    hRange.setBackground("#18120E");
    hRange.setFontColor("#ffffff");
  }

  var data = JSON.parse(e.postData.contents);

  sheet.appendRow([
    data.timestamp, data.nome, data.turma,
    data.opcao1_area, data.opcao1_tutor,
    data.opcao2_area, data.opcao2_tutor,
    data.opcao3_area, data.opcao3_tutor,
    data.opcao4_area, data.opcao4_tutor,
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Ler votos (admin.html) ---------- */
function doGet(e) {
  var sheet   = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return ContentService
      .createTextOutput(JSON.stringify([]))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var values  = sheet.getDataRange().getValues();
  var headers = values[0];
  var rows    = values.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });

  return ContentService
    .createTextOutput(JSON.stringify(rows))
    .setMimeType(ContentService.MimeType.JSON);
}
