// ============================================================
//  COLE ESTE CÓDIGO NO GOOGLE APPS SCRIPT
//  Veja o README.md para o passo a passo completo
// ============================================================

const SHEET_NAME = "Agendamentos";

function doGet(e) {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const data = rows.slice(1).map((row, i) => {
    const obj = { id: i + 2 }; // linha real na planilha
    headers.forEach((h, j) => obj[h] = row[j]);
    return obj;
  });
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const action = body.action;
  const sheet = getSheet();

  if (action === "post") {
    const { responsavel, telefone, aluno, data, turno, turma, horario, observacao } = body;

    // Verifica se horário já está ocupado
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][3] === data && rows[i][4] === turno && rows[i][5] === turma && rows[i][6] === horario) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: "ocupado" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    sheet.appendRow([
      responsavel, telefone, aluno, data, turno, turma, horario, observacao || "",
      new Date().toLocaleString("pt-BR")
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "delete") {
    const id = parseInt(body.id);
    sheet.deleteRow(id);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "deleteAll") {
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ status: "erro", msg: "ação desconhecida" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      "responsavel","telefone","aluno","data","turno","turma","horario","observacao","criado_em"
    ]);
  }
  return sheet;
}
