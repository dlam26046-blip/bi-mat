const SHEET_NAME = "Answers";
const VIEW_CODE = "THAY-MA-NAY-BANG-MAT-KHAU-CUA-BAN";

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(["Time","Joy","Partner","Crush","Final"]);
  }
}

function doPost(e) {
  setup();
  const data = JSON.parse(e.postData.contents || "{}");
  SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_NAME)
    .appendRow([
      new Date(),
      data.joy || "",
      data.partner || "",
      data.crush || "",
      data.final || ""
    ]);
  return ContentService.createTextOutput(JSON.stringify({ok:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  setup();
  if (e.parameter.action !== "list" || e.parameter.code !== VIEW_CODE) {
    return ContentService.createTextOutput(JSON.stringify({ok:false}))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const values = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_NAME).getDataRange().getValues();

  const rows = values.slice(1).map(r => ({
    time: r[0] ? new Date(r[0]).toLocaleString("vi-VN") : "",
    joy: r[1] || "",
    partner: r[2] || "",
    crush: r[3] || "",
    final: r[4] || ""
  }));

  return ContentService.createTextOutput(JSON.stringify({ok:true,rows}))
    .setMimeType(ContentService.MimeType.JSON);
}