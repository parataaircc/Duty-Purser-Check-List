var SHEET_NAME = 'Duty Purser 실무평가';

function doGet(e) {
  return ContentService.createTextOutput("OK - OJT 저장 스크립트 정상 작동중").setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  saveSubmission(data);
  return ContentService.createTextOutput(JSON.stringify({status: "success"}))
    .setMimeType(ContentService.MimeType.JSON);
}

// 수식으로 해석되지 않도록 방지
function safe(v) {
  if (v === null || v === undefined) return "";
  var s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function saveSubmission(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  var meta = data.itemMeta || [];
  var fixed = ["제출시각","일자","FLT NO","LEG","피평가자","피평가자 사번","평가자","평가자 사번"];
  var itemCount = meta.length;

  if (sheet.getLastRow() === 0) {
    var headers = fixed.slice();
    meta.forEach(function(m){ headers.push(m.code); });
    headers.push("피평가자 구두 동의", "종합평가", "Overall Comment");
    var hr = sheet.getRange(1, 1, 1, headers.length);
    hr.setNumberFormat("@");
    hr.setValues([headers]);
    hr.setFontWeight("bold");
    // 항목 코드 셀에 전체 문구를 메모로 달아둠
    meta.forEach(function(m, i){
      sheet.getRange(1, fixed.length + 1 + i).setNote(m.text);
    });
    sheet.setFrozenRows(1);
  }

  var answers = data.answers || {};
  var row = [safe(data.submittedAt), safe(data.date), safe(data.flightNo), safe(data.sector),
             safe(data.traineeName), safe(data.traineeEmp), safe(data.evaluatorName), safe(data.evaluatorEmp)];
  meta.forEach(function(m){ row.push(answers[m.code] || ""); });
  row.push(safe(data.consent), safe(data.overall), safe(data.comments));
  sheet.appendRow(row);

  var lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).sort({ column: 5, ascending: true });
  }
  applyFormatting(sheet, fixed.length, itemCount);
}

// N / FAIL = 빨강, PASS = 초록 (굵은 글씨)
function applyFormatting(sheet, fixedCols, itemCount) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var lastCol = fixedCols + itemCount + 2;
  var maxRows = sheet.getMaxRows() - 1;
  var itemRange = sheet.getRange(2, fixedCols + 1, maxRows, itemCount);
  var lcRange = sheet.getRange(2, fixedCols + itemCount + 2, maxRows, 1);
  var r1 = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("N").setFontColor("#C0392B").setBold(true).setRanges([itemRange]).build();
  var r1b = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("FAIL").setFontColor("#C0392B").setBold(true).setRanges([itemRange, lcRange]).build();
  var r1c = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("PASS").setFontColor("#1E8E3E").setBold(true).setRanges([itemRange, lcRange]).build();
  sheet.setConditionalFormatRules([r1, r1b, r1c]);
}
