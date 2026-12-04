// ===== 시트 이름 =====
var SUMMARY_SHEET = 'DP 취합';   // 취합본 (엑셀로 볼 화면)
var RAW_SHEET = 'DP 원본';           // 전체 원본 (일자, 모든 항목 답변 포함)

function doGet(e) {
  return ContentService.createTextOutput("OK - OJT 저장 스크립트 정상 작동중").setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (data.action === 'delete') {
      deleteSubmission(data.id);
    } else {
      // 제출/수정/재전송 모두: 같은 ID가 있으면 먼저 지우고 새로 저장 (중복 방지)
      if (data.id) deleteSubmission(data.id);
      saveSubmission(data);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify({status: "success"}))
    .setMimeType(ContentService.MimeType.JSON);
}

// 수식으로 해석되지 않도록 방지
function safe(v) {
  if (v === null || v === undefined) return "";
  var s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

var RAW_FIXED = ["ID","제출시각","일자","FLT NO","LEG","평가자","평가자 사번","피평가자","피평가자 사번","피평가자 구두 동의","종합평가","Overall Comment"];
var SUM_HEADERS = ["제출일자","FLT NO","LEG","피평가자(사번)","종합평가","Overall Comment","Fail 항목","피평가자 동의","평가자(사번)","ID"];
var SUM_ID_COL = 10;

function getOrCreateSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

// ---------- 저장 ----------
function saveSubmission(data) {
  var meta = data.itemMeta || [];
  var answers = data.answers || {};

  // Fail 항목: N 또는 FAIL 로 체크된 항목만 모아서 표시
  var fails = [];
  meta.forEach(function (m) {
    var a = answers[m.code];
    if (a === 'N' || a === 'FAIL') fails.push(m.code + ' ' + m.text + ' (' + a + ')');
  });

  // ---- 원본 시트 ----
  var raw = getOrCreateSheet(RAW_SHEET);
  if (raw.getLastRow() === 0) {
    var rh = RAW_FIXED.slice();
    meta.forEach(function (m) { rh.push(m.code); });
    var rr = raw.getRange(1, 1, 1, rh.length);
    rr.setNumberFormat("@");
    rr.setValues([rh]);
    rr.setFontWeight("bold");
    meta.forEach(function (m, i) { raw.getRange(1, RAW_FIXED.length + 1 + i).setNote(m.text); });
    raw.getRange(1, 1, raw.getMaxRows(), 1).setNumberFormat("@");
    raw.setFrozenRows(1);
  }
  var rawRow = [safe(data.id), safe(data.submittedAt), safe(data.date), safe(data.flightNo), safe(data.sector),
                safe(data.evaluatorName), safe(data.evaluatorEmp), safe(data.traineeName), safe(data.traineeEmp),
                safe(data.consent), safe(data.overall), safe(data.comments)];
  meta.forEach(function (m) { rawRow.push(answers[m.code] || ""); });
  raw.appendRow(rawRow);
  raw.hideColumns(1);   // ID 열 숨김 (삭제/수정용)
  applyRawFormatting(raw, meta.length);

  // ---- 취합 시트 ----
  var sum = ensureSummarySheet();
  sum.appendRow(makeSummaryRow(data, fails));
  finishSummary(sum);
}

function ensureSummarySheet() {
  var sum = getOrCreateSheet(SUMMARY_SHEET);
  if (sum.getLastRow() === 0) {
    var sr = sum.getRange(1, 1, 1, SUM_HEADERS.length);
    sr.setNumberFormat("@");
    sr.setValues([SUM_HEADERS]);
    sr.setFontWeight("bold");
    sum.getRange(1, SUM_ID_COL, sum.getMaxRows(), 1).setNumberFormat("@");
    sum.setFrozenRows(1);
    sum.setColumnWidth(4, 130);
    sum.setColumnWidth(6, 300);
    sum.setColumnWidth(7, 360);
  }
  sum.hideColumns(SUM_ID_COL);   // ID 열 숨김 (삭제/수정용)
  return sum;
}

function makeSummaryRow(d, fails) {
  var sub = String(d.submittedAt || '');
  var subDate = sub.split(' ')[0] + (/수정/.test(sub) ? ' (수정)' : '');
  return [safe(subDate), safe(d.flightNo), safe(d.sector),
          safe(d.traineeName + '(' + d.traineeEmp + ')'),
          safe(d.overall), safe(d.comments), safe(fails.join('\n')),
          safe(d.consent === 'Y' ? '동의' : ''),
          safe(d.evaluatorName + '(' + d.evaluatorEmp + ')'), safe(d.id)];
}

function finishSummary(sum) {
  var last = sum.getLastRow();
  if (last < 2) return;
  sum.getRange(2, 6, last - 1, 2).setWrap(true);
  sum.getRange(2, 1, last - 1, SUM_HEADERS.length).setVerticalAlignment("top");
  if (last > 2) {
    sum.getRange(2, 1, last - 1, SUM_HEADERS.length).sort({ column: 4, ascending: true }); // 피평가자 이름순
  }
  applySummaryFormatting(sum);
}

// ---------- 삭제 ----------
function deleteSubmission(id) {
  if (!id) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  removeRowById(ss.getSheetByName(RAW_SHEET), id);
  removeRowById(ss.getSheetByName(SUMMARY_SHEET), id);
}

// 1행 제목에서 "ID" 열을 찾아서, 그 열 값이 같은 행을 모두 삭제 (열 위치가 달라도 동작)
function removeRowById(sheet, id) {
  if (!sheet || sheet.getLastRow() < 2) return;
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var col = -1;
  for (var c = 0; c < header.length; c++) {
    if (String(header[c]).trim() === 'ID') { col = c + 1; break; }
  }
  if (col < 0) return;
  var target = String(id).trim();
  var vals = sheet.getRange(2, col, sheet.getLastRow() - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim() === target) sheet.deleteRow(i + 2);
  }
}

// ---------- 취합 탭 복구 ----------
// 취합 탭이 원본과 어긋났을 때: Apps Script에서 이 함수를 선택해 한 번 실행하면
// 원본 탭 내용으로 취합 탭을 처음부터 다시 만듭니다. (원본 탭은 그대로)
function rebuildSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var raw = ss.getSheetByName(RAW_SHEET);
  if (!raw || raw.getLastRow() < 2) return;
  var old = ss.getSheetByName(SUMMARY_SHEET);
  if (old) ss.deleteSheet(old);

  var width = raw.getLastColumn();
  var header = raw.getRange(1, 1, 1, width).getValues()[0];
  var notes = raw.getRange(1, 1, 1, width).getNotes()[0];
  var rows = raw.getRange(2, 1, raw.getLastRow() - 1, width).getValues();

  var sum = ensureSummarySheet();
  var out = rows.map(function (r) {
    var fails = [];
    for (var c = RAW_FIXED.length; c < width; c++) {
      if (r[c] === 'N' || r[c] === 'FAIL') fails.push(header[c] + ' ' + notes[c] + ' (' + r[c] + ')');
    }
    return makeSummaryRow({
      id: r[0], submittedAt: r[1], flightNo: r[3], sector: r[4],
      evaluatorName: r[5], evaluatorEmp: r[6], traineeName: r[7], traineeEmp: r[8],
      consent: r[9], overall: r[10], comments: r[11]
    }, fails);
  });
  var range = sum.getRange(2, 1, out.length, SUM_HEADERS.length);
  range.setNumberFormat("@");
  range.setValues(out);
  finishSummary(sum);
}

// ---------- 서식 ----------
// 취합: 종합평가 PASS=초록 / FAIL=빨강, Fail 항목 칸은 빨간 글씨
function applySummaryFormatting(sheet) {
  var maxRows = sheet.getMaxRows() - 1;
  var overall = sheet.getRange(2, 5, maxRows, 1);
  var failCol = sheet.getRange(2, 7, maxRows, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("FAIL").setFontColor("#C0392B").setBold(true).setRanges([overall]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("PASS").setFontColor("#1E8E3E").setBold(true).setRanges([overall]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=LEN($G2)>0').setFontColor("#C0392B").setRanges([failCol]).build()
  ];
  sheet.setConditionalFormatRules(rules);
}

// 원본: N / FAIL 빨강, PASS 초록
function applyRawFormatting(sheet, itemCount) {
  var maxRows = sheet.getMaxRows() - 1;
  var items = sheet.getRange(2, RAW_FIXED.length + 1, maxRows, itemCount);
  var overall = sheet.getRange(2, 11, maxRows, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("N").setFontColor("#C0392B").setBold(true).setRanges([items]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("FAIL").setFontColor("#C0392B").setBold(true).setRanges([items, overall]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("PASS").setFontColor("#1E8E3E").setBold(true).setRanges([items, overall]).build()
  ];
  sheet.setConditionalFormatRules(rules);
}
