// ===== 시트 이름 =====
var SUMMARY_SHEET = 'DP 취합';   // 취합본 (엑셀로 볼 화면)
var RAW_SHEET = 'DP 원본';       // 전체 원본 (모든 항목 답변 포함)

var CODE_VERSION = "v12-피평가자검색";
// 주소창에서 열면 버전이 보입니다. (새 버전 배포가 됐는지 확인용)
// 삭제 테스트: 주소 뒤에 ?action=delete&id=<ID> 를 붙여 열면 삭제 결과(개수)가 표시됩니다.
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'delete' && p.id) {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var r = deleteSubmission(p.id);
      return ContentService.createTextOutput("삭제 결과 - 원본: " + r.raw + "행, 취합: " + r.sum + "행 (" + CODE_VERSION + ")").setMimeType(ContentService.MimeType.TEXT);
    } finally { lock.releaseLock(); }
  }
  if (p.action === 'list') {
    return ContentService.createTextOutput(JSON.stringify({ entries: listByTrainee(p.trainee) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput("OK - 저장 스크립트 정상 작동중 (" + CODE_VERSION + ")").setMimeType(ContentService.MimeType.TEXT);
}

// ---------- 피평가자 이름으로 제출내역 조회 (앱의 '제출 내역' 검색용) ----------
function normEval(x) { return String(x || '').replace(/[\d\s()（）\-.]/g, '').toLowerCase(); }   // 이름만 비교 (사번·괄호·공백 무시)

function listByTrainee(trainee) {
  var key = normEval(trainee);
  if (!key) return [];
  var raw = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RAW_SHEET);
  if (!raw || raw.getLastRow() < 2) return [];
  var width = raw.getLastColumn();
  var header = raw.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
  var ix = function (t) { return header.indexOf(t); };
  var evCol = ix('평가자'), trCol = ix('피평가자'), idCol = ix('ID');
  if (evCol < 0 || trCol < 0 || idCol < 0) return [];
  var rows = raw.getRange(2, 1, raw.getLastRow() - 1, width).getDisplayValues();
  var cutoff = new Date().getTime() - 31 * 24 * 60 * 60 * 1000;
  var out = [];
  for (var r = rows.length - 1; r >= 0 && out.length < 200; r--) {
    var row = rows[r];
    if (normEval(row[trCol]) !== key || !row[idCol]) continue;
    var m = String(row[ix('일자')]).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    if (!m) continue;
    var iso = m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
    if (new Date(iso + 'T12:00:00').getTime() < cutoff) continue;
    var answers = {};
    for (var c = RAW_HEAD.length; c < evCol; c++) { if (row[c]) answers[header[c]] = row[c]; }
    out.push({
      id: row[idCol], date: iso, flightNo: row[ix('FLT NO')], sector: row[ix('LEG')],
      traineeName: row[ix('피평가자')], evaluatorName: row[evCol],
      consent: row[ix('동의 여부')], overall: row[ix('종합평가')], comments: row[ix('Overall Comment')],
      answers: answers
    });
  }
  return out;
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
function dotDate(d) { return String(d || '').replace(/-/g, '.'); }
function consentText(c) {
  if (c === 'Yes' || c === 'Y' || c === '동의') return 'Yes';
  if (c === 'No') return 'No';
  return '';
}

// 원본 순서: 일자, FLT NO, LEG, 피평가자, 동의 여부, 종합평가, Overall Comment, (항목 순서대로), 평가자, ID
var RAW_HEAD = ["일자","FLT NO","LEG","피평가자","동의 여부","종합평가","Overall Comment"];
var RAW_TAIL = ["평가자","ID"];
// 취합 순서: 일자, FLT NO, LEG, 피평가자, 동의 여부, 종합평가, Overall Comment, Fail 항목, 평가자, ID
var SUM_HEADERS = ["일자","FLT NO","LEG","피평가자","동의 여부","종합평가","Overall Comment","Fail 항목","평가자","ID"];
var SUM_ID_COL = 10;

function getOrCreateSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

// 1행 제목에서 이름으로 열 번호(1부터) 찾기, 없으면 -1
function findCol(sheet, title) {
  if (sheet.getLastColumn() < 1) return -1;
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  for (var c = 0; c < header.length; c++) {
    if (String(header[c]).trim() === title) return c + 1;
  }
  return -1;
}
function hideIdColumn(sheet) {
  var c = findCol(sheet, 'ID');
  if (c > 0) sheet.hideColumns(c);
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
    var rh = RAW_HEAD.slice();
    meta.forEach(function (m) { rh.push(m.code); });
    rh = rh.concat(RAW_TAIL);
    var rr = raw.getRange(1, 1, 1, rh.length);
    rr.setNumberFormat("@");
    rr.setValues([rh]);
    rr.setFontWeight("bold");
    meta.forEach(function (m, i) { raw.getRange(1, RAW_HEAD.length + 1 + i).setNote(m.text); });
    raw.getRange(1, rh.length, raw.getMaxRows(), 1).setNumberFormat("@");   // ID 열은 글자 형식
    raw.setFrozenRows(1);
  }
  var rawRow = [safe(dotDate(data.date)), safe(data.flightNo), safe(data.sector), safe(data.traineeName),
                safe(consentText(data.consent)), safe(data.overall), safe(data.comments)];
  meta.forEach(function (m) { rawRow.push(answers[m.code] || ""); });
  rawRow.push(safe(data.evaluatorName), safe(data.id));
  raw.appendRow(rawRow);
  hideIdColumn(raw);   // ID 열 숨김 (삭제/수정용)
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
    sum.setColumnWidth(4, 140);
    sum.setColumnWidth(7, 300);
    sum.setColumnWidth(8, 360);
    sum.setColumnWidth(9, 140);
  }
  hideIdColumn(sum);   // ID 열 숨김 (삭제/수정용)
  return sum;
}

function makeSummaryRow(d, fails) {
  return [safe(dotDate(d.date)), safe(d.flightNo), safe(d.sector), safe(d.traineeName),
          safe(consentText(d.consent)), safe(d.overall), safe(d.comments), safe(fails.join('\n')),
          safe(d.evaluatorName), safe(d.id)];
}

// 시트 순서: 취합 = 첫 번째, 원본 = 두 번째
function orderSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sum = ss.getSheetByName(SUMMARY_SHEET);
  var raw = ss.getSheetByName(RAW_SHEET);
  if (raw) { ss.setActiveSheet(raw); ss.moveActiveSheet(1); }
  if (sum) { ss.setActiveSheet(sum); ss.moveActiveSheet(1); }   // 마지막에 취합을 맨 앞으로
}

function finishSummary(sum) {
  orderSheets();
  var last = sum.getLastRow();
  if (last < 2) return;
  sum.getRange(2, 7, last - 1, 2).setWrap(true);
  sum.getRange(2, 1, last - 1, SUM_HEADERS.length).setVerticalAlignment("top");
  if (last > 2) {
    sum.getRange(2, 1, last - 1, SUM_HEADERS.length).sort({ column: 4, ascending: true }); // 피평가자 이름순
  }
  applySummaryFormatting(sum);
}

// ---------- 삭제 ----------
function deleteSubmission(id) {
  if (!id) return { raw: 0, sum: 0 };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var a = removeRowById(ss.getSheetByName(RAW_SHEET), id);
  var b = removeRowById(ss.getSheetByName(SUMMARY_SHEET), id);
  return { raw: a, sum: b };
}

// 1행 제목에서 "ID" 열을 찾아서, 그 열 값이 같은 행을 모두 삭제 (열 위치가 달라도 동작)
function removeRowById(sheet, id) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  var col = findCol(sheet, 'ID');
  if (col < 0) return 0;
  var target = String(id).trim().replace(/^'/, '');
  var vals = sheet.getRange(2, col, sheet.getLastRow() - 1, 1).getDisplayValues();
  var n = 0;
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim().replace(/^'/, '') === target) { sheet.deleteRow(i + 2); n++; }
  }
  return n;
}

// ---------- 취합 탭 복구 ----------
// 취합 탭이 원본과 어긋났을 때: Apps Script에서 이 함수를 선택해 한 번 실행하면
// 원본 탭 내용으로 취합 탭을 처음부터 다시 만듭니다. (원본 탭은 그대로)
function rebuildSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var raw = ss.getSheetByName(RAW_SHEET);
  if (!raw || raw.getLastRow() < 2) return;
  var width = raw.getLastColumn();
  var header = raw.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  var notes = raw.getRange(1, 1, 1, width).getNotes()[0];
  var rows = raw.getRange(2, 1, raw.getLastRow() - 1, width).getValues();
  var ix = function (t) { return header.indexOf(t); };
  var first = RAW_HEAD.length;          // 첫 항목 열(0부터)
  var lastItem = ix('평가자');          // 항목은 이 열 앞까지
  if (ix('ID') < 0 || lastItem < 0) return;

  var old = ss.getSheetByName(SUMMARY_SHEET);
  if (old) ss.deleteSheet(old);
  var sum = ensureSummarySheet();
  var out = rows.map(function (r) {
    var fails = [];
    for (var c = first; c < lastItem; c++) {
      if (r[c] === 'N' || r[c] === 'FAIL') fails.push(header[c] + ' ' + notes[c] + ' (' + r[c] + ')');
    }
    return makeSummaryRow({
      date: r[ix('일자')], flightNo: r[ix('FLT NO')], sector: r[ix('LEG')], traineeName: r[ix('피평가자')],
      consent: r[ix('동의 여부')], overall: r[ix('종합평가')], comments: r[ix('Overall Comment')],
      evaluatorName: r[ix('평가자')], id: r[ix('ID')]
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
  var overall = sheet.getRange(2, 6, maxRows, 1);
  var failCol = sheet.getRange(2, 8, maxRows, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("FAIL").setFontColor("#C0392B").setBold(true).setRanges([overall]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("PASS").setFontColor("#1E8E3E").setBold(true).setRanges([overall]).build(),
  ];
  sheet.setConditionalFormatRules(rules);
  colorFailCodes(sheet);
  alignSheet(sheet);
}

// Fail 항목: 각 줄의 맨 앞 문항번호(예: 1.3-2)만 빨강, 나머지 내용은 검정
function colorFailCodes(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return;
  var rng = sheet.getRange(2, 8, last - 1, 1);
  var vals = rng.getValues();
  var black = SpreadsheetApp.newTextStyle().setForegroundColor("#000000").setBold(false).build();
  var red = SpreadsheetApp.newTextStyle().setForegroundColor("#C0392B").setBold(true).build();
  var out = vals.map(function (r) {
    var text = String(r[0] || "");
    var b = SpreadsheetApp.newRichTextValue().setText(text).setTextStyle(0, text.length, black);
    var pos = 0;
    text.split("\n").forEach(function (line) {
      var m = line.match(/^\S+/);
      if (m) b.setTextStyle(pos, pos + m[0].length, red);
      pos += line.length + 1;
    });
    return [b.build()];
  });
  rng.setRichTextValues(out);
}

// 원본: N / FAIL 빨강, PASS 초록 (항목 칸 + 종합평가 칸)
function applyRawFormatting(sheet, itemCount) {
  var maxRows = sheet.getMaxRows() - 1;
  var items = sheet.getRange(2, RAW_HEAD.length + 1, maxRows, itemCount);
  var overall = sheet.getRange(2, 6, maxRows, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("N").setFontColor("#C0392B").setBold(true).setRanges([items]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("FAIL").setFontColor("#C0392B").setBold(true).setRanges([items, overall]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("PASS").setFontColor("#1E8E3E").setBold(true).setRanges([items, overall]).build()
  ];
  sheet.setConditionalFormatRules(rules);
  alignSheet(sheet);
}

// 가운데 정렬 (Fail 항목, Overall Comment 열만 왼쪽 정렬)
function alignSheet(sheet) {
  var width = sheet.getLastColumn();
  if (width < 1) return;
  var header = sheet.getRange(1, 1, 1, width).getValues()[0];
  var rows = sheet.getMaxRows();
  for (var c = 0; c < width; c++) {
    var h = String(header[c]).trim();
    var left = (h === 'Fail 항목' || h === 'Overall Comment');
    sheet.getRange(1, c + 1, rows, 1)
      .setHorizontalAlignment(left ? 'left' : 'center')
      .setVerticalAlignment(left ? 'top' : 'middle');
  }
}


// ---------- 기존 탭 정리 (탭을 지우지 않고 한 번만 실행) ----------
// Apps Script 편집기에서 함수 선택창에 cleanupSheets 를 고르고 ▶ 실행 → 권한 허용
// 하는 일: 원본/취합에서 '제출시각' 열 삭제, ID 열 숨김, 취합 탭을 원본 기준으로 다시 생성
function cleanupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [RAW_SHEET, SUMMARY_SHEET].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var c = findCol(sh, '제출시각');
    while (c > 0) { sh.deleteColumn(c); c = findCol(sh, '제출시각'); }
    hideIdColumn(sh);
  });
  rebuildSummary();
  var s2 = ss.getSheetByName(SUMMARY_SHEET);
  if (s2) hideIdColumn(s2);
}
