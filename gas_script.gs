/**
 * 배움마당 Google Apps Script (통합 Web App: 시트 조회 + 조회이력 기록)
 * - 시트 컬럼 구조 (A~K, 11열):
 *   A: 제품군 | B: 세부제품 | C: 제목 | D: URL | E: 업로드일 | F: 길이_초 | G: 모델코드 | H: 태그 | I: 콘텐츠ID | J: 제품군코드 | K: 세부제품코드
 * - 배포 방법: [배포] > [새 배포] > 유형: 웹 앱 > 실행 주체: 나 > 액세스 권한: 모든 사용자
 */

var LOG_SHEET_NAME = "조회이력";
var LOG_HEADERS = ["일시", "구분", "제품군", "세부제품", "콘텐츠ID", "제목", "검색어/조건", "결과수"];

function getOrCreateLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(LOG_HEADERS);
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatKoreanTimestamp_(isoString) {
  var date = isoString ? new Date(isoString) : new Date();
  if (isNaN(date.getTime())) {
    return Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
  }
  return Utilities.formatDate(date, "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
}

function appendLogEntries_(entries) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = getOrCreateLogSheet_();
    var rows = [];
    for (var i = 0; i < entries.length; i++) {
      var item = entries[i];
      if (!item || !item.action) continue;
      rows.push([
        formatKoreanTimestamp_(item.timestamp),
        String(item.action || ""),
        String(item.category || ""),
        String(item.subCategory || ""),
        String(item.contentId || ""),
        String(item.title || ""),
        String(item.query || ""),
        item.resultCount !== undefined && item.resultCount !== null && item.resultCount !== ""
          ? Number(item.resultCount)
          : ""
      ]);
    }
    if (rows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, LOG_HEADERS.length).setValues(rows);
    }
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

function buildOutput_(payloadObj, callback) {
  var payload = JSON.stringify(payloadObj);
  if (callback) {
    var safeCallback = String(callback).replace(/[^a-zA-Z0-9_.$]/g, "");
    return ContentService
      .createTextOutput(safeCallback + "(" + payload + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(payload)
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var callback = params.callback;

  // 1) 조회/검색 이력 기록 모드 (?mode=log&...)
  if (params.mode === "log") {
    try {
      var count = appendLogEntries_([{
        timestamp: params.timestamp || "",
        action: params.action || "",
        category: params.category || "",
        subCategory: params.subCategory || "",
        contentId: params.contentId || "",
        title: params.title || "",
        query: params.query || "",
        resultCount: params.resultCount
      }]);
      return buildOutput_({ ok: true, status: "success", count: count }, callback);
    } catch (err) {
      return buildOutput_({ ok: false, status: "error", error: String(err) }, callback);
    }
  }

  // 2) 배움마당 영상 목록 조회 모드
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("배움마당") || ss.getSheets()[0];
  var lastRow = sheet.getLastRow();
  var values = lastRow > 0 ? sheet.getRange(1, 1, lastRow, 11).getValues() : [];
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Seoul";

  var rows = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var category = String(r[0] || "").trim();
    var title = String(r[2] || "").trim();

    if (i === 0 && (category === "제품군" || title === "제목")) continue;
    if (!title) continue;

    var rawDate = r[4];
    var uploadDate = "";
    if (rawDate instanceof Date) {
      uploadDate = Utilities.formatDate(rawDate, tz, "yyyy-MM-dd");
    } else if (rawDate !== null && rawDate !== undefined) {
      uploadDate = String(rawDate).trim().slice(0, 10);
    }

    var rawDuration = r[5];
    var durationSec = (rawDuration !== "" && rawDuration !== null && !isNaN(Number(rawDuration)))
      ? Math.round(Number(rawDuration))
      : "";

    rows.push([
      category,
      String(r[1] || "").trim(),
      title,
      String(r[3] || "").trim(),
      uploadDate,
      durationSec,
      String(r[6] || "").trim(),
      String(r[7] || "").trim(),
      String(r[8] || "").trim(),
      String(r[9] || "").trim(),
      String(r[10] || "").trim()
    ]);
  }

  return buildOutput_({
    status: "success",
    count: rows.length,
    updatedAt: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss"),
    data: rows
  }, callback);
}

function doPost(e) {
  try {
    var rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var parsed = JSON.parse(rawBody);
    var entries = Array.isArray(parsed.items) ? parsed.items : [parsed];
    var count = appendLogEntries_(entries);
    return buildOutput_({ ok: true, count: count }, null);
  } catch (err) {
    return buildOutput_({ ok: false, error: String(err) }, null);
  }
}
