/**
 * 배움마당 영상 검색 앱 - 조회/검색 이력 구글 시트 자동 기록 스크립트
 *
 * [설치 방법]
 * 1. 구글 스프레드시트 상단 메뉴 > 확장 프로그램 > Apps Script 클릭
 * 2. 기존 코드를 모두 지우고 아래 코드를 그대로 붙여넣기 후 저장(Ctrl+S)
 * 3. 우측 상단 [배포] > [새 배포] > 유형 선택: [웹 앱]
 *    - 실행 주체: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 4. [배포] 클릭 후 생성된 웹 앱 URL(.../exec)을 복사해
 *    index.html / build_html.py 의 LOG_WEBAPP_URL 값에 붙여넣기
 */

const LOG_SHEET_NAME = "조회이력";
const LOG_HEADERS = ["일시", "구분", "제품군", "세부제품", "콘텐츠ID", "제목", "검색어/조건", "결과수"];

function getOrCreateLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    // 기존 영상 데이터 시트와 섞이지 않도록 별도 탭을 자동 생성한다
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
  const date = isoString ? new Date(isoString) : new Date();
  if (isNaN(date.getTime())) {
    return Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
  }
  return Utilities.formatDate(date, "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const callback = params.callback;
  let result;

  if (params.action) {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
      const sheet = getOrCreateLogSheet_();
      const row = [
        formatKoreanTimestamp_(params.timestamp),
        String(params.action || ""),
        String(params.category || ""),
        String(params.subCategory || ""),
        String(params.contentId || ""),
        String(params.title || ""),
        String(params.query || ""),
        params.resultCount !== undefined && params.resultCount !== null && params.resultCount !== ""
          ? Number(params.resultCount)
          : "",
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, LOG_HEADERS.length).setValues([row]);
      result = { ok: true, count: 1 };
    } catch (err) {
      result = { ok: false, error: String(err) };
    } finally {
      lock.releaseLock();
    }
  } else {
    result = { ok: true, message: "Logger Web App is running" };
  }

  const json = JSON.stringify(result);
  if (callback) {
    const safeCb = String(callback).replace(/[^a-zA-Z0-9_.$]/g, "");
    return ContentService
      .createTextOutput(`${safeCb}(${json})`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  // 여러 사용자가 동시에 조회해도 행이 겹치거나 누락되지 않도록 스크립트 잠금을 건다
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const parsed = JSON.parse(rawBody);
    const entries = Array.isArray(parsed.items) ? parsed.items : [parsed];

    const sheet = getOrCreateLogSheet_();
    const rows = entries
      .filter((item) => item && item.action)
      .map((item) => [
        formatKoreanTimestamp_(item.timestamp),
        String(item.action || ""),
        String(item.category || ""),
        String(item.subCategory || ""),
        String(item.contentId || ""),
        String(item.title || ""),
        String(item.query || ""),
        item.resultCount !== undefined && item.resultCount !== null ? Number(item.resultCount) : "",
      ]);

    if (rows.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, LOG_HEADERS.length).setValues(rows);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, count: rows.length }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
