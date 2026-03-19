/* ═══════════════════════════════════════════════════════════
 *  시설운영 실태조사 설문 백엔드 — Google Apps Script Web App
 *  doPost(e) 하나로 설문 접수 처리
 * ═══════════════════════════════════════════════════════════ */

// ─── 환경 상수 ────────────────────────────────────────────
// ⚠️ 아래 값을 실제 스프레드시트 ID / 시트 이름으로 교체하세요.
var SPREADSHEET_ID = "1DxogMjsDTfbcKK7vWZKWtlPZgKOAoy1Rj8l51V7b2Jk";
var SHEET_NAME     = "시트1";

// 스프레드시트 헤더 (appendRow 순서와 반드시 일치)
var HEADERS = [
  "접수번호", "접수일시(KST)",
  "시설명", "최초개소년도", "관할부서",
  "동일시설수", "동일시설명", "응답자명",
  "근거조례", "조례제정시기",
  "유사법령", "유사법정시설",
  "직원선발자격기준", "호봉적용기준", "경력인정",
  "수당_직급", "수당_명절", "수당_시간외", "수당_가족", "수당_지자체",
  "건강검진",
  "개선시급_1순위", "개선시급_2순위", "개선시급_3순위",
  "사회복지시설인증필요(1-5)",
  "기타논의사항"
];

// ─── 메인 엔드포인트 ──────────────────────────────────────
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    validatePayload(body);

    var receipt = generateReceiptId();
    var now     = formatKST(new Date());

    appendToSheet([
      receipt,
      now,
      body.facilityName      || "",
      body.openYear          || "",
      body.department        || "",
      body.sameFacilityCount || "",
      body.sameFacilityList  || "",
      body.respondentName    || "",
      body.ordinanceName     || "",
      body.ordinanceDate     || "",
      body.similarLaw        || "",
      body.similarFacility   || "",
      body.diffHiring        || "",
      body.diffPayGrade      || "",
      body.diffCareer        || "",
      body.diffAllowRank     || "",
      body.diffAllowHoliday  || "",
      body.diffAllowOvertime || "",
      body.diffAllowFamily   || "",
      body.diffAllowLocal    || "",
      body.diffHealth        || "",
      body.priority1         || "",
      body.priority2         || "",
      body.priority3         || "",
      body.likert            || "",
      body.otherComments     || ""
    ]);

    return jsonResponse({ ok: true, receiptId: receipt });

  } catch (err) {
    return jsonResponse({ ok: false, message: err.message || "서버 오류" });
  }
}

// ─── 유효성 검사 ──────────────────────────────────────────
function validatePayload(body) {
  var required = [
    "facilityName", "openYear", "department",
    "sameFacilityCount", "respondentName",
    "ordinanceName", "ordinanceDate",
    "similarLaw", "similarFacility",
    "diffHiring", "diffPayGrade", "diffCareer", "diffHealth",
    "priority1", "likert"
  ];

  for (var i = 0; i < required.length; i++) {
    if (!body[required[i]] || String(body[required[i]]).trim() === "") {
      throw new Error("필수값 누락: " + required[i]);
    }
  }

  // 리커트 범위 확인
  var lk = parseInt(body.likert, 10);
  if (isNaN(lk) || lk < 1 || lk > 5) {
    throw new Error("인증필요 점수는 1~5 사이여야 합니다.");
  }
}

// ─── 스프레드시트 행 추가 ─────────────────────────────────
function appendToSheet(rowArray) {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // 헤더가 비어 있으면 자동 생성
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    // 헤더 스타일
    var headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#4285F4");
    headerRange.setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);
  }

  sheet.appendRow(rowArray);
}

// ─── 접수번호 생성 ────────────────────────────────────────
function generateReceiptId() {
  var now   = new Date();
  var yyyy  = now.getFullYear();
  var mm    = ("0" + (now.getMonth() + 1)).slice(-2);
  var dd    = ("0" + now.getDate()).slice(-2);
  var chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
  var rand  = "";
  for (var i = 0; i < 6; i++) {
    rand += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return "SRV-" + yyyy + mm + dd + "-" + rand;
}

// ─── KST 포맷 ────────────────────────────────────────────
function formatKST(date) {
  return Utilities.formatDate(date, "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
}

// ─── JSON 응답 헬퍼 ───────────────────────────────────────
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
