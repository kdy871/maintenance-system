// ==========================================
// 브러쉬 관리 Google Apps Script (기존 기능 100% 유지 + 관리자 PIN 원격 변경)
// - 기본 비밀번호 초기값은 SHA-256 해시로만 저장 (평문 노출 없음)
// - 비밀번호를 잊어버린 경우: Apps Script [프로젝트 설정] -> [스크립트 속성]에서
//   BRUSH_ADMIN_PIN_HASH 항목을 삭제하면 초기 비밀번호로 복구됩니다.
// ==========================================
const DEFAULT_ADMIN_PIN_HASH = '3f6917c682c90f3b0725e21a978368562c0cb8ce3c07305f5afe315ab23655a6';
const PIN_PROP_KEY = 'BRUSH_ADMIN_PIN_HASH';

function getCurrentPinHash_() {
  const saved = PropertiesService.getScriptProperties().getProperty(PIN_PROP_KEY);
  return (saved && /^[a-f0-9]{64}$/i.test(saved)) ? saved.toLowerCase() : DEFAULT_ADMIN_PIN_HASH;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// 1. [외부 버튼용] 데이터 저장 + 관리자 PIN 변경
// ==========================================
function doPost(e) {
  var data = JSON.parse(e.postData.contents);

  // [신규] 웹에서 관리자 4자리 비밀번호 직접 변경 (모든 기기에 즉시 반영)
  if (data && data.action === 'changePin') {
    var currentHash = String(data.currentHash || '').trim().toLowerCase();
    var newHash = String(data.newHash || '').trim().toLowerCase();
    var savedHash = getCurrentPinHash_();

    if (currentHash !== savedHash) {
      return jsonOut_({ success: false, error: '현재 비밀번호가 일치하지 않습니다.' });
    }
    if (!/^[a-f0-9]{64}$/.test(newHash)) {
      return jsonOut_({ success: false, error: '새 비밀번호 형식이 올바르지 않습니다.' });
    }

    PropertiesService.getScriptProperties().setProperty(PIN_PROP_KEY, newHash);
    return jsonOut_({
      success: true,
      pinHash: newHash,
      message: '비밀번호가 변경되었습니다.'
    });
  }

  // 기존 브러쉬 교체 데이터 저장 (100% 동일)
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("data"); // 'data' 시트를 찾습니다.

  // 혹시 data 시트 이름을 못 찾으면 첫 번째 시트에 기록 (안전장치)
  if (!sheet) sheet = ss.getSheets()[0];

  // 데이터 기록 (날짜, 호기, 위치)
  sheet.appendRow([new Date(), data.brushId, data.location]);

  return ContentService.createTextOutput("Success");
}

// ==========================================
// 2. [엑셀 내부용] 클릭 시 이동 함수 (기존 동일)
// ==========================================
function onSelectionChange(e) {
  const sheet = e.source.getActiveSheet();
  const range = e.range;

  // 1. '통계' 시트에서만 작동하도록 설정
  if (sheet.getName() !== "통계") return;

  // 2. 제목 줄(1행) 제외하고, B열(위치 이름)을 클릭했을 때만 작동
  if (range.getRow() > 1 && range.getColumn() === 2) {

    const row = range.getRow();
    const unit = sheet.getRange(row, 1).getValue(); // A열 값: 호기
    const location = sheet.getRange(row, 2).getValue(); // B열 값: 위치

    // 빈 칸을 클릭했다면 무시
    if (location === "" || unit === "") return;

    // 3. '기록조회' 시트로 이동해서 값 입력하기
    const targetSheet = e.source.getSheetByName("기록조회");

    if (targetSheet) {
      targetSheet.getRange("B2").setValue(unit);     // B2에 호기 입력
      targetSheet.getRange("C2").setValue(location); // C2에 위치 입력
      targetSheet.activate(); // 화면 이동!
    }
  }
}

// ==========================================
// 3. [웹 대시보드용] 데이터 조회 + 관리자 PIN 해시 조회
// ==========================================
function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';

  // [신규] 현재 설정된 관리자 PIN 해시 조회 (전 기기 동기화)
  if (action == "getPinHash") {
    return jsonOut_({
      success: true,
      pinHash: getCurrentPinHash_()
    });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1) 전체 통계 목록 가져오기 (기존과 동일)
  if (action == "getStats") {
    const sheet = ss.getSheetByName("통계");
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return ContentService.createTextOutput(JSON.stringify([]));

    // A열부터 시작하므로 1번 컬럼부터 5개 가져옴
    const data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

    const result = data.map(row => ({
      unit: row[0],      // A열: 호기
      location: row[1],  // B열: 위치
      count: row[2],     // C열: 횟수
      lastDate: row[3]   // D열: 날짜
    }));

    return ContentService.createTextOutput(JSON.stringify(result));
  }

  // 2) 특정 브러쉬 히스토리 가져오기 (기존과 동일)
  else if (action == "getHistory") {
    const targetLoc = e.parameter.location;
    const targetUnit = e.parameter.unit;

    const sheet = ss.getSheetByName("data");
    const data = sheet.getDataRange().getValues();

    const history = [];
    for (let i = 1; i < data.length; i++) {
      // data 시트 구조: A=날짜(0), B=호기(1), C=위치(2)
      if (data[i][2] == targetLoc && data[i][1] == targetUnit) {
        history.push(data[i][0]);
      }
    }

    return ContentService.createTextOutput(JSON.stringify(history));
  }
}
