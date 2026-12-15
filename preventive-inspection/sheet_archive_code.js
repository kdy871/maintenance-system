/**
 * [Code.gs 교체/업그레이드용] 5개 파트 × (주간 / 월간 / 분기 / 반기) 전체 시트 주기별 우측 이동 스크립트 (v2.0)
 *
 * [개선 사항 (v2.0)]
 * 1. 한국시간(Asia/Seoul) 고정 계산 -> Apps Script 프로젝트 시간대 설정과 무관하게 정확히 금요일 18시/말일 18시 동작
 * 2. openById 폴백 적용 -> 시간 기반 트리거에서 getActiveSpreadsheet()가 null이 되어도 안전하게 동작
 * 3. 완전 독립 블록 감지 내장 -> WebApp.gs의 parseInspectionSheet가 없어도 단독으로 오류 없이 동작
 * 4. 시트별 개별 try/catch + 시트별 완료 기록 -> 한 시트에서 오류가 나도 다른 시트가 멈추거나 중복 이동되지 않음
 * 5. ScriptLock 적용 -> 금요일 18시에 웹 앱 저장(doPost)과 겹쳐도 충돌 방지
 * 6. 반기(6월·12월 말일 18시) 시트 지원 추가 + [자동 마감 상태 / 트리거 확인] 진단 메뉴 추가
 *
 * [주기별 자동 마감 기준 (한국시간 KST)]
 * - 시트명에 '주간' 포함 -> 매주 금요일 18시 이후 (금 18시~일요일) 1회 우측 이동
 * - 시트명에 '월간' 포함 -> 매월 말일 18시 이후 (익월 1일 새벽 06시 전 보정) 1회 우측 이동
 * - 시트명에 '분기' 포함 -> 3/6/9/12월 말일 18시 이후 1회 우측 이동
 * - 시트명에 '반기' 포함 -> 6/12월 말일 18시 이후 1회 우측 이동
 */

const ARCHIVE_SPREADSHEET_ID = '1fmNem3oXLQFqg22ZJ9an55x5gSudjWz5jONRl1f_2b8';
const ARCHIVE_TIMEZONE = 'Asia/Seoul';
const ARCHIVE_SHIFTED_MAP_KEY = 'ARCHIVE_LAST_SHIFTED_BY_SHEET_V2';
const ARCHIVE_LAST_RUN_LOG_KEY = 'ARCHIVE_LAST_AUTO_RUN_LOG_V2';
const ARCHIVE_EXCLUDED_SHEETS = ['점검이력_DB', 'OCR_대기열', '검토확인_이력'];
const ARCHIVE_WEEKLY_EXTRA_SHEETS = ['기타']; // 시트명에 '주간'이 없어도 매주 금요일 18시 마감에 포함할 시트

function isWeeklyArchiveSheet_(sheetName) {
  const name = String(sheetName || '').trim();
  if (name.indexOf('주간') !== -1) return true;
  return ARCHIVE_WEEKLY_EXTRA_SHEETS.indexOf(name) !== -1;
}

function matchesArchiveWindow_(sheetName, win) {
  if (!win) return false;
  if (win.cycle === 'WEEK') return isWeeklyArchiveSheet_(sheetName);
  return String(sheetName || '').indexOf(win.keyword) !== -1;
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('점검표 관리')
    .addItem('현재 시트 수동 마감 (우측으로 이동)', 'manualShiftCurrentSheet')
    .addItem('전체 주간 시트 수동 마감', 'manualShiftAllWeekly')
    .addSeparator()
    .addItem('주기별 자동 마감 트리거 설정', 'setupPeriodicTriggers')
    .addItem('자동 마감 상태 / 트리거 확인', 'checkAutoShiftStatus')
    .addToUi();
}

/**
 * [자동 날짜 기록] 구글 시트에서 E:F열(현재 입력칸)에 직접 값을 입력·붙여넣기 했을 때
 * 해당 블록의 날짜 헤더가 '미점검' 또는 빈칸이면 현재 한국시간(KST) 날짜·시간으로 자동 기록합니다.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();
    if (sheet.isSheetHidden() || ARCHIVE_EXCLUDED_SHEETS.indexOf(sheetName) !== -1) return;

    const startCol = e.range.getColumn();
    const endCol = startCol + e.range.getNumColumns() - 1;
    // E:F열(5~6열)을 건드리지 않은 편집은 즉시 종료 (속도 유지)
    if (endCol < 5 || startCol > 6) return;

    // 편집된 영역에 실제로 값이 하나 이상 들어갔는지 확인
    const editedVals = e.range.getDisplayValues();
    let hasValue = false;
    for (let r = 0; r < editedVals.length && !hasValue; r++) {
      for (let c = 0; c < editedVals[r].length; c++) {
        if (String(editedVals[r][c] || '').trim() !== '') {
          hasValue = true;
          break;
        }
      }
    }
    if (!hasValue) return;

    const startRow = e.range.getRow();
    const endRow = startRow + e.range.getNumRows() - 1;
    const blocks = detectArchiveBlocks_(sheet);
    if (!blocks || blocks.length === 0) return;

    const nowLabel = Utilities.formatDate(new Date(), ARCHIVE_TIMEZONE, 'yyyy년 M월 d일 HH:mm');
    for (let b = 0; b < blocks.length; b++) {
      const blk = blocks[b];
      if (endRow < blk.dataStartRow || startRow > blk.dataEndRow) continue;
      if (endCol < blk.valCol || startCol > blk.noteCol) continue;

      const headerCell = sheet.getRange(blk.dateHeaderRow, blk.valCol);
      const curHeader = String(headerCell.getDisplayValue() || '').trim();
      if (!curHeader || curHeader === '미점검') {
        headerCell.setNumberFormat('@').setValue(nowLabel);
      }
    }
  } catch (err) {
    Logger.log('onEdit 날짜 자동 기록 오류: ' + err.toString());
  }
}

/**
 * 트리거 / 메뉴 어느 컨텍스트에서도 안전하게 스프레드시트를 엽니다.
 */
function getArchiveSpreadsheet_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(ARCHIVE_SPREADSHEET_ID);
}

/**
 * 시트 메뉴에서는 알림창, Apps Script 편집기 실행에서는 로그로 안전하게 출력합니다.
 */
function showArchiveAlert_(title, message) {
  Logger.log('[' + title + ']\n' + message);
  try {
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    // Apps Script 편집기에서 직접 실행한 경우 UI 컨텍스트가 없으므로 로그만 남김
  }
}

/**
 * [수동 마감] 현재 보고 있는 시트의 E:F열을 오른쪽(G:H)으로 이동하고 새 입력칸 비우기
 */
function manualShiftCurrentSheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = getArchiveSpreadsheet_();
  const sheet = ss.getActiveSheet();
  const sheetName = sheet.getName();

  if (ARCHIVE_EXCLUDED_SHEETS.indexOf(sheetName) !== -1) {
    ui.alert('시스템 시트(' + sheetName + ')는 마감 대상이 아닙니다.');
    return;
  }

  const response = ui.alert(
    '수동 마감 확인',
    '[' + sheetName + '] 시트의 현재 입력 데이터(E:F열)를 오른쪽(G:H열)으로 이동하고 새 입력칸을 비우시겠습니까?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    ui.alert('다른 저장/마감 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.');
    return;
  }

  try {
    const shiftedBlocks = shiftSheetBlocksRight_(sheet);
    markManualShiftIfInWindow_(sheetName);
    ui.alert('[' + sheetName + '] ' + shiftedBlocks + '개 블록의 우측 이동 및 초기화가 완료되었습니다.');
  } catch (err) {
    ui.alert('수동 마감 중 오류 발생:\n' + err.toString());
  } finally {
    lock.releaseLock();
  }
}

/**
 * [수동 마감] 모든 '주간' 시트를 한 번에 우측 이동
 */
function manualShiftAllWeekly() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    '전체 주간 시트 마감 확인',
    '모든 주간 시트 탭의 E:F열을 오른쪽(G:H열)으로 이동하고 새 입력칸을 비우시겠습니까?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    ui.alert('다른 저장/마감 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.');
    return;
  }

  try {
    const ss = getArchiveSpreadsheet_();
    const sheets = ss.getSheets();
    const okList = [];
    const errList = [];

    for (let i = 0; i < sheets.length; i++) {
      const s = sheets[i];
      const name = s.getName();
      if (s.isSheetHidden() || ARCHIVE_EXCLUDED_SHEETS.indexOf(name) !== -1) continue;
      if (!isWeeklyArchiveSheet_(name)) continue;

      try {
        const blockCount = shiftSheetBlocksRight_(s);
        if (blockCount > 0) {
          markManualShiftIfInWindow_(name);
          okList.push(name + '(' + blockCount + '블록)');
        }
      } catch (sheetErr) {
        errList.push(name + ': ' + sheetErr.toString());
      }
    }

    let msg = '총 ' + okList.length + '개 주간 시트의 마감이 완료되었습니다.\n' + okList.join(', ');
    if (errList.length > 0) {
      msg += '\n\n[오류 발생 시트]\n' + errList.join('\n');
    }
    ui.alert(msg);
  } finally {
    lock.releaseLock();
  }
}

/**
 * [자동 마감] 시간 기반 트리거가 1시간마다 실행하여 주간/월간/분기/반기 마감 시점이면 시트별 1회씩 우측 이동
 */
function autoShiftBySchedule() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    Logger.log('autoShiftBySchedule: 다른 작업이 Lock을 점유 중이어서 다음 주기에 재시도합니다.');
    return;
  }

  const now = new Date();
  const kst = getKstParts_(now);
  const props = PropertiesService.getScriptProperties();
  const shiftedMap = readArchiveShiftedMap_(props);
  const runSummary = {
    runAtKst: kst.formatted,
    shifted: [],
    errors: [],
    checkedWindows: []
  };

  try {
    const ss = getArchiveSpreadsheet_();
    const sheets = ss.getSheets();
    const activeWindows = getActiveArchiveWindows_(kst);
    runSummary.checkedWindows = activeWindows.map(function (w) { return w.cycle + ':' + w.periodKey; });

    if (activeWindows.length === 0) {
      saveArchiveRunLog_(props, runSummary);
      return;
    }

    let mapChanged = false;

    for (let wIdx = 0; wIdx < activeWindows.length; wIdx++) {
      const win = activeWindows[wIdx];

      for (let i = 0; i < sheets.length; i++) {
        const s = sheets[i];
        const sheetName = s.getName();
        if (s.isSheetHidden() || ARCHIVE_EXCLUDED_SHEETS.indexOf(sheetName) !== -1) continue;
        if (!matchesArchiveWindow_(sheetName, win)) continue;

        const sheetKey = win.cycle + '|' + sheetName;
        if (shiftedMap[sheetKey] === win.periodKey) {
          continue; // 이번 기간에 이미 정상 마감 완료된 시트
        }

        try {
          const blockCount = shiftSheetBlocksRight_(s);
          if (blockCount > 0) {
            shiftedMap[sheetKey] = win.periodKey;
            mapChanged = true;
            runSummary.shifted.push(sheetName + '(' + win.periodKey + ', ' + blockCount + '블록)');
          }
        } catch (sheetErr) {
          const errText = sheetName + ' [' + win.periodKey + ']: ' + sheetErr.toString();
          runSummary.errors.push(errText);
          Logger.log('autoShiftBySchedule 오류 - ' + errText);
        }
      }
    }

    if (mapChanged) {
      props.setProperty(ARCHIVE_SHIFTED_MAP_KEY, JSON.stringify(shiftedMap));
    }
    saveArchiveRunLog_(props, runSummary);
  } catch (fatalErr) {
    runSummary.errors.push('치명 오류: ' + fatalErr.toString());
    saveArchiveRunLog_(props, runSummary);
    throw fatalErr;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 한국시간(KST) 기준 현재 시점에 열려 있는 마감 창(주간/월간/분기/반기) 목록 반환
 */
function getActiveArchiveWindows_(kst) {
  const windows = [];

  // 1. 주간: 금요일 18시 이후 ~ 일요일 23:59 (dow: 0=일, 5=금, 6=토)
  const isWeeklyWindow = (kst.dow === 5 && kst.hour >= 18) || kst.dow === 6 || kst.dow === 0;
  if (isWeeklyWindow) {
    windows.push({
      cycle: 'WEEK',
      keyword: '주간',
      periodKey: getIsoWeekKeyKst_(kst.year, kst.month, kst.day)
    });
  }

  // 2. 월말 판정: 매월 말일 18:00~23:59, 또는 누락 방지용 익월 1일 00:00~05:59(직전 달 기준)
  let targetMonthYear = null;
  let targetMonth = null;
  if (kst.day === kst.lastDayOfMonth && kst.hour >= 18) {
    targetMonthYear = kst.year;
    targetMonth = kst.month;
  } else if (kst.day === 1 && kst.hour < 6) {
    if (kst.month === 1) {
      targetMonthYear = kst.year - 1;
      targetMonth = 12;
    } else {
      targetMonthYear = kst.year;
      targetMonth = kst.month - 1;
    }
  }

  if (targetMonthYear !== null && targetMonth !== null) {
    const mm = targetMonth < 10 ? ('0' + targetMonth) : String(targetMonth);

    // 월간
    windows.push({
      cycle: 'MONTH',
      keyword: '월간',
      periodKey: targetMonthYear + '-' + mm
    });

    // 분기 (3, 6, 9, 12월 말일)
    if (targetMonth === 3 || targetMonth === 6 || targetMonth === 9 || targetMonth === 12) {
      const qNo = Math.ceil(targetMonth / 3);
      windows.push({
        cycle: 'QUARTER',
        keyword: '분기',
        periodKey: targetMonthYear + '-Q' + qNo
      });
    }

    // 반기 (6, 12월 말일)
    if (targetMonth === 6 || targetMonth === 12) {
      const hNo = targetMonth === 6 ? 1 : 2;
      windows.push({
        cycle: 'HALF',
        keyword: '반기',
        periodKey: targetMonthYear + '-H' + hNo
      });
    }
  }

  return windows;
}

/**
 * 마감 시간창(예: 금요일 18시~일요일) 안에 수동 마감한 경우, 자동 트리거가 같은 주에 중복 이동하지 않도록 기록
 * (평일 낮에 지난주 밀린 데이터를 수동 마감하는 경우에는 이번 주 자동 마감을 막지 않음!)
 */
function markManualShiftIfInWindow_(sheetName) {
  const kst = getKstParts_(new Date());
  const activeWindows = getActiveArchiveWindows_(kst);
  if (activeWindows.length === 0) return;

  const props = PropertiesService.getScriptProperties();
  const shiftedMap = readArchiveShiftedMap_(props);
  let changed = false;

  for (let i = 0; i < activeWindows.length; i++) {
    const win = activeWindows[i];
    if (matchesArchiveWindow_(sheetName, win)) {
      shiftedMap[win.cycle + '|' + sheetName] = win.periodKey;
      changed = true;
    }
  }

  if (changed) {
    props.setProperty(ARCHIVE_SHIFTED_MAP_KEY, JSON.stringify(shiftedMap));
  }
}

/**
 * 시트 안의 모든 점검표 블록을 독립적으로 감지합니다 (WebApp.gs 없이도 단독 동작).
 */
function detectArchiveBlocks_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return [];

  const allDisplay = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const rawHeaders = [];

  for (let r = 0; r < lastRow; r++) {
    let firstValColIdx = -1;
    for (let c = 0; c < lastCol; c++) {
      const cell = String(allDisplay[r][c] || '').replace(/\s+/g, '');
      if (cell.indexOf('점검값') !== -1) {
        firstValColIdx = c;
        break;
      }
    }
    if (firstValColIdx !== -1) {
      rawHeaders.push({ subRowIdx: r, firstValColIdx: firstValColIdx });
    }
  }

  if (rawHeaders.length === 0) return [];

  // 가로 병합 제목 행 파악 (블록 경계 계산용)
  const mergedRanges = sheet.getRange(1, 1, lastRow, lastCol).getMergedRanges();
  const horizMergeRows = {};
  for (let m = 0; m < mergedRanges.length; m++) {
    const mr = mergedRanges[m];
    const rStart = mr.getRow() - 1;
    const rEnd = mr.getLastRow() - 1;
    const cStart = mr.getColumn() - 1;
    const cEnd = mr.getLastColumn() - 1;
    if (rStart === rEnd && cStart === 0 && (cEnd - cStart + 1) >= 2) {
      const txt = String(mr.getDisplayValue() || '').trim();
      if (txt) horizMergeRows[rStart] = true;
    }
  }

  const blockMeta = [];
  for (let b = 0; b < rawHeaders.length; b++) {
    const subRowIdx = rawHeaders[b].subRowIdx;
    const firstValColIdx = rawHeaders[b].firstValColIdx;
    const prevSubIdx = b > 0 ? rawHeaders[b - 1].subRowIdx : -1;
    const searchFloor = Math.max(prevSubIdx + 1, subRowIdx - 2);
    const dateRowIdx = Math.max(0, subRowIdx - 1);

    let titleRowIdx = -1;
    for (let tr = subRowIdx - 1; tr >= searchFloor; tr--) {
      if (horizMergeRows[tr]) {
        titleRowIdx = tr;
        break;
      }
    }
    if (titleRowIdx === -1) {
      for (let tr = subRowIdx - 1; tr >= searchFloor; tr--) {
        const colAText = String(allDisplay[tr][0] || '').trim();
        if (colAText !== '' && !isNaN(Number(colAText))) continue;
        let hasText = false;
        for (let c = 0; c < firstValColIdx; c++) {
          if (String(allDisplay[tr][c] || '').trim() !== '') {
            hasText = true;
            break;
          }
        }
        if (hasText) {
          titleRowIdx = tr;
          break;
        }
      }
    }

    const blockStartRowIdx = titleRowIdx >= 0 ? Math.min(titleRowIdx, dateRowIdx) : dateRowIdx;
    blockMeta.push({
      subRowIdx: subRowIdx,
      dateRowIdx: dateRowIdx,
      firstValColIdx: firstValColIdx,
      blockStartRowIdx: blockStartRowIdx
    });
  }

  const blocks = [];
  for (let b = 0; b < blockMeta.length; b++) {
    const bm = blockMeta[b];
    const dataStartRowIdx = bm.subRowIdx + 1;
    const dataEndRowIdx = (b + 1 < blockMeta.length)
      ? (blockMeta[b + 1].blockStartRowIdx - 1)
      : (lastRow - 1);

    const valCol = bm.firstValColIdx + 1; // 1-based (보통 E=5)
    let noteCol = valCol + 1;             // 1-based (보통 F=6)
    if (bm.firstValColIdx + 1 < lastCol) {
      const nextText = String(allDisplay[bm.subRowIdx][bm.firstValColIdx + 1] || '').replace(/\s+/g, '');
      if (nextText.indexOf('점검내용') !== -1 || nextText === '') {
        noteCol = bm.firstValColIdx + 2;
      }
    }

    blocks.push({
      dateHeaderRow: bm.dateRowIdx + 1,
      subHeaderRow: bm.subRowIdx + 1,
      dataStartRow: dataStartRowIdx + 1,
      dataEndRow: dataEndRowIdx + 1,
      valCol: valCol,
      noteCol: noteCol
    });
  }

  return blocks;
}

/**
 * 시트 안의 모든 블록을 자동 감지해 E:F열 -> G:H열로 우측 이동 후 E:F열 초기화
 */
function shiftSheetBlocksRight_(sheet) {
  const blocks = detectArchiveBlocks_(sheet);
  if (!blocks || blocks.length === 0) return 0;

  const valCol = blocks[0].valCol || 5;      // 기본 E열(5)
  const noteCol = blocks[0].noteCol || (valCol + 1); // 기본 F열(6)

  // F열(noteCol) 바로 뒤에 2열(새 G:H)을 삽입 (기존 G:H...는 자동으로 I:J...로 밀림)
  sheet.insertColumnsAfter(noteCol, 2);

  const newHistValCol = noteCol + 1;
  const newHistNoteCol = noteCol + 2;

  // 열 너비 맞추기
  sheet.setColumnWidth(newHistValCol, sheet.getColumnWidth(valCol));
  sheet.setColumnWidth(newHistNoteCol, sheet.getColumnWidth(noteCol));

  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    const startRow = Math.min(blk.dateHeaderRow, blk.subHeaderRow);
    const endRow = Math.max(blk.dataEndRow, blk.subHeaderRow);
    const rowSpan = endRow - startRow + 1;
    if (rowSpan <= 0) continue;

    // 1. E:F 전체(날짜 헤더 + 서브헤더 + 데이터)를 새로 삽입된 G:H로 복사 (값 + 서식)
    const srcRange = sheet.getRange(startRow, valCol, rowSpan, 2);
    const dstRange = sheet.getRange(startRow, newHistValCol, rowSpan, 2);
    try {
      srcRange.copyTo(dstRange);
    } catch (copyErr) {
      // A:F 가로 병합 등 부분 병합 충돌 시 값과 서식만 안전 복사
      srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
      srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }

    // 과거 이력 열(G열)에 불필요한 드롭다운 유효성 검사 제거 (값은 그대로 유지)
    if (blk.dataEndRow >= blk.dataStartRow) {
      const dataRows = blk.dataEndRow - blk.dataStartRow + 1;
      const histDataRange = sheet.getRange(blk.dataStartRow, newHistValCol, dataRows, 2);
      sheet.getRange(blk.dataStartRow, newHistValCol, dataRows, 1).clearDataValidations();

      // 시트에서 직접 입력해 날짜 헤더가 '미점검'/빈칸인 채로 넘어간 블록은 마감 일시를 자동 표기
      const copiedHeaderText = String(sheet.getRange(blk.dateHeaderRow, newHistValCol).getDisplayValue() || '').trim();
      if (!copiedHeaderText || copiedHeaderText === '미점검') {
        const histVals = histDataRange.getDisplayValues();
        let hasAnyData = false;
        for (let r = 0; r < histVals.length; r++) {
          if (String(histVals[r][0] || '').trim() !== '' || String(histVals[r][1] || '').trim() !== '') {
            hasAnyData = true;
            break;
          }
        }
        if (hasAnyData) {
          const fallbackDateLabel = Utilities.formatDate(new Date(), ARCHIVE_TIMEZONE, 'yyyy년 M월 d일 HH:mm');
          sheet.getRange(blk.dateHeaderRow, newHistValCol).setValue(fallbackDateLabel);
        }
      }

      // 2. 현재 입력칸 E:F 데이터 비우기 (드롭다운과 서식은 그대로 유지)
      const clearTarget = sheet.getRange(blk.dataStartRow, valCol, dataRows, 2);
      try {
        clearTarget.clearContent();
      } catch (clearErr) {
        // 부분 병합 행이 섞여 있는 경우 행별로 안전하게 비우기
        for (let rr = blk.dataStartRow; rr <= blk.dataEndRow; rr++) {
          try {
            sheet.getRange(rr, valCol, 1, 2).clearContent();
          } catch (rowErr) {}
        }
      }
    }

    // 3. 새 입력칸 날짜 헤더를 '미점검'으로 설정 (웹에서 저장 시 실제 날짜·시간으로 자동 변경됨)
    sheet.getRange(blk.dateHeaderRow, valCol).setValue('미점검');
  }

  SpreadsheetApp.flush();
  return blocks.length;
}

/**
 * [트리거 자동 등록] 주간/월간/분기/반기 자동 마감 트리거 설정
 * - 시트 메뉴 또는 Apps Script 편집기 어디서 실행해도 동작합니다.
 */
function setupPeriodicTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    const fn = triggers[i].getHandlerFunction();
    if (fn === 'autoShiftAfterFriday18' || fn === 'autoShiftBySchedule') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }

  ScriptApp.newTrigger('autoShiftBySchedule')
    .timeBased()
    .everyHours(1)
    .create();

  const kst = getKstParts_(new Date());
  showArchiveAlert_(
    '자동 마감 트리거 설정 완료',
    '주간(금 18시) / 월간(말일 18시) / 분기(3·6·9·12월 말일 18시) / 반기(6·12월 말일 18시)\n' +
    '자동 마감 트리거(1시간 간격)가 정상 등록되었습니다.\n\n' +
    '• 기준 시각(KST): ' + kst.formatted + '\n' +
    '• 기존 중복 트리거 정리: ' + removed + '건'
  );
}

/**
 * [상태 진단] 현재 등록된 트리거와 마지막 자동 마감 실행 이력을 한눈에 확인합니다.
 */
function checkAutoShiftStatus() {
  const kst = getKstParts_(new Date());
  const triggers = ScriptApp.getProjectTriggers();
  const shiftTriggers = [];
  for (let i = 0; i < triggers.length; i++) {
    const fn = triggers[i].getHandlerFunction();
    if (fn === 'autoShiftBySchedule' || fn === 'autoShiftAfterFriday18') {
      shiftTriggers.push(fn + ' (' + triggers[i].getEventType() + ')');
    }
  }

  const props = PropertiesService.getScriptProperties();
  const rawLog = props.getProperty(ARCHIVE_LAST_RUN_LOG_KEY);
  let lastRunText = '아직 자동 실행 기록 없음 (트리거 등록 후 1시간 이내 첫 실행됨)';
  if (rawLog) {
    try {
      const log = JSON.parse(rawLog);
      lastRunText =
        '마지막 체크 시각(KST): ' + (log.runAtKst || '-') + '\n' +
        '열린 마감 창: ' + ((log.checkedWindows && log.checkedWindows.length > 0) ? log.checkedWindows.join(', ') : '없음(대기중)') + '\n' +
        '이동된 시트: ' + ((log.shifted && log.shifted.length > 0) ? log.shifted.join(', ') : '없음') + '\n' +
        '오류: ' + ((log.errors && log.errors.length > 0) ? log.errors.join(' / ') : '없음');
    } catch (e) {}
  }

  const shiftedMap = readArchiveShiftedMap_(props);
  const doneEntries = Object.keys(shiftedMap).map(function (k) { return k + ' => ' + shiftedMap[k]; });

  const msg =
    '• 현재 한국시간(KST): ' + kst.formatted + '\n' +
    '• 등록된 마감 트리거: ' + (shiftTriggers.length > 0 ? shiftTriggers.join(', ') : '없음 (반드시 트리거 설정을 실행하세요!)') + '\n\n' +
    '[최근 자동 실행 로그]\n' + lastRunText + '\n\n' +
    '[시트별 최근 마감 완료 기록]\n' + (doneEntries.length > 0 ? doneEntries.join('\n') : '기록 없음');

  showArchiveAlert_('자동 마감 상태 진단', msg);
}

/**
 * 한국시간(Asia/Seoul) 기준 연/월/일/시/분/요일/말일 계산
 */
function getKstParts_(dateObj) {
  const y = parseInt(Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'yyyy'), 10);
  const m = parseInt(Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'M'), 10);
  const d = parseInt(Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'd'), 10);
  const h = parseInt(Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'H'), 10);
  const min = parseInt(Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'm'), 10);
  const dow = new Date(Date.UTC(y, m - 1, d)).getUTCDay(); // 0=일, 1=월 ... 5=금, 6=토
  const lastDayOfMonth = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const dowNames = ['일', '월', '화', '수', '목', '금', '토'];
  const formatted = Utilities.formatDate(dateObj, ARCHIVE_TIMEZONE, 'yyyy-MM-dd HH:mm') + ' (' + dowNames[dow] + ')';

  return {
    year: y,
    month: m,
    day: d,
    hour: h,
    minute: min,
    dow: dow,
    lastDayOfMonth: lastDayOfMonth,
    formatted: formatted
  };
}

/**
 * KST 날짜 기준 ISO 주차 키 (예: '2026-W49')
 */
function getIsoWeekKeyKst_(y, m, d) {
  const utc = new Date(Date.UTC(y, m - 1, d));
  const dayNum = utc.getUTCDay() || 7; // 1=월 ~ 7=일
  utc.setUTCDate(utc.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(utc.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((utc - yearStart) / 86400000) + 1) / 7);
  return utc.getUTCFullYear() + '-W' + (weekNo < 10 ? '0' + weekNo : String(weekNo));
}

function readArchiveShiftedMap_(props) {
  try {
    const raw = props.getProperty(ARCHIVE_SHIFTED_MAP_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function saveArchiveRunLog_(props, summaryObj) {
  try {
    props.setProperty(ARCHIVE_LAST_RUN_LOG_KEY, JSON.stringify(summaryObj));
  } catch (e) {}
}
