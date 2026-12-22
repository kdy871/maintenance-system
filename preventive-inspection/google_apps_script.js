/**
 * 발전소 설비 예방점검 Google Apps Script (웹 앱용 - WebApp.gs에 추가)
 *
 * [주의] 기존 시트의 Code.gs (onOpen, manualSaveAndShift, autoShiftAfterFriday18 등)는 지우지 마세요!
 *        Apps Script 왼쪽 [파일 +] -> [스크립트] 추가(이름: WebApp) 후 이 코드를 넣어 함께 사용합니다.
 *
 * [동작 방식]
 * 1. 한 시트 안에 세로로 이어진 여러 점검표(3호기 발전기 주간 점검표, 4호기 발전기 주간 점검표 등)를 정확히 분리 인식합니다.
 * 2. 시트의 첫 번째 데이터 입력 열(E:F열)을 '현재 입력칸'으로 사용하여 저장합니다.
 *    -> 기존 금요일 18시/수동 저장(E:L -> G:N 우측 이동) 기능과 충돌 없이 그대로 이어집니다.
 * 3. 시트에서 항목(행)을 추가/삭제/수정하거나 새 시트 탭(월간/분기 등)을 추가하면 웹 새로고침 시 즉시 반영됩니다.
 */

const WEBAPP_SPREADSHEET_ID = '1fmNem3oXLQFqg22ZJ9an55x5gSudjWz5jONRl1f_2b8';
const OCR_QUEUE_SHEET_NAME = 'OCR_대기열';
const REVIEW_LOG_SHEET_NAME = '검토확인_이력';
const SCHEDULE_DB_SHEET_NAME = '주기표_설정_DB';
const SCHEDULE_CACHE_KEY = 'PREV_INSP_SCHEDULE_STATE_V1';
const OCR_CHUNK_SIZE = 45000;

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
    if (action === 'ocrQueueStatus') {
      const scope = e && e.parameter && e.parameter.scope ? String(e.parameter.scope).trim() : '';
      return handleGetOcrQueueStatus(scope);
    }
    if (action === 'getReviewLogs') {
      return handleGetReviewLogs(e && e.parameter ? e.parameter.sheet : '');
    }
    if (action === 'getScheduleState') {
      return handleGetScheduleState();
    }

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const sheets = ss.getSheets().filter(function (s) {
      const name = s.getName();
      return !s.isSheetHidden() && name !== '점검이력_DB' && name !== OCR_QUEUE_SHEET_NAME && name !== REVIEW_LOG_SHEET_NAME && name !== SCHEDULE_DB_SHEET_NAME;
    });

    if (sheets.length === 0) {
      return jsonResponse({ success: false, error: '사용 가능한 시트 탭이 없습니다.' });
    }

    const requestedSheetName = e && e.parameter && e.parameter.sheet ? String(e.parameter.sheet) : '';
    const sheet = (requestedSheetName && ss.getSheetByName(requestedSheetName)) || sheets[0];
    const sheetNames = sheets.map(function (s) { return s.getName(); });

    const parsed = parseInspectionSheet(sheet);
    const activeSheetName = sheet.getName();

    return jsonResponse({
      success: true,
      spreadsheetId: WEBAPP_SPREADSHEET_ID,
      sheetNames: sheetNames,
      activeSheet: activeSheetName,
      blocks: parsed.blocks,
      dates: parsed.allDates,
      items: parsed.items,
      hiddenSections: readHiddenBlocksForSheet_(activeSheetName),
      reviewLogs: readReviewLogs_(ss, activeSheetName),
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse({
      success: false,
      error: err.toString(),
      stack: err.stack || ''
    });
  }
}

function doPost(e) {
  try {
    const bodyText = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    let payload = {};
    try {
      payload = JSON.parse(bodyText);
    } catch (parseErr) {
      return jsonResponse({ success: false, error: '요청 JSON 파싱 오류: ' + parseErr.toString() });
    }

    // [신규] 제어실 모니터 사진 AI 자동 인식 (시트 쓰기 없음 -> Lock 없이 즉시 처리)
    if (payload && payload.action === 'ocrFill') {
      return handleOcrFill(payload);
    }

    // [신규] 사진 백그라운드 자동입력 대기열 등록 (드라이브 없이 숨김 시트 분할 임시저장 -> 1~2초 내 응답)
    if (payload && payload.action === 'enqueueOcrPhoto') {
      return handleEnqueueOcrPhoto(payload);
    }

    // [신규] 대기열 수동 즉시 실행 (테스트·빠른 확인·멈춘 작업 강제 재개용)
    if (payload && payload.action === 'runOcrQueueNow') {
      processOcrQueue(Boolean(payload.forceRecover));
      return handleGetOcrQueueStatus(payload.scope || '');
    }

    // [신규] 특정 OCR 대기열 작업 재시도
    if (payload && payload.action === 'retryOcrJob') {
      return handleRetryOcrJob(payload);
    }

    // [신규] 특정 OCR 대기열 작업 취소
    if (payload && payload.action === 'cancelOcrJob') {
      return handleCancelOcrJob(payload);
    }

    // [신규] 완료·오류·취소 로그 정리 (대기·진행중 항목은 유지)
    if (payload && payload.action === 'clearFinishedOcrJobs') {
      return handleClearFinishedOcrJobs(payload && payload.scope ? payload.scope : '');
    }

    // [신규] 브러쉬 교체 입력 시 3/4호기 발전기 주간점검 5번 항목 '점검내용(F열)' 자동 기입
    if (payload && payload.action === 'syncBrushReplacement') {
      return handleSyncBrushReplacement(payload);
    }

    // [신규] 관리자 종합 검토 확인 완료 기록 (검토확인_이력 시트)
    if (payload && payload.action === 'submitReviewConfirm') {
      return handleSubmitReviewConfirm(payload);
    }

    // [신규] 시트별 체크 해제(숨김) 블록 설정 서버 동기화 (모든 기기 공통 유지)
    if (payload && payload.action === 'saveHiddenSections') {
      return handleSaveHiddenSections(payload);
    }

    // [신규] 연간 예방점검 주기표(규칙 · 수동 수정 · 임시공휴일 · 알림 메일) 전 기기 서버 동기화
    if (payload && payload.action === 'saveScheduleState') {
      return handleSaveScheduleState(payload);
    }

    // [신규] 예방점검 누락 현황 실시간 미리보기 (발송 없이 점검 결과만 확인)
    if (payload && payload.action === 'previewOverdueAlerts') {
      return handlePreviewOverdueAlerts(payload);
    }

    // [신규] 예방점검 누락 알림 메일 테스트 즉시 발송
    if (payload && payload.action === 'sendTestOverdueEmail') {
      return handleSendTestOverdueEmail(payload);
    }

    // [신규] 보일러전기 EP SMPS 전용 사진인식 초기화 (전주 스파크 + 외부 PNL 상태 시트 고속 일괄 조회)
    if (payload && payload.action === 'epGetInitBundle') {
      return handleEpGetInitBundle(payload);
    }

    // [신규] 보일러전기 EP SMPS 전용 배치 사진 AI 추출 (gemini-3.6-flash / 3.8-flash)
    if (payload && payload.action === 'epExtractBatch') {
      return handleEpExtractBatch(payload);
    }

    // [신규] 보일러전기 EP SMPS 백그라운드 대기열 등록 (올리고 바로 닫기)
    if (payload && payload.action === 'enqueueEpPhotoBatch') {
      return handleEnqueueEpPhotoBatch(payload);
    }

    // [신규] 작업지시서 사진 AI 자동 인식 (시트 접근/Lock 없음 · 순수 글자 추출 공용 통로)
    if (payload && payload.action === 'ocrWorkOrderPhoto') {
      return handleOcrWorkOrderPhoto(payload);
    }

    // [신규] 작업지시서 사진 백그라운드 자동 등록 대기열 접수 (올리고 바로 화면 꺼도 자동 인식+시트 등록)
    if (payload && payload.action === 'enqueueWorkOrderPhoto') {
      return handleEnqueueWorkOrderPhoto(payload);
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      return jsonResponse({ success: false, error: '다른 저장 작업이 진행 중입니다. 2~3초 후 다시 눌러주세요.' });
    }

    try {
      const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
      const sheetName = payload.sheetName ? String(payload.sheetName) : '';
      const sheet = (sheetName && ss.getSheetByName(sheetName)) || ss.getSheets()[0];

      const dateLabel = String(payload.dateLabel || '').trim();
      const entries = Array.isArray(payload.entries) ? payload.entries : [];

      if (!dateLabel) {
        return jsonResponse({ success: false, error: '저장할 점검 날짜·시간(dateLabel)이 비어 있습니다.' });
      }

      const parsed = parseInspectionSheet(sheet);
      if (!parsed.blocks || parsed.blocks.length === 0) {
        return jsonResponse({ success: false, error: '시트에서 "점검값" 헤더를 찾지 못했습니다.' });
      }

      const blockById = {};
      for (let b = 0; b < parsed.blocks.length; b++) {
        blockById[parsed.blocks[b].id] = parsed.blocks[b];
      }

      const itemByKey = {};
      const itemByRow = {};
      for (let i = 0; i < parsed.items.length; i++) {
        const item = parsed.items[i];
        itemByKey[item.key] = item;
        itemByRow[item.row] = item;
      }

      // 블록별 '현재 입력칸'(첫 번째 점검값/점검내용 열, 예: E:F열)에 저장하고 날짜 헤더 갱신
      const targetColByBlockId = {};

      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i];
        let matchedItem = null;
        if (entry.key && itemByKey[entry.key]) {
          matchedItem = itemByKey[entry.key];
        } else if (entry.row && itemByRow[entry.row]) {
          const candidate = itemByRow[entry.row];
          if (!entry.label || candidate.label === entry.label) {
            matchedItem = candidate;
          }
        }
        if (!matchedItem) continue;

        const blk = blockById[matchedItem.blockId];
        if (!blk || targetColByBlockId[blk.id]) continue;

        let activePair = blk.dates && blk.dates.length > 0 ? blk.dates[0] : null;
        if (activePair) {
          // 기존 E:F 입력칸의 날짜 헤더(예: E1, E46)를 텍스트(@) 형식으로 업데이트 (GMT Date 문자열 변환 방지)
          sheet.getRange(blk.dateHeaderRow, activePair.valCol).setNumberFormat('@').setValue(dateLabel);
        } else {
          activePair = createFirstDateColumnPairForBlock(sheet, blk, dateLabel);
        }
        targetColByBlockId[blk.id] = activePair;
      }

      let updatedCount = 0;
      const unmatched = [];
      const updatesByBlockId = {};

      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i];
        let matchedItem = null;

        if (entry.key && itemByKey[entry.key]) {
          matchedItem = itemByKey[entry.key];
        } else if (entry.row && itemByRow[entry.row]) {
          const candidate = itemByRow[entry.row];
          if (!entry.label || candidate.label === entry.label) {
            matchedItem = candidate;
          }
        }

        if (!matchedItem) {
          unmatched.push(entry.label || entry.key || ('row:' + entry.row));
          continue;
        }

        const targetPair = targetColByBlockId[matchedItem.blockId];
        if (!targetPair) {
          unmatched.push(entry.label || entry.key);
          continue;
        }

        if (!updatesByBlockId[matchedItem.blockId]) {
          updatesByBlockId[matchedItem.blockId] = [];
        }
        updatesByBlockId[matchedItem.blockId].push({
          row: matchedItem.row,
          hasValue: entry.value !== undefined,
          value: entry.value,
          hasNote: entry.note !== undefined && Boolean(targetPair.noteCol),
          note: entry.note
        });
        updatedCount++;
      }

      // 블록 단위 배치 setValues()로 한 번에 기록 (141항목 기준 280회 -> 1회 API 호출로 5~10배 고속화)
      // 병합 셀 등 예외 발생 시에만 해당 블록을 안전하게 1셀씩 폴백 기록
      const touchedBlockIds = Object.keys(targetColByBlockId);
      for (let b = 0; b < touchedBlockIds.length; b++) {
        const bId = touchedBlockIds[b];
        const blk = blockById[bId];
        const pair = targetColByBlockId[bId];
        const blockUpdates = updatesByBlockId[bId] || [];
        if (!blk || !pair || blockUpdates.length === 0) continue;

        const isContiguousPair = !pair.noteCol || pair.noteCol === pair.valCol + 1;
        const canBatch = isContiguousPair && blk.dataEndRow >= blk.dataStartRow;
        let batchSucceeded = false;
        let hasAnyValueInBlock = null;

        if (canBatch) {
          try {
            const numRows = blk.dataEndRow - blk.dataStartRow + 1;
            const colCount = pair.noteCol ? 2 : 1;
            const blockRange = sheet.getRange(blk.dataStartRow, pair.valCol, numRows, colCount);
            const grid = blockRange.getValues();

            for (let u = 0; u < blockUpdates.length; u++) {
              const upd = blockUpdates[u];
              const rIdx = upd.row - blk.dataStartRow;
              if (rIdx < 0 || rIdx >= numRows) continue;
              if (upd.hasValue) grid[rIdx][0] = upd.value;
              if (upd.hasNote && colCount === 2) grid[rIdx][1] = upd.note;
            }

            blockRange.setValues(grid);
            batchSucceeded = true;

            hasAnyValueInBlock = false;
            for (let gr = 0; gr < grid.length && !hasAnyValueInBlock; gr++) {
              for (let gc = 0; gc < grid[gr].length; gc++) {
                if (String(grid[gr][gc] === null || grid[gr][gc] === undefined ? '' : grid[gr][gc]).trim() !== '') {
                  hasAnyValueInBlock = true;
                  break;
                }
              }
            }
          } catch (batchErr) {
            Logger.log('doPost batch setValues 폴백 (' + bId + '): ' + batchErr.toString());
            batchSucceeded = false;
          }
        }

        if (!batchSucceeded) {
          for (let u = 0; u < blockUpdates.length; u++) {
            const upd = blockUpdates[u];
            if (upd.hasValue) {
              sheet.getRange(upd.row, pair.valCol).setValue(upd.value);
            }
            if (upd.hasNote && pair.noteCol) {
              sheet.getRange(upd.row, pair.noteCol).setValue(upd.note);
            }
          }
          if (blk.dataEndRow >= blk.dataStartRow) {
            const colCount = pair.noteCol ? 2 : 1;
            const vals = sheet.getRange(blk.dataStartRow, pair.valCol, blk.dataEndRow - blk.dataStartRow + 1, colCount).getDisplayValues();
            hasAnyValueInBlock = vals.some(function (r) {
              return r.some(function (cell) { return String(cell || '').trim() !== ''; });
            });
          }
        }

        // 저장 후 해당 블록의 E:F 데이터가 모두 비워져 있다면 날짜 헤더도 '미점검'으로 정리
        if (hasAnyValueInBlock === false) {
          sheet.getRange(blk.dateHeaderRow, pair.valCol).setValue('미점검');
        }
      }

      SpreadsheetApp.flush();

      return jsonResponse({
        success: true,
        activeSheet: sheet.getName(),
        dateLabel: dateLabel,
        updatedCount: updatedCount,
        unmatched: unmatched
      });
    } catch (err) {
      return jsonResponse({
        success: false,
        error: err.toString(),
        stack: err.stack || ''
      });
    } finally {
      lock.releaseLock();
    }
  } catch (outerErr) {
    return jsonResponse({
      success: false,
      error: '서버 처리 중 오류: ' + outerErr.toString()
    });
  }
}

/**
 * 시트 전체를 스캔하여 세로로 여러 개 배치된 예방점검 블록(3호기, 4호기 등)을 정확히 파싱합니다.
 */
function parseInspectionSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow < 2 || lastCol < 2) {
    return { blocks: [], allDates: [], items: [] };
  }

  const allDisplay = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();

  // 1. 시트 내 모든 "점검값" 서브헤더 행 탐색
  const rawHeaderBlocks = [];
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
      rawHeaderBlocks.push({
        subHeaderRowIdx: r,
        firstValColIdx: firstValColIdx
      });
    }
  }

  if (rawHeaderBlocks.length === 0) {
    return { blocks: [], allDates: [], items: [] };
  }

  // 2. 병합 셀 맵 구축 (제목 가로 병합 행 포함)
  const fullMergedRanges = sheet.getRange(1, 1, lastRow, lastCol).getMergedRanges();
  const mergeFill = {};
  const horizMergeMeta = {};

  for (let m = 0; m < fullMergedRanges.length; m++) {
    const mr = fullMergedRanges[m];
    const rStart = mr.getRow() - 1;
    const rEnd = mr.getLastRow() - 1;
    const cStart = mr.getColumn() - 1;
    const cEnd = mr.getLastColumn() - 1;
    const val = String(mr.getDisplayValue() || '').trim();

    for (let r = rStart; r <= rEnd; r++) {
      for (let c = cStart; c <= cEnd; c++) {
        if (val) mergeFill[r + '_' + c] = val;
      }
    }

    if (rStart === rEnd && cStart === 0 && (cEnd - cStart + 1) >= 2 && val) {
      horizMergeMeta[rStart] = { text: val, cols: cEnd - cStart + 1 };
    }
  }

  function getCellText(r0, c0) {
    const direct = String(allDisplay[r0][c0] || '').trim();
    if (direct) return direct;
    return mergeFill[r0 + '_' + c0] || '';
  }

  // 3. 각 블록의 제목 행(titleRowIdx), 날짜 행(dateRowIdx), 시작 행(blockStartRowIdx)을 먼저 정확히 계산
  const blockMeta = [];
  for (let b = 0; b < rawHeaderBlocks.length; b++) {
    const hb = rawHeaderBlocks[b];
    const subRowIdx = hb.subHeaderRowIdx;
    const prevSubIdx = b > 0 ? rawHeaderBlocks[b - 1].subHeaderRowIdx : -1;
    const searchFloor = Math.max(prevSubIdx + 1, subRowIdx - 2);

    // 날짜 행: 보통 서브헤더 바로 위(subRowIdx - 1)
    const dateRowIdx = Math.max(0, subRowIdx - 1);

    // 대제목(3호기 발전기 주간 점검표, 4호기 발전기 주간 점검표 등) 탐색:
    // 서브헤더 바로 위(subRowIdx - 1)부터 위로 올라가며 가로 병합된 제목을 우선 찾음
    let blockTitle = '';
    let titleRowIdx = -1;

    for (let tr = subRowIdx - 1; tr >= searchFloor; tr--) {
      if (horizMergeMeta[tr] && horizMergeMeta[tr].text) {
        blockTitle = horizMergeMeta[tr].text;
        titleRowIdx = tr;
        break;
      }
    }

    // 가로 병합이 없는 경우에만 바로 위 1~2행 중 첫 번째 비어있지 않은 제목 행 확인
    if (!blockTitle) {
      for (let tr = subRowIdx - 1; tr >= searchFloor; tr--) {
        // 직전 블록의 마지막 데이터 행(예: No가 숫자이고 E열에 드롭다운이 있거나 일반 항목인 행)을 오인하지 않도록,
        // 오른쪽 첫 번째 날짜칸에 날짜/공백이 있고 A열이 숫자가 아닌 행만 제목 후보로 인정
        const colAText = getCellText(tr, 0);
        const looksLikeNumberedDataRow = colAText !== '' && !isNaN(Number(colAText));
        if (looksLikeNumberedDataRow) continue;

        const rowTexts = [];
        for (let c = 0; c < hb.firstValColIdx; c++) {
          const t = getCellText(tr, c);
          if (t && rowTexts.indexOf(t) === -1) rowTexts.push(t);
        }
        if (rowTexts.length > 0) {
          blockTitle = rowTexts.join(' ');
          titleRowIdx = tr;
          break;
        }
      }
    }

    if (!blockTitle) {
      blockTitle = '예방점검 #' + (b + 1);
    }

    const blockStartRowIdx = titleRowIdx >= 0 ? Math.min(titleRowIdx, dateRowIdx) : dateRowIdx;
    blockMeta.push({
      subRowIdx: subRowIdx,
      firstValColIdx: hb.firstValColIdx,
      dateRowIdx: dateRowIdx,
      titleRowIdx: titleRowIdx,
      blockStartRowIdx: blockStartRowIdx,
      blockTitle: blockTitle
    });
  }

  // 4. 블록별 데이터 행 파싱
  const parsedBlocks = [];
  const allDatesMap = {};
  const allDatesList = [];
  const allItems = [];
  const keyOccurrences = {};
  const validationsByCol = {}; // 열당 1회만 getDataValidations() 호출해 시트 로딩 고속화

  for (let b = 0; b < blockMeta.length; b++) {
    const bm = blockMeta[b];
    const subRowIdx = bm.subRowIdx;
    const dateRowIdx = bm.dateRowIdx;
    const dataStartRowIdx = subRowIdx + 1;
    const dataEndRowIdx = (b + 1 < blockMeta.length)
      ? (blockMeta[b + 1].blockStartRowIdx - 1)
      : (lastRow - 1);

    const metaColCount = bm.firstValColIdx;
    const metaHeaders = [];
    for (let c = 0; c < metaColCount; c++) {
      const lbl = String(allDisplay[subRowIdx][c] || '').trim();
      metaHeaders.push(lbl || ('열 ' + columnToLetter(c + 1)));
    }

    // 날짜 열 쌍 추출 (같은 블록 안에 '미점검' 등 동일 헤더가 중복되어도 과거 열이 현재 E열을 덮어쓰지 않도록 고유 라벨 부여)
    const blockDates = [];
    const usedBlockLabels = {};
    for (let c = bm.firstValColIdx; c < lastCol; c++) {
      const subText = String(allDisplay[subRowIdx][c] || '').replace(/\s+/g, '');
      if (subText.indexOf('점검값') !== -1) {
        let noteCol = null;
        if (c + 1 < lastCol) {
          const nextText = String(allDisplay[subRowIdx][c + 1] || '').replace(/\s+/g, '');
          if (nextText.indexOf('점검내용') !== -1 || nextText === '') {
            noteCol = c + 2; // 1-based
          }
        }
        const rawDateLabel = getCellText(dateRowIdx, c);
        const colLetter = columnToLetter(c + 1);
        let dateLabel = rawDateLabel || ('__EMPTY_DATE_' + colLetter);
        if (usedBlockLabels[dateLabel]) {
          dateLabel = dateLabel + ' (' + colLetter + '열)';
        }
        usedBlockLabels[dateLabel] = true;

        const valHeader = String(allDisplay[subRowIdx][c] || '').trim() || '점검값';
        const noteHeader = noteCol ? (String(allDisplay[subRowIdx][noteCol - 1] || '').trim() || '점검내용') : '점검내용';
        const dObj = {
          label: dateLabel,
          rawLabel: rawDateLabel,
          hasRealLabel: rawDateLabel !== '',
          valCol: c + 1,
          noteCol: noteCol,
          valHeader: valHeader,
          noteHeader: noteHeader
        };
        blockDates.push(dObj);

        if (rawDateLabel && !allDatesMap[dateLabel]) {
          allDatesMap[dateLabel] = true;
          allDatesList.push(dateLabel);
        }
      }
    }

    const blockId = 'block_' + (b + 1);
    const blockInfo = {
      id: blockId,
      title: bm.blockTitle,
      titleRow: bm.titleRowIdx >= 0 ? bm.titleRowIdx + 1 : null,
      dateHeaderRow: dateRowIdx + 1,
      subHeaderRow: subRowIdx + 1,
      dataStartRow: dataStartRowIdx + 1,
      dataEndRow: dataEndRowIdx + 1,
      metaColCount: metaColCount,
      metaHeaders: metaHeaders,
      valHeader: blockDates.length > 0 ? blockDates[0].valHeader : '점검값',
      noteHeader: blockDates.length > 0 ? blockDates[0].noteHeader : '점검내용',
      firstValCol: bm.firstValColIdx + 1,
      dates: blockDates
    };
    parsedBlocks.push(blockInfo);

    if (dataEndRowIdx < dataStartRowIdx) continue;

    // 드롭다운(Data Validation) 추출 (열당 1회 일괄 조회 후 메모리에서 슬라이스)
    const valColToInspect = blockDates.length > 0 ? blockDates[0].valCol : (bm.firstValColIdx + 1);
    if (!validationsByCol[valColToInspect]) {
      validationsByCol[valColToInspect] = sheet.getRange(1, valColToInspect, lastRow, 1).getDataValidations();
    }
    const colValidations = validationsByCol[valColToInspect];

    let currentSubSectionTitle = bm.blockTitle;

    for (let r = dataStartRowIdx; r <= dataEndRowIdx; r++) {
      // 중간에 A~D 전체가 가로 병합된 소제목 행이 있으면 소제목으로 분리
      if (horizMergeMeta[r] && horizMergeMeta[r].cols >= metaColCount && metaColCount >= 2) {
        let rightEmpty = true;
        for (let d = 0; d < blockDates.length; d++) {
          if (String(allDisplay[r][blockDates[d].valCol - 1] || '').trim() !== '') {
            rightEmpty = false;
            break;
          }
        }
        if (rightEmpty) {
          currentSubSectionTitle = horizMergeMeta[r].text;
          continue;
        }
      }

      const metaValues = [];
      let hasMeta = false;
      for (let c = 0; c < metaColCount; c++) {
        const val = getCellText(r, c);
        metaValues.push(val);
        if (val) hasMeta = true;
      }

      if (!hasMeta) continue;

      const nonEmptyMeta = metaValues.filter(function (v) { return v !== ''; });
      const label = nonEmptyMeta[nonEmptyMeta.length - 1];

      const baseKey = blockId + '||' + currentSubSectionTitle + '||' + metaValues.join('||');
      keyOccurrences[baseKey] = (keyOccurrences[baseKey] || 0) + 1;
      const uniqueKey = baseKey + '#' + keyOccurrences[baseKey];

      const rule = colValidations[r] ? colValidations[r][0] : null;
      const options = extractDropdownOptions(rule);

      const valuesByDate = {};
      let currentValue = '';
      let currentNote = '';
      for (let d = 0; d < blockDates.length; d++) {
        const bd = blockDates[d];
        const v = String(allDisplay[r][bd.valCol - 1] || '').trim();
        const n = bd.noteCol ? String(allDisplay[r][bd.noteCol - 1] || '').trim() : '';
        if (d === 0) {
          currentValue = v;
          currentNote = n;
        }
        valuesByDate[bd.label] = { value: v, note: n };
      }

      allItems.push({
        row: r + 1,
        blockId: blockId,
        blockTitle: bm.blockTitle,
        sectionTitle: currentSubSectionTitle,
        key: uniqueKey,
        label: label,
        meta: metaValues,
        options: options,
        currentValue: currentValue,
        currentNote: currentNote,
        valuesByDate: valuesByDate
      });
    }
  }

  return {
    blocks: parsedBlocks,
    allDates: allDatesList,
    items: allItems
  };
}

function createFirstDateColumnPairForBlock(sheet, blockInfo, dateLabel) {
  const newValCol = blockInfo.firstValCol || (blockInfo.metaColCount + 1);
  const newNoteCol = newValCol + 1;

  const dateRange = sheet.getRange(blockInfo.dateHeaderRow, newValCol, 1, 2);
  dateRange.breakApart();
  dateRange.merge();
  dateRange.setValue(dateLabel);
  dateRange.setHorizontalAlignment('center');

  sheet.getRange(blockInfo.subHeaderRow, newValCol).setValue('점검값');
  sheet.getRange(blockInfo.subHeaderRow, newNoteCol).setValue('점검내용');

  return {
    label: dateLabel,
    hasRealLabel: true,
    valCol: newValCol,
    noteCol: newNoteCol
  };
}

function extractDropdownOptions(rule) {
  if (!rule) return [];
  const type = rule.getCriteriaType();
  const args = rule.getCriteriaValues();

  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    const list = Array.isArray(args[0]) ? args[0] : [];
    return list.map(function (v) { return String(v).trim(); }).filter(Boolean);
  }

  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE && args[0]) {
    try {
      const vals = args[0].getDisplayValues();
      const flat = [];
      for (let i = 0; i < vals.length; i++) {
        for (let j = 0; j < vals[i].length; j++) {
          const s = String(vals[i][j] || '').trim();
          if (s && flat.indexOf(s) === -1) flat.push(s);
        }
      }
      return flat;
    } catch (e) {
      return [];
    }
  }

  return [];
}

function columnToLetter(col) {
  let temp;
  let letter = '';
  while (col > 0) {
    temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * [신규] 제어실 모니터 사진 -> Gemini Vision으로 숫자/상태 추출 후 점검표 항목 자동 매칭
 * - API 키 설정: Apps Script 좌측 [프로젝트 설정(톱니바퀴)] -> [스크립트 속성] -> 속성 추가:
 *   속성 이름: GEMINI_API_KEY / 값: Google AI Studio에서 발급한 API 키
 * - (선택) 모델 변경 필요 시 스크립트 속성 GEMINI_MODEL 에 모델명 입력 (기본: gemini-2.5-flash)
 */
function handleOcrFill(payload) {
  const res = runGeminiOcrCore_(
    String(payload.imageBase64 || '').trim(),
    String(payload.mimeType || 'image/jpeg').trim(),
    Array.isArray(payload.items) ? payload.items : [],
    String(payload.stoppedPolicy || 'numbers')
  );
  return jsonResponse(res);
}

/**
 * 양호/불량(현장 육안·직접 확인용) 드롭다운 항목 여부 판별
 * - 현장 확인 항목은 모니터 사진 OCR 대상에서 원천 제외하여 오입력 및 데이터 유효성 오류 방지
 */
function isPassFailDropdownItem_(it) {
  const opts = Array.isArray(it && it.options) ? it.options : [];
  if (opts.length === 0) return false;
  const joined = opts.join('/');
  return /양호|불량|정상|이상/.test(joined);
}

/**
 * OCR 프롬프트용 항목 라벨 생성:
 * - [No, 기기명, 점검항목, 기준값]에서 기준값("22000 V", "0.9", "현재값 입력" 등)과 순번(No)을 제외해
 *   AI가 기준값을 사진값으로 복사하거나 임의로 단위 환산(kV->V, %->소수)하는 문제를 원천 차단합니다.
 */
function buildOcrItemMetaLabel_(it) {
  const meta = Array.isArray(it && it.meta) ? it.meta : [];
  if (meta.length === 0) return String((it && it.label) || '').trim();

  let parts = meta.slice();
  if (parts.length >= 4) {
    parts = parts.slice(0, parts.length - 1);
  } else if (parts.length === 3) {
    const lastCell = String(parts[2] || '').trim();
    if (/^(현재값\s*입력|양호|정상|Normal값|[\d.,~-]+\s*(V|kV|A|℃|bar|rpm|Hz|LPM|kg\/cm|%|이상|이하))/i.test(lastCell)) {
      parts = parts.slice(0, 2);
    }
  }

  if (parts.length >= 2 && /^\d{1,3}$/.test(String(parts[0] || '').trim())) {
    parts = parts.slice(1);
  }

  const joined = parts.map(function (v) { return String(v || '').trim(); }).filter(Boolean).join(' | ');
  return joined || String((it && it.label) || '').trim();
}

/**
 * [공통 엔진] 제어실 모니터 사진 -> Gemini Vision 인식 및 항목 매칭 (즉시 모드 / 백그라운드 대기열 공용)
 */
function runGeminiOcrCore_(imageBase64, mimeType, targetItems, stoppedPolicy) {
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
    if (!apiKey) {
      return {
        success: false,
        needApiKey: true,
        retryable: false,
        error: 'Apps Script 프로젝트 설정(스크립트 속성)에 GEMINI_API_KEY가 등록되어 있지 않습니다.'
      };
    }

    if (!imageBase64) {
      return { success: false, retryable: false, error: '전송된 사진 데이터가 비어 있습니다.' };
    }
    if (!Array.isArray(targetItems) || targetItems.length === 0) {
      return { success: false, retryable: false, error: '매칭할 점검표 항목이 없습니다.' };
    }

    // [속도/정확도 최적화] 양호/불량 현장확인 드롭다운 항목 제외 + 짧은 숫자 번호(1..N) + 기준값 열 제외
    const ocrEligibleItems = targetItems.filter(function (it) {
      return !isPassFailDropdownItem_(it);
    });
    if (ocrEligibleItems.length === 0) {
      return { success: false, retryable: false, error: '사진으로 자동입력할 수치 점검 항목이 없습니다. (양호/불량 현장 확인 항목은 제외됩니다.)' };
    }
    const limitedItems = ocrEligibleItems.slice(0, 1200);
    const idToItem = {};
    const groupedLines = [];
    let lastBlockTitle = null;

    for (let idx = 0; idx < limitedItems.length; idx++) {
      const it = limitedItems[idx];
      const numId = idx + 1;
      const metaStr = buildOcrItemMetaLabel_(it);
      const optStr = Array.isArray(it.options) && it.options.length > 0 ? (' [' + it.options.join('/') + ']') : '';
      const blk = String(it.blockTitle || '').trim();
      if (blk && blk !== lastBlockTitle) {
        groupedLines.push('## ' + blk);
        lastBlockTitle = blk;
      }
      idToItem[numId] = { key: it.key, shortLabel: metaStr || it.label || '' };
      groupedLines.push(numId + ': ' + metaStr + optStr);
    }
    const itemLines = groupedLines.join('\n');

    let stoppedRule = '정지 중(0 rpm 등) 설비도 모니터에 숫자가 있으면 숫자 그대로 입력.';
    if (stoppedPolicy === 'skip') {
      stoppedRule = '정지 중(0 rpm 또는 전류 1A 미만) 설비는 제외하고 운전 중인 설비만 매칭.';
    } else if (stoppedPolicy === 'label') {
      stoppedRule = '정지 중(0 rpm 또는 전류 1A 미만) 설비는 "정지"(또는 유사 선택지)로 입력.';
    }

    const promptText = [
      '발전소 제어실 모니터 사진에서 수치/상태를 읽어 아래 [점검항목] 번호와 1:1 매칭하세요.',
      '규칙:',
      '1) 호기 일치 필수(#3 UNIT/3호기 사진은 3호기 항목만 매칭, 타 호기 절대 금지).',
      '2) 설비명·세부채널(SLP A~D, WIND TEMP U/V/W, TOP/BTM BRG, VIB X/Y, 전류, 전압 R/S/T 등) 정확히 1:1 매칭.',
      '3) 이미지에 표시된 숫자를 단위 환산 없이 그대로 입력(단위 문자만 제외, 소수점·음수 정확히 유지). kV→V, %→소수 등 임의 환산 절대 금지! 예: 화면이 21.5 kV면 "21.5", 99.4%면 "99.4" 그대로 입력.',
      '4) 항목명에 "(최고/최저)"가 있으면 반드시 "최고값/최저값" 형식(예: "72.5/61.2")으로 두 값을 모두 입력하고, "(R/L)" 등 "/"로 2개 값이 명시된 항목도 "값1/값2" 형식으로 모두 입력. 그 외 단일 통합 행만 해당 채널 최고값(MAX), U/V/W·R/S/T 분리 행은 각 상 개별 입력.',
      '5) 정지 설비: ' + stoppedRule,
      '6) 사진에 실제 표시되지 않은 정격·기준값(예: 22000, 480 등)을 추측·복사하지 말고, 사진에서 명확히 읽힌 항목만 반환.',
      '출력은 반드시 아래 초간결 JSON만 반환:',
      '{"t":"사진 호기/시스템명","m":[[번호,"값"],[번호,"값"]]}',
      '',
      '[점검항목]',
      itemLines
    ].join('\n');

    const startedAtMs = Date.now();
    const primaryModel = String(props.getProperty('GEMINI_MODEL') || 'gemini-3.5-flash-lite').trim();
    const baseContents = [
      {
        parts: [
          { text: promptText },
          {
            inline_data: {
              mime_type: mimeType,
              data: imageBase64
            }
          }
        ]
      }
    ];
    // [속도 핵심] 단순 숫자·글자 읽기(OCR)는 Gemini 3.x 내부 사고(Thinking)를 MINIMAL로 최소화해 응답 지연 대폭 단축
    const requestBodyLowThinking = {
      contents: baseContents,
      generationConfig: {
        temperature: 0,
        responseMimeType: 'application/json',
        thinkingConfig: {
          thinkingLevel: 'MINIMAL'
        }
      }
    };
    const requestBodyPlain = {
      contents: baseContents,
      generationConfig: {
        temperature: 0,
        responseMimeType: 'application/json'
      }
    };

    // 503/429 일시 혼잡 시 대기 재시도 없이 즉시 다음 고속 모델로 우회
    const candidateModels = getOcrCandidateModels_(apiKey, primaryModel);
    let statusCode = 0;
    let resText = '';
    let usedModel = primaryModel;
    const triedModels = [];

    for (let mIdx = 0; mIdx < candidateModels.length; mIdx++) {
      const mName = candidateModels[mIdx];
      triedModels.push(mName);
      const apiUrl = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(mName) + ':generateContent?key=' + encodeURIComponent(apiKey);

      let httpRes = UrlFetchApp.fetch(apiUrl, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(requestBodyLowThinking),
        muteHttpExceptions: true
      });
      statusCode = httpRes.getResponseCode();
      resText = httpRes.getContentText();
      usedModel = mName;

      // thinkingConfig 미지원 모델(HTTP 400)이면 즉시 thinkingConfig 제거 후 1회 재요청
      if (statusCode === 400 && /thinking/i.test(resText)) {
        httpRes = UrlFetchApp.fetch(apiUrl, {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify(requestBodyPlain),
          muteHttpExceptions: true
        });
        statusCode = httpRes.getResponseCode();
        resText = httpRes.getContentText();
      }

      if (statusCode >= 200 && statusCode < 300) {
        break;
      }
      if (statusCode === 503 || statusCode === 429 || statusCode === 500 || statusCode === 404) {
        continue; // 지연 없이 바로 다음 고속 모델로 우회
      }
      break;
    }

    if (statusCode < 200 || statusCode >= 300) {
      let errDetail = resText;
      try {
        const parsedErr = JSON.parse(resText);
        if (parsedErr && parsedErr.error && parsedErr.error.message) {
          errDetail = parsedErr.error.message;
        }
      } catch (e) {}
      return {
        success: false,
        retryable: (statusCode === 503 || statusCode === 429 || statusCode === 500),
        error: 'Gemini API 오류 (HTTP ' + statusCode + ', 시도: ' + triedModels.join(' → ') + '): ' + errDetail
      };
    }

    const geminiJson = JSON.parse(resText);
    const respParts = geminiJson &&
      geminiJson.candidates &&
      geminiJson.candidates[0] &&
      geminiJson.candidates[0].content &&
      Array.isArray(geminiJson.candidates[0].content.parts)
      ? geminiJson.candidates[0].content.parts
      : [];
    const answerParts = respParts.filter(function (p) { return p && !p.thought && typeof p.text === 'string'; });
    const rawText = answerParts.length > 0
      ? answerParts.map(function (p) { return p.text; }).join('\n').trim()
      : (respParts[0] && respParts[0].text ? String(respParts[0].text).trim() : '');

    if (!rawText) {
      return { success: false, retryable: true, error: 'AI 응답에서 인식 결과를 읽지 못했습니다.' };
    }

    // 혹시 코드블록(```json ... ```)이 섞여 들어온 경우 정리
    const cleanedJsonText = rawText.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
    const parsed = JSON.parse(cleanedJsonText);

    // 초간결 응답 {"t":"...", "m":[[번호,"값"], ...]} -> 기존 웹 호환 포맷으로 복원
    let rawMatches = [];
    if (Array.isArray(parsed.m)) {
      rawMatches = parsed.m;
    } else if (parsed.m && typeof parsed.m === 'object') {
      rawMatches = Object.keys(parsed.m).map(function (k) { return [k, parsed.m[k]]; });
    } else if (Array.isArray(parsed.matches)) {
      rawMatches = parsed.matches;
    }
    const safeMatches = [];
    const seenKey = {};
    for (let i = 0; i < rawMatches.length; i++) {
      const entry = rawMatches[i];
      let targetObj = null;
      let val = '';

      if (Array.isArray(entry) && entry.length >= 2) {
        const numId = parseInt(entry[0], 10);
        targetObj = idToItem[numId] || null;
        val = String(entry[1] === undefined || entry[1] === null ? '' : entry[1]).trim();
      } else if (entry && typeof entry === 'object') {
        const numId = parseInt(entry.id || entry.i || entry.key, 10);
        if (!isNaN(numId) && idToItem[numId]) {
          targetObj = idToItem[numId];
        }
        val = String(entry.value !== undefined ? entry.value : (entry.v !== undefined ? entry.v : '')).trim();
      }

      if (!targetObj || !targetObj.key || seenKey[targetObj.key] || val === '') continue;
      seenKey[targetObj.key] = true;
      safeMatches.push({
        key: targetObj.key,
        value: val,
        sourceLabel: val,
        confidence: 'high'
      });
    }

    const elapsedSec = ((Date.now() - startedAtMs) / 1000).toFixed(1);
    const detectedTitle = String(parsed.t || parsed.detectedTitle || '');
    const modelInfo = usedModel + ', ' + elapsedSec + '초' + (triedModels.length > 1 ? ', 우회 ' + (triedModels.length - 1) + '회' : '');
    return {
      success: true,
      model: usedModel,
      elapsedSec: Number(elapsedSec),
      detectedTitle: detectedTitle,
      detectedTime: String(parsed.detectedTime || ''),
      summary: (detectedTitle ? (detectedTitle + ' · ') : '') + '총 ' + safeMatches.length + '개 항목 인식 완료 (' + modelInfo + ')',
      matches: safeMatches
    };
  } catch (err) {
    return {
      success: false,
      retryable: true,
      error: '사진 인식 처리 중 오류: ' + err.toString()
    };
  }
}

/**
 * [신규] 드라이브 없이 숨김 시트(OCR_대기열)에 사진을 분할 임시저장하고 1~2초 내 즉시 응답
 * - 폰을 끄거나 웹을 닫아도 구글 서버 백그라운드 트리거(processOcrQueue)가 자동으로 인식·입력 후 임시 사진 삭제
 */
function getOrCreateOcrQueueSheet_(ss) {
  let qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
  if (!qSheet) {
    qSheet = ss.insertSheet(OCR_QUEUE_SHEET_NAME);
    qSheet.getRange(1, 1, 1, 12).setValues([[
      'jobId', 'createdAt', 'sheetName', 'sectionTitle', 'stoppedPolicy',
      'overwrite', 'dateLabel', 'status', 'summary', 'retryCount', 'mimeType', 'chunkCount'
    ]]);
    qSheet.hideSheet();
  } else if (!qSheet.isSheetHidden()) {
    qSheet.hideSheet();
  }
  return qSheet;
}

function handleEnqueueOcrPhoto(payload) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) {
    return jsonResponse({
      success: false,
      needApiKey: true,
      error: 'Apps Script 프로젝트 설정(스크립트 속성)에 GEMINI_API_KEY가 등록되어 있지 않습니다.'
    });
  }

  const imageBase64 = String(payload.imageBase64 || '').trim();
  if (!imageBase64) {
    return jsonResponse({ success: false, error: '전송된 사진 데이터가 비어 있습니다.' });
  }

  const sheetName = String(payload.sheetName || '').trim();
  const sectionTitle = String(payload.sectionTitle || 'ALL').trim() || 'ALL';
  const stoppedPolicy = String(payload.stoppedPolicy || 'numbers').trim() || 'numbers';
  const overwriteExisting = Boolean(payload.overwriteExisting);
  const dateLabel = String(payload.dateLabel || '').trim() || Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy년 M월 d일 HH:mm');
  const mimeType = String(payload.mimeType || 'image/jpeg').trim() || 'image/jpeg';
  const photoName = String(payload.photoName || '모니터 사진').trim();

  // 구글 시트 1셀 50,000자 제한을 피해 45,000자씩 안전 분할
  const chunks = [];
  for (let i = 0; i < imageBase64.length; i += OCR_CHUNK_SIZE) {
    chunks.push(imageBase64.substring(i, i + OCR_CHUNK_SIZE));
  }

  const lock = LockService.getScriptLock();
  let hasLock = false;
  let jobId = '';
  let triggerScheduled = false;

  try {
    hasLock = lock.tryLock(15000);
    if (!hasLock) {
      return jsonResponse({ success: false, error: '잠시 시트가 사용 중입니다. 2초 후 다시 시도해 주세요.' });
    }
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = getOrCreateOcrQueueSheet_(ss);

    const neededCols = 12 + chunks.length;
    if (qSheet.getMaxColumns() < neededCols) {
      qSheet.insertColumnsAfter(qSheet.getMaxColumns(), neededCols - qSheet.getMaxColumns());
    }

    const now = new Date();
    jobId = 'OCR_' + Utilities.formatDate(now, 'Asia/Seoul', 'yyyyMMdd_HHmmss') + '_' + Math.floor(Math.random() * 900 + 100);
    const createdAt = Utilities.formatDate(now, 'Asia/Seoul', 'MM/dd HH:mm:ss');

    const rowValues = [
      jobId,
      createdAt,
      sheetName,
      sectionTitle,
      stoppedPolicy,
      overwriteExisting ? 'TRUE' : 'FALSE',
      dateLabel,
      '대기중',
      photoName + ' (서버 자동 처리 대기)',
      0,
      mimeType,
      chunks.length
    ].concat(chunks);

    const targetRow = qSheet.getLastRow() + 1;
    const rowRange = qSheet.getRange(targetRow, 1, 1, rowValues.length);
    // Base64 청크가 '+' 또는 '='로 시작할 때 구글 시트가 수식(#ERROR!)으로 오인하지 않도록 텍스트 서식(@) 강제
    if (chunks.length > 0) {
      qSheet.getRange(targetRow, 13, 1, chunks.length).setNumberFormat('@');
    }
    rowRange.setValues([rowValues]);
    SpreadsheetApp.flush();

    triggerScheduled = scheduleOcrQueueWorker_(5000);
  } catch (err) {
    return jsonResponse({ success: false, error: '대기열 등록 중 오류: ' + err.toString() });
  } finally {
    if (hasLock) lock.releaseLock();
  }

  return jsonResponse({
    success: true,
    jobId: jobId,
    status: '대기중',
    triggerScheduled: triggerScheduled,
    message: triggerScheduled
      ? '사진 접수 완료! 이제 폰을 끄거나 웹을 닫으셔도 서버가 자동으로 시트에 입력합니다.'
      : '사진은 대기열에 저장되었으나 자동 트리거 예약에 실패했습니다. [지금 바로 처리]를 누르거나 트리거 권한을 확인해 주세요.'
  });
}

const OCR_WORKER_LOCK_KEY = 'OCR_QUEUE_WORKER_BUSY_V1';
const OCR_WORKER_META_PROP_KEY = 'OCR_QUEUE_WORKER_META_V1';

function parseOcrJobCreatedMs_(jobId) {
  const m = String(jobId || '').match(/^OCR_(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})/);
  if (!m) return 0;
  try {
    // KST(+09:00) 기준 밀리초 환산
    return Date.UTC(
      parseInt(m[1], 10),
      parseInt(m[2], 10) - 1,
      parseInt(m[3], 10),
      parseInt(m[4], 10) - 9,
      parseInt(m[5], 10),
      parseInt(m[6], 10)
    );
  } catch (e) {
    return 0;
  }
}

function readOcrWorkerLockInfo_() {
  try {
    const raw = CacheService.getScriptCache().get(OCR_WORKER_LOCK_KEY);
    if (!raw) return null;
    if (raw === '1') {
      return { running: true, startedAtMs: 0, updatedAtMs: 0, currentJobId: '' };
    }
    const parsed = JSON.parse(raw);
    return {
      running: true,
      startedAtMs: Number(parsed.startedAtMs || 0),
      updatedAtMs: Number(parsed.updatedAtMs || 0),
      currentJobId: String(parsed.currentJobId || '')
    };
  } catch (e) {
    return null;
  }
}

function readOcrWorkerMeta_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(OCR_WORKER_META_PROP_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function writeOcrWorkerMeta_(patch) {
  try {
    const props = PropertiesService.getScriptProperties();
    const cur = readOcrWorkerMeta_();
    const next = Object.assign({}, cur, patch || {});
    props.setProperty(OCR_WORKER_META_PROP_KEY, JSON.stringify(next));
  } catch (e) {}
}

function hasOcrQueueTrigger_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'processOcrQueue') {
        return true;
      }
    }
  } catch (e) {}
  return false;
}

function handleGetOcrQueueStatus(scope) {
  try {
    const scopeMode = String(scope || '').trim().toLowerCase(); // ''/'preventive' | 'work_order' | 'all'
    const nowMs = Date.now();
    const nowKst = Utilities.formatDate(new Date(nowMs), 'Asia/Seoul', 'MM/dd HH:mm:ss');
    const lockInfo = readOcrWorkerLockInfo_();
    const workerRunning = Boolean(lockInfo && lockInfo.running);
    const hasScheduledTrigger = hasOcrQueueTrigger_();
    const workerMeta = readOcrWorkerMeta_();

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (!qSheet || qSheet.getLastRow() <= 1) {
      return jsonResponse({
        success: true,
        pendingCount: 0,
        waitingCount: 0,
        processingCount: 0,
        completedCount: 0,
        errorCount: 0,
        stuckCount: 0,
        totalCount: 0,
        workerRunning: workerRunning,
        hasScheduledTrigger: hasScheduledTrigger,
        triggerDelayed: false,
        queueHealth: 'idle',
        serverNowMs: nowMs,
        serverNowKst: nowKst,
        lastWorkerRunAt: String(workerMeta.lastFinishedAt || workerMeta.lastStartedAt || ''),
        jobs: []
      });
    }

    const lastRow = qSheet.getLastRow();
    const startRow = Math.max(2, lastRow - 79); // 최근 최대 80건 전체 조회
    const numRows = lastRow - startRow + 1;
    const vals = qSheet.getRange(startRow, 1, numRows, 12).getDisplayValues();

    const triggerScheduledAtMs = Number(workerMeta.triggerScheduledAtMs || 0);
    const triggerDelayed = !workerRunning && hasScheduledTrigger && triggerScheduledAtMs > 0 && (nowMs - triggerScheduledAtMs > 120000);

    const jobs = [];
    let pendingCount = 0;
    let waitingCount = 0;
    let processingCount = 0;
    let completedCount = 0;
    let errorCount = 0;
    let stuckCount = 0;

    for (let i = vals.length - 1; i >= 0; i--) {
      const r = vals[i];
      if (!r[0]) continue;
      const jobId = String(r[0] || '').trim();
      const rowSec = String(r[3] || '').trim();
      const isWoRow = (rowSec === 'WORK_ORDER_AUTO' || jobId.indexOf('WO_') === 0);
      if (scopeMode === 'work_order' && !isWoRow) continue;
      if (scopeMode !== 'work_order' && scopeMode !== 'all' && isWoRow) continue;
      const st = String(r[7] || '').trim();
      const chunkCount = Number(r[11] || 0);
      const createdAtMs = parseOcrJobCreatedMs_(jobId);

      const isActiveWait = (st === '대기중' || st === '재시도대기');
      const isProcessing = (st === '처리중');
      if (isActiveWait || isProcessing) pendingCount++;
      if (isActiveWait) waitingCount++;
      if (isProcessing) processingCount++;
      if (st === '완료') completedCount++;
      if (st === '오류' || st === '취소됨') errorCount++;

      // 멈춤 판별:
      // 1) '처리중'인데 워커가 돌지 않거나 다른 작업을 처리 중인 경우
      // 2) '대기중/재시도대기'인데 워커도 안 돌고 예약 트리거도 없는(또는 2분 이상 지연된) 경우
      let isStuck = false;
      if (isProcessing) {
        if (!workerRunning || (lockInfo.currentJobId && lockInfo.currentJobId !== jobId)) {
          isStuck = true;
        }
      } else if (isActiveWait) {
        if (!workerRunning && (!hasScheduledTrigger || triggerDelayed)) {
          isStuck = true;
        }
      }
      if (isStuck) stuckCount++;

      jobs.push({
        jobId: jobId,
        createdAt: r[1],
        createdAtMs: createdAtMs,
        sheetName: r[2],
        sectionTitle: r[3],
        dateLabel: r[6],
        status: st,
        summary: r[8],
        retryCount: Number(r[9] || 0),
        hasChunks: chunkCount > 0,
        isStuck: isStuck
      });
    }

    let queueHealth = 'idle';
    if (pendingCount > 0) {
      if (workerRunning && stuckCount === 0) {
        queueHealth = 'running';
      } else if (stuckCount > 0 || (!workerRunning && !hasScheduledTrigger) || triggerDelayed) {
        queueHealth = 'stalled';
      } else if (hasScheduledTrigger) {
        queueHealth = 'scheduled';
      }
    }

    return jsonResponse({
      success: true,
      pendingCount: pendingCount,
      waitingCount: waitingCount,
      processingCount: processingCount,
      completedCount: completedCount,
      errorCount: errorCount,
      stuckCount: stuckCount,
      totalCount: jobs.length,
      workerRunning: workerRunning,
      activeWorkerJobId: lockInfo ? lockInfo.currentJobId : '',
      workerStartedAtMs: lockInfo ? lockInfo.startedAtMs : 0,
      hasScheduledTrigger: hasScheduledTrigger,
      triggerDelayed: triggerDelayed,
      queueHealth: queueHealth,
      serverNowMs: nowMs,
      serverNowKst: nowKst,
      lastWorkerRunAt: String(workerMeta.lastFinishedAt || workerMeta.lastStartedAt || ''),
      jobs: jobs
    });
  } catch (err) {
    return jsonResponse({ success: false, error: '대기열 조회 오류: ' + err.toString() });
  }
}

function handleRetryOcrJob(payload) {
  const targetJobId = String((payload && payload.jobId) || '').trim();
  if (!targetJobId) {
    return jsonResponse({ success: false, error: '재시도할 작업 ID가 비어 있습니다.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '시트가 사용 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (!qSheet || qSheet.getLastRow() <= 1) {
      return jsonResponse({ success: false, error: '대기열 시트가 비어 있습니다.' });
    }

    const lastRow = qSheet.getLastRow();
    const metaVals = qSheet.getRange(2, 1, lastRow - 1, 12).getValues();
    let foundRow = -1;
    let foundChunks = 0;
    for (let i = metaVals.length - 1; i >= 0; i--) {
      if (String(metaVals[i][0] || '').trim() === targetJobId) {
        foundRow = i + 2;
        foundChunks = Number(metaVals[i][11] || 0);
        break;
      }
    }

    if (foundRow < 0) {
      return jsonResponse({ success: false, error: '해당 작업을 찾지 못했습니다.' });
    }
    if (foundChunks <= 0) {
      return jsonResponse({ success: false, error: '임시 사진 데이터가 이미 정리되어 재시도할 수 없습니다. 사진을 다시 올려주세요.' });
    }

    qSheet.getRange(foundRow, 8, 1, 3).setValues([['대기중', '수동 재시도 요청됨 (서버 처리 대기)', 0]]);
    SpreadsheetApp.flush();
    scheduleOcrQueueWorker_(2000);
  } catch (err) {
    return jsonResponse({ success: false, error: '재시도 등록 오류: ' + err.toString() });
  } finally {
    lock.releaseLock();
  }

  return handleGetOcrQueueStatus(payload && payload.scope ? payload.scope : '');
}

function handleCancelOcrJob(payload) {
  const targetJobId = String((payload && payload.jobId) || '').trim();
  const scope = (payload && payload.scope) ? String(payload.scope) : '';
  if (!targetJobId) {
    return jsonResponse({ success: false, error: '취소할 작업 ID가 비어 있습니다.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '시트가 사용 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (!qSheet || qSheet.getLastRow() <= 1) {
      return handleGetOcrQueueStatus(scope);
    }

    const lastRow = qSheet.getLastRow();
    const metaVals = qSheet.getRange(2, 1, lastRow - 1, 12).getValues();
    for (let i = metaVals.length - 1; i >= 0; i--) {
      if (String(metaVals[i][0] || '').trim() === targetJobId) {
        const rowNum = i + 2;
        const chunkCount = Number(metaVals[i][11] || 0);
        qSheet.getRange(rowNum, 8, 1, 2).setValues([['취소됨', '사용자 요청으로 취소됨']]);
        if (chunkCount > 0) {
          qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
          qSheet.getRange(rowNum, 12).setValue(0);
        }
        SpreadsheetApp.flush();
        break;
      }
    }
  } catch (err) {
    return jsonResponse({ success: false, error: '작업 취소 오류: ' + err.toString() });
  } finally {
    lock.releaseLock();
  }

  return handleGetOcrQueueStatus(scope);
}

function handleClearFinishedOcrJobs(scope) {
  const scopeMode = String(scope || '').trim().toLowerCase();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '시트가 사용 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (qSheet && qSheet.getLastRow() > 1) {
      const lastRow = qSheet.getLastRow();
      const rowsMeta = qSheet.getRange(2, 1, lastRow - 1, 8).getValues();
      // 아래 행부터 역순 삭제해야 행 번호가 밀리지 않음
      for (let i = rowsMeta.length - 1; i >= 0; i--) {
        const jId = String(rowsMeta[i][0] || '').trim();
        const sec = String(rowsMeta[i][3] || '').trim();
        const isWoRow = (sec === 'WORK_ORDER_AUTO' || jId.indexOf('WO_') === 0);
        if (scopeMode === 'work_order' && !isWoRow) continue;
        if (scopeMode !== 'work_order' && scopeMode !== 'all' && isWoRow) continue;
        const st = String(rowsMeta[i][7] || '').trim();
        if (st === '완료' || st === '오류' || st === '취소됨') {
          qSheet.deleteRow(i + 2);
        }
      }
      SpreadsheetApp.flush();
    }
  } catch (err) {
    return jsonResponse({ success: false, error: '완료 로그 정리 오류: ' + err.toString() });
  } finally {
    lock.releaseLock();
  }

  return handleGetOcrQueueStatus(scopeMode);
}

function clearOcrQueueTriggers_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'processOcrQueue') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    writeOcrWorkerMeta_({ triggerScheduledAtMs: 0 });
  } catch (e) {}
}

function scheduleOcrQueueWorker_(delayMs) {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const meta = readOcrWorkerMeta_();
    const prevScheduledMs = Number(meta.triggerScheduledAtMs || 0);
    const isPrevTriggerStale = prevScheduledMs > 0 && (Date.now() - prevScheduledMs > 120000);

    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'processOcrQueue') {
        if (!isPrevTriggerStale) {
          return true; // 정상 예약된 워커가 이미 있음
        }
        ScriptApp.deleteTrigger(triggers[i]); // 2분 넘게 안 돈 좀비 트리거 정리 후 재예약
      }
    }
    ScriptApp.newTrigger('processOcrQueue')
      .timeBased()
      .after(Math.max(1000, delayMs || 5000))
      .create();
    writeOcrWorkerMeta_({ triggerScheduledAtMs: Date.now() });
    return true;
  } catch (e) {
    Logger.log('scheduleOcrQueueWorker_ error: ' + e.toString());
    return false;
  }
}

/**
 * [백그라운드 자동 워커] 구글 서버에서 자동 실행되어 OCR_대기열 사진을 인식 -> 시트 E:F열 자동 입력 -> 임시 사진 삭제
 * - Gemini 호출 중에는 ScriptLock을 잡지 않아, 사용자가 연속으로 사진을 올리거나 시트를 저장해도 절대 충돌/지연되지 않음!
 * - 이전 실행이 타임아웃으로 중단되어 '처리중'으로 멈춘 항목도 자동으로 복구해 이어서 처리합니다.
 */
function processOcrQueue(forceRecover) {
  const cache = CacheService.getScriptCache();
  const existingLock = readOcrWorkerLockInfo_();
  if (existingLock && existingLock.running && !forceRecover) {
    return; // 다른 백그라운드 워커가 이미 처리 중
  }

  const workerStartMs = Date.now();
  const putWorkerHeartbeat = function (jobId) {
    cache.put(OCR_WORKER_LOCK_KEY, JSON.stringify({
      startedAtMs: workerStartMs,
      updatedAtMs: Date.now(),
      currentJobId: String(jobId || '')
    }), 240);
  };

  putWorkerHeartbeat('');
  writeOcrWorkerMeta_({
    lastStartedAt: Utilities.formatDate(new Date(workerStartMs), 'Asia/Seoul', 'MM/dd HH:mm:ss'),
    triggerScheduledAtMs: 0
  });

  clearOcrQueueTriggers_();
  let needRescheduleDelay = 0;

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (!qSheet || qSheet.getLastRow() <= 1) return;

    const lastRow = qSheet.getLastRow();
    const metaVals = qSheet.getRange(2, 1, lastRow - 1, 12).getValues();

    for (let i = 0; i < metaVals.length; i++) {
      const rowNum = i + 2;
      const jobId = String(metaVals[i][0] || '').trim();
      const status = String(metaVals[i][7] || '').trim();
      const retryCount = Number(metaVals[i][9] || 0);

      // '처리중' 상태로 남아있는 행은 이전 워커가 비정상 종료된 고아 작업이므로 자동 복구 처리
      const isRunnable = (status === '대기중' || status === '재시도대기' || status === '처리중');
      if (!isRunnable) {
        continue;
      }

      // 실행 시간 4분 초과 방지 (남은 사진이 있으면 10초 뒤 새 실행으로 안전 이어받기)
      if (Date.now() - workerStartMs > 230000) {
        needRescheduleDelay = 10000;
        break;
      }

      const sheetName = String(metaVals[i][2] || '').trim();
      const sectionTitle = String(metaVals[i][3] || 'ALL').trim() || 'ALL';
      const stoppedPolicy = String(metaVals[i][4] || 'numbers').trim() || 'numbers';
      const overwriteExisting = String(metaVals[i][5] || '').toUpperCase() === 'TRUE';
      const dateLabel = String(metaVals[i][6] || '').trim() || Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy년 M월 d일 HH:mm');
      const mimeType = String(metaVals[i][10] || 'image/jpeg').trim() || 'image/jpeg';
      const chunkCount = Number(metaVals[i][11] || 0);

      putWorkerHeartbeat(jobId);
      const startSummary = status === '처리중' ? '멈춤 복구 후 AI 사진 분석 중...' : 'AI 사진 분석 중...';
      qSheet.getRange(rowNum, 8, 1, 2).setValues([['처리중', startSummary]]);
      SpreadsheetApp.flush();

      try {
        if (chunkCount <= 0) {
          qSheet.getRange(rowNum, 8, 1, 2).setValues([['오류', '임시 사진 데이터가 비어 있어 처리할 수 없습니다. 사진을 다시 올려주세요.']]);
          continue;
        }

        const chunkRow = qSheet.getRange(rowNum, 13, 1, chunkCount).getValues()[0];
        const imageBase64 = chunkRow.map(function (c) { return String(c || ''); }).join('');

        // [작업지시서 백그라운드 자동 등록 분기] 예방점검 시트를 건드리지 않고 해당 과 작업지시서 GAS로 직접 등록
        const isWorkOrderJob = (sectionTitle === 'WORK_ORDER_AUTO' || mimeType === 'application/wo-photo-json');
        if (isWorkOrderJob) {
          const woRes = runWorkOrderQueueJobCore_(imageBase64);
          if (woRes && woRes.success) {
            qSheet.getRange(rowNum, 8, 1, 2).setValues([['완료', woRes.summary || '작업지시서 자동등록 완료']]);
            qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
            qSheet.getRange(rowNum, 12).setValue(0);
            SpreadsheetApp.flush();
          } else {
            const nextRetryWo = retryCount + 1;
            const canRetryWo = Boolean(woRes && woRes.retryable) && nextRetryWo < 5;
            const errMsgWo = (woRes && woRes.error) ? String(woRes.error).substring(0, 220) : '작업지시서 자동등록 실패';
            if (canRetryWo) {
              qSheet.getRange(rowNum, 8, 1, 3).setValues([['재시도대기', '자동 재시도 예정 (' + nextRetryWo + '/5): ' + errMsgWo, nextRetryWo]]);
              if (!needRescheduleDelay || needRescheduleDelay > 60000) needRescheduleDelay = 60000;
            } else {
              qSheet.getRange(rowNum, 8, 1, 3).setValues([['오류', errMsgWo, nextRetryWo]]);
              qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
              qSheet.getRange(rowNum, 12).setValue(0);
            }
            SpreadsheetApp.flush();
          }
          continue;
        }

        const targetSheet = (sheetName && ss.getSheetByName(sheetName)) || ss.getSheets().filter(function (s) {
          return !s.isSheetHidden() && s.getName() !== '점검이력_DB' && s.getName() !== OCR_QUEUE_SHEET_NAME && s.getName() !== REVIEW_LOG_SHEET_NAME;
        })[0];

        if (!targetSheet) {
          qSheet.getRange(rowNum, 8, 1, 2).setValues([['오류', '대상 시트(' + sheetName + ')를 찾지 못했습니다.']]);
          qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
          qSheet.getRange(rowNum, 12).setValue(0);
          continue;
        }

        const isEpJob = (sectionTitle === 'EP_SMPS_BATCH' || mimeType === 'application/ep-batch-json');
        const parsed = parseInspectionSheet(targetSheet);
        let candidateItems = parsed.items || [];
        if (!isEpJob && sectionTitle && sectionTitle !== 'ALL') {
          const filtered = candidateItems.filter(function (it) {
            return (it.sectionTitle || it.blockTitle) === sectionTitle;
          });
          if (filtered.length > 0) candidateItems = filtered;
        }

        // Gemini 호출은 Lock 없이 실행 (사용자의 추가 사진 접수/시트 저장과 충돌 없음)
        const ocrResult = isEpJob
          ? runEpQueueBatchCore_(imageBase64, targetSheet, parsed, stoppedPolicy === 'ep_init')
          : runGeminiOcrCore_(imageBase64, mimeType, candidateItems, stoppedPolicy);

        if (ocrResult && ocrResult.success) {
          const matchedCount = Array.isArray(ocrResult.matches) ? ocrResult.matches.length : 0;
          const writeLock = LockService.getScriptLock();
          const gotWriteLock = writeLock.tryLock(10000);
          let writeStats = { writtenCount: 0, skippedCount: 0, invalidSkippedCount: 0 };
          try {
            writeStats = writeOcrMatchesToSheet_(targetSheet, parsed, ocrResult.matches || [], dateLabel, overwriteExisting, isEpJob);
          } finally {
            if (gotWriteLock) writeLock.releaseLock();
          }
          const titlePrefix = ocrResult.detectedTitle ? (ocrResult.detectedTitle + ' · ') : '';
          const skipNote = writeStats.skippedCount > 0 ? (' (기존값 ' + writeStats.skippedCount + '건 유지)') : '';
          const diagNote = (writeStats.writtenCount === 0 && writeStats.skippedCount === 0)
            ? (' [대상 ' + candidateItems.length + '항목 중 매칭 ' + matchedCount + '건]')
            : '';
          const doneSummary = titlePrefix + writeStats.writtenCount + '건 자동입력 완료' + skipNote + diagNote + ' (' + ocrResult.model + ', ' + ocrResult.elapsedSec + '초)';

          qSheet.getRange(rowNum, 8, 1, 2).setValues([['완료', doneSummary]]);
          // 처리 완료 즉시 임시 사진 데이터 삭제 (시트 용량 깔끔하게 유지)
          qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
          qSheet.getRange(rowNum, 12).setValue(0);
          SpreadsheetApp.flush();
        } else {
          const nextRetry = retryCount + 1;
          const canRetry = Boolean(ocrResult && ocrResult.retryable) && nextRetry < 5;
          const errMsg = (ocrResult && ocrResult.error) ? String(ocrResult.error).substring(0, 220) : '인식 실패';
          if (canRetry) {
            qSheet.getRange(rowNum, 8, 1, 3).setValues([['재시도대기', '자동 재시도 예정 (' + nextRetry + '/5): ' + errMsg, nextRetry]]);
            if (!needRescheduleDelay || needRescheduleDelay > 60000) needRescheduleDelay = 60000;
          } else {
            qSheet.getRange(rowNum, 8, 1, 3).setValues([['오류', errMsg, nextRetry]]);
            qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
            qSheet.getRange(rowNum, 12).setValue(0);
          }
          SpreadsheetApp.flush();
        }
      } catch (jobErr) {
        // 개별 작업 예외 시 전체 워커가 죽거나 '처리중'에 멈추지 않도록 안전하게 오류 기록 후 다음 사진 진행
        const safeErr = ('처리 중 오류: ' + jobErr.toString()).substring(0, 220);
        qSheet.getRange(rowNum, 8, 1, 2).setValues([['오류', safeErr]]);
        SpreadsheetApp.flush();
      }
    }

    // 처리 도중 새로 접수된 '대기중' 행이 있는지 확인
    const latestLastRow = qSheet.getLastRow();
    if (latestLastRow > lastRow) {
      needRescheduleDelay = 5000;
    }

    // 오래된 완료/오류/취소 로그 정리 (최근 80건만 유지)
    if (latestLastRow > 101) {
      const checkCount = latestLastRow - 81;
      const oldStatuses = qSheet.getRange(2, 8, checkCount, 1).getValues();
      let deletableTopRows = 0;
      for (let k = 0; k < oldStatuses.length; k++) {
        const st = String(oldStatuses[k][0] || '').trim();
        if (st === '완료' || st === '오류' || st === '취소됨') deletableTopRows++;
        else break;
      }
      if (deletableTopRows > 0) {
        qSheet.deleteRows(2, deletableTopRows);
      }
    }
  } finally {
    cache.remove(OCR_WORKER_LOCK_KEY);
    writeOcrWorkerMeta_({
      lastFinishedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM/dd HH:mm:ss')
    });
    if (needRescheduleDelay > 0) {
      scheduleOcrQueueWorker_(needRescheduleDelay);
    }
  }
}

/**
 * OCR 매칭 결과를 예방점검 시트의 현재 입력칸(E:F열)에 안전하게 기록
 */
function writeOcrMatchesToSheet_(sheet, parsed, matches, dateLabel, overwriteExisting, allowDropdownValues) {
  if (!parsed || !parsed.blocks || parsed.blocks.length === 0 || !Array.isArray(matches) || matches.length === 0) {
    return { writtenCount: 0, skippedCount: 0 };
  }

  const blockById = {};
  for (let b = 0; b < parsed.blocks.length; b++) {
    blockById[parsed.blocks[b].id] = parsed.blocks[b];
  }
  const itemByKey = {};
  for (let i = 0; i < parsed.items.length; i++) {
    itemByKey[parsed.items[i].key] = parsed.items[i];
  }

  const targetColByBlockId = {};
  const writtenBlockIds = {};
  let writtenCount = 0;
  let skippedCount = 0;
  let invalidSkippedCount = 0;

  for (let i = 0; i < matches.length; i++) {
    const m = matches[i];
    const item = m && m.key ? itemByKey[m.key] : null;
    if (!item) continue;

    // 1. 양호/불량(현장 확인) 드롭다운 항목은 일반 OCR 자동입력 제외 (EP 전용 프리셋/PNL 연동 시에만 허용)
    if (!allowDropdownValues && isPassFailDropdownItem_(item)) {
      invalidSkippedCount++;
      continue;
    }

    // 2. 그 외 드롭다운(Auto/Manual/선택 등)은 허용 목록과 정확히 일치할 때만 입력
    let valueToWrite = String(m.value === undefined || m.value === null ? '' : m.value).trim();
    if (valueToWrite === '') continue;
    if (Array.isArray(item.options) && item.options.length > 0) {
      const lowerVal = valueToWrite.toLowerCase();
      let matchedOpt = '';
      for (let oi = 0; oi < item.options.length; oi++) {
        if (String(item.options[oi] || '').trim().toLowerCase() === lowerVal) {
          matchedOpt = String(item.options[oi]).trim();
          break;
        }
      }
      if (!matchedOpt) {
        invalidSkippedCount++;
        continue;
      }
      valueToWrite = matchedOpt;
    }

    const blk = blockById[item.blockId];
    if (!blk) continue;

    let activePair = targetColByBlockId[blk.id];
    if (!activePair) {
      activePair = blk.dates && blk.dates.length > 0 ? blk.dates[0] : null;
      if (!activePair) {
        activePair = createFirstDateColumnPairForBlock(sheet, blk, dateLabel);
      }
      targetColByBlockId[blk.id] = activePair;
    }

    const cell = sheet.getRange(item.row, activePair.valCol);
    if (!overwriteExisting) {
      const existingVal = String(cell.getDisplayValue() || '').trim();
      if (existingVal !== '') {
        skippedCount++;
        continue;
      }
    }

    try {
      cell.setValue(valueToWrite);
      writtenBlockIds[blk.id] = true;
      writtenCount++;
    } catch (cellErr) {
      // 시트 데이터 유효성 규칙 위반 등 개별 셀 오류 시 전체 작업을 중단하지 않고 안전 건너뜀
      Logger.log('writeOcrMatchesToSheet_ cell skip (row ' + item.row + '): ' + cellErr.toString());
      invalidSkippedCount++;
    }
  }

  // 실제 값이 1건 이상 입력된 블록의 날짜 헤더(예: E1, E46)만 갱신
  if (writtenCount > 0) {
    const touchedIds = Object.keys(writtenBlockIds);
    for (let t = 0; t < touchedIds.length; t++) {
      const blk = blockById[touchedIds[t]];
      const pair = targetColByBlockId[touchedIds[t]];
      if (blk && pair) {
        sheet.getRange(blk.dateHeaderRow, pair.valCol).setNumberFormat('@').setValue(dateLabel);
      }
    }
    SpreadsheetApp.flush();
  }

  return { writtenCount: writtenCount, skippedCount: skippedCount, invalidSkippedCount: invalidSkippedCount };
}

/**
 * 현재 API 키에서 사용 가능한 대체 Flash/Lite 모델 목록을 동적으로 조회 (6시간 캐시)
 */
function getOcrCandidateModels_(apiKey, primaryModel) {
  const result = [];
  const addUnique = function (name) {
    if (name && result.indexOf(name) === -1) result.push(name);
  };
  addUnique(primaryModel);
  // 무료 티어 지원 고속 비전 모델 우선 순위
  [
    'gemini-3.5-flash-lite',
    'gemini-3.6-flash',
    'gemini-4-hydrogen',
    'gemini-3.1-flash-lite',
    'gemini-3.8-flash'
  ].forEach(addUnique);

  try {
    const cache = CacheService.getScriptCache();
    let cachedList = cache.get('OCR_ALT_MODELS_V3');
    let altModels = [];

    if (cachedList) {
      altModels = JSON.parse(cachedList);
    } else {
      const listUrl = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(apiKey);
      const res = UrlFetchApp.fetch(listUrl, { method: 'get', muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        const data = JSON.parse(res.getContentText());
        const models = Array.isArray(data.models) ? data.models : [];
        models.forEach(function (m) {
          const methods = Array.isArray(m.supportedGenerationMethods) ? m.supportedGenerationMethods : [];
          if (methods.indexOf('generateContent') === -1) return;
          const shortName = String(m.name || '').replace(/^models\//, '');
          if (!shortName) return;
          // 무료 티어 지원 Flash / Lite / Hydrogen 계열만 포함 (유료 전용 omni/pro/carbon/neon/argon 제외)
          const isAllowedFamily =
            shortName.indexOf('flash') !== -1 ||
            shortName.indexOf('lite') !== -1 ||
            shortName.indexOf('hydrogen') !== -1;
          const isExcluded =
            shortName.indexOf('omni') !== -1 ||
            shortName.indexOf('tts') !== -1 ||
            shortName.indexOf('audio') !== -1 ||
            shortName.indexOf('image') !== -1 ||
            shortName.indexOf('embedding') !== -1 ||
            shortName.indexOf('robotics') !== -1 ||
            shortName.indexOf('decision') !== -1;
          if (shortName.indexOf('gemini') !== -1 && isAllowedFamily && !isExcluded) {
            altModels.push(shortName);
          }
        });
        altModels.sort().reverse();
        cache.put('OCR_ALT_MODELS_V3', JSON.stringify(altModels.slice(0, 6)), 21600);
      }
    }

    for (let i = 0; i < altModels.length; i++) {
      addUnique(altModels[i]);
      if (result.length >= 6) break;
    }
  } catch (e) {}
  return result;
}

/**
 * [신규] 브러쉬 교체 페이지에서 등록한 위치들을
 * 터빈전기(주간) 시트 -> 3호기/4호기 발전기 주간 점검표 -> 5번 항목 '점검내용(F열)'에 간결하게 자동 기입합니다.
 * - 점검값(E열, 양호/불량 드롭다운) 및 날짜 헤더는 건드리지 않습니다.
 * - 같은 주에 이미 기입된 위치가 있으면 쉼표(, )로 깔끔하게 누적(중복 위치 자동 제외)합니다.
 */
function handleSyncBrushReplacement(payload) {
  const rawUnit = String((payload && payload.unit) || '').trim();
  const unitMatch = rawUnit.match(/([34])/);
  if (!unitMatch) {
    return jsonResponse({ success: false, error: '유효한 호기(3호기/4호기) 정보가 없습니다: ' + rawUnit });
  }
  const unitNum = unitMatch[1];

  const rawLocations = Array.isArray(payload && payload.locations) ? payload.locations : [];
  const cleanLocations = [];
  const seenIncoming = {};
  for (let i = 0; i < rawLocations.length; i++) {
    const loc = String(rawLocations[i] || '').trim();
    if (!loc) continue;
    const upper = loc.toUpperCase();
    if (seenIncoming[upper]) continue;
    seenIncoming[upper] = true;
    cleanLocations.push(loc);
  }
  if (cleanLocations.length === 0) {
    return jsonResponse({ success: false, error: '기입할 브러쉬 위치 목록이 비어 있습니다.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const sheets = ss.getSheets().filter(function (s) {
      const name = s.getName();
      return !s.isSheetHidden() && name !== '점검이력_DB' && name !== OCR_QUEUE_SHEET_NAME && name !== REVIEW_LOG_SHEET_NAME;
    });

    // 1. 주간 시트 후보 정렬 (터빈전기+주간 최우선 -> 터빈+주간 -> 발전기+주간 -> 기타 주간)
    const scoredSheets = [];
    for (let i = 0; i < sheets.length; i++) {
      const s = sheets[i];
      const normName = String(s.getName() || '').replace(/\s+/g, '');
      let priority = 0;
      if (normName.indexOf('터빈전기') !== -1 && normName.indexOf('주간') !== -1) priority = 40;
      else if (normName.indexOf('터빈') !== -1 && normName.indexOf('주간') !== -1) priority = 30;
      else if (normName.indexOf('발전기') !== -1 && normName.indexOf('주간') !== -1) priority = 20;
      else if (normName.indexOf('주간') !== -1) priority = 10;
      if (priority > 0) {
        scoredSheets.push({ sheet: s, priority: priority });
      }
    }
    scoredSheets.sort(function (a, b) { return b.priority - a.priority; });

    if (scoredSheets.length === 0) {
      return jsonResponse({ success: false, error: '주간 예방점검 시트를 찾지 못했습니다.' });
    }

    // 2. 모든 주간 시트/블록 중 [호기 일치 + Brush/마모(교체) 5번 항목] 최고 점수 대상 탐색
    //    (같은 시트 앞쪽의 비상발전기·보조설비 블록을 잘못 선택하는 문제 원천 차단)
    const unitToken = unitNum + '호기';
    const otherUnitNum = unitNum === '3' ? '4' : '3';
    const otherUnitToken = otherUnitNum + '호기';

    let bestMatch = null;

    for (let si = 0; si < scoredSheets.length; si++) {
      const candSheet = scoredSheets[si].sheet;
      const sheetBonus = scoredSheets[si].priority;
      const parsed = parseInspectionSheet(candSheet);
      if (!parsed.blocks || parsed.blocks.length === 0) continue;

      for (let b = 0; b < parsed.blocks.length; b++) {
        const blk = parsed.blocks[b];
        const tNorm = String(blk.title || '').replace(/\s+/g, '');
        const hasTargetUnit = tNorm.indexOf(unitToken) !== -1 || tNorm.indexOf('#' + unitNum) !== -1;
        const hasOtherUnit = tNorm.indexOf(otherUnitToken) !== -1 || tNorm.indexOf('#' + otherUnitNum) !== -1;

        // 호기가 전혀 없거나 다른 호기 전용 블록은 제외
        if (!hasTargetUnit) continue;
        if (hasOtherUnit && tNorm.indexOf(unitToken) === -1) continue;

        let noColIdx = 0;
        if (Array.isArray(blk.metaHeaders)) {
          for (let h = 0; h < blk.metaHeaders.length; h++) {
            const hdr = String(blk.metaHeaders[h] || '').replace(/\s+/g, '').toLowerCase();
            if (hdr === 'no' || hdr === 'no.' || hdr === '번호' || hdr === '순번' || hdr === '항목번호') {
              noColIdx = h;
              break;
            }
          }
        }

        const blockItems = parsed.items.filter(function (it) { return it.blockId === blk.id; });
        if (blockItems.length === 0) continue;

        let blockHasBrush = false;
        let bestItemInBlock = null;
        let bestItemScore = -1;

        for (let i = 0; i < blockItems.length; i++) {
          const it = blockItems[i];
          const rawNo = String((it.meta && it.meta[noColIdx]) || '').trim();
          const normNo = rawNo.replace(/[\s.번()\-]/g, '').replace(/^0+/, '');
          const isNo5 = normNo === '5';
          const joined = (it.meta || []).join(' ').toLowerCase();
          const hasBrushWord = /브러쉬|브러시|brush/.test(joined);
          const hasWearReplaceWord = /마모|교체/.test(joined);

          if (hasBrushWord) blockHasBrush = true;

          let itemScore = 0;
          if (isNo5 && hasBrushWord && hasWearReplaceWord) itemScore = 200; // 완벽 일치 (5번 Brush 마모(교체))
          else if (hasBrushWord && hasWearReplaceWord) itemScore = 170;     // 번호가 밀려도 Brush 마모(교체) 일치
          else if (isNo5 && hasBrushWord) itemScore = 150;
          else if (hasBrushWord) itemScore = 110;
          else if (isNo5) itemScore = 40;

          if (itemScore > bestItemScore) {
            bestItemScore = itemScore;
            bestItemInBlock = it;
          }
        }

        if (!bestItemInBlock || bestItemScore <= 0) continue;

        let totalScore = bestItemScore + sheetBonus;
        if (tNorm.indexOf('발전기') !== -1) totalScore += 60;
        if (tNorm.indexOf('주간') !== -1) totalScore += 20;
        if (blockHasBrush) totalScore += 80;
        if (tNorm.indexOf('비상') !== -1 || tNorm.indexOf('디젤') !== -1) totalScore -= 120;
        if (hasOtherUnit) totalScore -= 50;

        if (!bestMatch || totalScore > bestMatch.score) {
          bestMatch = {
            score: totalScore,
            sheet: candSheet,
            block: blk,
            item: bestItemInBlock
          };
        }
      }

      // 터빈전기(주간)에서 완벽 일치(Brush + 마모/교체 + 발전기)를 찾았으면 다른 시트까지 스캔하지 않고 즉시 종료
      if (bestMatch && bestMatch.score >= 350) {
        break;
      }
    }

    if (!bestMatch) {
      return jsonResponse({ success: false, error: unitToken + ' 발전기 주간점검 5번(Brush) 항목을 찾지 못했습니다.' });
    }

    const targetSheet = bestMatch.sheet;
    const targetBlock = bestMatch.block;
    const targetItem = bestMatch.item;

    // 4. 점검내용(F열)만 위치 간결 누적 (점검값 E열 및 날짜 헤더는 그대로 유지)
    const activePair = targetBlock.dates && targetBlock.dates.length > 0 ? targetBlock.dates[0] : null;
    const noteCol = (activePair && activePair.noteCol)
      ? activePair.noteCol
      : ((activePair ? activePair.valCol : (targetBlock.firstValCol || 5)) + 1);

    const noteRange = targetSheet.getRange(targetItem.row, noteCol);
    const existingText = String(noteRange.getDisplayValue() || '').trim();

    const existingTokens = {};
    if (existingText) {
      existingText.split(/[,\n]+/).forEach(function (tok) {
        const t = String(tok || '').trim().toUpperCase();
        if (t) existingTokens[t] = true;
      });
    }

    const toAdd = cleanLocations.filter(function (loc) {
      return !existingTokens[loc.toUpperCase()];
    });

    let nextText = existingText;
    if (toAdd.length > 0) {
      nextText = existingText ? (existingText + ', ' + toAdd.join(', ')) : toAdd.join(', ');
      noteRange.setValue(nextText);
      SpreadsheetApp.flush();
    }

    return jsonResponse({
      success: true,
      sheetName: targetSheet.getName(),
      blockTitle: targetBlock.title,
      row: targetItem.row,
      itemLabel: targetItem.label,
      noteValue: nextText,
      addedLocations: toAdd
    });
  } catch (err) {
    return jsonResponse({
      success: false,
      error: err.toString(),
      stack: err.stack || ''
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * =========================================================================
 * [신규] 관리자 종합 검토 확인 기록 (검토확인_이력 시트)
 * =========================================================================
 */
function getOrCreateReviewLogSheet_(ss) {
  let sheet = ss.getSheetByName(REVIEW_LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(REVIEW_LOG_SHEET_NAME);
    const headers = [
      '확인일시', '시트명', '파트', '주기', '확인자',
      '진행률', '완료/전체', '이상건수', '메모건수', '검토의견', '기간키'
    ];
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setBackground('#1e293b')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readReviewLogs_(ss, filterSheetName) {
  const sheet = ss.getSheetByName(REVIEW_LOG_SHEET_NAME);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const vals = sheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
  const filterNorm = String(filterSheetName || '').trim();
  const logs = [];

  for (let i = vals.length - 1; i >= 0; i--) {
    const r = vals[i];
    const rowSheet = String(r[1] || '').trim();
    if (!r[0] && !rowSheet) continue;
    if (filterNorm && rowSheet !== filterNorm) continue;
    logs.push({
      confirmedAt: String(r[0] || '').trim(),
      sheetName: rowSheet,
      partLabel: String(r[2] || '').trim(),
      cycleLabel: String(r[3] || '').trim(),
      reviewerName: String(r[4] || '').trim(),
      progressText: String(r[5] || '').trim(),
      doneTotalText: String(r[6] || '').trim(),
      issueCount: Number(r[7] || 0) || 0,
      noteCount: Number(r[8] || 0) || 0,
      comment: String(r[9] || '').trim(),
      periodKey: String(r[10] || '').trim()
    });
    if (logs.length >= 300) break;
  }
  return logs;
}

function handleGetReviewLogs(sheetName) {
  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const logs = readReviewLogs_(ss, sheetName);
    return jsonResponse({
      success: true,
      sheetName: String(sheetName || '').trim(),
      logs: logs
    });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  }
}

function handleSubmitReviewConfirm(payload) {
  const sheetName = String((payload && payload.sheetName) || '').trim();
  const reviewerName = String((payload && payload.reviewerName) || '').trim();
  if (!sheetName) {
    return jsonResponse({ success: false, error: '검토 대상 시트명이 비어 있습니다.' });
  }
  if (!reviewerName) {
    return jsonResponse({ success: false, error: '확인자 이름을 입력해 주세요.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const logSheet = getOrCreateReviewLogSheet_(ss);
    const nowText = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const partLabel = String((payload && payload.partLabel) || '').trim();
    const cycleLabel = String((payload && payload.cycleLabel) || '').trim();
    const progressText = String((payload && payload.progressText) || '').trim();
    const doneTotalText = String((payload && payload.doneTotalText) || '').trim();
    const issueCount = Number((payload && payload.issueCount) || 0) || 0;
    const noteCount = Number((payload && payload.noteCount) || 0) || 0;
    const comment = String((payload && payload.comment) || '').trim();
    const periodKey = String((payload && payload.periodKey) || '').trim();

    const rowData = [
      nowText,
      sheetName,
      partLabel,
      cycleLabel,
      reviewerName,
      progressText,
      doneTotalText,
      issueCount,
      noteCount,
      comment,
      periodKey
    ];
    const nextRow = logSheet.getLastRow() + 1;
    const targetRange = logSheet.getRange(nextRow, 1, 1, rowData.length);
    targetRange.setNumberFormat('@');
    targetRange.setValues([rowData]);
    SpreadsheetApp.flush();

    const logs = readReviewLogs_(ss, sheetName);
    return jsonResponse({
      success: true,
      record: {
        confirmedAt: nowText,
        sheetName: sheetName,
        partLabel: partLabel,
        cycleLabel: cycleLabel,
        reviewerName: reviewerName,
        progressText: progressText,
        doneTotalText: doneTotalText,
        issueCount: issueCount,
        noteCount: noteCount,
        comment: comment,
        periodKey: periodKey
      },
      logs: logs
    });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

/**
 * =========================================================================
 * [신규] 시트별 체크 해제(숨김) 블록 설정 (ScriptProperties로 모든 기기 공통 동기화)
 * =========================================================================
 */
const HIDDEN_BLOCKS_PROP_KEY = 'PREV_INSP_HIDDEN_BLOCKS_MAP_V1';

function readHiddenBlocksMap_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(HIDDEN_BLOCKS_PROP_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function readHiddenBlocksForSheet_(sheetName) {
  const key = String(sheetName || '').trim();
  if (!key) return [];
  const map = readHiddenBlocksMap_();
  return Array.isArray(map[key]) ? map[key] : [];
}

function handleSaveHiddenSections(payload) {
  const sheetName = String((payload && payload.sheetName) || '').trim();
  if (!sheetName) {
    return jsonResponse({ success: false, error: '시트명이 비어 있습니다.' });
  }
  const rawList = Array.isArray(payload && payload.hiddenSections) ? payload.hiddenSections : [];
  const cleanList = [];
  const seen = {};
  for (let i = 0; i < rawList.length; i++) {
    const t = String(rawList[i] || '').trim();
    if (!t || seen[t]) continue;
    seen[t] = true;
    cleanList.push(t);
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return jsonResponse({ success: false, error: '다른 저장 작업이 진행 중입니다.' });
  }
  try {
    const map = readHiddenBlocksMap_();
    if (cleanList.length === 0) {
      delete map[sheetName];
    } else {
      map[sheetName] = cleanList;
    }
    PropertiesService.getScriptProperties().setProperty(HIDDEN_BLOCKS_PROP_KEY, JSON.stringify(map));
    return jsonResponse({
      success: true,
      sheetName: sheetName,
      hiddenSections: cleanList
    });
  } catch (err) {
    return jsonResponse({ success: false, error: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

/**
 * =========================================================================
 * [신규] 연간 예방점검 주기표 설정 전 기기 동기화 (숨김 시트 '주기표_설정_DB' + CacheService)
 * - 규칙(partRulesMap), 날짜별 수동수정(overridesMap), 임시공휴일(customHolidaysMap) 저장
 * - 일반 점검 시트 목록에서는 숨김 처리되어 시트 사용에 전혀 방해되지 않음
 * =========================================================================
 */
function getOrCreateScheduleDbSheet_(ss) {
  let sheet = ss.getSheetByName(SCHEDULE_DB_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SCHEDULE_DB_SHEET_NAME);
    sheet.getRange(1, 1, 1, 3).setValues([['구분', 'JSON데이터', '수정시각']]);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    try { sheet.hideSheet(); } catch (e) {}
  }
  return sheet;
}

function readScheduleStateFromSheet_() {
  const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SCHEDULE_DB_SHEET_NAME);
  if (!sheet) {
    return {
      success: true,
      isScheduleState: true,
      hasServerData: false,
      partRulesMap: null,
      overridesMap: {},
      customHolidaysMap: {},
      emailConfig: normalizeEmailAlertConfig_(null),
      triggerActive: hasPreventiveAlertTrigger_(),
      rulesVersion: 0,
      updatedAt: ''
    };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {
      success: true,
      isScheduleState: true,
      hasServerData: false,
      partRulesMap: null,
      overridesMap: {},
      customHolidaysMap: {},
      emailConfig: normalizeEmailAlertConfig_(null),
      triggerActive: hasPreventiveAlertTrigger_(),
      rulesVersion: 0,
      updatedAt: ''
    };
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const dataByKey = {};
  let latestUpdatedAt = '';
  for (let i = 0; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    const v = String(rows[i][1] || '').trim();
    const ts = String(rows[i][2] || '').trim();
    if (!k) continue;
    if (ts && ts > latestUpdatedAt) latestUpdatedAt = ts;
    // 긴 JSON이 분할(rules_0, rules_1 ...)되었을 경우 대비하여 문자열 이어붙이기 지원
    const baseKey = k.replace(/_\d+$/, '');
    if (!dataByKey[baseKey]) dataByKey[baseKey] = '';
    dataByKey[baseKey] += v;
  }

  let partRulesMap = null;
  let overridesMap = {};
  let customHolidaysMap = {};
  let emailConfig = null;
  let meta = {};

  try { if (dataByKey.rules) partRulesMap = JSON.parse(dataByKey.rules); } catch (e) {}
  try { if (dataByKey.overrides) overridesMap = JSON.parse(dataByKey.overrides) || {}; } catch (e) {}
  try { if (dataByKey.holidays) customHolidaysMap = JSON.parse(dataByKey.holidays) || {}; } catch (e) {}
  try { if (dataByKey.emailConfig) emailConfig = JSON.parse(dataByKey.emailConfig); } catch (e) {}
  try { if (dataByKey.meta) meta = JSON.parse(dataByKey.meta) || {}; } catch (e) {}

  const hasData = Boolean(partRulesMap && typeof partRulesMap === 'object') ||
    Object.keys(overridesMap).length > 0 ||
    Object.keys(customHolidaysMap).length > 0 ||
    Boolean(emailConfig && typeof emailConfig === 'object');

  return {
    success: true,
    isScheduleState: true,
    hasServerData: hasData,
    partRulesMap: partRulesMap,
    overridesMap: overridesMap,
    customHolidaysMap: customHolidaysMap,
    emailConfig: normalizeEmailAlertConfig_(emailConfig),
    triggerActive: hasPreventiveAlertTrigger_(),
    rulesVersion: Number(meta.rulesVersion || 0),
    updatedAt: meta.updatedAt || latestUpdatedAt || ''
  };
}

function handleGetScheduleState() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedRaw = cache.get(SCHEDULE_CACHE_KEY);
    if (cachedRaw) {
      try {
        return jsonResponse(JSON.parse(cachedRaw));
      } catch (e) {}
    }

    const state = readScheduleStateFromSheet_();
    try {
      const serialized = JSON.stringify(state);
      if (serialized.length < 95000) {
        cache.put(SCHEDULE_CACHE_KEY, serialized, 21600);
      }
    } catch (e) {}
    return jsonResponse(state);
  } catch (err) {
    return jsonResponse({ success: false, isScheduleState: true, error: err.toString() });
  }
}

function appendChunkedRow_(rowsOut, key, jsonStr, nowIso) {
  const CHUNK = 45000;
  if (jsonStr.length <= CHUNK) {
    rowsOut.push([key, jsonStr, nowIso]);
    return;
  }
  let idx = 0;
  for (let pos = 0; pos < jsonStr.length; pos += CHUNK) {
    rowsOut.push([key + '_' + idx, jsonStr.slice(pos, pos + CHUNK), nowIso]);
    idx++;
  }
}

function handleSaveScheduleState(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(12000)) {
    return jsonResponse({ success: false, isScheduleState: true, error: '다른 기기에서 주기표를 저장 중입니다. 잠시 후 다시 시도해 주세요.' });
  }
  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const sheet = getOrCreateScheduleDbSheet_(ss);
    const nowIso = new Date().toISOString();

    const partRulesMap = (payload && payload.partRulesMap && typeof payload.partRulesMap === 'object') ? payload.partRulesMap : {};
    const overridesMap = (payload && payload.overridesMap && typeof payload.overridesMap === 'object') ? payload.overridesMap : {};
    const customHolidaysMap = (payload && payload.customHolidaysMap && typeof payload.customHolidaysMap === 'object') ? payload.customHolidaysMap : {};
    const existingState = readScheduleStateFromSheet_();
    const emailConfig = (payload && payload.emailConfig && typeof payload.emailConfig === 'object')
      ? normalizeEmailAlertConfig_(payload.emailConfig)
      : normalizeEmailAlertConfig_(existingState.emailConfig);
    const rulesVersion = Number((payload && payload.rulesVersion) || 0);

    const meta = {
      rulesVersion: rulesVersion,
      updatedAt: nowIso
    };

    const rowsOut = [];
    appendChunkedRow_(rowsOut, 'rules', JSON.stringify(partRulesMap), nowIso);
    appendChunkedRow_(rowsOut, 'overrides', JSON.stringify(overridesMap), nowIso);
    appendChunkedRow_(rowsOut, 'holidays', JSON.stringify(customHolidaysMap), nowIso);
    appendChunkedRow_(rowsOut, 'emailConfig', JSON.stringify(emailConfig), nowIso);
    appendChunkedRow_(rowsOut, 'meta', JSON.stringify(meta), nowIso);

    const prevLastRow = sheet.getLastRow();
    if (prevLastRow > 1) {
      sheet.getRange(2, 1, prevLastRow - 1, 3).clearContent();
    }
    sheet.getRange(2, 1, rowsOut.length, 3).setNumberFormat('@').setValues(rowsOut);

    // 메일 자동 발송 트리거 동기화 시도 (웹 앱 호출 권한 내 가능할 경우 자동 반영)
    let triggerActive = false;
    let triggerNotice = '';
    if (payload && payload.syncTrigger) {
      const trigRes = syncPreventiveAlertTrigger_(emailConfig);
      triggerActive = trigRes.active;
      triggerNotice = trigRes.notice || '';
    } else {
      triggerActive = hasPreventiveAlertTrigger_();
    }

    const resultState = {
      success: true,
      isScheduleState: true,
      hasServerData: true,
      partRulesMap: partRulesMap,
      overridesMap: overridesMap,
      customHolidaysMap: customHolidaysMap,
      emailConfig: emailConfig,
      triggerActive: triggerActive,
      triggerNotice: triggerNotice,
      rulesVersion: rulesVersion,
      updatedAt: nowIso
    };

    try {
      const cache = CacheService.getScriptCache();
      const serialized = JSON.stringify(resultState);
      if (serialized.length < 95000) {
        cache.put(SCHEDULE_CACHE_KEY, serialized, 21600);
      } else {
        cache.remove(SCHEDULE_CACHE_KEY);
      }
    } catch (e) {}

    return jsonResponse(resultState);
  } catch (err) {
    return jsonResponse({ success: false, isScheduleState: true, error: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

/**
 * =========================================================================
 * [신규] 예방점검 누락 자동 이메일 알림 시스템
 * - 주기표(규칙 + 수동 수정 + 공휴일) 기반으로 당일/이번 주 예정 항목을 계산하고
 *   실제 구글 시트 블록 입력 현황(미점검/일부 미입력)과 대조하여
 *   각 과(파트)에 지정된 이메일로 HTML 누락 알림 메일을 자동 발송합니다.
 * - 작업지시서의 checkAllMonthsAndSendEmail()과 동일한 매일 자동 트리거 방식입니다.
 * =========================================================================
 */
const SCHED_ALERT_LAST_SENT_PROP = 'PREV_INSP_ALERT_LAST_SENT_V1';
const SCHED_ALERT_HANDLER_FN = 'checkPreventiveScheduleAndSendEmail';

const SCHED_PARTS_META_ = [
  { id: 'turbine', label: '터빈전기', keywords: ['터빈전기', '터빈'] },
  { id: 'boiler', label: '보일러전기', keywords: ['보일러전기', '보일러'] },
  { id: 'power', label: '전력기기', keywords: ['전력기기', '전력'] },
  { id: 'electronics', label: '전자회로', keywords: ['전자회로', '전자'] },
  { id: 'desulfurization', label: '탈황전기', keywords: ['탈황전기', '탈황'] },
  { id: 'etc', label: '기타', keywords: ['기타', '공용'] }
];

const SCHED_FIXED_HOLIDAYS_ = {
  '01-01': '신정', '03-01': '삼일절', '05-05': '어린이날', '06-06': '현충일',
  '08-15': '광복절', '10-03': '개천절', '10-09': '한글날', '12-25': '성탄절'
};

const SCHED_VAR_HOLIDAYS_ = {
  2025: { '01-27': '임시공휴일', '01-28': '설 연휴', '01-29': '설날', '01-30': '설 연휴', '03-03': '대체공휴일(삼일절)', '05-05': '어린이날·부처님오신날', '05-06': '대체공휴일', '10-05': '추석 연휴', '10-06': '추석', '10-07': '추석 연휴', '10-08': '대체공휴일(추석)' },
  2026: { '02-16': '설 연휴', '02-17': '설날', '02-18': '설 연휴', '03-02': '대체공휴일(삼일절)', '05-24': '부처님오신날', '05-25': '대체공휴일(부처님오신날)', '06-03': '지방선거', '08-17': '대체공휴일(광복절)', '09-24': '추석 연휴', '09-25': '추석', '09-26': '추석 연휴', '10-05': '대체공휴일(개천절)' },
  2027: { '02-06': '설 연휴', '02-07': '설날', '02-08': '설 연휴', '02-09': '대체공휴일(설날)', '05-13': '부처님오신날', '08-16': '대체공휴일(광복절)', '09-14': '추석 연휴', '09-15': '추석', '09-16': '추석 연휴', '10-04': '대체공휴일(개천절)', '10-11': '대체공휴일(한글날)', '12-27': '대체공휴일(성탄절)' },
  2028: { '01-26': '설 연휴', '01-27': '설날', '01-28': '설 연휴', '04-12': '국회의원 선거', '05-02': '부처님오신날', '10-02': '추석 연휴', '10-03': '추석·개천절', '10-04': '추석 연휴', '10-05': '대체공휴일(추석)' },
  2029: { '02-12': '설 연휴', '02-13': '설날', '02-14': '설 연휴', '05-07': '대체공휴일(어린이날)', '05-20': '부처님오신날', '05-21': '대체공휴일(부처님오신날)', '09-21': '추석 연휴', '09-22': '추석', '09-23': '추석 연휴', '09-24': '대체공휴일(추석)' },
  2030: { '02-02': '설 연휴', '02-03': '설날', '02-04': '설 연휴', '02-05': '대체공휴일(설날)', '05-06': '대체공휴일(어린이날)', '05-09': '부처님오신날', '06-05': '지방선거', '09-11': '추석 연휴', '09-12': '추석', '09-13': '추석 연휴' },
  2031: { '01-22': '설 연휴', '01-23': '설날', '01-24': '설 연휴', '03-03': '대체공휴일(삼일절)', '05-28': '부처님오신날', '09-30': '추석 연휴', '10-01': '추석', '10-02': '추석 연휴' },
  2032: { '02-10': '설 연휴', '02-11': '설날', '02-12': '설 연휴', '05-16': '부처님오신날', '05-17': '대체공휴일(부처님오신날)', '08-16': '대체공휴일(광복절)', '09-18': '추석 연휴', '09-19': '추석', '09-20': '추석 연휴', '09-21': '대체공휴일(추석)', '10-04': '대체공휴일(개천절)', '10-11': '대체공휴일(한글날)', '12-27': '대체공휴일(성탄절)' }
};

function normalizeEmailAlertConfig_(raw) {
  const src = (raw && typeof raw === 'object') ? raw : {};
  const partsOut = {};
  const srcParts = (src.parts && typeof src.parts === 'object') ? src.parts : {};
  for (let i = 0; i < SCHED_PARTS_META_.length; i++) {
    const pid = SCHED_PARTS_META_[i].id;
    const pSrc = (srcParts[pid] && typeof srcParts[pid] === 'object') ? srcParts[pid] : {};
    partsOut[pid] = {
      enabled: Boolean(pSrc.enabled),
      emails: String(pSrc.emails || '').trim()
    };
  }
  const mode = ['week_cum', 'today_only', 'prev_workday'].indexOf(src.checkMode) !== -1 ? src.checkMode : 'week_cum';
  let hour = Number(src.sendHour);
  if (isNaN(hour) || hour < 0 || hour > 23) hour = 17;
  return {
    autoEnabled: Boolean(src.autoEnabled),
    checkMode: mode,
    sendHour: Math.floor(hour),
    parts: partsOut
  };
}

function hasPreventiveAlertTrigger_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === SCHED_ALERT_HANDLER_FN) return true;
    }
  } catch (e) {}
  return false;
}

function syncPreventiveAlertTrigger_(emailConfig) {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === SCHED_ALERT_HANDLER_FN) {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    if (emailConfig && emailConfig.autoEnabled) {
      const hour = Math.max(0, Math.min(23, Math.floor(Number(emailConfig.sendHour) || 17)));
      ScriptApp.newTrigger(SCHED_ALERT_HANDLER_FN)
        .timeBased()
        .everyDays(1)
        .atHour(hour)
        .create();
      return { active: true, notice: '매일 ' + hour + '시 자동 알림 트리거가 설정되었습니다.' };
    }
    return { active: false, notice: '자동 발송 트리거가 해제되었습니다.' };
  } catch (err) {
    return {
      active: hasPreventiveAlertTrigger_(),
      notice: '트리거 자동 설정 권한이 없어 Apps Script 편집기에서 setupPreventiveAlertTrigger를 1회 실행해 주세요. (' + err.toString() + ')'
    };
  }
}

/**
 * [편집기 1회 실행용] 메일 발송 권한 승인 + 매일 자동 알림 트리거 설치
 */
function setupPreventiveAlertTrigger() {
  const state = readScheduleStateFromSheet_();
  const cfg = normalizeEmailAlertConfig_(state.emailConfig);
  cfg.autoEnabled = true;
  const res = syncPreventiveAlertTrigger_(cfg);
  Logger.log('예방점검 누락 알림 트리거 설정 결과: ' + JSON.stringify(res));
}

function schedPad2_(n) { return String(n).padStart(2, '0'); }
function schedDaysInMonth_(y, m) { return new Date(y, m, 0).getDate(); }

function schedGetHolidaysForYear_(year, customHolidaysMap) {
  const map = {};
  Object.keys(SCHED_FIXED_HOLIDAYS_).forEach(function (mmdd) { map[year + '-' + mmdd] = SCHED_FIXED_HOLIDAYS_[mmdd]; });
  const varMap = SCHED_VAR_HOLIDAYS_[year] || {};
  Object.keys(varMap).forEach(function (mmdd) { map[year + '-' + mmdd] = varMap[mmdd]; });
  if (customHolidaysMap) {
    Object.keys(customHolidaysMap).forEach(function (iso) {
      if (iso.indexOf(year + '-') === 0) map[iso] = customHolidaysMap[iso];
    });
  }
  return map;
}

function schedIsNonWorkday_(y, m, d, holidayMap) {
  const wd = new Date(y, m - 1, d).getDay();
  if (wd === 0 || wd === 6) return true;
  return Boolean(holidayMap[y + '-' + schedPad2_(m) + '-' + schedPad2_(d)]);
}

function schedShiftWorkday_(y, m, day, dir, holidayMap) {
  const maxDay = schedDaysInMonth_(y, m);
  const target = Math.max(1, Math.min(maxDay, day));
  if (!schedIsNonWorkday_(y, m, target, holidayMap)) return target;
  if (dir === 'smart_tue') {
    if (target - 1 >= 1 && !schedIsNonWorkday_(y, m, target - 1, holidayMap)) return target - 1;
    for (let s = 1; s <= 7; s++) { if (target + s <= maxDay && !schedIsNonWorkday_(y, m, target + s, holidayMap)) return target + s; }
    for (let s = 2; s <= 7; s++) { if (target - s >= 1 && !schedIsNonWorkday_(y, m, target - s, holidayMap)) return target - s; }
    return target;
  }
  const sign = dir === 'prev' ? -1 : 1;
  for (let s = 1; s <= 10; s++) {
    const c = target + sign * s;
    if (c >= 1 && c <= maxDay && !schedIsNonWorkday_(y, m, c, holidayMap)) return c;
  }
  for (let s = 1; s <= 10; s++) {
    const c = target - sign * s;
    if (c >= 1 && c <= maxDay && !schedIsNonWorkday_(y, m, c, holidayMap)) return c;
  }
  return target;
}

function schedMonthWeekdays_(y, m, wd) {
  const maxDay = schedDaysInMonth_(y, m);
  const list = [];
  for (let d = 1; d <= maxDay; d++) {
    if (new Date(y, m - 1, d).getDay() === wd) list.push(d);
  }
  return list;
}

function schedNthWeekday_(y, m, n, wd, holidayMap, shiftDir) {
  const dates = schedMonthWeekdays_(y, m, wd);
  if (dates.length === 0) return null;
  const rawDay = n === 'last' ? dates[dates.length - 1] : dates[Math.min(dates.length - 1, Math.max(0, Number(n) - 1))];
  const dir = shiftDir || (wd >= 4 ? 'prev' : 'next');
  return schedShiftWorkday_(y, m, rawDay, dir, holidayMap);
}

function schedComputeAutoMarks_(rule, y, m, holidayMap) {
  const marks = {};
  const maxDay = schedDaysInMonth_(y, m);
  function addMark(day, kind) {
    if (!day || day < 1 || day > maxDay) return;
    if (!marks[day] || marks[day] === 'solid') marks[day] = kind;
  }
  const type = rule.type;
  if (type === 'weekly') {
    schedMonthWeekdays_(y, m, rule.weekday).forEach(function (d) {
      addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'next', holidayMap), 'solid');
    });
  } else if (type === 'weekly_plus_monthly') {
    schedMonthWeekdays_(y, m, rule.weekday).forEach(function (d) {
      addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'smart_tue', holidayMap), 'solid');
    });
    addMark(schedNthWeekday_(y, m, rule.monthlyWeek || 2, rule.monthlyWeekday || 3, holidayMap, 'next'), 'monthly');
  } else if (type === 'weekly_seasonal_wd') {
    const isWin = (rule.winterMonths || [1, 11, 12]).indexOf(m) !== -1;
    const wd = isWin ? (rule.winterWeekday || 5) : (rule.weekday || 4);
    schedMonthWeekdays_(y, m, wd).forEach(function (d) {
      addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'prev', holidayMap), 'solid');
    });
  } else if (type === 'weekly_last_monthly') {
    const dates = schedMonthWeekdays_(y, m, rule.weekday || 5);
    dates.forEach(function (d, idx) {
      addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'prev', holidayMap), idx === dates.length - 1 ? 'monthly' : 'solid');
    });
  } else if (type === 'summer_weekly_else_monthly') {
    if ((rule.summerMonths || [5, 6, 7, 8, 9]).indexOf(m) !== -1) {
      schedMonthWeekdays_(y, m, rule.summerWeekday || 4).forEach(function (d) {
        addMark(schedShiftWorkday_(y, m, d, 'prev', holidayMap), 'solid');
      });
    } else {
      addMark(schedNthWeekday_(y, m, rule.offWeek || 1, rule.offWeekday || 1, holidayMap, 'next'), 'monthly');
    }
  } else if (type === 'winter_weekly') {
    if ((rule.winterMonths || [11, 12, 1, 2]).indexOf(m) !== -1) {
      const wd = (m === 2 && rule.febWeekday) ? rule.febWeekday : (rule.weekday || 4);
      schedMonthWeekdays_(y, m, wd).forEach(function (d) {
        addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'prev', holidayMap), 'solid');
      });
    }
  } else if (type === 'winter_weekly_else_monthly') {
    if ((rule.winterMonths || [11, 12, 1, 2]).indexOf(m) !== -1) {
      const wd = (m === 2 && rule.febWeekday) ? rule.febWeekday : (rule.weekday || 4);
      schedMonthWeekdays_(y, m, wd).forEach(function (d) {
        addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'prev', holidayMap), 'solid');
      });
    } else {
      addMark(schedNthWeekday_(y, m, rule.offWeek || 1, rule.offWeekday || 1, holidayMap, 'next'), 'monthly');
    }
  } else if (type === 'monthly_nth') {
    const wd = rule.weekday || 3;
    addMark(schedNthWeekday_(y, m, rule.week || 1, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev')), 'monthly');
  } else if (type === 'monthly_selected_months') {
    if ((rule.months || [1, 2, 3, 4, 6, 7, 9, 10]).indexOf(m) !== -1) {
      const wd = rule.weekday || 3;
      addMark(schedNthWeekday_(y, m, rule.week || 3, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev')), 'monthly');
    }
  } else if (type === 'monthly_last') {
    const wd = rule.weekday || 4;
    addMark(schedNthWeekday_(y, m, 'last', wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev')), 'monthly');
  } else if (type === 'quarterly' || type === 'quarterly_25811' || type === 'quarterly_36912') {
    const qMonths = rule.months || (type === 'quarterly_36912' ? [3, 6, 9, 12] : [2, 5, 8, 11]);
    if (qMonths.indexOf(m) !== -1) {
      const wd = rule.weekday || 4;
      addMark(schedNthWeekday_(y, m, rule.week || 1, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev')), 'quarterly');
    }
  } else if (type === 'monthly_last_plus_quarter') {
    const isQ = (rule.quarterMonths || [3, 6, 9, 12]).indexOf(m) !== -1;
    addMark(schedNthWeekday_(y, m, 'last', rule.weekday || 4, holidayMap, 'prev'), isQ ? 'quarterly' : 'monthly');
  } else if (type === 'biweekly') {
    const parts = String(rule.anchorDate || '2026-01-12').split('-').map(Number);
    const anchorMs = Date.UTC(parts[0], parts[1] - 1, parts[2]);
    for (let d = 1; d <= maxDay; d++) {
      const diffDays = Math.round((Date.UTC(y, m - 1, d) - anchorMs) / 86400000);
      if (diffDays % 14 === 0) {
        addMark(schedShiftWorkday_(y, m, d, rule.shiftDir || 'next', holidayMap), 'solid');
      }
    }
  }
  return marks;
}

function getScheduledItemsForDate_(partId, dt, state) {
  const rules = (state.partRulesMap && Array.isArray(state.partRulesMap[partId])) ? state.partRulesMap[partId] : [];
  if (rules.length === 0) return [];
  const y = dt.getFullYear();
  const m = dt.getMonth() + 1;
  const d = dt.getDate();
  const holidayMap = schedGetHolidaysForYear_(y, state.customHolidaysMap || {});
  const overrides = state.overridesMap || {};
  const list = [];

  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i];
    const autoMarks = schedComputeAutoMarks_(rule, y, m, holidayMap);
    const autoVal = autoMarks[d] || '';
    const oKey = partId + '::' + y + '-' + schedPad2_(m) + '::' + rule.id + '::' + d;
    let finalVal = autoVal;
    if (Object.prototype.hasOwnProperty.call(overrides, oKey)) {
      finalVal = overrides[oKey] === 'off' ? '' : overrides[oKey];
    }
    if (finalVal) {
      list.push({
        ruleId: rule.id,
        name: rule.name,
        val: finalVal,
        cycleLabel: finalVal === 'monthly' ? '월간' : (finalVal === 'quarterly' ? '분기' : '주간'),
        dateIso: y + '-' + schedPad2_(m) + '-' + schedPad2_(d),
        dateShort: m + '/' + d + '(' + ['일', '월', '화', '수', '목', '금', '토'][dt.getDay()] + ')'
      });
    }
  }
  return list;
}

function normMatchText_(s) {
  return String(s || '').toUpperCase().replace(/[^0-9A-Z가-힣]/g, '');
}

function doesRuleMatchBlockTitle_(ruleName, blockTitle) {
  const rn = normMatchText_(ruleName);
  const bt = normMatchText_(blockTitle);
  if (!rn || !bt) return false;

  // 특화 구분 규칙 (오매칭 방지)
  if (rn.indexOf('비상발전기') !== -1) return bt.indexOf('비상발전기') !== -1;
  if (rn.indexOf('발전기BCT') !== -1) return bt.indexOf('BCT') !== -1;
  if (rn.indexOf('축전압') !== -1) return bt.indexOf('축전압') !== -1;
  if (rn.indexOf('H2GASLEAK') !== -1) return bt.indexOf('H2GASLEAK') !== -1;
  if (rn.indexOf('누설감지기') !== -1) return bt.indexOf('누설감지기') !== -1;
  if (rn.indexOf('발전기') !== -1 && rn.indexOf('비상') === -1 && rn.indexOf('BCT') === -1 && rn.indexOf('축전압') === -1 && rn.indexOf('H2') === -1) {
    return bt.indexOf('발전기') !== -1 && bt.indexOf('비상') === -1 && bt.indexOf('BCT') === -1 && bt.indexOf('축전압') === -1 && bt.indexOf('H2') === -1;
  }

  if (rn.indexOf('필터') !== -1) return bt.indexOf('FILTER') !== -1 || bt.indexOf('필터') !== -1;
  if (rn.indexOf('주유') !== -1 || rn.indexOf('GREAS') !== -1) return bt.indexOf('GREASE') !== -1 || bt.indexOf('OIL') !== -1 || bt.indexOf('주유') !== -1;
  if (rn.indexOf('예비전동기') !== -1) return bt.indexOf('예비품') !== -1 || bt.indexOf('예비전동기') !== -1;
  if (rn.indexOf('신뢰성저압') !== -1) return bt.indexOf('신뢰성저압') !== -1;
  if (rn.indexOf('저압전동기') !== -1 && rn.indexOf('신뢰성') === -1) return bt.indexOf('저압전동기') !== -1 && bt.indexOf('신뢰성') === -1;
  if (rn.indexOf('고압전동기') !== -1) return bt.indexOf('고압전동기') !== -1 && bt.indexOf('FILTER') === -1 && bt.indexOf('필터') === -1 && bt.indexOf('예비') === -1;

  if (rn.indexOf('12항공장애등') !== -1) return bt.indexOf('항공장애등') !== -1 && (bt.indexOf('1항공') !== -1 || bt.indexOf('2항공') !== -1 || bt.indexOf('12항공') !== -1);
  if (rn.indexOf('항공장애등') !== -1) return bt.indexOf('항공장애등') !== -1 && bt.indexOf('1항공') === -1 && bt.indexOf('2항공') === -1;

  if (rn.indexOf('12화재수신반') !== -1) return bt.indexOf('화재수신반') !== -1 && (bt.indexOf('1화재') !== -1 || bt.indexOf('2화재') !== -1 || bt.indexOf('12화재') !== -1);
  if (rn.indexOf('화재수신반') !== -1) return bt.indexOf('화재수신반') !== -1 && bt.indexOf('1화재') === -1 && bt.indexOf('2화재') === -1;

  if (rn.indexOf('변압기PNL') !== -1 && rn.indexOf('LOCALPNL') !== -1) return bt.indexOf('변압기판넬') !== -1 || bt.indexOf('현장판넬') !== -1;
  if (rn.indexOf('변압기PNL') !== -1) return bt.indexOf('변압기') !== -1;
  if (rn.indexOf('LOCALPNL') !== -1) return bt.indexOf('현장판넬') !== -1;

  const pairTable = [
    ['AIRCOMP', ['AIRCOMP', 'DRYER']],
    ['전력구', ['전력구', '케이블']],
    ['SUMP', ['SUMP']],
    ['EHT', ['EHT']],
    ['UNITHTR', ['UNITHTR']],
    ['MCC', ['MCC']],
    ['HPU', ['HPU']],
    ['MAINAUX', ['MAINAUX']],
    ['DC전동기', ['DCMOTOR', 'DC전동기']],
    ['맨홀', ['맨홀']],
    ['SLP컨테이너', ['SLP컨테이너']],
    ['CRANE', ['CRANE', 'HOIST']],
    ['소수력', ['소수력']],
    ['12호기터빈', ['12호기터빈']],
    ['CHILLER', ['CHILLER']],
    ['전기집진기', ['전기집진기']],
    ['남부회처리장', ['남부회처리장']],
    ['REBOILER', ['리보일러', 'REBOILER']],
    ['물처리실', ['물처리실']],
    ['EXCITATION', ['EXCITATION']],
    ['UPS', ['전원설비', 'UPS']],
    ['SOOTBLOWER', ['SB', 'SOOT']],
    ['전기방식', ['전기방식', '전식방지']],
    ['WATERBOXCP', ['전식방지', '전기방식']],
    ['CCWHECP', ['전식방지', '전기방식']],
    ['ASH', ['ASH']],
    ['FSSS', ['FSSS']],
    ['BATTERY', ['BATTERY']],
    ['1발', ['1전자회로', '2전자회로']]
  ];

  for (let i = 0; i < pairTable.length; i++) {
    if (rn.indexOf(pairTable[i][0]) !== -1) {
      const kws = pairTable[i][1];
      for (let k = 0; k < kws.length; k++) {
        if (bt.indexOf(kws[k]) !== -1) return true;
      }
      return false;
    }
  }
  return bt.indexOf(rn) !== -1 || rn.indexOf(bt) !== -1;
}

function getTargetCheckDates_(checkMode, holidayMap) {
  const nowKst = new Date(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy/MM/dd HH:mm:ss'));
  const today = new Date(nowKst.getFullYear(), nowKst.getMonth(), nowKst.getDate());
  const dates = [];

  if (checkMode === 'today_only') {
    dates.push(today);
    return dates;
  }

  if (checkMode === 'prev_workday') {
    for (let s = 1; s <= 10; s++) {
      const cand = new Date(today.getFullYear(), today.getMonth(), today.getDate() - s);
      if (!schedIsNonWorkday_(cand.getFullYear(), cand.getMonth() + 1, cand.getDate(), holidayMap)) {
        dates.push(cand);
        break;
      }
    }
    return dates;
  }

  // 기본('week_cum'): 이번 주 월요일 ~ 오늘까지의 평일 (당일 + 이번 주 지난 누락분 통합)
  const wd = today.getDay();
  const diffToMon = wd === 0 ? -6 : (1 - wd);
  const mon = new Date(today.getFullYear(), today.getMonth(), today.getDate() + diffToMon);
  for (let cur = new Date(mon.getTime()); cur.getTime() <= today.getTime(); cur.setDate(cur.getDate() + 1)) {
    const dt = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate());
    if (!schedIsNonWorkday_(dt.getFullYear(), dt.getMonth() + 1, dt.getDate(), holidayMap)) {
      dates.push(dt);
    }
  }
  return dates;
}

function auditPartOverdueInspections_(ss, allVisibleSheets, partMeta, state, checkMode) {
  const nowKst = new Date(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy/MM/dd HH:mm:ss'));
  const holidayMap = schedGetHolidaysForYear_(nowKst.getFullYear(), state.customHolidaysMap || {});
  const targetDates = getTargetCheckDates_(checkMode, holidayMap);

  // 대상 날짜들의 예정 항목 수집 (동일 ruleId는 가장 최근 예정일 1회 기준으로 합침)
  const scheduledMap = {};
  const scheduledList = [];
  for (let i = 0; i < targetDates.length; i++) {
    const dayItems = getScheduledItemsForDate_(partMeta.id, targetDates[i], state);
    for (let j = 0; j < dayItems.length; j++) {
      const it = dayItems[j];
      const key = it.ruleId + '::' + it.val;
      if (!scheduledMap[key]) {
        scheduledMap[key] = it;
        scheduledList.push(it);
      } else {
        scheduledMap[key].dateIso = it.dateIso;
        scheduledMap[key].dateShort = it.dateShort;
      }
    }
  }

  if (scheduledList.length === 0) {
    return { partId: partMeta.id, partLabel: partMeta.label, scheduledCount: 0, overdueItems: [], completedCount: 0 };
  }

  // 해당 파트 시트(+기타 시트) 파싱 캐시
  const parsedSheets = [];
  for (let i = 0; i < allVisibleSheets.length; i++) {
    const sh = allVisibleSheets[i];
    const sName = sh.getName();
    const normS = normMatchText_(sName);
    const isPartSheet = partMeta.keywords.some(function (kw) { return normS.indexOf(normMatchText_(kw)) !== -1; });
    const isEtcSheet = (partMeta.id === 'turbine' || partMeta.id === 'electronics') && normS.indexOf('기타') !== -1;
    if (!isPartSheet && !isEtcSheet) continue;

    const parsed = parseInspectionSheet(sh);
    const hiddenList = readHiddenBlocksForSheet_(sName);
    const hiddenSet = {};
    hiddenList.forEach(function (h) { hiddenSet[h] = true; });

    // 블록별 완료율 계산
    const blockStats = {};
    for (let k = 0; k < parsed.items.length; k++) {
      const item = parsed.items[k];
      const secTitle = item.sectionTitle || item.blockTitle || '';
      if (!secTitle || hiddenSet[secTitle]) continue;
      if (!blockStats[secTitle]) blockStats[secTitle] = { title: secTitle, total: 0, filled: 0 };
      blockStats[secTitle].total++;
      if (String(item.currentValue || '').trim() !== '') {
        blockStats[secTitle].filled++;
      }
    }

    parsedSheets.push({
      sheetName: sName,
      normSheet: normS,
      blocks: Object.keys(blockStats).map(function (k) { return blockStats[k]; })
    });
  }

  const overdueItems = [];
  let completedCount = 0;

  for (let i = 0; i < scheduledList.length; i++) {
    const sc = scheduledList[i];
    const wantCycle = sc.cycleLabel; // '주간' | '월간' | '분기'
    const matchedBlocks = [];

    for (let s = 0; s < parsedSheets.length; s++) {
      const ps = parsedSheets[s];
      const isCycleMatch =
        (wantCycle === '주간' && (ps.normSheet.indexOf('주간') !== -1 || ps.normSheet.indexOf('기타') !== -1)) ||
        (wantCycle === '월간' && (ps.normSheet.indexOf('월간') !== -1 || ps.normSheet.indexOf('반기') !== -1)) ||
        (wantCycle === '분기' && (ps.normSheet.indexOf('분기') !== -1 || ps.normSheet.indexOf('반기') !== -1));
      if (!isCycleMatch) continue;

      for (let b = 0; b < ps.blocks.length; b++) {
        if (doesRuleMatchBlockTitle_(sc.name, ps.blocks[b].title)) {
          matchedBlocks.push({
            sheetName: ps.sheetName,
            title: ps.blocks[b].title,
            filled: ps.blocks[b].filled,
            total: ps.blocks[b].total
          });
        }
      }
    }

    if (matchedBlocks.length === 0) continue; // 시트 미연동 행정 항목 등은 오알람 방지

    const incompleteBlocks = matchedBlocks.filter(function (b) { return b.filled < b.total; });
    if (incompleteBlocks.length === 0) {
      completedCount++;
    } else {
      overdueItems.push({
        dateIso: sc.dateIso,
        dateShort: sc.dateShort,
        cycleLabel: sc.cycleLabel,
        ruleName: sc.name,
        incompleteBlocks: incompleteBlocks
      });
    }
  }

  return {
    partId: partMeta.id,
    partLabel: partMeta.label,
    scheduledCount: scheduledList.length,
    completedCount: completedCount,
    overdueItems: overdueItems
  };
}

function buildOverdueEmailHtml_(auditRes, todayStr, isTest) {
  const webUrl = 'https://kdy871.github.io/maintenance-system/preventive-inspection/index.html?part=' + encodeURIComponent(auditRes.partId);
  const schedUrl = 'https://kdy871.github.io/maintenance-system/preventive-inspection/schedule.html?part=' + encodeURIComponent(auditRes.partId);
  const badge = isTest ? '<span style="background:#f59e0b;color:#fff;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:bold;margin-left:6px;">테스트 발송</span>' : '';

  let html = '<div style="font-family:Malgun Gothic,Apple SD Gothic Neo,sans-serif;max-width:680px;margin:0 auto;color:#0f172a;">' +
    '<div style="background:linear-gradient(135deg,#0284c7,#0369a1);color:#fff;padding:16px 20px;border-radius:12px 12px 0 0;">' +
    '<div style="font-size:12px;opacity:0.85;font-weight:bold;">ONE PLANT · 예방점검 자동 알림</div>' +
    '<div style="font-size:18px;font-weight:900;margin-top:4px;">' + auditRes.partLabel + ' 예방점검 누락 현황 (' + todayStr + ')' + badge + '</div>' +
    '</div>' +
    '<div style="border:1px solid #cbd5e1;border-top:none;padding:18px 20px;border-radius:0 0 12px 12px;background:#fff;">';

  if (auditRes.overdueItems.length === 0) {
    html += '<p style="font-size:14px;font-weight:bold;color:#059669;margin:0 0 12px 0;">✅ 현재 기준 누락(미완료)된 예방점검 항목이 없습니다.</p>' +
      '<p style="font-size:12px;color:#64748b;margin:0;">이 메일은 알림 수신 설정 확인을 위한 테스트 메일입니다.</p>';
  } else {
    html += '<p style="font-size:13px;margin:0 0 12px 0;">안녕하세요. 주기표 기준 예정일이 도래했으나 아직 미완료 상태인 예방점검 <b>' + auditRes.overdueItems.length + '건</b>을 안내드립니다.</p>' +
      '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:14px;">' +
      '<thead><tr style="background:#f1f5f9;border-top:2px solid #0284c7;border-bottom:1px solid #cbd5e1;">' +
      '<th style="padding:8px 6px;text-align:center;width:74px;">예정일</th>' +
      '<th style="padding:8px 6px;text-align:center;width:48px;">주기</th>' +
      '<th style="padding:8px 8px;text-align:left;">주기표 항목</th>' +
      '<th style="padding:8px 8px;text-align:left;">미완료 시트 블록 (진행률)</th>' +
      '</tr></thead><tbody>';

    for (let i = 0; i < auditRes.overdueItems.length; i++) {
      const ov = auditRes.overdueItems[i];
      const blockLines = ov.incompleteBlocks.map(function (b) {
        const statusTxt = b.filled === 0
          ? '<span style="color:#dc2626;font-weight:bold;">미점검 (0/' + b.total + ')</span>'
          : '<span style="color:#d97706;font-weight:bold;">일부 미입력 (' + b.filled + '/' + b.total + ')</span>';
        return '• ' + b.title + ' — ' + statusTxt;
      }).join('<br>');

      html += '<tr style="border-bottom:1px solid #e2e8f0;">' +
        '<td style="padding:8px 6px;text-align:center;font-weight:bold;color:#0369a1;">' + ov.dateShort + '</td>' +
        '<td style="padding:8px 6px;text-align:center;font-weight:bold;">' + ov.cycleLabel + '</td>' +
        '<td style="padding:8px 8px;font-weight:bold;">' + ov.ruleName + '</td>' +
        '<td style="padding:8px 8px;line-height:1.5;">' + blockLines + '</td>' +
        '</tr>';
    }
    html += '</tbody></table>';
  }

  html += '<div style="margin-top:16px;padding-top:12px;border-top:1px solid #e2e8f0;font-size:12px;">' +
    '🔗 <b>예방점검 입력 바로가기:</b> <a href="' + webUrl + '" style="color:#0284c7;font-weight:bold;">' + auditRes.partLabel + ' 점검 입력 열기</a><br>' +
    '📅 <b>연간 주기표 확인:</b> <a href="' + schedUrl + '" style="color:#0284c7;">주기표 바로가기</a>' +
    '</div></div></div>';
  return html;
}

/**
 * [매일 자동 실행 트리거 대상 함수]
 * - 각 과별로 알림 ON & 이메일 주소가 입력된 과만 검사하여 누락 시 자동 발송
 */
function checkPreventiveScheduleAndSendEmail() {
  const state = readScheduleStateFromSheet_();
  const cfg = normalizeEmailAlertConfig_(state.emailConfig);
  if (!cfg.autoEnabled) {
    Logger.log('예방점검 누락 자동 알림이 꺼져 있어 종료합니다.');
    return;
  }

  const nowKst = new Date(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy/MM/dd HH:mm:ss'));
  const todayStr = Utilities.formatDate(nowKst, 'Asia/Seoul', 'yyyy-MM-dd');
  const holidayMap = schedGetHolidaysForYear_(nowKst.getFullYear(), state.customHolidaysMap || {});
  if (schedIsNonWorkday_(nowKst.getFullYear(), nowKst.getMonth() + 1, nowKst.getDate(), holidayMap)) {
    Logger.log('주말/공휴일(' + todayStr + ')이므로 알림을 발송하지 않습니다.');
    return;
  }

  const props = PropertiesService.getScriptProperties();
  let lastSentMap = {};
  try { lastSentMap = JSON.parse(props.getProperty(SCHED_ALERT_LAST_SENT_PROP) || '{}') || {}; } catch (e) {}

  const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
  const allVisibleSheets = ss.getSheets().filter(function (s) {
    const n = s.getName();
    return !s.isSheetHidden() && n !== '점검이력_DB' && n !== OCR_QUEUE_SHEET_NAME && n !== REVIEW_LOG_SHEET_NAME && n !== SCHEDULE_DB_SHEET_NAME;
  });

  let sentCount = 0;
  for (let i = 0; i < SCHED_PARTS_META_.length; i++) {
    const pm = SCHED_PARTS_META_[i];
    const pCfg = cfg.parts[pm.id];
    if (!pCfg || !pCfg.enabled || !pCfg.emails) continue;

    const recipients = pCfg.emails.split(/[,;\s]+/).filter(function (e) { return e && e.indexOf('@') !== -1; }).join(',');
    if (!recipients) continue;
    if (lastSentMap[pm.id] === todayStr) continue;

    const audit = auditPartOverdueInspections_(ss, allVisibleSheets, pm, state, cfg.checkMode);
    if (audit.overdueItems.length === 0) {
      Logger.log(pm.label + ': 누락 항목 없음');
      continue;
    }

    const subject = '[예방점검 누락알림] ' + pm.label + ' 미완료 ' + audit.overdueItems.length + '건 (' + todayStr + ')';
    const htmlBody = buildOverdueEmailHtml_(audit, todayStr, false);
    MailApp.sendEmail({ to: recipients, subject: subject, htmlBody: htmlBody });
    lastSentMap[pm.id] = todayStr;
    sentCount++;
    Logger.log(pm.label + ' 누락 알림 발송 완료 -> ' + recipients);
  }

  if (sentCount > 0) {
    props.setProperty(SCHED_ALERT_LAST_SENT_PROP, JSON.stringify(lastSentMap));
  }
}

function handlePreviewOverdueAlerts(payload) {
  try {
    const state = readScheduleStateFromSheet_();
    if (payload && payload.partRulesMap) state.partRulesMap = payload.partRulesMap;
    if (payload && payload.overridesMap) state.overridesMap = payload.overridesMap;
    if (payload && payload.customHolidaysMap) state.customHolidaysMap = payload.customHolidaysMap;
    const cfg = normalizeEmailAlertConfig_(payload && payload.emailConfig ? payload.emailConfig : state.emailConfig);

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const allVisibleSheets = ss.getSheets().filter(function (s) {
      const n = s.getName();
      return !s.isSheetHidden() && n !== '점검이력_DB' && n !== OCR_QUEUE_SHEET_NAME && n !== REVIEW_LOG_SHEET_NAME && n !== SCHEDULE_DB_SHEET_NAME;
    });

    const targetPartId = payload && payload.partId ? String(payload.partId) : '';
    const results = [];
    for (let i = 0; i < SCHED_PARTS_META_.length; i++) {
      const pm = SCHED_PARTS_META_[i];
      if (targetPartId && pm.id !== targetPartId) continue;
      const rules = (state.partRulesMap && state.partRulesMap[pm.id]) || [];
      if (rules.length === 0 && !targetPartId) continue;
      results.push(auditPartOverdueInspections_(ss, allVisibleSheets, pm, state, cfg.checkMode));
    }
    return jsonResponse({ success: true, isScheduleAlert: true, checkMode: cfg.checkMode, results: results });
  } catch (err) {
    return jsonResponse({ success: false, isScheduleAlert: true, error: err.toString() });
  }
}

function handleSendTestOverdueEmail(payload) {
  try {
    const partId = String((payload && payload.partId) || 'turbine');
    const pm = SCHED_PARTS_META_.find(function (p) { return p.id === partId; }) || SCHED_PARTS_META_[0];
    const rawEmails = String((payload && payload.emails) || '').trim();
    const recipients = rawEmails.split(/[,;\s]+/).filter(function (e) { return e && e.indexOf('@') !== -1; }).join(',');
    if (!recipients) {
      return jsonResponse({ success: false, isScheduleAlert: true, error: pm.label + ' 수신 이메일 주소를 먼저 입력해 주세요.' });
    }

    const state = readScheduleStateFromSheet_();
    if (payload && payload.partRulesMap) state.partRulesMap = payload.partRulesMap;
    if (payload && payload.overridesMap) state.overridesMap = payload.overridesMap;
    if (payload && payload.customHolidaysMap) state.customHolidaysMap = payload.customHolidaysMap;
    const cfg = normalizeEmailAlertConfig_(payload && payload.emailConfig ? payload.emailConfig : state.emailConfig);

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const allVisibleSheets = ss.getSheets().filter(function (s) {
      const n = s.getName();
      return !s.isSheetHidden() && n !== '점검이력_DB' && n !== OCR_QUEUE_SHEET_NAME && n !== REVIEW_LOG_SHEET_NAME && n !== SCHEDULE_DB_SHEET_NAME;
    });

    const audit = auditPartOverdueInspections_(ss, allVisibleSheets, pm, state, cfg.checkMode);
    const todayStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    const subject = '[테스트·예방점검 알림] ' + pm.label + (audit.overdueItems.length > 0 ? ' 미완료 ' + audit.overdueItems.length + '건' : ' 현재 누락 없음') + ' (' + todayStr + ')';
    const htmlBody = buildOverdueEmailHtml_(audit, todayStr, true);
    MailApp.sendEmail({ to: recipients, subject: subject, htmlBody: htmlBody });

    return jsonResponse({
      success: true,
      isScheduleAlert: true,
      sentTo: recipients,
      overdueCount: audit.overdueItems.length,
      message: pm.label + ' 테스트 메일을 발송했습니다. (' + recipients + ')'
    });
  } catch (err) {
    return jsonResponse({ success: false, isScheduleAlert: true, error: err.toString() });
  }
}

/**
 * =========================================================================
 * [신규] 보일러전기 EP SMPS 전용 사진인식 엔진 (ONE PLANT 통합)
 * - epGetInitBundle : 보일러전기(주간) 시트의 전주 금주스파크 + 외부 PNL 상태 시트(#3(3)) 일괄 조회
 * - epExtractBatch  : 7장 단위 배치 사진 -> gemini-3.6-flash / gemini-3.8-flash 구조화 JSON 추출
 * =========================================================================
 */
const EP_GEMINI_PRIORITY_MODELS = [
  'gemini-3.6-flash',
  'gemini-3.8-flash',
  'gemini-2.5-flash',
  'gemini-4-hydrogen',
  'gemini-3.5-flash-lite',
  'gemini-3.1-flash-lite',
  'gemini-2.5-flash-lite'
];

function getEpCandidateModels_(apiKey) {
  const result = [];
  const addUnique = function (name) {
    if (name && result.indexOf(name) === -1) result.push(name);
  };
  EP_GEMINI_PRIORITY_MODELS.forEach(addUnique);
  try {
    const discovered = getOcrCandidateModels_(apiKey, 'gemini-3.6-flash');
    for (let i = 0; i < discovered.length; i++) {
      addUnique(discovered[i]);
      if (result.length >= 8) break;
    }
  } catch (e) {}
  return result;
}

/**
 * #3(3) PNL 상태 시트 안전 조회
 * - 권한 없는 외부 시트를 기본값으로 openById 하면 Apps Script가 try/catch 불가 HTML 오류를 반환(CORS Failed to fetch)하므로
 *   1) 현재 예방점검 스프레드시트 내부의 'EP_PNL상태'/'PNL상태' 탭 우선 조회
 *   2) 사용자가 스크립트 속성(PNL_STATUS_SPREADSHEET_ID)을 직접 등록한 경우에만 외부 시트 조회
 */
function epReadPnlStatusSheet_(mainSs) {
  const entries = [];
  try {
    let psheet = null;
    if (mainSs) {
      psheet = mainSs.getSheetByName('EP_PNL상태') || mainSs.getSheetByName('PNL상태') || null;
    }
    if (!psheet) {
      const props = PropertiesService.getScriptProperties();
      const pnlSheetId = String(props.getProperty('PNL_STATUS_SPREADSHEET_ID') || '').trim();
      if (pnlSheetId) {
        const pss = SpreadsheetApp.openById(pnlSheetId);
        const curYear = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy');
        psheet = pss.getSheetByName(curYear + '년') || pss.getSheetByName('2026년') || pss.getSheets()[0];
      }
    }
    if (!psheet) {
      return {
        ok: false,
        entries: [],
        note: '전주 스파크 자동 연동 완료 · #3(3) 모듈은 미입력 유지(직접 선택)'
      };
    }
    const maxRow = Math.min(80, psheet.getLastRow());
    if (maxRow >= 3) {
      const vals = psheet.getRange(3, 1, maxRow - 2, 3).getValues();
      let currentPnl = '';
      for (let r = 0; r < vals.length; r++) {
        const pnlCell = String(vals[r][0] || '').trim();
        if (pnlCell) currentPnl = pnlCell;
        const modNo = String(vals[r][1] || '').trim();
        const statusRaw = vals[r][2];
        if (currentPnl && modNo && /^\d+$/.test(modNo)) {
          const mapped = epMapPnlStatus_(statusRaw);
          entries.push({ pnl: currentPnl, modNo: modNo, kind: 'driver', device: currentPnl + ' Driver Module #' + modNo, value: mapped });
          entries.push({ pnl: currentPnl, modNo: modNo, kind: 'hv', device: currentPnl + ' HV Module #' + modNo, value: mapped });
        }
      }
    }
    return {
      ok: entries.length > 0,
      entries: entries,
      note: entries.length > 0
        ? ('PNL 상태 시트(' + psheet.getName() + ') ' + entries.length + '개 모듈 자동 연동 완료')
        : 'PNL 상태 시트에서 모듈 데이터를 찾지 못했습니다.'
    };
  } catch (err) {
    Logger.log('epReadPnlStatusSheet_ err: ' + err);
    return {
      ok: false,
      entries: [],
      note: '외부 PNL 상태 시트 연동 건너뜀 (#3(3)은 미입력 유지 · 직접 선택)'
    };
  }
}

function epMapPnlStatus_(rawStatus) {
  const s = String(rawStatus || '').trim();
  if (!s || s === '정지') return '공백';
  if (s.indexOf('불량') !== -1) return '불량';
  if (s.indexOf('운전') !== -1 || s.indexOf('대기') !== -1) return '양호';
  return '공백';
}

function epNormalizePanelCode_(rawPanel) {
  const s = String(rawPanel || '').trim().toUpperCase().replace(/\s+/g, '');
  const m1 = s.match(/([AB]\d{2})/);
  if (m1) return m1[1];
  const m2 = s.match(/(\d{2})([AB])/);
  if (m2) return m2[2] + m2[1];
  return s;
}

function handleEpGetInitBundle(payload) {
  const prevSpark3 = {};
  let page3_3 = [];
  let pnlStatusOk = false;
  let pnlStatusNote = '전주 스파크 자동 연동 완료 · #3(3) 모듈은 미입력 유지(직접 선택)';
  let ss = null;

  // 1. 보일러전기(주간) 시트에서 3호기 전기집진기(1) 직전 주 금주 스파크 자동 추출
  try {
    ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const targetName = String((payload && payload.sheetName) || '보일러전기(주간)');
    const sheet = ss.getSheetByName(targetName);
    if (sheet) {
      const parsed = parseInspectionSheet(sheet);
      const blockById = {};
      (parsed.blocks || []).forEach(function (b) { blockById[b.id] = b; });

      for (let i = 0; i < (parsed.items || []).length; i++) {
        const it = parsed.items[i];
        const blk = blockById[it.blockId];
        if (!blk || String(blk.title || '').indexOf('#3') === -1 || String(blk.title || '').indexOf('전기집진기(1)') === -1) continue;

        const meta = Array.isArray(it.meta) ? it.meta : [];
        const equip = String(meta[1] || it.label || '').trim();
        const itemTitle = String(meta[2] || it.label || '').trim();
        if (itemTitle.indexOf('스파크') === -1) continue;

        const panel = epNormalizePanelCode_(equip);
        if (!/^[AB]\d{2}$/.test(panel)) continue;

        // 직전 주 열(dates[1])의 금주 스파크 우선 사용, 없으면 현재 열 전주 스파크 사용
        if (itemTitle.indexOf('금주') !== -1) {
          const prevDateObj = blk.dates && blk.dates.length > 1 ? blk.dates[1] : null;
          if (prevDateObj && it.valuesByDate && it.valuesByDate[prevDateObj.label]) {
            const pv = String(it.valuesByDate[prevDateObj.label].value || '').trim();
            if (pv !== '') prevSpark3[panel] = pv;
          }
        } else if (itemTitle.indexOf('전주') !== -1 && prevSpark3[panel] === undefined) {
          const cv = String(it.currentValue || '').trim();
          if (cv !== '') prevSpark3[panel] = cv;
        }
      }
    }
  } catch (e1) {
    Logger.log('epGetInitBundle prevSpark3 err: ' + e1);
  }

  // 2. PNL 상태 시트 안전 조회 (내부 탭 또는 사용자가 직접 등록한 외부 ID만 사용)
  const pnlRes = epReadPnlStatusSheet_(ss);
  page3_3 = pnlRes.entries || [];
  pnlStatusOk = Boolean(pnlRes.ok);
  pnlStatusNote = pnlRes.note || pnlStatusNote;

  return jsonResponse({
    success: true,
    isEpOcr: true,
    prevSpark3: prevSpark3,
    page3_3: page3_3,
    pnlStatusOk: pnlStatusOk,
    pnlStatusNote: pnlStatusNote
  });
}

function callEpGeminiExtract_(images) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return { success: false, retryable: false, error: '스크립트 속성에 GEMINI_API_KEY가 설정되어 있지 않습니다.' };
  }
  if (!Array.isArray(images) || images.length === 0) {
    return { success: true, modelUsed: 'preset-only', data: { panels: [], chamber_dust: [], motors: [] } };
  }

  const systemPrompt = [
    '당신은 발전소 EP-SMPS 및 보조 설비 점검 사진을 분석하여 구조화된 JSON만 반환하는 추출기입니다.',
    '마크다운이나 설명 없이 유효한 JSON 객체 하나만 출력하세요.',
    '규칙 1: 10~30번대(11~34), 40~50번대(41~54), 60번대(61~64) 모터 전류는 이미 고정값으로 처리되므로 추출하지 말고 motors는 []로 반환하세요.',
    '규칙 2: 단위 표기 없이 숫자 1개만 단독 표시된 경우 전류(A) 값으로 간주하세요.',
    '규칙 3: 3호기 SMPS 모듈 화면(A11, A12, A21, A22, A31, A32, B11, B12, B21, B22, B31, B32)은 병렬 구조이므로 각 모듈의 전압, 전류, 온도, 누적 스파크(spark_cum) 원시 숫자를 빠짐없이 읽으세요. 온도 매핑을 절대 혼동하지 마세요: Temperature OIL(Oil Temp)=hv_temp, Temperature Main(Main Temp)=drive_temp, Dynamic T-Lim(T-Lim)=t_lim 입니다. Temperature Main 값을 hv_temp에 넣거나 drive_temp를 0으로 채우지 말고 화면 각 항목의 실제 숫자를 정확히 분리해 넣으세요.',
    '규칙 4: 4호기 NWL TR 화면(A11, A12, A21, A22, A31, A32, B11, B12, B21, B22, B31, B32)은 V AC(pri_v), A AC(pri_a), kV DC(sec_kv), mA DC(sec_ma), Tank T(hv_temp), IGBT T(drive_temp), SPM(spark_spm) 값을 읽으세요. panel 코드는 반드시 A11~B32 형식(예: A21, B11)으로 출력하세요.',
    '규칙 5: 하전실 온도(A측/B측, TT-26, TT-27), Dust 농도, 4호기 분당 스파크(SPM)를 읽으세요.',
    '규칙 6: 1,2,30번대 및 60번대 모터 전류 추출은 생략하고, motors 배열은 빈 배열([])로 두세요.',
    '규칙 7 (허위 데이터 절대 금지): 사진에 실제로 보이지 않거나 흐려서 판독 불가능한 패널·항목·숫자는 절대 추측하거나 0 또는 임의의 숫자로 지어내지 마세요. 사진에 없는 패널은 panels 배열에 포함하지 말고, 확인되지 않는 항목은 반드시 null 또는 빈 배열([])로 비워두세요.',
    '반환 JSON 형식:',
    '{"panels":[{"unit":"3호기","panel":"A11","pri_v":[],"pri_a":[],"sec_kv":[],"sec_ma":[],"hv_temp":[],"drive_temp":[],"t_lim":[],"spark_cum":null,"spark_spm":null}],"chamber_dust":[{"unit":"3호기","tt_a":null,"tt_b":null,"dust":null}],"motors":[]}'
  ].join('\n');

  const parts = [{ text: systemPrompt }];
  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    if (!img || !img.base64) continue;
    parts.push({
      inlineData: {
        mimeType: img.mimeType || 'image/jpeg',
        data: img.base64
      }
    });
  }

  const reqBodyMinimal = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json',
      thinkingConfig: {
        thinkingLevel: 'MINIMAL'
      }
    }
  };
  const reqBodyPlain = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };

  const candidateModels = getEpCandidateModels_(apiKey);
  let lastErr = null;
  let lastRetryable = false;
  let modelUsed = '';
  let parsedApi = null;
  const retryableModels = [];

  for (let round = 0; round < 2 && !parsedApi; round++) {
    const modelsThisRound = round === 0 ? candidateModels : retryableModels.slice(0, 3);
    if (modelsThisRound.length === 0) break;
    if (round === 1) {
      Utilities.sleep(2500);
    }

    for (let m = 0; m < modelsThisRound.length; m++) {
      const modelName = modelsThisRound[m];
      const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + modelName + ':generateContent?key=' + encodeURIComponent(apiKey);
      try {
        let res = UrlFetchApp.fetch(url, {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify(reqBodyMinimal),
          muteHttpExceptions: true
        });
        let code = res.getResponseCode();
        let text = res.getContentText();
        if (code === 400 && /thinking/i.test(text)) {
          res = UrlFetchApp.fetch(url, {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify(reqBodyPlain),
            muteHttpExceptions: true
          });
          code = res.getResponseCode();
          text = res.getContentText();
        }
        if (code >= 200 && code < 300) {
          modelUsed = modelName;
          parsedApi = JSON.parse(text);
          break;
        }
        lastErr = 'Gemini API 오류 (' + code + ') [' + modelName + ']: ' + text.slice(0, 220);
        if (code === 404) {
          continue; // 미지원 모델 즉시 건너뜀
        }
        if (code === 429 || code === 503 || code >= 500) {
          lastRetryable = true;
          if (round === 0 && retryableModels.indexOf(modelName) === -1) {
            retryableModels.push(modelName);
          }
          continue; // 지연 없이 즉시 다음 후보 모델로 우회
        }
        return { success: false, retryable: false, error: lastErr };
      } catch (fetchErr) {
        lastErr = String(fetchErr && fetchErr.message || fetchErr);
        lastRetryable = true;
        if (round === 0 && retryableModels.indexOf(modelName) === -1) {
          retryableModels.push(modelName);
        }
      }
    }
  }

  if (!parsedApi) {
    return { success: false, retryable: lastRetryable, error: lastErr || '모든 Gemini 후보 모델 호출에 실패했습니다.' };
  }

  const candParts = (parsedApi.candidates && parsedApi.candidates[0] && parsedApi.candidates[0].content && parsedApi.candidates[0].content.parts) || [];
  const rawText = candParts.map(function (p) { return p.text || ''; }).join('').trim() || '{}';
  let cleaned = rawText.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
  let extracted = null;
  try {
    extracted = JSON.parse(cleaned);
  } catch (parseErr) {
    const firstBrace = cleaned.indexOf('{');
    const lastBrace = cleaned.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      extracted = JSON.parse(cleaned.slice(firstBrace, lastBrace + 1));
    } else {
      throw parseErr;
    }
  }
  return { success: true, modelUsed: modelUsed, data: extracted };
}

function handleEpExtractBatch(payload) {
  try {
    const images = Array.isArray(payload && payload.images) ? payload.images : [];
    if (images.length === 0) {
      return jsonResponse({ success: false, isEpOcr: true, error: '전송할 이미지가 없습니다.' });
    }
    const res = callEpGeminiExtract_(images);
    if (!res.success) {
      return jsonResponse({ success: false, isEpOcr: true, error: res.error });
    }
    return jsonResponse({
      success: true,
      isEpOcr: true,
      modelUsed: res.modelUsed,
      data: res.data
    });
  } catch (err) {
    return jsonResponse({ success: false, isEpOcr: true, error: err.toString() });
  }
}

function epToNumArray_(val) {
  if (val === null || val === undefined || val === '') return [];
  const arr = Array.isArray(val) ? val : [val];
  const out = [];
  for (let i = 0; i < arr.length; i++) {
    const v = arr[i];
    if (v === null || v === undefined || v === '') continue;
    if (typeof v === 'number') {
      if (!isNaN(v) && isFinite(v)) out.push(v);
      continue;
    }
    const parts = String(v).trim().split(/[\/,\s]+/);
    for (let j = 0; j < parts.length; j++) {
      const cleaned = parts[j].replace(/[^0-9.\-]/g, '');
      if (!cleaned) continue;
      const n = Number(cleaned);
      if (!isNaN(n) && isFinite(n)) out.push(n);
    }
  }
  return out;
}

function epMaxNum_(arr) {
  const nums = epToNumArray_(arr);
  if (!nums.length) return null;
  let m = nums[0];
  for (let i = 1; i < nums.length; i++) if (nums[i] > m) m = nums[i];
  return m;
}

function epSumNum_(arr) {
  const nums = epToNumArray_(arr);
  if (!nums.length) return null;
  let s = 0;
  for (let i = 0; i < nums.length; i++) s += nums[i];
  return s;
}

function epFloorInt_(val) {
  const n = Number(val);
  return (!isNaN(n) && isFinite(n)) ? Math.floor(n) : null;
}

function epFloor1_(val) {
  const n = Number(val);
  return (!isNaN(n) && isFinite(n)) ? (Math.floor(n * 10) / 10).toFixed(1) : null;
}

function epComputeSheetItemMatchKey_(tabKey, item) {
  const meta = Array.isArray(item.meta) ? item.meta : [];
  const equip = String(meta[1] || item.label || '').trim();
  const check = String(meta[2] || item.label || '').trim();
  const normCheck = check.replace(/\s+/g, '').toLowerCase();
  const normEquip = equip.replace(/\s+/g, '').toLowerCase();

  if (tabKey === '#3(1)' || tabKey === '#4(1)') {
    if (normEquip.indexOf('dust') !== -1 || normCheck.indexOf('dust') !== -1 || normCheck.indexOf('먼지') !== -1) {
      return tabKey === '#3(1)' ? '3_dust' : '4_dust';
    }
    const panel = epNormalizePanelCode_(equip);
    if (!/^[AB]\d{2}$/.test(panel)) return '';
    const prefix = (tabKey === '#3(1)' ? '3_' : '4_') + panel + '_';
    if (normCheck.indexOf('1차전압') !== -1) return prefix + 'pri_v';
    if (normCheck.indexOf('1차전류') !== -1) return prefix + 'pri_a';
    if (normCheck.indexOf('2차전압') !== -1) return prefix + 'sec_kv';
    if (normCheck.indexOf('2차전류') !== -1) return prefix + 'sec_ma';
    if (normCheck.indexOf('냉각수') !== -1) return prefix + 'coolant';
    if (normCheck.indexOf('절연유') !== -1) return prefix + 'oil';
    if (normCheck.indexOf('hvmodule') !== -1 || normCheck.indexOf('hv온도') !== -1 || normCheck.indexOf('tankt') !== -1) return prefix + 'hv_temp';
    if (normCheck.indexOf('drivermodule') !== -1 || normCheck.indexOf('driv온도') !== -1 || normCheck.indexOf('igbtt') !== -1) return prefix + 'driv_temp';
    if (normCheck.indexOf('t-lim') !== -1 || normCheck.indexOf('tlim') !== -1) return prefix + 't_lim';
    if (normCheck.indexOf('스파크') !== -1 && normCheck.indexOf('전주') !== -1) return prefix + 'spark_prev';
    if (normCheck.indexOf('스파크') !== -1 && normCheck.indexOf('금주') !== -1) return prefix + 'spark_curr';
    if (normCheck.indexOf('spm') !== -1 || normCheck.indexOf('분당스파크') !== -1) return prefix + 'spm';
    return '';
  }

  if (tabKey === '#3(2)' || tabKey === '#4(2)') {
    const unitPfx = tabKey === '#3(2)' ? '3_' : '4_';
    const mtrMatch = equip.toUpperCase().match(/\b(\d{2}[AB])\b/);
    if (mtrMatch) {
      if (normEquip.indexOf('de') !== -1) return unitPfx + 'DE_' + mtrMatch[1];
      if (normEquip.indexOf('ce') !== -1) return unitPfx + 'CE_' + mtrMatch[1];
      if (normEquip.indexOf('gas') !== -1 || normEquip.indexOf('gds') !== -1) return unitPfx + 'GDS_' + mtrMatch[1];
      if (normEquip.indexOf('meep') !== -1) return unitPfx + 'MEEP_' + mtrMatch[1];
    }
    if (/purge\s+[ab]ir\s+blower/i.test(equip)) {
      if (/-\s*b\b|\bb$/i.test(equip)) return unitPfx + 'PAB_B';
      return unitPfx + 'PAB_A';
    }
    if (normEquip.indexOf('하전실') !== -1 || normCheck.indexOf('tt-26') !== -1 || normCheck.indexOf('tt-27') !== -1) {
      if (normEquip.indexOf('bside') !== -1 || normCheck.indexOf('tt-27') !== -1) return unitPfx + 'CHAMBER_B';
      return unitPfx + 'CHAMBER_A';
    }
    return '';
  }

  if (tabKey === '#3(3)') {
    const pnlMatch = equip.toUpperCase().match(/(\d{2}[AB]|[AB]\d{2})/);
    const modMatch = equip.match(/#\s*(\d+)/);
    if (pnlMatch && modMatch) {
      const panel = epNormalizePanelCode_(pnlMatch[1]);
      const kind = normEquip.indexOf('hv') !== -1 ? 'hv' : 'driver';
      return '3_PNL_' + panel + '_' + kind + '_' + modMatch[1];
    }
    return '';
  }

  return '';
}

function handleEnqueueEpPhotoBatch(payload) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) {
    return jsonResponse({ success: false, isEpOcr: true, error: 'Apps Script 속성에 GEMINI_API_KEY가 설정되어 있지 않습니다.' });
  }

  const images = Array.isArray(payload && payload.images) ? payload.images : [];
  const applyDefaults = Boolean(payload && payload.applyDefaults);
  if (images.length === 0 && !applyDefaults) {
    return jsonResponse({ success: false, isEpOcr: true, error: '등록할 EP 사진 데이터가 비어 있습니다.' });
  }

  const sheetName = String((payload && payload.sheetName) || '보일러전기(주간)').trim();
  const overwriteExisting = Boolean(payload && payload.overwriteExisting);
  const dateLabel = String((payload && payload.dateLabel) || '').trim() || Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy년 M월 d일 HH:mm');
  const batchIndex = Number((payload && payload.batchIndex) || 0);
  const totalBatches = Math.max(1, Number((payload && payload.totalBatches) || 1));

  const batchJson = JSON.stringify({
    images: images,
    applyDefaults: applyDefaults,
    batchIndex: batchIndex,
    totalBatches: totalBatches
  });

  const chunks = [];
  for (let i = 0; i < batchJson.length; i += OCR_CHUNK_SIZE) {
    chunks.push(batchJson.substring(i, i + OCR_CHUNK_SIZE));
  }

  const lock = LockService.getScriptLock();
  let hasLock = false;
  let jobId = '';
  let triggerScheduled = false;

  try {
    hasLock = lock.tryLock(15000);
    if (!hasLock) {
      return jsonResponse({ success: false, isEpOcr: true, error: '잠시 시트가 사용 중입니다. 2초 후 다시 시도해 주세요.' });
    }
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = getOrCreateOcrQueueSheet_(ss);

    const neededCols = 12 + chunks.length;
    if (qSheet.getMaxColumns() < neededCols) {
      qSheet.insertColumnsAfter(qSheet.getMaxColumns(), neededCols - qSheet.getMaxColumns());
    }

    const now = new Date();
    jobId = 'EP_' + Utilities.formatDate(now, 'Asia/Seoul', 'yyyyMMdd_HHmmss') + '_' + (batchIndex + 1) + 'of' + totalBatches + '_' + Math.floor(Math.random() * 900 + 100);
    const createdAt = Utilities.formatDate(now, 'Asia/Seoul', 'MM/dd HH:mm:ss');
    const summaryLabel = 'EP SMPS 배치 ' + (batchIndex + 1) + '/' + totalBatches + ' (' + images.length + '장' + (applyDefaults ? ' + 고정값·PNL' : '') + ' · 서버 자동 처리 대기)';

    const rowValues = [
      jobId,
      createdAt,
      sheetName,
      'EP_SMPS_BATCH',
      applyDefaults ? 'ep_init' : 'ep_batch',
      overwriteExisting ? 'TRUE' : 'FALSE',
      dateLabel,
      '대기중',
      summaryLabel,
      0,
      'application/ep-batch-json',
      chunks.length
    ].concat(chunks);

    const targetRow = qSheet.getLastRow() + 1;
    if (chunks.length > 0) {
      qSheet.getRange(targetRow, 13, 1, chunks.length).setNumberFormat('@');
    }
    qSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    SpreadsheetApp.flush();

    triggerScheduled = scheduleOcrQueueWorker_(5000);
  } catch (err) {
    return jsonResponse({ success: false, isEpOcr: true, error: 'EP 대기열 등록 오류: ' + err.toString() });
  } finally {
    if (hasLock) lock.releaseLock();
  }

  return jsonResponse({
    success: true,
    isEpOcr: true,
    jobId: jobId,
    status: '대기중',
    triggerScheduled: triggerScheduled
  });
}

function runEpQueueBatchCore_(rawBatchJson, targetSheet, parsed, applyDefaultsFlag) {
  const startMs = Date.now();
  let batchObj = null;
  try {
    batchObj = JSON.parse(String(rawBatchJson || '{}'));
  } catch (e) {
    return { success: false, retryable: false, error: 'EP 배치 데이터 파싱 실패: ' + e.toString() };
  }

  const images = Array.isArray(batchObj.images) ? batchObj.images : [];
  const applyDefaults = Boolean(applyDefaultsFlag || batchObj.applyDefaults);
  const batchNo = Number(batchObj.batchIndex || 0) + 1;
  const totalBatches = Math.max(1, Number(batchObj.totalBatches || 1));

  // 1. 시트 5개 전기집진기 블록의 446개 항목 인덱스 생성
  const blockTabMap = {};
  (parsed.blocks || []).forEach(function (b) {
    const t = String(b.title || '').replace(/\s+/g, '');
    if (t.indexOf('#3전기집진기(1)') !== -1) blockTabMap[b.id] = '#3(1)';
    else if (t.indexOf('#3전기집진기(2)') !== -1) blockTabMap[b.id] = '#3(2)';
    else if (t.indexOf('#3전기집진기(3)') !== -1) blockTabMap[b.id] = '#3(3)';
    else if (t.indexOf('#4전기집진기(1)') !== -1) blockTabMap[b.id] = '#4(1)';
    else if (t.indexOf('#4전기집진기(2)') !== -1) blockTabMap[b.id] = '#4(2)';
  });

  const itemByMatchKey = {};
  const blockById = {};
  (parsed.blocks || []).forEach(function (b) { blockById[b.id] = b; });
  const prevSpark3 = {};

  (parsed.items || []).forEach(function (it) {
    const tabKey = blockTabMap[it.blockId];
    if (!tabKey) return;
    const mk = epComputeSheetItemMatchKey_(tabKey, it);
    if (mk && !itemByMatchKey[mk]) {
      itemByMatchKey[mk] = it;
    }
    if (tabKey === '#3(1)' && mk && /_spark_curr$/.test(mk)) {
      const panel = mk.replace(/^3_/, '').replace(/_spark_curr$/, '');
      const blk = blockById[it.blockId];
      const prevDateObj = blk && blk.dates && blk.dates.length > 1 ? blk.dates[1] : null;
      if (prevDateObj && it.valuesByDate && it.valuesByDate[prevDateObj.label]) {
        const pv = String(it.valuesByDate[prevDateObj.label].value || '').trim();
        if (pv !== '') prevSpark3[panel] = pv;
      }
    }
  });

  const valueByMatchKey = {};
  const setVal = function (mk, v) {
    if (!mk || v === null || v === undefined || String(v).trim() === '') return;
    valueByMatchKey[mk] = String(v).trim();
  };

  // 2. 첫 번째 배치(applyDefaults=true)일 때 고정값 + 전주 스파크 + 외부 PNL 상태(#3(3)) 반영
  if (applyDefaults) {
    const PANELS = ['A11', 'A12', 'A21', 'A22', 'A31', 'A32', 'B11', 'B12', 'B21', 'B22', 'B31', 'B32'];
    const COOLANT_3_PRESET = {
      A11: '50% ~ 25%', A12: '~75%', A21: '75% ~ 50%', A22: '75% ~ 50%',
      A31: '75% ~ 50%', A32: '75% ~ 50%', B21: '~75%', B22: '50% ~ 25%',
      B31: '75% ~ 50%', B32: '75% ~ 50%'
    };
    PANELS.forEach(function (p) {
      if (COOLANT_3_PRESET[p]) setVal('3_' + p + '_coolant', COOLANT_3_PRESET[p]);
      setVal('3_' + p + '_oil', '양호');
      setVal('3_' + p + '_spark_prev', prevSpark3[p] !== undefined ? prevSpark3[p] : '0');
      setVal('4_' + p + '_oil', '양호');
    });

    const deIds = ['11A', '12A', '13A', '14A', '21A', '22A', '23A', '24A', '31A', '32A', '33A', '34A', '11B', '12B', '13B', '14B', '21B', '22B', '23B', '24B', '31B', '32B', '33B', '34B'];
    const ceIds = ['41A', '42A', '43A', '44A', '41B', '42B', '43B', '44B'];
    const gdsIds = ['51A', '52A', '53A', '54A', '51B', '52B', '53B', '54B'];
    const meepIds = ['61A', '62A', '63A', '64A', '61B', '62B', '63B', '64B'];

    deIds.forEach(function (id) { setVal('3_DE_' + id, '0.3'); setVal('4_DE_' + id, '0.5'); });
    ceIds.forEach(function (id) { setVal('3_CE_' + id, 'N/A'); setVal('4_CE_' + id, 'N/A'); });
    gdsIds.forEach(function (id) { setVal('3_GDS_' + id, 'N/A'); setVal('4_GDS_' + id, 'N/A'); });
    meepIds.forEach(function (id) { setVal('3_MEEP_' + id, '1.1'); setVal('4_MEEP_' + id, '0.7'); });
    setVal('3_PAB_A', 'N/A'); setVal('3_PAB_B', 'N/A');
    setVal('4_PAB_A', 'N/A'); setVal('4_PAB_B', 'N/A');

    // PNL 상태 시트(#3(3)) 안전 연동 (내부 탭 또는 직접 등록된 외부 ID만 조회)
    try {
      const parentSs = targetSheet ? targetSheet.getParent() : null;
      const pnlRes = epReadPnlStatusSheet_(parentSs);
      (pnlRes.entries || []).forEach(function (entry) {
        const pCode = epNormalizePanelCode_(entry.pnl);
        if (pCode && entry.modNo) {
          setVal('3_PNL_' + pCode + '_' + entry.kind + '_' + entry.modNo, entry.value);
        }
      });
    } catch (pnlErr) {
      Logger.log('EP bg PNL skip: ' + pnlErr);
    }
  }

  // 3. Gemini EP 전용 사진 추출 (사진이 있는 배치)
  let modelUsed = 'preset-only';
  if (images.length > 0) {
    const gemRes = callEpGeminiExtract_(images);
    if (!gemRes.success) {
      return { success: false, retryable: gemRes.retryable, error: gemRes.error };
    }
    modelUsed = gemRes.modelUsed || 'gemini';
    const data = gemRes.data || {};

    (data.panels || []).forEach(function (p) {
      const unit = String(p.unit || '').trim();
      const panel = epNormalizePanelCode_(p.panel);
      if (!/^[AB]\d{2}$/.test(panel)) return;
      if (unit.indexOf('3') !== -1) {
        const v1 = epFloorInt_(epMaxNum_(p.pri_v));
        const a1 = epFloorInt_(epSumNum_(p.pri_a));
        const v2 = epFloorInt_(epMaxNum_(p.sec_kv));
        const a2 = epFloorInt_(epSumNum_(p.sec_ma));
        const rawHv = p.hv_temp !== undefined ? p.hv_temp : (p.oil_temp !== undefined ? p.oil_temp : p.temp_oil);
        const rawDr = p.drive_temp !== undefined ? p.drive_temp : (p.driver_temp !== undefined ? p.driver_temp : (p.driv_temp !== undefined ? p.driv_temp : (p.main_temp !== undefined ? p.main_temp : p.temp_main)));
        const rawTl = p.t_lim !== undefined ? p.t_lim : (p.tlim !== undefined ? p.tlim : p.dynamic_t_lim);
        const hv = epFloorInt_(epMaxNum_(rawHv));
        const dr = epFloorInt_(epMaxNum_(rawDr));
        const tl = epFloorInt_(epMaxNum_(rawTl));
        const sp = p.spark_cum != null ? epFloorInt_(epMaxNum_(p.spark_cum)) : null;

        if (v1 !== null) setVal('3_' + panel + '_pri_v', v1);
        if (a1 !== null) setVal('3_' + panel + '_pri_a', a1);
        if (v2 !== null) setVal('3_' + panel + '_sec_kv', v2);
        if (a2 !== null) setVal('3_' + panel + '_sec_ma', a2);
        if (hv !== null) setVal('3_' + panel + '_hv_temp', hv);
        if (dr !== null) setVal('3_' + panel + '_driv_temp', dr);
        if (tl !== null) setVal('3_' + panel + '_t_lim', tl);
        if (sp !== null) setVal('3_' + panel + '_spark_curr', sp);
      } else if (unit.indexOf('4') !== -1) {
        const v1 = epFloorInt_(epMaxNum_(p.pri_v));
        const a1 = epFloorInt_(epSumNum_(p.pri_a));
        const v2 = epFloorInt_(epMaxNum_(p.sec_kv));
        const a2 = epFloorInt_(epSumNum_(p.sec_ma));
        const rawHv = p.hv_temp !== undefined ? p.hv_temp : p.tank_temp;
        const rawDr = p.drive_temp !== undefined ? p.drive_temp : (p.driver_temp !== undefined ? p.driver_temp : (p.driv_temp !== undefined ? p.driv_temp : p.igbt_temp));
        const hv = epFloorInt_(epMaxNum_(rawHv));
        const dr = epFloorInt_(epMaxNum_(rawDr));
        const spm = p.spark_spm != null ? epFloorInt_(epMaxNum_(p.spark_spm)) : null;

        if (v1 !== null) setVal('4_' + panel + '_pri_v', v1);
        if (a1 !== null) setVal('4_' + panel + '_pri_a', a1);
        if (v2 !== null) setVal('4_' + panel + '_sec_kv', v2);
        if (a2 !== null) setVal('4_' + panel + '_sec_ma', a2);
        if (hv !== null) setVal('4_' + panel + '_hv_temp', hv);
        if (dr !== null) setVal('4_' + panel + '_driv_temp', dr);
        if (spm !== null) setVal('4_' + panel + '_spm', spm);
      }
    });

    (data.chamber_dust || []).forEach(function (c) {
      const unit = String(c.unit || '').trim();
      const valA = c.tt_a != null ? c.tt_a : c.tt26;
      const valB = c.tt_b != null ? c.tt_b : c.tt27;
      if (unit.indexOf('3') !== -1) {
        if (valA != null) setVal('3_CHAMBER_A', epFloorInt_(valA));
        if (valB != null) setVal('3_CHAMBER_B', epFloorInt_(valB));
        if (c.dust != null) setVal('3_dust', epFloor1_(c.dust));
      } else if (unit.indexOf('4') !== -1) {
        if (valA != null) setVal('4_CHAMBER_A', epFloorInt_(valA));
        if (valB != null) setVal('4_CHAMBER_B', epFloorInt_(valB));
        if (c.dust != null) setVal('4_dust', epFloor1_(c.dust));
      }
    });

    (data.motors || []).forEach(function (m) {
      const num = parseInt(String(m.code || '').replace(/\D/g, ''), 10);
      if (!isNaN(num)) {
        const isFixed = (num >= 11 && num <= 34) || (num >= 61 && num <= 64) || (num >= 40 && num <= 59);
        if (isFixed) return;
      }
      const unit = String(m.unit || '').trim();
      const side = String(m.side || '').toUpperCase().indexOf('B') !== -1 ? 'B' : 'A';
      const u = unit.indexOf('4') !== -1 ? '4' : '3';
      const val = epFloor1_(m.current);
      if (val !== null && String(m.group || '').toUpperCase() === 'PAB') {
        setVal(u + '_PAB_' + side, val);
      }
    });
  }

  const matches = [];
  Object.keys(valueByMatchKey).forEach(function (mk) {
    const it = itemByMatchKey[mk];
    if (it && it.key) {
      matches.push({ key: it.key, value: valueByMatchKey[mk] });
    }
  });

  return {
    success: true,
    matches: matches,
    detectedTitle: 'EP 배치 ' + batchNo + '/' + totalBatches + ' (' + images.length + '장)',
    model: modelUsed,
    elapsedSec: Math.max(1, Math.round((Date.now() - startMs) / 1000))
  };
}

/**
 * =========================================================================
 * [신규] 작업지시서 사진 AI 자동 추출 (순수 읽기/추출 전용 · 시트 접근 없음 · 충돌 0%)
 * - 한국중부발전(보령발전본부) 작업지시서 표준 양식 최적화:
 *   설계일(designDate = 설계일정 시작일), 준공예정일(dueDate = 설계일정 종료일),
 *   호기(unit), 오더번호(orderNo), 설비구분(equipType), 오더제목(title), 설계자(designer),
 *   작업시방 메모(titleNote = H열 오더제목 셀 메모 저장용)
 * - 정비내용, 고장원인, 실준공일, 정비원, 공량(M/H)은 의도적으로 추출 제외
 * =========================================================================
 */
function extractWorkOrderPhotoCore_(imageBase64, mimeType, deptHint) {
  const startMs = Date.now();
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
    if (!apiKey) {
      return { success: false, retryable: false, error: '스크립트 속성에 GEMINI_API_KEY가 등록되어 있지 않습니다.' };
    }
    if (!imageBase64) {
      return { success: false, retryable: false, error: '전송된 사진 데이터가 비어 있습니다.' };
    }

    const todayStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    const curYear = todayStr.slice(0, 4);

    const promptText = [
      '당신은 한국중부발전 보령발전본부 작업지시서(출력물, SAP/ERP 화면, 메모/캡처) 사진에서 신규 작업 등록용 정보를 정확히 추출하는 AI입니다.',
      '마크다운이나 부가 설명 없이 유효한 JSON 객체 하나만 반환하세요.',
      '오늘 날짜는 ' + todayStr + ' (' + curYear + '년) 입니다.' + (deptHint ? (' 현재 담당 과는 ' + deptHint + ' 입니다.') : ''),
      '',
      '[추출할 항목 및 정확한 위치 매핑 규칙]',
      '1. designDate (설계일, YYYY-MM-DD):',
      '   - 반드시 "설계일정 : YYYY-MM-DD ~ YYYY-MM-DD" 의 앞쪽 [시작 날짜]를 사용하세요! (예: "2026-12-16 ~ 2026-12-28" -> "2026-12-16")',
      '   - "발행일자"가 따로 있더라도 "설계일정"이 있으면 무조건 설계일정의 시작 날짜를 우선 사용하세요. 설계일정이 아예 없을 때만 발행일자/요청일을 사용하세요.',
      '2. dueDate (준공 예정일, YYYY-MM-DD):',
      '   - 반드시 "설계일정 : YYYY-MM-DD ~ YYYY-MM-DD" 의 뒤쪽 [종료 날짜]를 사용하세요! (예: "2026-12-16 ~ 2026-12-28" -> "2026-12-28")',
      '   - 설계일정이 없으면 완료예정일/마감일을 사용하고, 없으면 "".',
      '3. unit (호기):',
      '   - 우측 상단 박스(예: "보령3,4호기 공용설비", "보령3호기" 등) 또는 제목/대상설비를 보고 "#1", "#2", "#3", "#4", "공용" 중 하나로 정규화하세요.',
      '   - 예: "보령3,4호기 공용설비" 또는 "공용" 또는 "#3,4" -> "공용", "보령3호기" -> "#3", "보령4호기" -> "#4". 알 수 없으면 "".',
      '4. orderNo (오더번호):',
      '   - "오더번호 : 1506242" 처럼 적힌 숫자·영문 원문 그대로 추출하세요. 없으면 "".',
      '5. equipType (설비구분):',
      '   - 시트에 부서 기본값이 자동 채워지므로, 사진에 명시적인 설비구분 칸이 없으면 빈 문자열("")로 두세요. ("경상오더", "중요작업" 같은 오더유형은 넣지 마세요.)',
      '6. title (오더제목):',
      '   - "오더제목 : [장비임차] 지게차 장비임차" 등 오더제목 원문 한 줄을 그대로 추출하세요.',
      '7. designer (설계자):',
      '   - "설계부서 : 전기기술부 터빈전기과 (여광재 : 2552)" 의 괄호 안 이름 또는 하단 결재란 "담당"의 사람 이름만 추출하세요. (예: "여광재" — 내선번호 ": 2552"는 제거!)',
      '8. titleNote (작업시방 메모 — 시트 H열 오더제목 셀의 메모로 저장될 텍스트):',
      '   - 사진에 있는 "□ 대상설비", "□ 작업시방" 본문 전체, 그리고 "□ 장비임차" 또는 "□ 자재" 표가 있으면 핵심 내역을 사람이 보기 좋게 줄바꿈(\\n)으로 정리해 담아주세요.',
      '   - 형식 예시:',
      '     [대상설비] 10420720 : AIR COMPRESSOR-D',
      '     [작업시방]',
      '     고압전동기 정비를 위한 Motor 이송 관련입니다.',
      '     1. 작업대상: ...',
      '     2. 작업내용: ...',
      '     [장비임차] 지게차 7ton/1시간 2.00식 (200,000원, 전국지게차연)',
      '   - 대상설비/작업시방/장비임차/자재 내용이 전혀 없는 단순 목록 사진이면 "".',
      '',
      '[절대 제외 규칙]',
      '- 정비내용, 고장원인, 실준공일, 정비원, 공량(M/H)은 사용자가 정비 후 직접 입력하므로 절대 추출하지 마세요.',
      '- 사진 1장에 작업지시서가 여러 건(목록/표) 보이면 orders 배열에 위에서부터 순서대로 모두 담아주세요.',
      '- 사진에 없는 값은 추측해서 지어내지 말고 반드시 빈 문자열("")로 두세요.',
      '',
      '반환 JSON 형식:',
      '{"orders":[{"designDate":"","dueDate":"","unit":"","orderNo":"","equipType":"","title":"","designer":"","titleNote":""}]}'
    ].join('\n');

    const reqBodyMinimal = {
      contents: [{
        role: 'user',
        parts: [
          { text: promptText },
          { inlineData: { mimeType: mimeType || 'image/jpeg', data: imageBase64 } }
        ]
      }],
      generationConfig: {
        temperature: 0.1,
        responseMimeType: 'application/json',
        thinkingConfig: {
          thinkingLevel: 'MINIMAL'
        }
      }
    };
    const reqBodyPlain = {
      contents: reqBodyMinimal.contents,
      generationConfig: {
        temperature: 0.1,
        responseMimeType: 'application/json'
      }
    };

    // 출력물 작업지시서는 초고속 flash-lite 1순위 + MINIMAL 사고 + 동적 후보 모델 자동 우회
    const models = getOcrCandidateModels_(apiKey, 'gemini-3.5-flash-lite');
    let lastErr = '';
    let retryable = false;
    let modelUsed = '';
    let parsedApi = null;
    const woRetryModels = [];

    for (let round = 0; round < 2 && !parsedApi; round++) {
      const roundModels = round === 0 ? models : woRetryModels.slice(0, 3);
      if (roundModels.length === 0) break;
      if (round === 1) Utilities.sleep(2000);

      for (let m = 0; m < roundModels.length; m++) {
        const modelName = roundModels[m];
        const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + modelName + ':generateContent?key=' + encodeURIComponent(apiKey);
        try {
          let res = UrlFetchApp.fetch(url, {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify(reqBodyMinimal),
            muteHttpExceptions: true
          });
          let code = res.getResponseCode();
          let text = res.getContentText();
          if (code === 400 && /thinking/i.test(text)) {
            res = UrlFetchApp.fetch(url, {
              method: 'post',
              contentType: 'application/json',
              payload: JSON.stringify(reqBodyPlain),
              muteHttpExceptions: true
            });
            code = res.getResponseCode();
            text = res.getContentText();
          }
          if (code >= 200 && code < 300) {
            modelUsed = modelName;
            parsedApi = JSON.parse(text);
            break;
          }
          lastErr = 'Gemini API 오류 (' + code + ') [' + modelName + ']: ' + text.slice(0, 200);
          if (code === 404) continue;
          if (code === 429 || code === 503 || code >= 500) {
            retryable = true;
            if (round === 0 && woRetryModels.indexOf(modelName) === -1) woRetryModels.push(modelName);
            continue; // 지연 없이 즉시 다음 고속 모델로 우회
          }
          return { success: false, retryable: false, error: lastErr };
        } catch (fetchErr) {
          retryable = true;
          lastErr = String(fetchErr && fetchErr.message || fetchErr);
          if (round === 0 && woRetryModels.indexOf(modelName) === -1) woRetryModels.push(modelName);
        }
      }
    }

    if (!parsedApi) {
      return { success: false, retryable: retryable, error: lastErr || 'AI 모델 호출에 실패했습니다.' };
    }

    const candParts = (parsedApi.candidates && parsedApi.candidates[0] && parsedApi.candidates[0].content && parsedApi.candidates[0].content.parts) || [];
    const rawText = candParts.map(function (p) { return p.text || ''; }).join('').trim() || '{}';
    const cleaned = rawText.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
    const parsedJson = JSON.parse(cleaned);

    const rawOrders = Array.isArray(parsedJson.orders)
      ? parsedJson.orders
      : (parsedJson && (parsedJson.title || parsedJson.orderNo) ? [parsedJson] : []);

    const normDate = function (raw) {
      const s = String(raw || '').trim();
      if (!s) return '';
      const m1 = s.match(/(\d{4})[.\-\/년\s]+(\d{1,2})[.\-\/월\s]+(\d{1,2})/);
      if (m1) {
        return m1[1] + '-' + ('0' + m1[2]).slice(-2) + '-' + ('0' + m1[3]).slice(-2);
      }
      const m2 = s.match(/^(\d{1,2})[.\-\/](\d{1,2})$/);
      if (m2) {
        return curYear + '-' + ('0' + m2[1]).slice(-2) + '-' + ('0' + m2[2]).slice(-2);
      }
      return '';
    };

    const normUnit = function (raw) {
      const s = String(raw || '').trim();
      if (!s) return '';
      if (s.indexOf('공용') !== -1 || s.indexOf('공통') !== -1 || /[1-4]\s*[,·&~]\s*[1-4]/.test(s)) return '공용';
      const m = s.match(/#?\s*([1-4])\s*호기?/);
      if (m) return '#' + m[1];
      return s;
    };

    const normDesigner = function (raw) {
      let s = String(raw || '').trim();
      if (!s) return '';
      s = s.replace(/\s*[:：]\s*\d+.*$/, '').replace(/\([^)]*\d+[^)]*\)/g, '').trim();
      return s;
    };

    const orders = [];
    for (let i = 0; i < rawOrders.length; i++) {
      const o = rawOrders[i] || {};
      const title = String(o.title || '').trim();
      const orderNo = String(o.orderNo || '').trim();
      if (!title && !orderNo) continue;
      const rawNote = String(o.titleNote || '').replace(/\r\n/g, '\n').trim();
      orders.push({
        designDate: normDate(o.designDate),
        dueDate: normDate(o.dueDate),
        unit: normUnit(o.unit),
        orderNo: orderNo,
        equipType: String(o.equipType || '').trim(),
        title: title,
        designer: normDesigner(o.designer),
        titleNote: rawNote.length > 1800 ? (rawNote.slice(0, 1800) + '\n…') : rawNote
      });
    }

    return {
      success: true,
      modelUsed: modelUsed,
      elapsedSec: Math.max(1, Math.round((Date.now() - startMs) / 1000)),
      orders: orders
    };
  } catch (err) {
    return { success: false, retryable: false, error: err.toString() };
  }
}

function handleOcrWorkOrderPhoto(payload) {
  const imageBase64 = String((payload && payload.imageBase64) || '').trim();
  const mimeType = String((payload && payload.mimeType) || 'image/jpeg').trim() || 'image/jpeg';
  const deptHint = String((payload && payload.deptLabel) || '').trim();
  const res = extractWorkOrderPhotoCore_(imageBase64, mimeType, deptHint);
  if (!res.success) {
    return jsonResponse({ success: false, isWorkOrderOcr: true, error: res.error || 'AI 인식 실패' });
  }
  return jsonResponse({
    success: true,
    isWorkOrderOcr: true,
    modelUsed: res.modelUsed,
    orders: res.orders
  });
}

function handleEnqueueWorkOrderPhoto(payload) {
  const imageBase64 = String((payload && payload.imageBase64) || '').trim();
  const mimeType = String((payload && payload.mimeType) || 'image/jpeg').trim() || 'image/jpeg';
  const workOrderGasUrl = String((payload && payload.workOrderGasUrl) || '').trim();
  const deptLabel = String((payload && payload.deptLabel) || '작업지시서').trim();
  const targetSheet = String((payload && payload.targetSheet) || 'AUTO').trim();
  const fileName = String((payload && payload.fileName) || '').trim();

  if (!imageBase64) {
    return jsonResponse({ success: false, isWorkOrderOcr: true, error: '전송된 사진 데이터가 비어 있습니다.' });
  }
  if (!workOrderGasUrl || workOrderGasUrl.indexOf('https://script.google.com/') !== 0) {
    return jsonResponse({ success: false, isWorkOrderOcr: true, error: '유효한 작업지시서 시트 연동 주소가 아닙니다.' });
  }

  const jobPayloadJson = JSON.stringify({
    imageBase64: imageBase64,
    mimeType: mimeType,
    workOrderGasUrl: workOrderGasUrl,
    deptLabel: deptLabel,
    targetSheet: targetSheet,
    fileName: fileName
  });

  const chunks = [];
  for (let i = 0; i < jobPayloadJson.length; i += OCR_CHUNK_SIZE) {
    chunks.push(jobPayloadJson.substring(i, i + OCR_CHUNK_SIZE));
  }

  const lock = LockService.getScriptLock();
  let hasLock = false;
  let jobId = '';
  let triggerScheduled = false;

  try {
    hasLock = lock.tryLock(15000);
    if (!hasLock) {
      return jsonResponse({ success: false, isWorkOrderOcr: true, error: '잠시 대기열이 사용 중입니다. 2초 후 다시 시도해 주세요.' });
    }
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = getOrCreateOcrQueueSheet_(ss);

    const neededCols = 12 + chunks.length;
    if (qSheet.getMaxColumns() < neededCols) {
      qSheet.insertColumnsAfter(qSheet.getMaxColumns(), neededCols - qSheet.getMaxColumns());
    }

    const now = new Date();
    jobId = 'WO_' + Utilities.formatDate(now, 'Asia/Seoul', 'yyyyMMdd_HHmmss') + '_' + Math.floor(Math.random() * 900 + 100);
    const createdAt = Utilities.formatDate(now, 'Asia/Seoul', 'MM/dd HH:mm:ss');
    const summaryLabel = deptLabel + ' 작업지시서 자동등록 대기중' + (fileName ? (' (' + fileName.slice(0, 20) + ')') : '');

    const rowValues = [
      jobId,
      createdAt,
      '작업지시서 · ' + deptLabel,
      'WORK_ORDER_AUTO',
      targetSheet,
      'FALSE',
      fileName || deptLabel,
      '대기중',
      summaryLabel,
      0,
      'application/wo-photo-json',
      chunks.length
    ].concat(chunks);

    const targetRow = qSheet.getLastRow() + 1;
    if (chunks.length > 0) {
      qSheet.getRange(targetRow, 13, 1, chunks.length).setNumberFormat('@');
    }
    qSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    SpreadsheetApp.flush();

    triggerScheduled = scheduleOcrQueueWorker_(3000);
  } catch (err) {
    return jsonResponse({ success: false, isWorkOrderOcr: true, error: '작업지시서 대기열 접수 오류: ' + err.toString() });
  } finally {
    if (hasLock) lock.releaseLock();
  }

  return jsonResponse({
    success: true,
    isWorkOrderOcr: true,
    jobId: jobId,
    status: '대기중',
    triggerScheduled: triggerScheduled
  });
}

function runWorkOrderQueueJobCore_(rawPayloadJson) {
  const startMs = Date.now();
  let jobObj = null;
  try {
    jobObj = JSON.parse(String(rawPayloadJson || '{}'));
  } catch (e) {
    return { success: false, retryable: false, error: '작업지시서 대기열 데이터 파싱 실패: ' + e.toString() };
  }

  const imageBase64 = String(jobObj.imageBase64 || '').trim();
  const mimeType = String(jobObj.mimeType || 'image/jpeg').trim() || 'image/jpeg';
  const workOrderGasUrl = String(jobObj.workOrderGasUrl || '').trim();
  const deptLabel = String(jobObj.deptLabel || '작업지시서').trim();
  const fallbackSheet = String(jobObj.targetSheet || '').trim();

  if (!imageBase64 || !workOrderGasUrl) {
    return { success: false, retryable: false, error: '사진 또는 대상 시트 연동 정보가 누락되었습니다.' };
  }

  const ocrRes = extractWorkOrderPhotoCore_(imageBase64, mimeType, deptLabel);
  if (!ocrRes || !ocrRes.success) {
    return {
      success: false,
      retryable: Boolean(ocrRes && ocrRes.retryable),
      error: (ocrRes && ocrRes.error) || 'AI 인식 실패'
    };
  }

  const orders = Array.isArray(ocrRes.orders) ? ocrRes.orders : [];
  if (orders.length === 0) {
    return { success: false, retryable: false, error: '사진에서 작업지시서(오더번호·오더제목)를 찾지 못했습니다.' };
  }

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  const curMonthName = parseInt(todayStr.slice(5, 7), 10) + '월';
  const registeredLabels = [];
  const dupLabels = [];
  const failErrors = [];
  let savedNoteCount = 0;

  // [속도 핵심: 3회 왕복 -> 1회 통합 호출!]
  // 작업지시서 GAS v7의 createRow가 서버 내부에서 중복검사(checkDuplicate) + 부서 기본값 상속(autoFillDefaults) + H열 메모 저장을 1방에 처리!
  const normKey = function (v) { return String(v == null ? '' : v).replace(/\s+/g, '').toLowerCase(); };
  const batchSeenOrder = {};
  const batchSeenTitle = {};

  for (let i = 0; i < orders.length; i++) {
    const o = orders[i];
    let sheetToUse = curMonthName;
    const dm = String(o.designDate || '').match(/^\d{4}-(\d{2})-\d{2}$/);
    if (dm) {
      const mNum = parseInt(dm[1], 10);
      if (mNum >= 1 && mNum <= 12) sheetToUse = mNum + '월';
    } else if (fallbackSheet && fallbackSheet !== 'ALL' && fallbackSheet !== 'AUTO') {
      sheetToUse = fallbackSheet;
    }

    const titleText = String(o.title || '').trim() || (o.orderNo ? ('오더 ' + o.orderNo) : '');
    if (!titleText) continue;

    // 같은 사진 안의 중복 항목 1차 차단
    const kOrder = normKey(o.orderNo);
    const kTitle = normKey(titleText);
    if ((kOrder && batchSeenOrder[kOrder]) || (!kOrder && kTitle && batchSeenTitle[sheetToUse + '::' + kTitle])) {
      const dTag0 = o.orderNo ? ('[' + o.orderNo + ']') : ('[' + titleText.slice(0, 12) + ']');
      dupLabels.push(sheetToUse + ' ' + dTag0);
      continue;
    }

    const updates = [
      { col: 3, value: o.designDate || todayStr },
      { col: 8, value: titleText },
      { col: 17, value: '미완료' }
    ];
    if (o.dueDate) updates.push({ col: 4, value: o.dueDate });
    if (o.unit) updates.push({ col: 5, value: o.unit });
    if (o.orderNo) updates.push({ col: 6, value: o.orderNo });
    if (o.equipType) updates.push({ col: 7, value: o.equipType });
    if (o.designer) updates.push({ col: 13, value: o.designer });

    const postBody = {
      action: 'createRow',
      sheet: sheetToUse,
      updates: updates,
      checkDuplicate: true,
      autoFillDefaults: true
    };
    if (o.titleNote && String(o.titleNote).trim() !== '') {
      postBody.titleNote = String(o.titleNote).trim();
    }

    try {
      const saveRes = UrlFetchApp.fetch(workOrderGasUrl, {
        method: 'post',
        contentType: 'text/plain;charset=utf-8',
        payload: JSON.stringify(postBody),
        followRedirects: true,
        muteHttpExceptions: true
      });
      const saveCode = saveRes.getResponseCode();
      const saveText = saveRes.getContentText() || '';
      let saveJson = null;
      try { saveJson = JSON.parse(saveText); } catch (e) {}

      if (saveCode >= 200 && saveCode < 300 && saveJson && saveJson.success !== false) {
        if (saveJson.duplicate) {
          const di = saveJson.duplicateInfo || {};
          const dTag = o.orderNo ? ('[' + o.orderNo + ']') : ('[' + titleText.slice(0, 12) + ']');
          dupLabels.push((di.sheet || sheetToUse) + ' ' + (di.rowNumber || '?') + '행 ' + dTag);
          if (kOrder) batchSeenOrder[kOrder] = true;
          if (kTitle) batchSeenTitle[sheetToUse + '::' + kTitle] = true;
          continue;
        }
        if (saveJson.noteSaved) savedNoteCount++;
        const savedSheet = saveJson.sheet || sheetToUse;
        const savedRow = saveJson.rowNumber || '?';
        const idTag = o.orderNo ? ('[' + o.orderNo + ']') : ('[' + titleText.slice(0, 12) + ']');
        registeredLabels.push(savedSheet + ' ' + savedRow + '행 ' + idTag);
        if (kOrder) batchSeenOrder[kOrder] = true;
        if (kTitle) batchSeenTitle[savedSheet + '::' + kTitle] = true;
      } else {
        failErrors.push((saveJson && saveJson.error) || ('시트 저장 오류 HTTP ' + saveCode));
      }
    } catch (postErr) {
      failErrors.push(String(postErr && postErr.message || postErr));
    }
  }

  const elapsedSec = Math.max(1, Math.round((Date.now() - startMs) / 1000));
  if (registeredLabels.length === 0 && dupLabels.length > 0 && failErrors.length === 0) {
    const dupPreview = dupLabels.length <= 2
      ? dupLabels.join(', ')
      : (dupLabels[0] + ' 외 ' + (dupLabels.length - 1) + '건');
    return {
      success: true,
      summary: deptLabel + ' · 이미 등록됨 (' + dupPreview + ') · 중복 등록 방지됨 (' + elapsedSec + '초)'
    };
  }
  if (registeredLabels.length === 0) {
    return {
      success: false,
      retryable: true,
      error: failErrors[0] || '작업지시서 시트 등록에 실패했습니다.'
    };
  }

  const noteSuffix = savedNoteCount > 0 ? ' · 시방메모 포함' : '';
  const dupSuffix = dupLabels.length > 0 ? (' · 중복 ' + dupLabels.length + '건 건너뜀') : '';
  const failSuffix = failErrors.length > 0 ? (' · 실패 ' + failErrors.length + '건') : '';
  const previewLabel = registeredLabels.length <= 2
    ? registeredLabels.join(', ')
    : (registeredLabels[0] + ' 외 ' + (registeredLabels.length - 1) + '건');

  return {
    success: true,
    summary: deptLabel + ' · ' + previewLabel + ' 자동등록 완료 (' + ocrRes.modelUsed + noteSuffix + dupSuffix + failSuffix + ', ' + elapsedSec + '초)'
  };
}

/**
 * =========================================================================
 * [신규] 일간 예방점검 시트 매일 18시 자동 넘김 (E:F -> G:H 우측 이월)
 * - 시트 이름에 '일간'이 포함된 모든 탭(예: 전력기기(일간), 향후 추가되는 일간 탭 포함)을 자동 탐색합니다.
 * - 기존 Code.gs의 주간(금요일 18시)·월간·분기 자동 넘김과 전혀 충돌하지 않습니다.
 * - 오늘 실제로 1건 이상 입력되었거나 날짜 헤더가 '미점검'이 아닌 경우에만 우측으로 이월하고,
 *   주말·공휴일 등 미점검 상태(빈 칸)일 때는 빈 열이 쌓이지 않도록 자동으로 건너뜁니다.
 *
 * [최초 1회 설정 방법]
 * Apps Script 편집기 상단 함수 선택에서 [setupDaily18ShiftTrigger] 선택 후 ▶ 실행
 * =========================================================================
 */
const DAILY_SHIFT_LAST_DATE_PROP = 'PREV_INSP_DAILY_SHIFT_LAST_DATE_V1';
const DAILY_SHIFT_HANDLER_FN = 'autoShiftDailyAt18';

function isDailyInspectionSheetName_(sheetName) {
  const n = String(sheetName || '').trim();
  if (!n) return false;
  if (n === '점검이력_DB' || n === OCR_QUEUE_SHEET_NAME || n === REVIEW_LOG_SHEET_NAME || n === SCHEDULE_DB_SHEET_NAME) {
    return false;
  }
  return n.indexOf('일간') !== -1;
}

/**
 * 단일 일간 시트의 현재 입력 열(보통 E:F)을 우측(G:H)으로 안전하게 이월하고 새 '미점검' 입력 열을 생성
 */
function shiftSingleDailySheet_(sheet, skipIfUninspected) {
  const parsed = parseInspectionSheet(sheet);
  const blocks = parsed && Array.isArray(parsed.blocks) ? parsed.blocks : [];
  if (blocks.length === 0) {
    return { shifted: false, reason: '점검 블록을 찾지 못해 건너뜀' };
  }

  const firstValCol = blocks[0].firstValCol || 5; // 기본 E열(5), F열(6)
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { shifted: false, reason: '데이터 행이 없어 건너뜀' };
  }

  // 오늘 실제 점검 입력 여부 확인 (날짜 헤더가 '미점검'이 아니거나, 데이터 행 E:F에 1건이라도 입력된 경우)
  const colValues = sheet.getRange(1, firstValCol, lastRow, 2).getDisplayValues();
  let hasAnyInspection = false;
  const stampedLabels = [];

  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];
    const hdrText = String((colValues[blk.dateHeaderRow - 1] && colValues[blk.dateHeaderRow - 1][0]) || '').trim();
    if (hdrText && hdrText !== '미점검') {
      hasAnyInspection = true;
      stampedLabels.push(hdrText);
    }
    const startR = Math.max(1, blk.dataStartRow);
    const endR = Math.min(lastRow, blk.dataEndRow);
    for (let r = startR; r <= endR; r++) {
      const v = String((colValues[r - 1] && colValues[r - 1][0]) || '').trim();
      const n = String((colValues[r - 1] && colValues[r - 1][1]) || '').trim();
      if (v !== '' || n !== '') {
        hasAnyInspection = true;
        break;
      }
    }
  }

  if (skipIfUninspected && !hasAnyInspection) {
    return { shifted: false, reason: '미점검(입력값 없음) 상태라 빈 열 생성을 건너뜀' };
  }

  // 기존 E:F 열 너비 보존용 조회
  const valColWidth = sheet.getColumnWidth(firstValCol);
  const noteColWidth = sheet.getColumnWidth(firstValCol + 1);

  // E:F 앞에 새 2열 삽입 -> 기존 E:F는 모든 값·병합·서식·유효성검사 그대로 G:H로 이동
  sheet.insertColumnsBefore(firstValCol, 2);

  // 새 E:F 열 너비 복원
  sheet.setColumnWidth(firstValCol, valColWidth);
  sheet.setColumnWidth(firstValCol + 1, noteColWidth);

  // 이동된 G:H의 서식·테두리·드롭다운 유효성검사를 새 E:F에 그대로 복사
  const shiftedSrc = sheet.getRange(1, firstValCol + 2, lastRow, 2);
  const freshDst = sheet.getRange(1, firstValCol, lastRow, 2);
  shiftedSrc.copyTo(freshDst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  shiftedSrc.copyTo(freshDst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  freshDst.clearContent();

  // 각 블록별 날짜 헤더('미점검' 병합), 서브헤더('점검값'/'점검내용'), 수식 복원
  const shiftedFormulas = shiftedSrc.getFormulasR1C1();
  for (let b = 0; b < blocks.length; b++) {
    const blk = blocks[b];

    // 1) 날짜 헤더 행: E:F 병합 후 '미점검'
    const hdrRange = sheet.getRange(blk.dateHeaderRow, firstValCol, 1, 2);
    hdrRange.breakApart();
    hdrRange.merge();
    hdrRange.setNumberFormat('@').setValue('미점검');
    hdrRange.setHorizontalAlignment('center');

    // 2) 서브헤더 행: G:H의 헤더명('점검값', '점검내용' 등) 그대로 복사
    const srcSubVals = sheet.getRange(blk.subHeaderRow, firstValCol + 2, 1, 2).getDisplayValues()[0];
    const vHdr = String(srcSubVals[0] || blk.valHeader || '점검값').trim() || '점검값';
    const nHdr = String(srcSubVals[1] || blk.noteHeader || '점검내용').trim() || '점검내용';
    sheet.getRange(blk.subHeaderRow, firstValCol, 1, 2).setValues([[vHdr, nHdr]]);

    // 3) 데이터 행 중 수식이 있던 셀이 있다면 수식 유지
    const startR = Math.max(1, blk.dataStartRow);
    const endR = Math.min(lastRow, blk.dataEndRow);
    for (let r = startR; r <= endR; r++) {
      const fRow = shiftedFormulas[r - 1];
      if (!fRow) continue;
      if (fRow[0] && String(fRow[0]).trim() !== '') {
        sheet.getRange(r, firstValCol).setFormulaR1C1(fRow[0]);
      }
      if (fRow[1] && String(fRow[1]).trim() !== '') {
        sheet.getRange(r, firstValCol + 1).setFormulaR1C1(fRow[1]);
      }
    }
  }

  SpreadsheetApp.flush();
  return {
    shifted: true,
    movedLabel: stampedLabels[0] || '입력 데이터',
    blockCount: blocks.length
  };
}

/**
 * 모든 '(일간)' 시트 일괄 넘김 코어 함수
 */
function runDailyShiftCore_(options) {
  const opts = options || {};
  const isManual = Boolean(opts.isManual);
  const skipIfUninspected = opts.skipIfUninspected !== false;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    Logger.log('[일간 자동넘김] 다른 저장 작업이 진행 중이라 종료합니다.');
    return { success: false, error: '잠금 획득 실패' };
  }

  try {
    const props = PropertiesService.getScriptProperties();
    const todayKey = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    if (!isManual && props.getProperty(DAILY_SHIFT_LAST_DATE_PROP) === todayKey) {
      Logger.log('[일간 자동넘김] 오늘(' + todayKey + ') 이미 처리되어 중복 실행을 건너뜁니다.');
      return { success: true, skippedDuplicate: true, date: todayKey };
    }

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const dailySheets = ss.getSheets().filter(function (s) {
      return !s.isSheetHidden() && isDailyInspectionSheetName_(s.getName());
    });

    if (dailySheets.length === 0) {
      Logger.log('[일간 자동넘김] 대상 일간 시트가 없습니다.');
      return { success: true, shiftedCount: 0, results: [] };
    }

    const results = [];
    let shiftedCount = 0;

    for (let i = 0; i < dailySheets.length; i++) {
      const sh = dailySheets[i];
      const name = sh.getName();
      try {
        const res = shiftSingleDailySheet_(sh, skipIfUninspected);
        if (res.shifted) shiftedCount++;
        results.push({ sheet: name, shifted: res.shifted, detail: res.shifted ? (res.movedLabel + ' -> G:H 이월 완료') : res.reason });
        Logger.log('[일간 자동넘김] ' + name + ': ' + (res.shifted ? ('이월 완료 (' + res.movedLabel + ')') : res.reason));
      } catch (shErr) {
        results.push({ sheet: name, shifted: false, detail: '오류: ' + shErr.toString() });
        Logger.log('[일간 자동넘김] ' + name + ' 오류: ' + shErr);
      }
    }

    if (!isManual) {
      props.setProperty(DAILY_SHIFT_LAST_DATE_PROP, todayKey);
    }

    return {
      success: true,
      date: todayKey,
      shiftedCount: shiftedCount,
      results: results
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * [매일 18시 자동 트리거 실행 함수] 일간 예방점검 시트 자동 넘김
 */
function autoShiftDailyAt18() {
  return runDailyShiftCore_({ isManual: false, skipIfUninspected: true });
}

/**
 * [수동 즉시 실행/테스트용] 편집기에서 바로 일간 시트 넘김을 실행할 때 사용
 */
function runDailyShiftNow() {
  const res = runDailyShiftCore_({ isManual: true, skipIfUninspected: true });
  Logger.log('수동 일간 넘김 결과: ' + JSON.stringify(res));
  return res;
}

/**
 * [최초 1회 실행] 매일 18시(한국시간 18:00~19:00) 일간 예방점검 자동 넘김 트리거 설치
 */
function setupDaily18ShiftTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === DAILY_SHIFT_HANDLER_FN) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger(DAILY_SHIFT_HANDLER_FN)
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .inTimezone('Asia/Seoul')
    .create();
  Logger.log('매일 18시(Asia/Seoul) 일간 예방점검 자동 넘김 트리거(autoShiftDailyAt18)가 설치되었습니다.');
}

/**
 * [필요 시 해제용] 매일 18시 일간 자동 넘김 트리거 삭제
 */
function removeDaily18ShiftTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === DAILY_SHIFT_HANDLER_FN) {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  Logger.log('일간 자동 넘김 트리거 ' + removed + '건 해제 완료');
}

/**
 * [최초 1회 권한 승인용] 편집기에서 이 함수를 선택 후 실행하면 외부 통신(UrlFetchApp) 권한 검토 창이 뜹니다.
 */
function testOcrAuth() {
  Logger.log('외부 통신 권한 테스트 응답 코드: ' + UrlFetchApp.fetch('https://www.google.com').getResponseCode());
}
