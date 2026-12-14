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
const OCR_CHUNK_SIZE = 45000;

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
    if (action === 'ocrQueueStatus') {
      return handleGetOcrQueueStatus();
    }
    if (action === 'getReviewLogs') {
      return handleGetReviewLogs(e && e.parameter ? e.parameter.sheet : '');
    }

    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const sheets = ss.getSheets().filter(function (s) {
      const name = s.getName();
      return !s.isSheetHidden() && name !== '점검이력_DB' && name !== OCR_QUEUE_SHEET_NAME && name !== REVIEW_LOG_SHEET_NAME;
    });

    if (sheets.length === 0) {
      return jsonResponse({ success: false, error: '사용 가능한 시트 탭이 없습니다.' });
    }

    const requestedSheetName = e && e.parameter && e.parameter.sheet ? String(e.parameter.sheet) : '';
    const sheet = (requestedSheetName && ss.getSheetByName(requestedSheetName)) || sheets[0];
    const sheetNames = sheets.map(function (s) { return s.getName(); });

    const parsed = parseInspectionSheet(sheet);

    return jsonResponse({
      success: true,
      spreadsheetId: WEBAPP_SPREADSHEET_ID,
      sheetNames: sheetNames,
      activeSheet: sheet.getName(),
      blocks: parsed.blocks,
      dates: parsed.allDates,
      items: parsed.items,
      hiddenSections: readHiddenBlocksForSheet_(sheet.getName()),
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
      return handleGetOcrQueueStatus();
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
      return handleClearFinishedOcrJobs();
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
    // [속도 핵심] Gemini 3.x 기본 내부 사고(Thinking)가 켜져 있으면 항목 많은 표에서 60초+ 지연되므로 'low'로 제한
    const requestBodyLowThinking = {
      contents: baseContents,
      generationConfig: {
        temperature: 0,
        responseMimeType: 'application/json',
        thinkingConfig: {
          thinkingLevel: 'low'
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

function handleGetOcrQueueStatus() {
  try {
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

  return handleGetOcrQueueStatus();
}

function handleCancelOcrJob(payload) {
  const targetJobId = String((payload && payload.jobId) || '').trim();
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
      return handleGetOcrQueueStatus();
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

  return handleGetOcrQueueStatus();
}

function handleClearFinishedOcrJobs() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse({ success: false, error: '시트가 사용 중입니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(WEBAPP_SPREADSHEET_ID);
    const qSheet = ss.getSheetByName(OCR_QUEUE_SHEET_NAME);
    if (qSheet && qSheet.getLastRow() > 1) {
      const lastRow = qSheet.getLastRow();
      const statuses = qSheet.getRange(2, 8, lastRow - 1, 1).getValues();
      // 아래 행부터 역순 삭제해야 행 번호가 밀리지 않음
      for (let i = statuses.length - 1; i >= 0; i--) {
        const st = String(statuses[i][0] || '').trim();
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

  return handleGetOcrQueueStatus();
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

        const targetSheet = (sheetName && ss.getSheetByName(sheetName)) || ss.getSheets().filter(function (s) {
          return !s.isSheetHidden() && s.getName() !== '점검이력_DB' && s.getName() !== OCR_QUEUE_SHEET_NAME && s.getName() !== REVIEW_LOG_SHEET_NAME;
        })[0];

        if (!targetSheet) {
          qSheet.getRange(rowNum, 8, 1, 2).setValues([['오류', '대상 시트(' + sheetName + ')를 찾지 못했습니다.']]);
          qSheet.getRange(rowNum, 13, 1, chunkCount).clearContent();
          qSheet.getRange(rowNum, 12).setValue(0);
          continue;
        }

        const parsed = parseInspectionSheet(targetSheet);
        let candidateItems = parsed.items || [];
        if (sectionTitle && sectionTitle !== 'ALL') {
          const filtered = candidateItems.filter(function (it) {
            return (it.sectionTitle || it.blockTitle) === sectionTitle;
          });
          if (filtered.length > 0) candidateItems = filtered;
        }

        // Gemini 호출은 Lock 없이 실행 (사용자의 추가 사진 접수/시트 저장과 충돌 없음)
        const ocrResult = runGeminiOcrCore_(imageBase64, mimeType, candidateItems, stoppedPolicy);

        if (ocrResult && ocrResult.success) {
          const matchedCount = Array.isArray(ocrResult.matches) ? ocrResult.matches.length : 0;
          const writeLock = LockService.getScriptLock();
          const gotWriteLock = writeLock.tryLock(10000);
          let writeStats = { writtenCount: 0, skippedCount: 0, invalidSkippedCount: 0 };
          try {
            writeStats = writeOcrMatchesToSheet_(targetSheet, parsed, ocrResult.matches || [], dateLabel, overwriteExisting);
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
function writeOcrMatchesToSheet_(sheet, parsed, matches, dateLabel, overwriteExisting) {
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

    // 1. 양호/불량(현장 확인) 드롭다운 항목은 OCR 자동입력 절대 제외
    if (isPassFailDropdownItem_(item)) {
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
 * [최초 1회 권한 승인용] 편집기에서 이 함수를 선택 후 실행하면 외부 통신(UrlFetchApp) 권한 검토 창이 뜹니다.
 */
function testOcrAuth() {
  Logger.log('외부 통신 권한 테스트 응답 코드: ' + UrlFetchApp.fetch('https://www.google.com').getResponseCode());
}
