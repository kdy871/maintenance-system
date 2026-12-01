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

const SPREADSHEET_ID = '1fmNem3oXLQFqg22ZJ9an55x5gSudjWz5jONRl1f_2b8';

function doGet(e) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheets = ss.getSheets().filter(function (s) {
      return !s.isSheetHidden() && s.getName() !== '점검이력_DB';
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
      spreadsheetId: SPREADSHEET_ID,
      sheetNames: sheetNames,
      activeSheet: sheet.getName(),
      blocks: parsed.blocks,
      dates: parsed.allDates,
      items: parsed.items,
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

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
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
        // 기존 E:F 입력칸의 날짜 헤더(예: E1, E46)를 웹에서 저장한 현재 날짜·시간으로 업데이트
        sheet.getRange(blk.dateHeaderRow, activePair.valCol).setValue(dateLabel);
      } else {
        activePair = createFirstDateColumnPairForBlock(sheet, blk, dateLabel);
      }
      targetColByBlockId[blk.id] = activePair;
    }

    let updatedCount = 0;
    const unmatched = [];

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

      const rowNum = matchedItem.row;
      if (entry.value !== undefined) {
        sheet.getRange(rowNum, targetPair.valCol).setValue(entry.value);
      }
      if (entry.note !== undefined && targetPair.noteCol) {
        sheet.getRange(rowNum, targetPair.noteCol).setValue(entry.note);
      }
      updatedCount++;
    }

    SpreadsheetApp.flush();

    // 저장 후 해당 블록의 E:F 데이터가 모두 비워져 있다면 날짜 헤더도 '미점검'으로 정리
    const touchedBlockIds = Object.keys(targetColByBlockId);
    for (let b = 0; b < touchedBlockIds.length; b++) {
      const bId = touchedBlockIds[b];
      const blk = blockById[bId];
      const pair = targetColByBlockId[bId];
      if (!blk || !pair || blk.dataEndRow < blk.dataStartRow) continue;

      const colCount = pair.noteCol ? 2 : 1;
      const vals = sheet.getRange(blk.dataStartRow, pair.valCol, blk.dataEndRow - blk.dataStartRow + 1, colCount).getDisplayValues();
      const hasAnyValue = vals.some(function (r) {
        return r.some(function (cell) { return String(cell || '').trim() !== ''; });
      });
      if (!hasAnyValue) {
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

    // 날짜 열 쌍 추출
    const blockDates = [];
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
        const dateLabel = rawDateLabel || ('__EMPTY_DATE_' + columnToLetter(c + 1));
        const valHeader = String(allDisplay[subRowIdx][c] || '').trim() || '점검값';
        const noteHeader = noteCol ? (String(allDisplay[subRowIdx][noteCol - 1] || '').trim() || '점검내용') : '점검내용';
        const dObj = {
          label: dateLabel,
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

    // 드롭다운(Data Validation) 추출 (E열 기준)
    const numRows = dataEndRowIdx - dataStartRowIdx + 1;
    const valColToInspect = blockDates.length > 0 ? blockDates[0].valCol : (bm.firstValColIdx + 1);
    const validations = sheet.getRange(dataStartRowIdx + 1, valColToInspect, numRows, 1).getDataValidations();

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

      const rule = validations[r - dataStartRowIdx][0];
      const options = extractDropdownOptions(rule);

      const valuesByDate = {};
      for (let d = 0; d < blockDates.length; d++) {
        const bd = blockDates[d];
        const v = String(allDisplay[r][bd.valCol - 1] || '').trim();
        const n = bd.noteCol ? String(allDisplay[r][bd.noteCol - 1] || '').trim() : '';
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
  try {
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
    const mimeType = String(payload.mimeType || 'image/jpeg').trim();
    const targetItems = Array.isArray(payload.items) ? payload.items : [];
    const stoppedPolicy = String(payload.stoppedPolicy || 'numbers'); // 'numbers' | 'skip' | 'label'

    if (!imageBase64) {
      return jsonResponse({ success: false, error: '전송된 사진 데이터가 비어 있습니다.' });
    }
    if (targetItems.length === 0) {
      return jsonResponse({ success: false, error: '매칭할 점검표 항목이 없습니다.' });
    }

    // 토큰 절약 & 정확도 향상을 위해 항목 리스트를 간결한 표 형식으로 정리 (최대 250항목)
    const limitedItems = targetItems.slice(0, 250);
    const validKeySet = {};
    const itemLines = limitedItems.map(function (it, idx) {
      validKeySet[it.key] = true;
      const metaStr = Array.isArray(it.meta) ? it.meta.filter(Boolean).join(' | ') : (it.label || '');
      const optStr = Array.isArray(it.options) && it.options.length > 0 ? (' [선택지: ' + it.options.join('/') + ']') : '';
      return (idx + 1) + '. key="' + it.key + '" | 블록="' + (it.blockTitle || '') + '" | 항목="' + metaStr + '"' + optStr;
    }).join('\n');

    let stoppedRule = '정지 중(0 rpm 등)인 설비라도 모니터에 숫자가 표시되어 있으면 그 숫자를 그대로 입력합니다.';
    if (stoppedPolicy === 'skip') {
      stoppedRule = '정지 중(0 rpm 또는 전류 1A 미만 정지 상태)인 설비는 matches 배열에 포함하지 말고, 현재 운전 중인 설비만 매칭하세요.';
    } else if (stoppedPolicy === 'label') {
      stoppedRule = '정지 중(0 rpm 또는 전류 1A 미만 정지 상태)인 설비의 점검값은 "정지"로 입력하세요 (단, 선택지가 있으면 그중 가장 유사한 값 선택).';
    }

    const promptText = [
      '당신은 발전소 전기설비 예방점검 전문가입니다. 첨부된 제어실(DCS/HMI) 모니터 사진에서 수치와 상태를 정확히 읽어 아래 [점검표 항목 목록]의 key와 1:1로 매칭하세요.',
      '',
      '[엄격한 매칭 규칙]',
      '1. 호기(Unit) 일치 필수: 사진에 "#3 UNIT" / "3호기"가 보이면 반드시 3호기 항목에만 매칭하고, 1/2/4호기 항목에는 절대 매칭하지 마세요.',
      '2. 설비명·세부채널 1:1 매칭: 예) SLP A/B/C/D, WIND TEMP U/V/W, TOP/BTM BRG TEMP, VIB X/Y, 전류(amp) 등 각 행의 기기명과 세부 항목명이 정확히 일치하는 항목만 매칭하세요.',
      '3. 단위는 빼고 순수 숫자(예: "37.7", "170.7", "89")만 value에 넣으세요. 소수점과 음수(-)를 정확히 읽으세요.',
      '4. 점검표에 U/V/W 또는 X/Y가 하나로 합쳐진 단일 행만 있을 경우, 해당 채널들 중 최고값(MAX) 숫자를 value에 넣고 sourceLabel에 전체 값을 적어주세요. 반대로 U, V, W가 각각 별도 행이면 반드시 각 상(phase) 값을 개별 매칭하세요.',
      '5. 정지 설비 규칙: ' + stoppedRule,
      '6. 사진에서 확인되지 않거나 불확실한 항목은 절대 추측하지 말고 matches에서 제외하세요.',
      '7. key 값은 반드시 아래 목록에 있는 문자열 그대로 정확히 복사해 반환하세요.',
      '',
      '[출력 JSON 형식 - 반드시 이 JSON 객체만 출력]',
      '{',
      '  "detectedTitle": "사진 상단의 호기/시스템명 (예: 3호기 P3300 SEA WATER LIFT PUMP SYSTEM)",',
      '  "detectedTime": "사진에 표시된 시각 (없으면 빈 문자열)",',
      '  "summary": "인식 요약 한 줄",',
      '  "matches": [',
      '    { "key": "목록의 정확한 key", "value": "추출된 값", "sourceLabel": "모니터의 원래 항목명과 값 (예: SLP D WIND TEMP U = 37.7℃)", "confidence": "high 또는 medium" }',
      '  ]',
      '}',
      '',
      '[점검표 항목 목록]',
      itemLines
    ].join('\n');

    const modelName = String(props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash').trim();
    const apiUrl = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(modelName) + ':generateContent?key=' + encodeURIComponent(apiKey);

    const requestBody = {
      contents: [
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
      ],
      generationConfig: {
        temperature: 0.1,
        responseMimeType: 'application/json'
      }
    };

    const httpRes = UrlFetchApp.fetch(apiUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    });

    const statusCode = httpRes.getResponseCode();
    const resText = httpRes.getContentText();

    if (statusCode < 200 || statusCode >= 300) {
      let errDetail = resText;
      try {
        const parsedErr = JSON.parse(resText);
        if (parsedErr && parsedErr.error && parsedErr.error.message) {
          errDetail = parsedErr.error.message;
        }
      } catch (e) {}
      return jsonResponse({
        success: false,
        error: 'Gemini API 오류 (HTTP ' + statusCode + '): ' + errDetail
      });
    }

    const geminiJson = JSON.parse(resText);
    const rawText = geminiJson &&
      geminiJson.candidates &&
      geminiJson.candidates[0] &&
      geminiJson.candidates[0].content &&
      geminiJson.candidates[0].content.parts &&
      geminiJson.candidates[0].content.parts[0] &&
      geminiJson.candidates[0].content.parts[0].text
      ? String(geminiJson.candidates[0].content.parts[0].text).trim()
      : '';

    if (!rawText) {
      return jsonResponse({ success: false, error: 'AI 응답에서 인식 결과를 읽지 못했습니다.' });
    }

    // 혹시 코드블록(```json ... ```)이 섞여 들어온 경우 정리
    const cleanedJsonText = rawText.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
    const parsed = JSON.parse(cleanedJsonText);

    const rawMatches = Array.isArray(parsed.matches) ? parsed.matches : [];
    const safeMatches = [];
    const seenKey = {};
    for (let i = 0; i < rawMatches.length; i++) {
      const m = rawMatches[i];
      if (!m || !m.key || !validKeySet[m.key] || seenKey[m.key]) continue;
      const val = String(m.value === undefined || m.value === null ? '' : m.value).trim();
      if (val === '') continue;
      seenKey[m.key] = true;
      safeMatches.push({
        key: m.key,
        value: val,
        sourceLabel: String(m.sourceLabel || '').trim(),
        confidence: String(m.confidence || 'high')
      });
    }

    return jsonResponse({
      success: true,
      model: modelName,
      detectedTitle: String(parsed.detectedTitle || ''),
      detectedTime: String(parsed.detectedTime || ''),
      summary: String(parsed.summary || ('총 ' + safeMatches.length + '개 항목을 인식했습니다.')),
      matches: safeMatches
    });
  } catch (err) {
    return jsonResponse({
      success: false,
      error: '사진 인식 처리 중 오류: ' + err.toString()
    });
  }
}
