/**
 * [최종본 v4] 작업지시서 통합 관리 Apps Script
 * - 기존 기능 100% 유지: 대시보드 조회(P열 공량 포함), 로고 저장(App_Settings), 마감 알림 메일 발송(checkAllMonthsAndSendEmail)
 * - 신규 기능:
 *   1) GET  ?action=getRow&sheet=11월&row=18&orderNo=...   -> 기존 작업 행의 엑셀(A~Q열) 구조·값·드롭다운·수식 + H열 셀 메모(작업시방) 조회
 *   2) GET  ?action=getNewRow&sheet=12월                  -> 신규 등록용 첫 번째 빈 양식 행(순번/설계부서/수식 포함) 조회
 *   3) POST { action: "updateRow", ..., titleNote }       -> 기존 작업 행의 변경된 칸 + H열 셀 메모(작업시방) 안전 저장 (수식 셀 자동 보호)
 *   4) POST { action: "createRow", ..., titleNote }       -> 첫 번째 빈 양식 행에 신규 작업 등록 + H열 셀 메모(작업시방) 자동 기록 (시트 열 변경 없음)
 *
 * [적용 방법]
 * 1. 구글 시트 -> 확장 프로그램 -> Apps Script -> 기존 Code.gs 내용을 이 코드로 전체 교체 후 저장(Ctrl+S)
 * 2. 우측 상단 [배포] -> [배포 관리] -> 연필(수정) 아이콘 -> 버전: [새 버전] 선택 -> [배포]
 */

/**
 * 1. 작업 데이터, 설정값(로고), 기존 행 상세, 신규 행 양식을 가져오는 함수 (GET)
 */
function doGet(e) {
    try {
        const params = (e && e.parameter) ? e.parameter : {};

        // [신규] 특정 작업 행 상세 조회 (엑셀 동일 배치 팝업용)
        if (params.action === "getRow") {
            const rowResult = getWorkOrderRowDetail(params.sheet, params.row, params.orderNo, params.title);
            return ContentService.createTextOutput(JSON.stringify(rowResult))
                .setMimeType(ContentService.MimeType.JSON);
        }

        // [신규] 새 작업 등록용 빈 행 양식 조회
        if (params.action === "getNewRow") {
            const newRowResult = getNewWorkOrderTemplate(params.sheet);
            return ContentService.createTextOutput(JSON.stringify(newRowResult))
                .setMimeType(ContentService.MimeType.JSON);
        }

        // [기존] 대시보드 전체 조회 (100% 기존 형식 유지 + sheetNames 추가)
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const tasks = getDashboardData();
        const settingsSheet = getOrCreateSettingsSheet(ss);
        const logoUrl = settingsSheet.getRange("A1").getValue();
        const sheetNames = ss.getSheets()
            .map(s => s.getName())
            .filter(name => !name.includes("명단") && name !== "App_Settings");

        const result = {
            tasks: tasks,
            logoUrl: logoUrl || "",
            sheetNames: sheetNames
        };
        return ContentService.createTextOutput(JSON.stringify(result))
            .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
            .setMimeType(ContentService.MimeType.JSON);
    }
}

/**
 * 2. 설정(로고) 저장, 기존 행 수정, 신규 행 등록 함수 (POST)
 */
function doPost(e) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const params = JSON.parse(e.postData.contents || "{}");

        // [신규] 기존 작업 행 업데이트 (빈 칸 채우기 / 수정)
        if (params.action === "updateRow") {
            const updateResult = updateWorkOrderRow(ss, params);
            return ContentService.createTextOutput(JSON.stringify(updateResult))
                .setMimeType(ContentService.MimeType.JSON);
        }

        // [신규] 신규 작업 행 등록
        if (params.action === "createRow") {
            const createResult = createWorkOrderRow(ss, params);
            return ContentService.createTextOutput(JSON.stringify(createResult))
                .setMimeType(ContentService.MimeType.JSON);
        }

        // [기존] 로고 이미지 저장 (100% 기존 동작 유지)
        const settingsSheet = getOrCreateSettingsSheet(ss);
        if (params.logoUrl) {
            settingsSheet.getRange("A1").setValue(params.logoUrl);
            return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
        }

        return ContentService.createTextOutput(JSON.stringify({ success: false, error: "알 수 없는 요청입니다." }))
            .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
            .setMimeType(ContentService.MimeType.JSON);
    } finally {
        lock.releaseLock();
    }
}

/**
 * 설정 저장용 시트가 없으면 생성하고 있으면 가져오는 헬퍼 함수
 */
function getOrCreateSettingsSheet(ss) {
    let s = ss.getSheetByName("App_Settings");
    if (!s) {
        s = ss.insertSheet("App_Settings");
        s.hideSheet();
    }
    return s;
}

/**
 * [기존 유지 + rowNumber 추가] 대시보드 데이터 추출 로직
 */
function getDashboardData() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    let tasks = [];

    allSheets.forEach(sheet => {
        const name = sheet.getName();
        if (name.includes("명단") || name === "App_Settings") return;
        const lastRow = sheet.getLastRow();
        if (lastRow < 10) return;

        const data = sheet.getRange(10, 1, lastRow - 9, 17).getValues();
        const notesH = sheet.getRange(10, 8, lastRow - 9, 1).getNotes();
        data.forEach((row, idx) => {
            const deadlineRaw = row[3];  // D열
            const orderNo = row[5];      // F열
            const orderTitle = row[7] ? row[7].toString().trim() : ""; // H열
            const titleNote = (notesH[idx] && notesH[idx][0]) ? String(notesH[idx][0]).trim() : ""; // H열 셀 메모 (작업시방)
            const designer = row[12] ? row[12].toString().trim() : "미지정"; // M열
            const manHour = (row[15] !== "" && !isNaN(row[15])) ? parseFloat(row[15]) : 0; // P열
            const status = row[16] ? row[16].toString().trim() : ""; // Q열

            if (orderTitle !== "") {
                let diff = null;
                let isUrgent = false;
                let deadlineObj = null;
                if (deadlineRaw instanceof Date) {
                    deadlineObj = deadlineRaw;
                } else if (deadlineRaw && !isNaN(Date.parse(deadlineRaw))) {
                    deadlineObj = new Date(deadlineRaw);
                }
                if (deadlineObj) {
                    deadlineObj.setHours(0, 0, 0, 0);
                    diff = Math.round((deadlineObj - today) / 86400000);
                    if (status.includes("미완료") && diff >= 0 && diff <= 5) isUrgent = true;
                }
                tasks.push({
                    id: Utilities.getUuid(),
                    sheet: name,
                    rowNumber: 10 + idx,
                    orderNo: orderNo,
                    title: orderTitle,
                    titleNote: titleNote,
                    designer: designer,
                    manHour: manHour,
                    deadline: deadlineObj ? Utilities.formatDate(deadlineObj, "GMT+9", "yyyy-MM-dd") : "기한없음",
                    daysLeft: diff,
                    isUrgent: isUrgent,
                    status: status
                });
            }
        });
    });
    return tasks;
}

/**
 * 시트에서 헤더 행(보통 8행 또는 9행)을 자동 탐색
 */
function findHeaderRow(sheet) {
    const scanRows = Math.min(sheet.getLastRow(), 9);
    if (scanRows < 1) return 8;
    const vals = sheet.getRange(1, 1, scanRows, 17).getDisplayValues();
    for (let r = scanRows - 1; r >= 0; r--) {
        const joined = vals[r].join(" ").replace(/\s+/g, "");
        if (joined.indexOf("순번") !== -1 || joined.indexOf("오더제목") !== -1 || joined.indexOf("정비내용") !== -1) {
            return r + 1;
        }
    }
    return 8;
}

/**
 * 시트에서 10행부터 내려가며 첫 번째 빈 작업 행(오더번호·오더제목 모두 비어있는 행) 찾기
 */
function findFirstEmptyTaskRow(sheet) {
    const lastRow = Math.max(sheet.getLastRow(), 10);
    const numRows = lastRow - 9;
    const vals = sheet.getRange(10, 1, numRows, 17).getDisplayValues();
    for (let i = 0; i < vals.length; i++) {
        const orderNo = String(vals[i][5] || "").trim(); // F열
        const title = String(vals[i][7] || "").trim();   // H열
        if (orderNo === "" && title === "") {
            return 10 + i;
        }
    }
    return lastRow + 1;
}

/**
 * 행 번호 + 오더번호/제목 2중 검증으로 정확한 시트 행 위치 찾기
 */
function resolveTargetRow(sheet, requestedRow, orderNo, title) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 10) return -1;

    const reqOrder = String(orderNo === undefined || orderNo === null ? "" : orderNo).trim();
    const reqTitle = String(title === undefined || title === null ? "" : title).trim();
    const parsedRow = parseInt(requestedRow, 10);

    if (!isNaN(parsedRow) && parsedRow >= 10 && parsedRow <= lastRow) {
        const rowVals = sheet.getRange(parsedRow, 1, 1, 17).getDisplayValues()[0];
        const cellOrder = String(rowVals[5] || "").trim();
        const cellTitle = String(rowVals[7] || "").trim();
        const orderOk = !reqOrder || cellOrder === reqOrder;
        const titleOk = !reqTitle || cellTitle === reqTitle;
        if (orderOk && titleOk) return parsedRow;
    }

    const allRows = sheet.getRange(10, 1, lastRow - 9, 17).getDisplayValues();
    for (let i = 0; i < allRows.length; i++) {
        const cellOrder = String(allRows[i][5] || "").trim();
        const cellTitle = String(allRows[i][7] || "").trim();
        if (reqOrder && reqTitle && cellOrder === reqOrder && cellTitle === reqTitle) {
            return 10 + i;
        }
    }
    for (let i = 0; i < allRows.length; i++) {
        const cellOrder = String(allRows[i][5] || "").trim();
        const cellTitle = String(allRows[i][7] || "").trim();
        if (reqOrder && cellOrder === reqOrder) return 10 + i;
        if (reqTitle && cellTitle === reqTitle) return 10 + i;
    }
    return -1;
}

/**
 * 드롭다운(DataValidation) 선택지 추출 헬퍼
 */
function extractValidationOptions(rule) {
    if (!rule) return [];
    try {
        const type = rule.getCriteriaType();
        const args = rule.getCriteriaValues();
        if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
            const list = Array.isArray(args[0]) ? args[0] : [];
            return list.map(v => String(v).trim()).filter(Boolean);
        }
        if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE && args[0]) {
            const vals = args[0].getDisplayValues();
            const out = [];
            vals.forEach(r => r.forEach(c => {
                const s = String(c || "").trim();
                if (s && out.indexOf(s) === -1) out.push(s);
            }));
            return out;
        }
    } catch (e) {}
    return [];
}

/**
 * 공통: 특정 시트의 특정 행을 엑셀(A~Q열) 구조 배열로 파싱
 */
function buildRowColumnsPayload(ss, sheet, rowNumber, isNewMode) {
    const headerRow = findHeaderRow(sheet);
    const totalCols = 17; // A~Q열

    const headerDisplays = sheet.getRange(headerRow, 1, 1, totalCols).getDisplayValues()[0];
    const headerMerges = sheet.getRange(headerRow, 1, 1, totalCols).getMergedRanges();

    const safeRow = Math.min(rowNumber, Math.max(sheet.getLastRow(), rowNumber));
    const rowRange = sheet.getRange(safeRow, 1, 1, totalCols);
    const rowValues = rowRange.getValues()[0];
    const rowDisplays = rowRange.getDisplayValues()[0];
    const rowFormulas = rowRange.getFormulas()[0];
    const rowValidations = rowRange.getDataValidations()[0];
    const rowMerges = rowRange.getMergedRanges();

    const skipCols = {};
    const headerSpan = {};
    headerMerges.forEach(mr => {
        const cStart = mr.getColumn();
        const cEnd = mr.getLastColumn();
        headerSpan[cStart] = cEnd - cStart + 1;
        for (let c = cStart + 1; c <= cEnd; c++) skipCols[c] = true;
    });
    rowMerges.forEach(mr => {
        const cStart = mr.getColumn();
        const cEnd = mr.getLastColumn();
        for (let c = cStart + 1; c <= cEnd; c++) skipCols[c] = true;
    });

    // 같은 시트(비어있으면 다른 월 시트 포함)에서 자주 쓰이는 추천값 수집
    const sampleRows = [];
    const curLast = sheet.getLastRow();
    if (curLast >= 10) {
        const curData = sheet.getRange(10, 1, Math.min(curLast - 9, 150), totalCols).getDisplayValues();
        curData.forEach(r => sampleRows.push(r));
    }
    if (sampleRows.filter(r => String(r[7] || "").trim() !== "").length < 5) {
        const allSheets = ss.getSheets();
        for (let s = allSheets.length - 1; s >= 0; s--) {
            const sh = allSheets[s];
            const nm = sh.getName();
            if (nm === sheet.getName() || nm.includes("명단") || nm === "App_Settings") continue;
            const lr = sh.getLastRow();
            if (lr >= 10) {
                const d = sh.getRange(10, 1, Math.min(lr - 9, 80), totalCols).getDisplayValues();
                d.forEach(r => sampleRows.push(r));
                if (sampleRows.length >= 120) break;
            }
        }
    }

    // 가장 최근에 쓰인 설계부서/설비구분 기본값 (신규 행에 비어있을 경우 참고용)
    let latestDept = "";
    let latestEquip = "";
    for (let r = sampleRows.length - 1; r >= 0; r--) {
        if (!latestDept && String(sampleRows[r][1] || "").trim()) latestDept = String(sampleRows[r][1]).trim();
        if (!latestEquip && String(sampleRows[r][6] || "").trim()) latestEquip = String(sampleRows[r][6]).trim();
        if (latestDept && latestEquip) break;
    }

    const colLetters = "ABCDEFGHIJKLMNOPQ".split("");
    const columns = [];
    const todayStr = Utilities.formatDate(new Date(), "GMT+9", "yyyy-MM-dd");

    for (let c = 1; c <= totalCols; c++) {
        if (skipCols[c]) continue;
        try {
            if (sheet.isColumnHiddenByUser(c)) continue;
        } catch (e) {}

        const idx = c - 1;
        const headerText = String(headerDisplays[idx] || "").replace(/\s+/g, " ").trim();
        if (!headerText && String(rowDisplays[idx] || "").trim() === "") continue;

        const rawVal = rowValues[idx];
        const displayVal = String(rowDisplays[idx] || "").trim();
        const formula = String(rowFormulas[idx] || "").trim();
        const options = extractValidationOptions(rowValidations[idx]);

        let fieldType = "text";
        const cleanHeader = headerText.replace(/\s+/g, "");
        if (cleanHeader.indexOf("일") !== -1 && (cleanHeader.indexOf("설계일") !== -1 || cleanHeader.indexOf("예정일") !== -1 || cleanHeader.indexOf("준공일") !== -1)) {
            fieldType = "date";
        } else if (cleanHeader.indexOf("공량") !== -1 || cleanHeader.indexOf("M/H") !== -1) {
            fieldType = "number";
        } else if (cleanHeader.indexOf("정비내용") !== -1 || cleanHeader.indexOf("제목") !== -1 || cleanHeader.indexOf("작업명") !== -1) {
            fieldType = "textarea";
        }

        let inputValue = displayVal;
        if (fieldType === "date" && rawVal instanceof Date) {
            inputValue = Utilities.formatDate(rawVal, "GMT+9", "yyyy-MM-dd");
        } else if (fieldType === "date" && displayVal) {
            const normalized = displayVal.replace(/\./g, "-").replace(/\//g, "-").trim();
            if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(normalized)) {
                const parts = normalized.split("-");
                inputValue = parts[0] + "-" + ("0" + parts[1]).slice(-2) + "-" + ("0" + parts[2]).slice(-2);
            }
        }

        // 신규 등록 모드 기본값 자동 채움 (기존 시트 양식에 이미 값이 있으면 그대로 존중)
        if (isNewMode && !formula) {
            if (idx === 0 && !inputValue) inputValue = String(rowNumber - 9); // 순번
            if (idx === 1 && !inputValue && latestDept) inputValue = latestDept; // 설계부서
            if (idx === 2 && !inputValue) inputValue = todayStr; // 설계일 기본 오늘
            if (idx === 6 && !inputValue && latestEquip) inputValue = latestEquip; // 설비구분
            if (idx === 16 && !inputValue) inputValue = "미완료"; // 비고 기본 미완료
        }

        let suggestions = [];
        if (options.length === 0 && (
            cleanHeader.indexOf("원인") !== -1 ||
            cleanHeader.indexOf("정비원") !== -1 ||
            cleanHeader.indexOf("비고") !== -1 ||
            cleanHeader.indexOf("설계자") !== -1 ||
            cleanHeader.indexOf("설계부서") !== -1 ||
            cleanHeader.indexOf("설비구분") !== -1 ||
            cleanHeader.indexOf("호기") !== -1
        )) {
            const seen = {};
            for (let r = 0; r < sampleRows.length; r++) {
                const v = String(sampleRows[r][idx] || "").trim();
                if (v && !seen[v]) {
                    seen[v] = true;
                    suggestions.push(v);
                }
            }
            suggestions.sort();
        }

        columns.push({
            col: c,
            colLetter: colLetters[idx] || String(c),
            header: headerText || (colLetters[idx] + "열"),
            value: inputValue,
            displayValue: displayVal,
            isEmpty: displayVal === "",
            hasFormula: formula !== "",
            fieldType: fieldType,
            options: options,
            suggestions: suggestions,
            span: headerSpan[c] || 1
        });
    }

    return columns;
}

/**
 * 특정 작업 행의 엑셀 동일 구조(A~Q열) 상세 조회
 */
function getWorkOrderRowDetail(sheetName, requestedRow, orderNo, title) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : null;
    if (!sheet) {
        return { success: false, error: "시트를 찾을 수 없습니다: " + sheetName };
    }

    const rowNumber = resolveTargetRow(sheet, requestedRow, orderNo, title);
    if (rowNumber === -1) {
        return { success: false, error: "해당 작업을 시트에서 찾지 못했습니다. 목록을 새로고침해 주세요." };
    }

    const rowDisplays = sheet.getRange(rowNumber, 1, 1, 17).getDisplayValues()[0];
    const titleNote = String(sheet.getRange(rowNumber, 8).getNote() || "").trim();
    const columns = buildRowColumnsPayload(ss, sheet, rowNumber, false);

    return {
        success: true,
        sheet: sheet.getName(),
        rowNumber: rowNumber,
        orderNo: String(rowDisplays[5] || "").trim(),
        title: String(rowDisplays[7] || "").trim(),
        titleNote: titleNote,
        columns: columns
    };
}

/**
 * [신규] 새 작업 등록용 첫 번째 빈 양식 행 조회
 */
function getNewWorkOrderTemplate(requestedSheetName) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const availableSheets = ss.getSheets()
        .map(s => s.getName())
        .filter(name => !name.includes("명단") && name !== "App_Settings");

    let targetName = String(requestedSheetName || "").trim();
    let sheet = targetName ? ss.getSheetByName(targetName) : null;

    if (!sheet) {
        const curMonthName = (new Date().getMonth() + 1) + "월";
        sheet = ss.getSheetByName(curMonthName) || (availableSheets.length > 0 ? ss.getSheetByName(availableSheets[availableSheets.length - 1]) : null);
    }

    if (!sheet) {
        return { success: false, error: "등록할 월별 시트를 찾지 못했습니다." };
    }

    const rowNumber = findFirstEmptyTaskRow(sheet);
    const columns = buildRowColumnsPayload(ss, sheet, rowNumber, true);

    return {
        success: true,
        mode: "create",
        sheet: sheet.getName(),
        availableSheets: availableSheets,
        rowNumber: rowNumber,
        columns: columns
    };
}

/**
 * 셀 값 변환 & 쓰기 공통 헬퍼 (수식 셀 자동 보호)
 */
function applyUpdatesToRow(sheet, rowNumber, updates) {
    const headerRow = findHeaderRow(sheet);
    const headerDisplays = sheet.getRange(headerRow, 1, 1, 17).getDisplayValues()[0];
    const existingFormulas = sheet.getRange(rowNumber, 1, 1, 17).getFormulas()[0];

    let updatedCount = 0;
    const skippedFormulas = [];

    updates.forEach(item => {
        const col = parseInt(item.col, 10);
        if (isNaN(col) || col < 1 || col > 17) return;

        // 수식이 들어있는 셀은 절대 덮어쓰지 않음
        if (existingFormulas[col - 1] && String(existingFormulas[col - 1]).trim() !== "") {
            skippedFormulas.push(col);
            return;
        }

        const headerClean = String(headerDisplays[col - 1] || "").replace(/\s+/g, "");
        let val = item.value === undefined || item.value === null ? "" : String(item.value).trim();

        if (val !== "" && headerClean.indexOf("일") !== -1 && /^\d{4}-\d{2}-\d{2}$/.test(val)) {
            const p = val.split("-");
            val = new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10));
        } else if (val !== "" && (headerClean.indexOf("공량") !== -1 || headerClean.indexOf("M/H") !== -1 || headerClean === "순번")) {
            const num = Number(val);
            if (!isNaN(num)) val = num;
        }

        sheet.getRange(rowNumber, col).setValue(val);
        updatedCount++;
    });

    SpreadsheetApp.flush();
    return { updatedCount: updatedCount, skippedFormulas: skippedFormulas };
}

/**
 * 기존 작업 행의 변경된 칸만 안전하게 시트에 기록
 */
function updateWorkOrderRow(ss, params) {
    const sheetName = String(params.sheet || "").trim();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : null;
    if (!sheet) {
        return { success: false, error: "시트를 찾을 수 없습니다: " + sheetName };
    }

    const rowNumber = resolveTargetRow(sheet, params.rowNumber, params.orderNo, params.title);
    if (rowNumber === -1) {
        return { success: false, error: "저장할 작업 행을 찾지 못했습니다. 시트에서 행이 변경되었을 수 있습니다." };
    }

    const updates = Array.isArray(params.updates) ? params.updates : [];
    const hasTitleNote = typeof params.titleNote === "string";
    if (updates.length === 0 && !hasTitleNote) {
        return { success: false, error: "저장할 변경 내용이 없습니다." };
    }

    const res = updates.length > 0
        ? applyUpdatesToRow(sheet, rowNumber, updates)
        : { updatedCount: 0, skippedFormulas: [] };

    let noteUpdated = false;
    if (hasTitleNote) {
        const cleanNote = params.titleNote.replace(/\r\n/g, "\n").trim();
        sheet.getRange(rowNumber, 8).setNote(cleanNote);
        SpreadsheetApp.flush();
        noteUpdated = true;
    }

    return {
        success: true,
        sheet: sheet.getName(),
        rowNumber: rowNumber,
        updatedCount: res.updatedCount + (noteUpdated ? 1 : 0),
        noteUpdated: noteUpdated,
        skippedFormulas: res.skippedFormulas
    };
}

/**
 * [신규] 신규 작업 행 등록 (빈 양식 행 자동 배정 + 동시 입력 충돌 방지 + 서식/수식 보존)
 */
function createWorkOrderRow(ss, params) {
    const sheetName = String(params.sheet || "").trim();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : null;
    if (!sheet) {
        return { success: false, error: "등록할 시트를 찾을 수 없습니다: " + sheetName };
    }

    const updates = Array.isArray(params.updates) ? params.updates : [];
    const titleUpdate = updates.find(u => parseInt(u.col, 10) === 8 && String(u.value || "").trim() !== "");
    if (!titleUpdate) {
        return { success: false, error: "오더제목(작업명)을 입력해 주세요." };
    }

    // Lock 안에서 첫 번째 빈 행을 다시 확인 (동시 등록 충돌 완벽 방지)
    const targetRow = findFirstEmptyTaskRow(sheet);

    // 시트 기존 마지막 행을 넘어 새 행을 추가할 경우, 직전 행의 서식·유효성검사·수식을 그대로 복사
    if (targetRow > sheet.getLastRow() && targetRow > 10) {
        const prevRowRange = sheet.getRange(targetRow - 1, 1, 1, 17);
        const newRowRange = sheet.getRange(targetRow, 1, 1, 17);
        prevRowRange.copyTo(newRowRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        prevRowRange.copyTo(newRowRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
        const prevFormulas = prevRowRange.getFormulasR1C1()[0];
        prevFormulas.forEach((f, idx) => {
            if (f && String(f).trim() !== "") {
                sheet.getRange(targetRow, idx + 1).setFormulaR1C1(f);
            }
        });
    }

    // 비어있지 않은 값만 필터링해 기록 (기존 순번/설계부서 유지)
    const nonEmptyUpdates = updates.filter(u => String(u.value === undefined || u.value === null ? "" : u.value).trim() !== "");
    const res = applyUpdatesToRow(sheet, targetRow, nonEmptyUpdates);

    // 작업시방(H열 오더제목 셀 메모) 기록 — 시트 열/서식 변경 전혀 없음
    let noteSaved = false;
    if (typeof params.titleNote === "string" && params.titleNote.trim() !== "") {
        sheet.getRange(targetRow, 8).setNote(params.titleNote.replace(/\r\n/g, "\n").trim());
        SpreadsheetApp.flush();
        noteSaved = true;
    }

    return {
        success: true,
        sheet: sheet.getName(),
        rowNumber: targetRow,
        updatedCount: res.updatedCount,
        noteSaved: noteSaved,
        skippedFormulas: res.skippedFormulas
    };
}

/**
 * [기존 유지] 메일 발송 로직 - 기존 로직 100% 동일하게 유지됨
 */
function checkAllMonthsAndSendEmail() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allSheets = ss.getSheets();
    var today = new Date();
    today.setHours(0, 0, 0, 0);

    var listSheet = allSheets[0];
    var lastRowList = listSheet.getLastRow();
    var recipients = "";
    if (lastRowList >= 10) {
        var emailRange = listSheet.getRange(10, 19, lastRowList - 9, 1).getValues();
        recipients = emailRange
            .map(function (row) { return row[0].toString().trim(); })
            .filter(function (email) { return email !== "" && email.indexOf("@") !== -1; })
            .join(",");
    }
    if (!recipients) {
        Logger.log("이메일 주소를 찾을 수 없어 종료합니다.");
        return;
    }

    var urgentTasks = [];
    var allPendingTasks = [];

    allSheets.forEach(function (sheet) {
        var sheetName = sheet.getName();
        if (sheetName.includes("명단") || sheetName === "App_Settings") return;
        var lastRow = sheet.getLastRow();
        if (lastRow < 10) return;
        var data = sheet.getRange(10, 1, lastRow - 9, 17).getValues();
        data.forEach(function (row) {
            var deadlineVal = row[3];     // D열
            var orderTitle = row[7] ? row[7].toString().trim() : ""; // H열
            var designer = row[12] ? row[12].toString().trim() : "미지정"; // M열
            var status = row[16] ? row[16].toString().trim() : ""; // Q열
            if (orderTitle !== "" && status.indexOf("미완료") !== -1) {
                allPendingTasks.push("- [" + sheetName + "] " + orderTitle + " (담당: " + designer + ")");
                if (deadlineVal instanceof Date) {
                    var deadline = new Date(deadlineVal);
                    deadline.setHours(0, 0, 0, 0);
                    var daysDiff = Math.round((deadline - today) / (1000 * 60 * 60 * 24));
                    if (daysDiff >= 0 && daysDiff <= 5) {
                        urgentTasks.push({
                            title: orderTitle,
                            date: Utilities.formatDate(deadline, "GMT+9", "yyyy-MM-dd"),
                            diff: daysDiff === 0 ? "당일" : daysDiff + "일 전",
                            sheet: sheetName
                        });
                    }
                }
            }
        });
    });

    if (urgentTasks.length > 0) {
        var subject = "[종합알림] 작업 마감 현황 알림";
        var body = "안녕하세요, 업무 자동 알림입니다.<br><br>" +
            "⚠️ <b>[긴급] 마감 5일 이내 작업 안내</b><br>" +
            "--------------------------------------------------<br>";
        urgentTasks.forEach(function (task) {
            body += "• " + task.title + " [" + task.sheet + "]<br>" +
                "   - 마감일: " + task.date + " (" + task.diff + ")<br><br>";
        });
        var displayLimit = 150;
        var totalPending = allPendingTasks.length;
        var displayedTasks = allPendingTasks.slice(0, displayLimit);
        body += "<br>📋 <b>전체 미완료 작업 목록 (총 " + totalPending + "건)</b><br>" +
            "--------------------------------------------------<br>" +
            (displayedTasks.length > 0 ? displayedTasks.join("<br>") : "없음");
        if (totalPending > displayLimit) {
            body += "<br><br>... 외 " + (totalPending - displayLimit) + "건의 작업이 더 있습니다.<br>" +
                "전체 목록은 아래 관리페이지에서 확인해 주세요.";
        }
        body += "<br><br>--------------------------------------------------<br>" +
            "🔗 <b>실시간 보드 확인:</b> <a href='https://kdy871.github.io/maintenance-system/'>보드 바로가기</a>";
        MailApp.sendEmail({
            to: recipients,
            subject: subject,
            htmlBody: body
        });
        Logger.log("메일 발송 완료");
    } else {
        Logger.log("긴급 마감 대상 작업이 없어 메일을 발송하지 않았습니다.");
    }
}
