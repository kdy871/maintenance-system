/**
 * [최종본 v7] 작업지시서 통합 관리 Apps Script (연도별 이력 탭 자동 보관 + 1회 초고속 사진 등록 통합)
 * - 기존 기능 100% 유지: 대시보드 조회(P열 공량 · A~Q열 전체 cells · H열 셀 메모), 로고 저장(App_Settings), 마감 알림 메일 발송
 * - 신규 기능:
 *   1) 연도 마감 보관: 시트 상단 메뉴 [📅 작업지시서 연도 마감] 클릭 -> 1~12월 전체(+H열 메모)를 [2026년_이력] 탭에 자동 보관 & 1~12월 초기화(미완료 이월 선택 가능)
 *   2) 연도별 조회: GET ?year=2026 (보관 이력 조회) / ?year=ALL_YEARS (전체 연도 통합 조회) / 기본(현재 활성 1~12월 고속 조회)
 *   3) GET  ?action=getRow&sheet=11월&row=18&orderNo=...   -> 기존 작업 행의 엑셀(A~Q열) 구조·값·드롭다운·수식 + H열 셀 메모 조회
 *   4) GET  ?action=getNewRow&sheet=12월                  -> 신규 등록용 첫 번째 빈 양식 행 조회 (새해 1월 빈 시트일 때도 작년 이력에서 부서/설비구분 자동 상속)
 *   5) POST { action: "updateRow" / "createRow", ..., titleNote } -> 수식 셀 자동 보호 + H열 셀 메모 저장
 *
 * [적용 방법]
 * 1. 구글 시트 -> 확장 프로그램 -> Apps Script -> 기존 Code.gs 내용을 이 코드로 전체 교체 후 저장(Ctrl+S)
 * 2. 우측 상단 [배포] -> [배포 관리] -> 연필(수정) 아이콘 -> 버전: [새 버전] 선택 -> [배포]
 */

function isArchiveSheetName(name) {
    return /^\d{4}년_이력$/.test(String(name || "").trim());
}

function isExcludedTaskSheet(name) {
    const n = String(name || "").trim();
    return n.includes("명단") || n === "App_Settings" || isArchiveSheetName(n);
}

function listArchiveYears(ss) {
    const years = [];
    ss.getSheets().forEach(s => {
        const m = String(s.getName() || "").trim().match(/^(\d{4})년_이력$/);
        if (m) {
            const y = parseInt(m[1], 10);
            if (!isNaN(y) && years.indexOf(y) === -1) years.push(y);
        }
    });
    years.sort((a, b) => b - a);
    return years;
}

function resolveActiveYearLabel(archiveYears) {
    const curYear = parseInt(Utilities.formatDate(new Date(), "GMT+9", "yyyy"), 10);
    if (Array.isArray(archiveYears) && archiveYears.length > 0 && archiveYears[0] >= curYear) {
        return archiveYears[0] + 1;
    }
    return curYear;
}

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

        // [기존 + 연도 전환] 대시보드 조회 (기본: 현재 활성 1~12월 고속 조회 / ?year=2026: 이력 탭 조회 / ?year=ALL_YEARS: 전체 연도 합산)
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const archiveYears = listArchiveYears(ss);
        const activeYear = resolveActiveYearLabel(archiveYears);
        const requestedYear = String(params.year || "").trim();

        let tasks = [];
        let selectedYear = activeYear;
        let isArchiveView = false;

        if (requestedYear === "ALL_YEARS") {
            tasks = getDashboardData(activeYear);
            archiveYears.forEach(y => {
                tasks = tasks.concat(getArchivedDashboardData(ss, y));
            });
            selectedYear = "ALL_YEARS";
            isArchiveView = false;
        } else if (/^\d{4}$/.test(requestedYear) && archiveYears.indexOf(parseInt(requestedYear, 10)) !== -1) {
            const yNum = parseInt(requestedYear, 10);
            tasks = getArchivedDashboardData(ss, yNum);
            selectedYear = yNum;
            isArchiveView = true;
        } else {
            tasks = getDashboardData(activeYear);
            selectedYear = activeYear;
            isArchiveView = false;
        }

        const settingsSheet = getOrCreateSettingsSheet(ss);
        const logoUrl = settingsSheet.getRange("A1").getValue();
        const sheetNames = ss.getSheets()
            .map(s => s.getName())
            .filter(name => !isExcludedTaskSheet(name));

        const result = {
            tasks: tasks,
            logoUrl: logoUrl || "",
            sheetNames: sheetNames,
            activeYear: activeYear,
            selectedYear: selectedYear,
            archiveYears: archiveYears,
            isArchiveView: isArchiveView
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
function getDashboardData(activeYearLabel) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allSheets = ss.getSheets();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const yearTag = activeYearLabel || parseInt(Utilities.formatDate(new Date(), "GMT+9", "yyyy"), 10);
    let tasks = [];

    allSheets.forEach(sheet => {
        const name = sheet.getName();
        if (isExcludedTaskSheet(name)) return;
        const lastRow = sheet.getLastRow();
        if (lastRow < 10) return;

        const data = sheet.getRange(10, 1, lastRow - 9, 17).getValues();
        const notesH = sheet.getRange(10, 8, lastRow - 9, 1).getNotes();
        data.forEach((row, idx) => {
            const deadlineRaw = row[3];  // D열
            const orderNo = row[5];      // F열
            const orderTitle = row[7] ? row[7].toString().trim() : ""; // H열
            const titleNote = (notesH[idx] && notesH[idx][0]) ? String(notesH[idx][0]).trim() : ""; // H열 셀 메모 (작업 상세)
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
                // A~Q열(17칸) 값을 그대로 함께 내려줘서 웹에서 카드 클릭 시 0.01초 만에 작성창 즉시 오픈
                const cells = [];
                for (let c = 0; c < 17; c++) {
                    const v = row[c];
                    if (v instanceof Date) {
                        cells.push(Utilities.formatDate(v, "GMT+9", "yyyy-MM-dd"));
                    } else if (v === null || v === undefined) {
                        cells.push("");
                    } else {
                        cells.push(String(v).trim());
                    }
                }
                tasks.push({
                    id: Utilities.getUuid(),
                    year: yearTag,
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
                    status: status,
                    cells: cells
                });
            }
        });
    });
    return tasks;
}

/**
 * [신규] 보관된 과거 연도 이력 탭(예: 2026년_이력) 읽기 전용 조회
 * - 컬럼 배치: Col1=월, Col2~18=원본 A~Q열 (Col9=오더제목 + 셀 메모)
 */
function getArchivedDashboardData(ss, yearNum) {
    const archiveName = yearNum + "년_이력";
    const sheet = ss.getSheetByName(archiveName);
    if (!sheet) return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const data = sheet.getRange(2, 1, lastRow - 1, 18).getValues();
    const notesTitle = sheet.getRange(2, 9, lastRow - 1, 1).getNotes();
    const tasks = [];

    data.forEach((fullRow, idx) => {
        const monthName = String(fullRow[0] || "").trim() || "기타";
        const row = fullRow.slice(1, 18); // 원본 A~Q 17칸
        const deadlineRaw = row[3];
        const orderNo = row[5];
        const orderTitle = row[7] ? row[7].toString().trim() : "";
        const titleNote = (notesTitle[idx] && notesTitle[idx][0]) ? String(notesTitle[idx][0]).trim() : "";
        const designer = row[12] ? row[12].toString().trim() : "미지정";
        const manHour = (row[15] !== "" && !isNaN(row[15])) ? parseFloat(row[15]) : 0;
        const status = row[16] ? row[16].toString().trim() : "";

        if (orderTitle !== "") {
            let deadlineObj = null;
            if (deadlineRaw instanceof Date) {
                deadlineObj = deadlineRaw;
            } else if (deadlineRaw && !isNaN(Date.parse(deadlineRaw))) {
                deadlineObj = new Date(deadlineRaw);
            }
            const cells = [];
            for (let c = 0; c < 17; c++) {
                const v = row[c];
                if (v instanceof Date) {
                    cells.push(Utilities.formatDate(v, "GMT+9", "yyyy-MM-dd"));
                } else if (v === null || v === undefined) {
                    cells.push("");
                } else {
                    cells.push(String(v).trim());
                }
            }
            tasks.push({
                id: "ARCH_" + yearNum + "_" + (idx + 2),
                year: yearNum,
                archiveYear: yearNum,
                archiveSheet: archiveName,
                sheet: monthName,
                rowNumber: idx + 2,
                orderNo: orderNo,
                title: orderTitle,
                titleNote: titleNote,
                designer: designer,
                manHour: manHour,
                deadline: deadlineObj ? Utilities.formatDate(deadlineObj, "GMT+9", "yyyy-MM-dd") : "기한없음",
                daysLeft: null,
                isUrgent: false,
                status: status,
                cells: cells
            });
        }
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
            if (nm === sheet.getName() || isExcludedTaskSheet(nm)) continue;
            const lr = sh.getLastRow();
            if (lr >= 10) {
                const d = sh.getRange(10, 1, Math.min(lr - 9, 80), totalCols).getDisplayValues();
                d.forEach(r => sampleRows.push(r));
                if (sampleRows.length >= 120) break;
            }
        }
        // 새해 1월 등 1~12월이 전부 비어 있을 때는 직전 연도 이력 탭에서 설계부서·설비구분·자동완성 추천값 상속!
        if (sampleRows.filter(r => String(r[7] || "").trim() !== "").length < 5) {
            const archYears = listArchiveYears(ss);
            if (archYears.length > 0) {
                const archSheet = ss.getSheetByName(archYears[0] + "년_이력");
                if (archSheet && archSheet.getLastRow() >= 2) {
                    const aLast = archSheet.getLastRow();
                    const aStart = Math.max(2, aLast - 119);
                    const aData = archSheet.getRange(aStart, 2, aLast - aStart + 1, totalCols).getDisplayValues();
                    aData.forEach(r => sampleRows.push(r));
                }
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
        .filter(name => !isExcludedTaskSheet(name));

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
 * [v7 고속 헬퍼] 전체 활성 시트(1~12월)에서 중복 오더 빠른 탐색 (메모리 내 <100ms)
 */
function findDuplicateWorkOrderInActiveSheets_(ss, targetSheetName, orderNo, title) {
    const norm = function (v) { return String(v == null ? "" : v).replace(/\s+/g, "").toLowerCase(); };
    const kOrder = norm(orderNo);
    const kTitle = norm(title);
    if (!kOrder && !kTitle) return null;

    const sheets = ss.getSheets();
    for (let s = 0; s < sheets.length; s++) {
        const sh = sheets[s];
        const nm = sh.getName();
        if (isExcludedTaskSheet(nm)) continue;
        const lr = sh.getLastRow();
        if (lr < 10) continue;
        // F(6)~H(8) 3열만 초고속 읽기
        const vals = sh.getRange(10, 6, lr - 9, 3).getDisplayValues();
        for (let i = 0; i < vals.length; i++) {
            const cOrder = norm(vals[i][0]);
            const cTitle = norm(vals[i][2]);
            if (kOrder && cOrder === kOrder) {
                return { sheet: nm, rowNumber: 10 + i, orderNo: String(vals[i][0] || "").trim(), title: String(vals[i][2] || "").trim() };
            }
            if (!kOrder && kTitle && nm === targetSheetName && cTitle === kTitle) {
                return { sheet: nm, rowNumber: 10 + i, orderNo: String(vals[i][0] || "").trim(), title: String(vals[i][2] || "").trim() };
            }
        }
    }
    return null;
}

/**
 * [v7 고속 헬퍼] 부서 기본 설계부서(B열)·설비구분(G열) 빠른 조회
 */
function findLatestDeptAndEquip_(ss, activeSheet) {
    let latestDept = "";
    let latestEquip = "";
    const scanSheet = function (sh, startRow, colDept, colEquip) {
        if (!sh || (latestDept && latestEquip)) return;
        const lr = sh.getLastRow();
        if (lr < startRow) return;
        const cnt = Math.min(lr - startRow + 1, 60);
        const topRow = lr - cnt + 1;
        const maxCol = Math.max(colDept, colEquip);
        const vals = sh.getRange(topRow, 1, cnt, maxCol).getDisplayValues();
        for (let r = vals.length - 1; r >= 0; r--) {
            if (!latestDept && String(vals[r][colDept - 1] || "").trim()) latestDept = String(vals[r][colDept - 1]).trim();
            if (!latestEquip && String(vals[r][colEquip - 1] || "").trim()) latestEquip = String(vals[r][colEquip - 1]).trim();
            if (latestDept && latestEquip) break;
        }
    };

    scanSheet(activeSheet, 10, 2, 7);
    if (!latestDept || !latestEquip) {
        const all = ss.getSheets();
        for (let s = all.length - 1; s >= 0 && (!latestDept || !latestEquip); s--) {
            const nm = all[s].getName();
            if (nm === activeSheet.getName() || isExcludedTaskSheet(nm)) continue;
            scanSheet(all[s], 10, 2, 7);
        }
    }
    if (!latestDept || !latestEquip) {
        const archYears = listArchiveYears(ss);
        if (archYears.length > 0) {
            // 이력 탭은 Col1=월, Col3=설계부서, Col8=설비구분
            scanSheet(ss.getSheetByName(archYears[0] + "년_이력"), 2, 3, 8);
        }
    }
    return { latestDept: latestDept, latestEquip: latestEquip };
}

/**
 * [신규] 신규 작업 행 등록 (빈 양식 행 자동 배정 + 동시 입력 충돌 방지 + 서식/수식 보존 + v7 1회 고속 중복검사/기본값 상속)
 */
function createWorkOrderRow(ss, params) {
    const sheetName = String(params.sheet || "").trim();
    const sheet = sheetName ? ss.getSheetByName(sheetName) : null;
    if (!sheet) {
        return { success: false, error: "등록할 시트를 찾을 수 없습니다: " + sheetName };
    }

    const updates = Array.isArray(params.updates) ? params.updates.slice() : [];
    const titleUpdate = updates.find(u => parseInt(u.col, 10) === 8 && String(u.value || "").trim() !== "");
    if (!titleUpdate) {
        return { success: false, error: "오더제목(작업명)을 입력해 주세요." };
    }

    // [v7 고속] 서버 내부 1회 중복 검사 (별도 GET 왕복 불필요!)
    if (params.checkDuplicate) {
        const orderUpdate = updates.find(u => parseInt(u.col, 10) === 6);
        const dup = findDuplicateWorkOrderInActiveSheets_(
            ss,
            sheet.getName(),
            orderUpdate ? orderUpdate.value : "",
            titleUpdate.value
        );
        if (dup) {
            return {
                success: true,
                duplicate: true,
                handledFastCreate: true,
                duplicateInfo: dup
            };
        }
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

    // [v7 고속] 백그라운드 자동등록 시 순번(1)·설계부서(2)·설비구분(7)·비고(17) 기본값 자동 상속
    if (params.autoFillDefaults) {
        const existingRowDisp = sheet.getRange(targetRow, 1, 1, 17).getDisplayValues()[0];
        const hasColInUpdates = function (colNum) {
            return updates.some(u => parseInt(u.col, 10) === colNum && String(u.value || "").trim() !== "");
        };
        if (!hasColInUpdates(1) && !String(existingRowDisp[0] || "").trim()) {
            updates.push({ col: 1, value: String(targetRow - 9) });
        }
        const needDept = !hasColInUpdates(2) && !String(existingRowDisp[1] || "").trim();
        const needEquip = !hasColInUpdates(7) && !String(existingRowDisp[6] || "").trim();
        if (needDept || needEquip) {
            const defaults = findLatestDeptAndEquip_(ss, sheet);
            if (needDept && defaults.latestDept) updates.push({ col: 2, value: defaults.latestDept });
            if (needEquip && defaults.latestEquip) updates.push({ col: 7, value: defaults.latestEquip });
        }
        if (!hasColInUpdates(17) && !String(existingRowDisp[16] || "").trim()) {
            updates.push({ col: 17, value: "미완료" });
        }
    }

    // 비어있지 않은 값만 필터링해 기록 (기존 순번/설계부서 유지)
    const nonEmptyUpdates = updates.filter(u => String(u.value === undefined || u.value === null ? "" : u.value).trim() !== "");
    const res = applyUpdatesToRow(sheet, targetRow, nonEmptyUpdates);

    // 작업 상세(H열 오더제목 셀 메모) 기록 — 시트 열/서식 변경 전혀 없음
    let noteSaved = false;
    if (typeof params.titleNote === "string" && params.titleNote.trim() !== "") {
        sheet.getRange(targetRow, 8).setNote(params.titleNote.replace(/\r\n/g, "\n").trim());
        SpreadsheetApp.flush();
        noteSaved = true;
    }

    return {
        success: true,
        handledFastCreate: true,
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
        if (isExcludedTaskSheet(sheetName)) return;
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

/**
 * =========================================================================
 * [신규 v6] 연도 마감 자동 보관 (YYYY년_이력 탭 생성 + 1~12월 초기화)
 * - 구글 시트 상단 메뉴 [📅 작업지시서 연도 마감]에서 1클릭 실행!
 * - 모든 서식 · 수식 · 드롭다운 · R~S열 이메일 명단은 100% 보존됩니다.
 * =========================================================================
 */
function onOpen() {
    try {
        SpreadsheetApp.getUi()
            .createMenu("📅 작업지시서 연도 마감")
            .addItem("📦 올해 마감 보관 + 내년(1~12월) 초기화", "menuArchiveYearAndReset")
            .addItem("🛡️ 이력 탭 백업만 생성 (1~12월 초기화 안 함)", "menuArchiveYearOnly")
            .addToUi();
    } catch (e) {}
}

function menuArchiveYearOnly() {
    const ui = SpreadsheetApp.getUi();
    const defaultYear = Utilities.formatDate(new Date(), "GMT+9", "yyyy");
    const prompt = ui.prompt(
        "🛡️ 연도 이력 백업만 생성 (초기화 안 함)",
        "보관할 연도 4자리를 입력하세요 (예: " + defaultYear + ").\n현재 1~12월 데이터는 그대로 두고 [" + defaultYear + "년_이력] 탭만 생성합니다.",
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) return;
    const yearStr = String(prompt.getResponseText() || "").trim();
    if (!/^\d{4}$/.test(yearStr)) {
        ui.alert("올바른 4자리 연도(예: 2026)를 입력해 주세요.");
        return;
    }
    const res = archiveYearCore_(SpreadsheetApp.getActiveSpreadsheet(), parseInt(yearStr, 10), {
        resetActiveSheets: false,
        carryOverPending: false
    });
    ui.alert(res.message);
}

function menuArchiveYearAndReset() {
    const ui = SpreadsheetApp.getUi();
    const defaultYear = Utilities.formatDate(new Date(), "GMT+9", "yyyy");
    const prompt = ui.prompt(
        "📦 연도 마감 보관 + 내년(1~12월) 초기화",
        "마감할 연도 4자리를 입력하세요 (예: " + defaultYear + ").\n1~12월 데이터(+H열 작업 상세 메모)가 [" + defaultYear + "년_이력] 탭에 보관됩니다.",
        ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) return;
    const yearStr = String(prompt.getResponseText() || "").trim();
    if (!/^\d{4}$/.test(yearStr)) {
        ui.alert("올바른 4자리 연도(예: 2026)를 입력해 주세요.");
        return;
    }
    const yearNum = parseInt(yearStr, 10);

    const carryChoice = ui.alert(
        "미완료 작업 이월 선택 (" + yearNum + "년 -> " + (yearNum + 1) + "년)",
        "[" + yearNum + "년_이력] 탭에 전체 기록을 보관한 뒤 1~12월 시트를 초기화합니다.\n" +
        "(서식 · 수식 · 드롭다운 · S열 이메일 명단은 모두 유지됩니다)\n\n" +
        "아직 [미완료] 상태인 작업은 어떻게 할까요?\n" +
        "• [예(YES)] : 미완료 작업을 [1월] 시트로 자동 이월\n" +
        "• [아니오(NO)] : 1~12월 전체 깨끗이 비움 (이력 탭에만 보관)\n" +
        "• [취소(CANCEL)] : 마감 취소",
        ui.ButtonSet.YES_NO_CANCEL
    );
    if (carryChoice === ui.Button.CANCEL || carryChoice === ui.Button.CLOSE) return;

    const res = archiveYearCore_(SpreadsheetApp.getActiveSpreadsheet(), yearNum, {
        resetActiveSheets: true,
        carryOverPending: (carryChoice === ui.Button.YES)
    });
    ui.alert(res.message);
}

/**
 * Apps Script 편집기에서 바로 실행할 수 있는 단축 함수 (메뉴 없이 실행 시)
 */
function archive2026BackupOnly() {
    const res = archiveYearCore_(SpreadsheetApp.getActiveSpreadsheet(), 2026, { resetActiveSheets: false, carryOverPending: false });
    Logger.log(res.message);
}

function archive2026AndResetWithCarryOver() {
    const res = archiveYearCore_(SpreadsheetApp.getActiveSpreadsheet(), 2026, { resetActiveSheets: true, carryOverPending: true });
    Logger.log(res.message);
}

function archive2026AndResetClean() {
    const res = archiveYearCore_(SpreadsheetApp.getActiveSpreadsheet(), 2026, { resetActiveSheets: true, carryOverPending: false });
    Logger.log(res.message);
}

function archiveYearCore_(ss, yearNum, options) {
    const opts = options || {};
    const archiveName = yearNum + "년_이력";

    if (ss.getSheetByName(archiveName)) {
        return {
            success: false,
            message: "⚠️ [" + archiveName + "] 탭이 이미 존재합니다! 실수로 덮어쓰는 것을 방지하기 위해 중단했습니다."
        };
    }

    // 1~12월 순서대로 활성 시트 정렬
    const activeSheets = ss.getSheets().filter(s => !isExcludedTaskSheet(s.getName()));
    const monthOrder = function (name) {
        const m = String(name || "").match(/^(\d{1,2})월/);
        return m ? parseInt(m[1], 10) : 99;
    };
    activeSheets.sort((a, b) => monthOrder(a.getName()) - monthOrder(b.getName()));

    const archivedRows = [];
    const archivedNotes = [];
    const pendingCarryRows = []; // { row17, noteH }

    activeSheets.forEach(sheet => {
        const sName = sheet.getName();
        const lastRow = sheet.getLastRow();
        if (lastRow < 10) return;

        const numRows = lastRow - 9;
        const vals = sheet.getRange(10, 1, numRows, 17).getValues();
        const notesH = sheet.getRange(10, 8, numRows, 1).getNotes();

        for (let i = 0; i < vals.length; i++) {
            const row = vals[i];
            const orderTitle = row[7] ? String(row[7]).trim() : "";
            const orderNo = row[5] ? String(row[5]).trim() : "";
            if (orderTitle === "" && orderNo === "") continue;

            const noteText = (notesH[i] && notesH[i][0]) ? String(notesH[i][0]).trim() : "";
            archivedRows.push([sName].concat(row));
            archivedNotes.push([noteText]);

            const statusStr = row[16] ? String(row[16]).trim() : "";
            if (opts.carryOverPending && orderTitle !== "" && statusStr.indexOf("미완료") !== -1) {
                pendingCarryRows.push({ row17: row.slice(), noteH: noteText });
            }
        }
    });

    if (archivedRows.length === 0) {
        return {
            success: false,
            message: "⚠️ 보관할 작업 데이터가 1건도 없어 중단했습니다."
        };
    }

    // 1. 이력 탭 생성 (시트 맨 오른쪽에 배치)
    const archSheet = ss.insertSheet(archiveName, ss.getSheets().length);
    const headers = [
        "월", "순번", "설계부서", "설계일", "준공 예정일", "호기", "오더번호",
        "설비구분", "오더제목", "정비내용", "고장원인", "실준공일", "정비원",
        "설계자", "비고1", "비고2", "공량(M/H)", "비고"
    ];
    archSheet.getRange(1, 1, 1, 18)
        .setValues([headers])
        .setBackground("#1e293b")
        .setFontColor("#ffffff")
        .setFontWeight("bold")
        .setHorizontalAlignment("center");
    archSheet.setFrozenRows(1);

    archSheet.getRange(2, 1, archivedRows.length, 18).setValues(archivedRows);
    // 날짜 열(설계일=4, 준공예정일=5, 실준공일=12) 포맷 통일
    archSheet.getRange(2, 4, archivedRows.length, 2).setNumberFormat("yyyy-mm-dd");
    archSheet.getRange(2, 12, archivedRows.length, 1).setNumberFormat("yyyy-mm-dd");
    // H열 오더제목 셀 메모 -> 이력 탭 9열(I열 오더제목)에 그대로 보존!
    archSheet.getRange(2, 9, archivedNotes.length, 1).setNotes(archivedNotes);
    SpreadsheetApp.flush();

    let carriedCount = 0;
    if (opts.resetActiveSheets) {
        // 2. 1~12월 활성 시트 초기화 (수식·서식·드롭다운·R~S열 이메일 명단 100% 보존!)
        activeSheets.forEach(sheet => {
            const lastRow = sheet.getLastRow();
            if (lastRow < 10) return;
            const numRows = lastRow - 9;
            const range = sheet.getRange(10, 1, numRows, 17);
            const formulas = range.getFormulas();
            // 수식이 있는 셀은 수식 그대로 유지하고, 일반 값 셀만 ""로 비움
            range.setValues(formulas);
            sheet.getRange(10, 8, numRows, 1).clearNote();
        });
        SpreadsheetApp.flush();

        // 3. 미완료 이월 옵션 선택 시 [1월] 시트 10행부터 안전하게 자동 이월
        if (opts.carryOverPending && pendingCarryRows.length > 0) {
            const janSheet = ss.getSheetByName("1월") || activeSheets[0];
            if (janSheet) {
                const startRow = 10;
                const needLastRow = startRow + pendingCarryRows.length - 1;
                if (needLastRow > janSheet.getMaxRows()) {
                    janSheet.insertRowsAfter(janSheet.getMaxRows(), needLastRow - janSheet.getMaxRows());
                }
                const targetRange = janSheet.getRange(startRow, 1, pendingCarryRows.length, 17);
                const existingFormulas = targetRange.getFormulas();
                const outVals = [];
                const outNotes = [];
                for (let r = 0; r < pendingCarryRows.length; r++) {
                    const src = pendingCarryRows[r].row17;
                    const rowOut = [];
                    for (let c = 0; c < 17; c++) {
                        if (existingFormulas[r][c] && String(existingFormulas[r][c]).trim() !== "") {
                            rowOut.push(existingFormulas[r][c]); // 수식 셀 보호
                        } else if (c === 0) {
                            rowOut.push(r + 1); // 1월 새 순번 부여
                        } else {
                            rowOut.push(src[c]);
                        }
                    }
                    outVals.push(rowOut);
                    outNotes.push([pendingCarryRows[r].noteH || ""]);
                }
                targetRange.setValues(outVals);
                janSheet.getRange(startRow, 8, outNotes.length, 1).setNotes(outNotes);
                carriedCount = pendingCarryRows.length;
            }
        }
        SpreadsheetApp.flush();
    }

    const modeMsg = opts.resetActiveSheets
        ? ("1~12월 시트가 " + (yearNum + 1) + "년 입력용으로 초기화되었습니다." + (opts.carryOverPending ? ("\n• 미완료 작업 " + carriedCount + "건이 [1월]로 자동 이월되었습니다.") : ""))
        : "백업만 생성했으며, 기존 1~12월 시트 데이터는 그대로 유지되었습니다.";

    return {
        success: true,
        archivedCount: archivedRows.length,
        carriedCount: carriedCount,
        message: "✅ " + yearNum + "년 마감 완료!\n• 총 " + archivedRows.length + "건이 [" + archiveName + "] 탭에 안전 보관되었습니다 (작업 상세 메모 포함).\n• " + modeMsg
    };
}
