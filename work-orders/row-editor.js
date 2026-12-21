/**
 * ONE PLANT 작업지시서 - 구글 시트 스타일 중앙 팝업 입력 모듈 (v2)
 * - 화면 세로 정중앙에 구글 시트와 동일한 A~Q열 그리드 + fx 수식 입력줄 UI로 표시
 * - 신규 작업 등록 시 로컬 템플릿 캐시 + 백그라운드 프리페치로 0.01초 즉시 오픈 (긴 로딩 제거)
 * - 수식이 들어있는 셀은 자동 보호(읽기 전용)되어 시트 수식이 깨지지 않습니다.
 */
(function (global) {
  const NEW_TPL_CACHE_PREFIX = 'wo_new_tpl_v2::';
  const DEPT_TPL_CACHE_PREFIX = 'wo_dept_tpl_v2::';
  const ROW_CACHE_PREFIX = 'wo_row_cache_v2::';
  const inflightPrefetch = {};

  let state = {
    open: false,
    mode: 'edit', // 'edit' | 'create'
    loading: false,
    syncingTemplate: false,
    saving: false,
    allowEditFilled: false,
    viewMode: 'auto', // 'table' | 'cards'
    activeCol: 8,
    loadToken: 0,
    task: null,
    options: null,
    rowData: null,
    draft: {}, // { [col]: string }
    original: {}, // { [col]: string }
    userEditedCols: new Set(),
    titleNote: '',
    originalTitleNote: '',
    userEditedTitleNote: false,
    noteExpanded: false
  };

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getTodayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function buildFallbackNewRowTemplate(sheetName, deptLabel) {
    const today = getTodayISO();
    const eqDefault = deptLabel || '';
    const stdCols = [
      { col: 1, colLetter: 'A', header: '순번', value: '', fieldType: 'text' },
      { col: 2, colLetter: 'B', header: '설계부서', value: '', fieldType: 'text' },
      { col: 3, colLetter: 'C', header: '설계일', value: today, fieldType: 'date' },
      { col: 4, colLetter: 'D', header: '준공 예정일', value: '', fieldType: 'date' },
      { col: 5, colLetter: 'E', header: '호기', value: '', fieldType: 'text', suggestions: ['#1', '#2', '#3', '#4', '공용'] },
      { col: 6, colLetter: 'F', header: '오더번호', value: '', fieldType: 'text' },
      { col: 7, colLetter: 'G', header: '설비구분', value: eqDefault, fieldType: 'text' },
      { col: 8, colLetter: 'H', header: '오더제목(작업명)', value: '', fieldType: 'textarea' },
      { col: 9, colLetter: 'I', header: '정비내용', value: '', fieldType: 'textarea' },
      { col: 10, colLetter: 'J', header: '고장원인', value: '', fieldType: 'text' },
      { col: 11, colLetter: 'K', header: '실준공일', value: '', fieldType: 'date' },
      { col: 12, colLetter: 'L', header: '정비원', value: '', fieldType: 'text' },
      { col: 13, colLetter: 'M', header: '설계자', value: '', fieldType: 'text' },
      { col: 14, colLetter: 'N', header: '비고1', value: '', fieldType: 'text' },
      { col: 15, colLetter: 'O', header: '비고2', value: '', fieldType: 'text' },
      { col: 16, colLetter: 'P', header: '공량(M/H)', value: '', fieldType: 'number' },
      { col: 17, colLetter: 'Q', header: '비고', value: '미완료', fieldType: 'text', suggestions: ['미완료', '완료'] }
    ].map((c) => ({
      ...c,
      displayValue: c.value,
      isEmpty: c.value === '',
      hasFormula: false,
      options: [],
      suggestions: c.suggestions || [],
      span: 1
    }));

    return {
      success: true,
      sheet: sheetName,
      rowNumber: null,
      columns: stdCols,
      availableSheets: Array.from({ length: 12 }, (_, i) => `${i + 1}월`),
      _isFallback: true
    };
  }

  function readCachedNewTemplate(gasUrl, sheetName) {
    if (!gasUrl) return null;
    const keys = [
      `${NEW_TPL_CACHE_PREFIX}${gasUrl}::${sheetName}`,
      `${DEPT_TPL_CACHE_PREFIX}${gasUrl}`
    ];
    for (let i = 0; i < keys.length; i++) {
      try {
        const raw = localStorage.getItem(keys[i]);
        if (!raw) continue;
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.columns) && parsed.columns.length > 0) {
          const clone = JSON.parse(JSON.stringify(parsed));
          clone.sheet = sheetName;
          // 캐시된 날짜 기본값은 항상 오늘로 최신화
          const today = getTodayISO();
          clone.columns.forEach((c) => {
            if (c.col === 3 && !c.hasFormula) c.value = today;
            if (c.col === 17 && !c.hasFormula && !c.value) c.value = '미완료';
            if (i === 1) {
              // 다른 월 캐시를 재사용할 때는 순번/행번호를 비워두고 서버 응답으로 보정
              if (c.col === 1 && !c.hasFormula) c.value = '';
              clone.rowNumber = null;
            }
          });
          return clone;
        }
      } catch {}
    }
    return null;
  }

  function writeCachedNewTemplate(gasUrl, sheetName, data) {
    if (!gasUrl || !data || !Array.isArray(data.columns)) return;
    try {
      const payload = JSON.stringify({ ...data, _cachedAt: Date.now() });
      localStorage.setItem(`${NEW_TPL_CACHE_PREFIX}${gasUrl}::${sheetName}`, payload);
      localStorage.setItem(`${DEPT_TPL_CACHE_PREFIX}${gasUrl}`, payload);
    } catch {}
  }

  function readCachedRow(gasUrl, sheetName, rowNumber) {
    if (!gasUrl || !sheetName || !rowNumber) return null;
    try {
      const raw = localStorage.getItem(`${ROW_CACHE_PREFIX}${gasUrl}::${sheetName}::${rowNumber}`);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      return (parsed && Array.isArray(parsed.columns)) ? parsed : null;
    } catch {
      return null;
    }
  }

  function writeCachedRow(gasUrl, sheetName, rowNumber, data) {
    if (!gasUrl || !sheetName || !rowNumber || !data || !Array.isArray(data.columns)) return;
    try {
      localStorage.setItem(`${ROW_CACHE_PREFIX}${gasUrl}::${sheetName}::${rowNumber}`, JSON.stringify({ ...data, _cachedAt: Date.now() }));
    } catch {}
  }

  async function prefetchWorkOrderNewRowTemplate(options) {
    const opts = options || {};
    if (!opts.gasUrl) return;
    const sheetName = (opts.targetSheet && opts.targetSheet !== 'ALL')
      ? opts.targetSheet
      : `${new Date().getMonth() + 1}월`;
    const key = `${opts.gasUrl}::${sheetName}`;
    if (inflightPrefetch[key]) return;

    // 이미 15분 이내에 캐시된 양식이 있으면 중복 호출 생략
    try {
      const raw = localStorage.getItem(`${NEW_TPL_CACHE_PREFIX}${key}`);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed._cachedAt && (Date.now() - parsed._cachedAt < 15 * 60 * 1000)) {
          return;
        }
      }
    } catch {}

    inflightPrefetch[key] = true;
    try {
      const params = new URLSearchParams({
        action: 'getNewRow',
        sheet: sheetName,
        _t: String(Date.now())
      });
      const res = await fetch(`${opts.gasUrl}?${params.toString()}`, {
        method: 'GET',
        redirect: 'follow',
        cache: 'no-cache'
      });
      if (!res.ok) return;
      const data = await res.json();
      if (data && data.success !== false && Array.isArray(data.columns)) {
        writeCachedNewTemplate(opts.gasUrl, sheetName, data);
      }
    } catch {} finally {
      delete inflightPrefetch[key];
    }
  }

  function injectStyles() {
    if (document.getElementById('wo-row-editor-styles')) return;
    const style = document.createElement('style');
    style.id = 'wo-row-editor-styles';
    style.textContent = `
      #wo-row-editor-backdrop {
        position: fixed;
        inset: 0;
        z-index: 10020;
        background: rgba(15, 23, 42, 0.52);
        -webkit-backdrop-filter: blur(4px);
        backdrop-filter: blur(4px);
        display: none;
        align-items: center;
        justify-content: center;
        padding: calc(14px + env(safe-area-inset-top, 0px)) 12px calc(18px + env(safe-area-inset-bottom, 0px));
        overflow-y: auto;
        font-family: 'Pretendard', 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      }
      #wo-row-editor-backdrop.open {
        display: flex;
      }
      #wo-row-editor-modal {
        width: 100%;
        max-width: min(96vw, 1680px);
        margin: auto;
        background: #ffffff;
        border-radius: 16px;
        border: 1px solid #d1d5db;
        box-shadow: 0 28px 70px -12px rgba(15, 23, 42, 0.42);
        overflow: hidden;
        animation: woPopCenter 0.2s cubic-bezier(0.22, 1, 0.36, 1);
      }
      @keyframes woPopCenter {
        from { opacity: 0; transform: scale(0.97) translateY(8px); }
        to { opacity: 1; transform: scale(1) translateY(0); }
      }

      /* 구글 시트 스타일 fx 수식/입력 바 */
      .wo-fx-bar {
        display: flex;
        align-items: center;
        background: #ffffff;
        border-bottom: 1px solid #dadce0;
        height: 34px;
        font-size: 12px;
      }
      .wo-fx-addr {
        min-width: 68px;
        padding: 0 10px;
        height: 100%;
        display: flex;
        align-items: center;
        justify-content: center;
        font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
        font-size: 11.5px;
        font-weight: 800;
        color: #1f2937;
        border-right: 1px solid #dadce0;
        background: #f8f9fa;
        flex-shrink: 0;
      }
      .wo-fx-label {
        padding: 0 10px;
        font-style: italic;
        font-family: Georgia, serif;
        font-weight: 700;
        color: #5f6368;
        border-right: 1px solid #eceff1;
        flex-shrink: 0;
        user-select: none;
      }
      .wo-fx-input {
        flex: 1;
        min-width: 0;
        height: 100%;
        border: none;
        outline: none;
        padding: 0 10px;
        font-size: 12.5px;
        font-weight: 600;
        color: #111827;
        background: #ffffff;
      }
      .wo-fx-input::placeholder {
        color: #9ca3af;
        font-weight: 500;
      }

      /* 구글 시트 동일 그리드 표 */
      .wo-excel-scroll {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
        background: #ffffff;
      }
      .wo-excel-table {
        width: 100%;
        border-collapse: collapse;
        min-width: 1120px;
        table-layout: auto;
      }
      .wo-excel-table tr.wo-letter-row th {
        background: #f8f9fa;
        border: 1px solid #dadce0;
        padding: 3px 4px;
        font-size: 10.5px;
        font-weight: 700;
        color: #5f6368;
        text-align: center;
        user-select: none;
        transition: background-color 0.12s, color 0.12s;
      }
      .wo-excel-table tr.wo-letter-row th.col-active {
        background: #e8f0fe;
        color: #1a73e8;
        font-weight: 900;
      }
      .wo-excel-table tr.wo-header-row th {
        background: #f1f3f4;
        border: 1px solid #dadce0;
        padding: 5px 6px;
        font-size: 11px;
        font-weight: 800;
        color: #202124;
        text-align: center;
        white-space: nowrap;
        line-height: 1.25;
      }
      .wo-excel-table tr.wo-header-row th.is-req-col {
        background: #fef7e0;
        color: #92400e;
      }
      .wo-excel-table th.wo-row-gutter,
      .wo-excel-table td.wo-row-gutter {
        width: 44px;
        min-width: 44px;
        max-width: 44px;
        background: #f8f9fa !important;
        border: 1px solid #dadce0;
        color: #5f6368;
        font-size: 11px;
        font-weight: 800;
        text-align: center;
        padding: 0 4px;
        user-select: none;
      }
      .wo-excel-table td.wo-row-gutter.row-active {
        background: #e8f0fe !important;
        color: #1a73e8;
      }
      .wo-excel-table td {
        border: 1px solid #dadce0;
        padding: 0;
        height: 44px;
        vertical-align: middle;
        background: #ffffff;
        position: relative;
        transition: background-color 0.12s;
      }
      .wo-excel-table td.cell-readonly {
        background: #f8fafc;
        color: #475569;
        font-size: 12px;
        font-weight: 600;
        text-align: center;
        padding: 4px 8px;
        line-height: 1.3;
        white-space: pre-wrap;
      }
      .wo-excel-table td.cell-empty {
        background: #fffdf2;
      }
      .wo-excel-table td.cell-dirty {
        background: #f0fdf4;
      }
      .wo-excel-table td:focus-within {
        background: #ffffff !important;
        box-shadow: inset 0 0 0 2px #1a73e8;
        z-index: 2;
      }
      /* 표(시트) 안쪽: 테두리 없는 콤팩트 1행 셀 일체형 입력 */
      .wo-excel-table .wo-cell-wrap {
        display: flex;
        align-items: center;
        width: 100%;
        height: 44px;
      }
      .wo-excel-table .wo-input,
      .wo-excel-table .wo-select,
      .wo-excel-table .wo-textarea {
        width: 100%;
        height: 44px;
        border: none;
        border-radius: 0;
        padding: 4px 7px;
        font-size: 12.5px;
        font-weight: 600;
        color: #111827;
        background: transparent;
        box-sizing: border-box;
        outline: none;
        box-shadow: none;
      }
      .wo-excel-table .wo-input.wo-date-with-today {
        flex: 1;
        min-width: 0;
        padding: 2px 4px 2px 6px;
        font-size: 11.5px;
      }
      .wo-excel-table .wo-textarea {
        resize: none;
        padding-top: 11px;
        line-height: 1.35;
      }
      .wo-excel-table .wo-input::placeholder,
      .wo-excel-table .wo-textarea::placeholder {
        color: #94a3b8;
        font-weight: 500;
      }
      .wo-excel-table .wo-today-btn {
        flex-shrink: 0;
        height: 24px;
        margin-right: 4px;
        padding: 0 5px;
        border: 1px solid #cbd5e1;
        border-radius: 5px;
        background: #f8fafc;
        color: #334155;
        font-size: 10px;
        font-weight: 800;
        cursor: pointer;
        transition: all 0.12s;
      }
      .wo-excel-table .wo-today-btn:hover {
        background: #e8f0fe;
        border-color: #93c5fd;
        color: #1a73e8;
      }

      /* 모바일 카드 뷰 전용 입력 스타일 */
      .wo-card-view .wo-input,
      .wo-card-view .wo-select,
      .wo-card-view .wo-textarea {
        width: 100%;
        border: 1.5px solid #cbd5e1;
        border-radius: 10px;
        padding: 8px 10px;
        font-size: 15px;
        font-weight: 600;
        color: #0f172a;
        background: #ffffff;
        box-sizing: border-box;
        transition: border-color 0.15s, box-shadow 0.15s;
      }
      .wo-card-view .wo-input.is-empty,
      .wo-card-view .wo-select.is-empty,
      .wo-card-view .wo-textarea.is-empty {
        border-color: #f59e0b;
        background: #fffbeb;
      }
      .wo-card-view .wo-input.is-dirty,
      .wo-card-view .wo-select.is-dirty,
      .wo-card-view .wo-textarea.is-dirty {
        border-color: #10b981;
        background: #ffffff;
      }
      .wo-card-view .wo-input:focus,
      .wo-card-view .wo-select:focus,
      .wo-card-view .wo-textarea:focus {
        outline: none;
        border-color: #1a73e8;
        background: #ffffff;
        box-shadow: 0 0 0 3px rgba(26, 115, 232, 0.16);
      }
      .wo-card-view .wo-textarea {
        min-height: 70px;
        resize: vertical;
        line-height: 1.45;
      }
      .wo-card-view .wo-today-btn {
        margin-top: 6px;
        width: 100%;
        border: 1px solid #cbd5e1;
        border-radius: 8px;
        background: #f8fafc;
        color: #334155;
        font-size: 12px;
        font-weight: 700;
        padding: 6px 8px;
        cursor: pointer;
      }
      .wo-toast {
        position: fixed;
        top: calc(18px + env(safe-area-inset-top, 0px));
        left: 50%;
        transform: translateX(-50%) translateY(-12px);
        z-index: 10090;
        background: #0f172a;
        color: #ffffff;
        padding: 10px 18px;
        border-radius: 9999px;
        font-size: 13px;
        font-weight: 700;
        box-shadow: 0 12px 30px rgba(15, 23, 42, 0.3);
        opacity: 0;
        pointer-events: none;
        transition: all 0.25s ease;
      }
      .wo-toast.show {
        opacity: 1;
        transform: translateX(-50%) translateY(0);
      }
    `;
    document.head.appendChild(style);
  }

  function ensureModalDOM() {
    injectStyles();
    if (!document.getElementById('wo-row-editor-backdrop')) {
      const backdrop = document.createElement('div');
      backdrop.id = 'wo-row-editor-backdrop';
      backdrop.innerHTML = `<div id="wo-row-editor-modal" role="dialog" aria-modal="true" aria-label="작업지시서 행 입력"></div>`;
      backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop && !state.saving) closeEditor();
      });
      document.body.appendChild(backdrop);

      document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape' && state.open && !state.saving) closeEditor();
      });
    }
    if (!document.getElementById('wo-editor-toast')) {
      const toast = document.createElement('div');
      toast.id = 'wo-editor-toast';
      toast.className = 'wo-toast';
      document.body.appendChild(toast);
    }
  }

  let toastTimer = null;
  function showToast(msg) {
    ensureModalDOM();
    const el = document.getElementById('wo-editor-toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 3200);
  }

  function getChangedUpdates() {
    if (!state.rowData || !Array.isArray(state.rowData.columns)) return [];
    const updates = [];
    state.rowData.columns.forEach((colInfo) => {
      if (colInfo.hasFormula) return;
      const col = colInfo.col;
      const cur = String(state.draft[col] ?? '').trim();
      if (state.mode === 'create') {
        if (cur !== '') updates.push({ col, value: cur });
        return;
      }
      const orig = String(state.original[col] ?? '').trim();
      if (cur !== orig) updates.push({ col, value: cur });
    });
    return updates;
  }

  function getColumnMinWidth(colInfo) {
    const h = String(colInfo.header || '').replace(/\s+/g, '');
    if (h.indexOf('제목') !== -1 || h.indexOf('작업명') !== -1) return '220px';
    if (h.indexOf('정비내용') !== -1) return '210px';
    if (h.indexOf('설계부서') !== -1) return '96px';
    if (h.indexOf('일') !== -1) return '148px';
    if (h.indexOf('원인') !== -1) return '96px';
    if (h.indexOf('정비원') !== -1 || h.indexOf('설계자') !== -1) return '86px';
    if (h.indexOf('공량') !== -1) return '68px';
    if (h.indexOf('비고') !== -1) return '80px';
    if (h.indexOf('순번') !== -1 || h.indexOf('호기') !== -1) return '54px';
    return '84px';
  }

  function isEditableCol(colInfo) {
    if (colInfo.hasFormula) return false;
    if (state.mode === 'create') return true;
    const h = String(colInfo.header || '').replace(/\s+/g, '');
    if (colInfo.isEmpty || h.indexOf('비고') !== -1) return true;
    return state.allowEditFilled;
  }

  function buildInputHtml(colInfo, idPrefix) {
    const col = colInfo.col;
    const val = state.draft[col] ?? '';
    const orig = state.original[col] ?? '';
    const isDirty = state.mode === 'create' ? String(val).trim() !== '' : String(val).trim() !== String(orig).trim();
    const emptyCls = colInfo.isEmpty && !isDirty ? 'is-empty' : (isDirty ? 'is-dirty' : '');
    const inputId = `${idPrefix}-col-${col}`;
    const listId = `${idPrefix}-list-${col}`;

    if (colInfo.hasFormula) {
      return `
        <div class="text-center py-1">
          <div class="text-xs font-bold text-slate-600">${escapeHtml(val || '-')}</div>
          <span class="inline-block text-[9px] font-bold px-1 rounded bg-slate-200 text-slate-500">수식</span>
        </div>`;
    }

    if (!isEditableCol(colInfo)) {
      return `<div class="text-xs font-semibold text-slate-600 leading-snug break-words">${escapeHtml(val || '-')}</div>`;
    }

    let datalistHtml = '';
    let listAttr = '';
    if ((!colInfo.options || colInfo.options.length === 0) && Array.isArray(colInfo.suggestions) && colInfo.suggestions.length > 0) {
      listAttr = `list="${listId}"`;
      datalistHtml = `<datalist id="${listId}">${colInfo.suggestions.map((s) => `<option value="${escapeHtml(s)}"></option>`).join('')}</datalist>`;
    }

    if (Array.isArray(colInfo.options) && colInfo.options.length > 0) {
      const opts = ['<option value="">선택</option>']
        .concat(colInfo.options.map((opt) => `<option value="${escapeHtml(opt)}" ${val === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`))
        .join('');
      return `<select id="${inputId}" data-wo-col="${col}" class="wo-select ${emptyCls}">${opts}</select>`;
    }

    if (colInfo.fieldType === 'textarea') {
      if (idPrefix === 'tbl') {
        return `<input type="text" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" class="wo-input ${emptyCls}" placeholder="${col === 8 ? '작업명(필수) 입력' : '내용 입력'}" />`;
      }
      return `<textarea rows="2" id="${inputId}" data-wo-col="${col}" class="wo-textarea ${emptyCls}" placeholder="내용 입력">${escapeHtml(val)}</textarea>`;
    }

    if (colInfo.fieldType === 'date') {
      const showToday = colInfo.isEmpty || String(colInfo.header || '').indexOf('실준공') !== -1 || state.mode === 'create';
      return `
        <div class="wo-cell-wrap">
          <input type="date" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" class="wo-input ${showToday ? 'wo-date-with-today' : ''} ${emptyCls}" />
          ${showToday ? `<button type="button" data-wo-today="${col}" class="wo-today-btn" title="오늘 날짜(${getTodayISO()}) 입력">오늘</button>` : ''}
        </div>`;
    }

    if (colInfo.fieldType === 'number') {
      return `<input type="number" step="0.5" min="0" inputmode="decimal" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" class="wo-input text-center ${emptyCls}" placeholder="0" />`;
    }

    const alignCls = (String(colInfo.header || '').match(/순번|호기|오더번호|설비구분|설계자|정비원|비고|원인/)) ? 'text-center' : '';
    return `
      <input type="text" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" ${listAttr} class="wo-input ${alignCls} ${emptyCls}" placeholder="" />
      ${datalistHtml}
    `;
  }

  function resolveEffectiveViewMode() {
    if (state.viewMode === 'table' || state.viewMode === 'cards') return state.viewMode;
    return window.innerWidth >= 768 ? 'table' : 'cards';
  }

  function updateFxBar(col) {
    const cols = (state.rowData && state.rowData.columns) || [];
    const colInfo = cols.find((c) => c.col === col);
    if (!colInfo) return;
    state.activeCol = col;

    const modal = document.getElementById('wo-row-editor-modal');
    if (!modal) return;

    const rowNum = (state.rowData && state.rowData.rowNumber) ? state.rowData.rowNumber : '신규';
    const addrEl = modal.querySelector('#wo-fx-addr');
    const fxInput = modal.querySelector('#wo-fx-input');
    if (addrEl) addrEl.textContent = `${colInfo.colLetter}${rowNum === '신규' ? '' : rowNum}`;
    if (fxInput) {
      fxInput.value = state.draft[col] ?? '';
      fxInput.disabled = !isEditableCol(colInfo);
      fxInput.placeholder = `${colInfo.colLetter}열 · ${colInfo.header} 입력`;
    }

    // 구글 시트처럼 현재 선택된 열 문자(A~Q) 파란색 강조
    modal.querySelectorAll('tr.wo-letter-row th[data-letter-col]').forEach((th) => {
      th.classList.toggle('col-active', Number(th.getAttribute('data-letter-col')) === col);
    });
    const gutterTd = modal.querySelector('td.wo-row-gutter');
    if (gutterTd) gutterTd.classList.add('row-active');
  }

  function isTitleNoteChanged() {
    const cur = String(state.titleNote || '').trim();
    const orig = String(state.originalTitleNote || '').trim();
    return state.mode === 'create' ? cur !== '' : cur !== orig;
  }

  function refreshChangeSummaryUI() {
    const summary = document.getElementById('wo-change-summary');
    if (!summary) return;
    const isCreate = state.mode === 'create';
    const cnt = getChangedUpdates().length;
    const noteDirty = isTitleNoteChanged();
    if (isCreate) {
      summary.innerHTML = `<span class="text-emerald-700">${cnt}개 셀${noteDirty ? ' + 작업 상세 메모' : ''} 입력됨 · 등록 준비</span>`;
    } else {
      const totalChanged = cnt + (noteDirty ? 1 : 0);
      summary.innerHTML = totalChanged > 0
        ? `<span class="text-emerald-700">${totalChanged}개 항목${noteDirty ? ' (상세 메모 포함)' : ''} 변경됨 · 저장 준비 완료</span>`
        : '비어있는 칸을 입력한 뒤 저장하세요';
    }
  }

  function renderModal() {
    const modal = document.getElementById('wo-row-editor-modal');
    if (!modal) return;

    const task = state.task || {};
    const sheetLabel = (state.rowData && state.rowData.sheet) || task.sheet || '';
    const rowNum = (state.rowData && state.rowData.rowNumber) ? state.rowData.rowNumber : null;
    const rowLabel = rowNum ? `${rowNum}행` : (state.mode === 'create' ? '자동 배정' : '');
    const orderLabel = (state.rowData && state.rowData.orderNo) || task.orderNo || '-';
    const titleLabel = (state.rowData && state.rowData.title) || task.title || '';

    // 1. 로딩 중 화면 (수정 모드 캐시 미스 시에만 표시)
    if (state.loading) {
      modal.innerHTML = `
        <div class="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-3 bg-[#f8f9fa]">
          <div class="flex items-center gap-2 min-w-0">
            <span class="w-7 h-7 rounded-lg bg-[#188038] text-white flex items-center justify-center text-xs font-black shrink-0">⊞</span>
            <div class="min-w-0">
              <div class="flex items-center gap-1.5 text-[11px] font-extrabold text-slate-500">
                <span class="px-2 py-0.5 rounded bg-emerald-100 text-emerald-800">${escapeHtml(sheetLabel)}</span>
                <span>오더 ${escapeHtml(orderLabel)}</span>
              </div>
              <h3 class="text-sm font-black text-slate-900 truncate mt-0.5">${escapeHtml(titleLabel)}</h3>
            </div>
          </div>
          <button type="button" id="wo-close-x" class="w-8 h-8 rounded-full bg-white border border-slate-200 text-slate-500 hover:text-slate-900 font-bold shrink-0">✕</button>
        </div>
        <div class="p-10 text-center">
          <div class="w-8 h-8 border-4 border-emerald-100 border-t-emerald-600 rounded-full animate-spin mx-auto mb-3"></div>
          <p class="text-sm font-bold text-slate-700">구글 시트 행 데이터를 불러오는 중...</p>
        </div>`;
      modal.querySelector('#wo-close-x').addEventListener('click', closeEditor);
      return;
    }

    // 2. 에러 화면
    if (state.error) {
      const sheetUrl = state.options && state.options.spreadsheetUrl;
      modal.innerHTML = `
        <div class="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-3 bg-[#f8f9fa]">
          <h3 class="text-sm md:text-base font-black text-slate-900 truncate">${escapeHtml(titleLabel || '작업 행 입력')}</h3>
          <button type="button" id="wo-close-x" class="w-8 h-8 rounded-full bg-white border border-slate-200 text-slate-500 hover:text-slate-900 font-bold shrink-0">✕</button>
        </div>
        <div class="p-6 md:p-8 text-center space-y-3">
          <div class="w-12 h-12 rounded-2xl bg-amber-50 text-amber-600 flex items-center justify-center mx-auto text-xl font-black">!</div>
          <p class="text-sm font-extrabold text-slate-800">${escapeHtml(state.error)}</p>
          ${state.errorHint ? `<p class="text-xs text-slate-500 leading-relaxed max-w-md mx-auto">${escapeHtml(state.errorHint)}</p>` : ''}
          <div class="flex items-center justify-center gap-2 pt-2">
            ${sheetUrl ? `<a href="${sheetUrl}" target="_blank" rel="noopener noreferrer" class="px-4 py-2.5 rounded-xl bg-emerald-600 text-white text-xs font-bold hover:bg-emerald-700">구글 시트 바로 열기</a>` : ''}
            <button type="button" id="wo-err-close" class="px-4 py-2.5 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold hover:bg-slate-200">닫기</button>
          </div>
        </div>`;
      modal.querySelector('#wo-close-x').addEventListener('click', closeEditor);
      modal.querySelector('#wo-err-close').addEventListener('click', closeEditor);
      return;
    }

    // 3. 구글 시트 동일 배치 입력 화면
    const isCreate = state.mode === 'create';
    const cols = (state.rowData && state.rowData.columns) || [];
    const emptyCount = cols.filter((c) => c.isEmpty && !c.hasFormula).length;
    const changes = getChangedUpdates();
    const effectiveMode = resolveEffectiveViewMode();
    const availableSheets = (state.rowData && Array.isArray(state.rowData.availableSheets) && state.rowData.availableSheets.length > 0)
      ? state.rowData.availableSheets
      : Array.from({ length: 12 }, (_, i) => `${i + 1}월`);

    let bodyHtml = '';
    if (effectiveMode === 'table') {
      const letterThs = cols.map((c) => `
        <th data-letter-col="${c.col}" style="min-width:${getColumnMinWidth(c)};">${escapeHtml(c.colLetter)}</th>`).join('');

      const nameThs = cols.map((c) => {
        const isReq = isCreate && c.col === 8;
        return `
        <th class="${isReq ? 'is-req-col' : ''}" style="min-width:${getColumnMinWidth(c)};">
          ${escapeHtml(c.header)}${isReq ? ' <span style="color:#dc2626">*</span>' : ''}
        </th>`;
      }).join('');

      const tdHtml = cols.map((c) => {
        const cur = String(state.draft[c.col] ?? '').trim();
        const orig = String(state.original[c.col] ?? '').trim();
        const dirty = isCreate ? cur !== '' : cur !== orig;
        const editable = isEditableCol(c);
        const isYellow = isCreate ? (cur === '' && editable && c.col === 8) : (c.isEmpty && editable);
        const cls = !editable ? 'cell-readonly' : (dirty ? 'cell-dirty' : (isYellow ? 'cell-empty' : ''));
        return `<td class="${cls}" data-td-col="${c.col}" style="min-width:${getColumnMinWidth(c)};">${buildInputHtml(c, 'tbl')}</td>`;
      }).join('');

      bodyHtml = `
        <!-- 구글 시트 동일 fx 수식/입력줄 -->
        <div class="wo-fx-bar">
          <div id="wo-fx-addr" class="wo-fx-addr">F${rowNum || ''}</div>
          <div class="wo-fx-label">fx</div>
          <input type="text" id="wo-fx-input" class="wo-fx-input" placeholder="셀을 클릭하면 여기서도 긴 내용을 편하게 입력할 수 있습니다" />
        </div>

        <!-- 구글 시트 A~Q열 그리드 -->
        <div class="wo-excel-scroll">
          <table class="wo-excel-table">
            <thead>
              <tr class="wo-letter-row">
                <th class="wo-row-gutter"></th>
                ${letterThs}
              </tr>
              <tr class="wo-header-row">
                <th class="wo-row-gutter">행</th>
                ${nameThs}
              </tr>
            </thead>
            <tbody>
              <tr>
                <td class="wo-row-gutter row-active">${rowNum || '신규'}</td>
                ${tdHtml}
              </tr>
            </tbody>
          </table>
        </div>`;
    } else {
      const readonlyCols = cols.filter((c) => !isEditableCol(c));
      const editableCols = cols.filter((c) => isEditableCol(c));

      const refStrip = readonlyCols.map((c) => `
        <div class="bg-slate-50 border border-slate-200/80 rounded-xl px-2.5 py-1.5">
          <div class="text-[9px] font-bold text-slate-400">${escapeHtml(c.colLetter)} · ${escapeHtml(c.header)}</div>
          <div class="text-xs font-bold text-slate-700 truncate">${escapeHtml(state.draft[c.col] || '-')}</div>
        </div>`).join('');

      const editFields = editableCols.map((c) => {
        const isReq = isCreate && c.col === 8;
        return `
        <div class="p-3 rounded-2xl border ${(isReq || (!isCreate && c.isEmpty)) ? 'bg-amber-50/50 border-amber-200' : 'bg-white border-slate-200'}">
          <div class="flex items-center justify-between mb-1.5">
            <label for="mob-col-${c.col}" class="text-xs font-extrabold ${(isReq || (!isCreate && c.isEmpty)) ? 'text-amber-800' : 'text-slate-700'}">
              <span class="text-[10px] font-mono text-slate-400 mr-1">${escapeHtml(c.colLetter)}열</span>${escapeHtml(c.header)}${isReq ? ' *' : ''}
            </label>
            ${isReq ? '<span class="text-[10px] font-black px-1.5 py-0.5 rounded bg-rose-100 text-rose-700">필수</span>' : (c.isEmpty && !isCreate ? '<span class="text-[10px] font-black px-1.5 py-0.5 rounded bg-amber-100 text-amber-700">빈 칸</span>' : '')}
          </div>
          ${buildInputHtml(c, 'mob')}
        </div>`;
      }).join('');

      bodyHtml = `
        <div class="wo-card-view p-4 space-y-3.5 max-h-[64vh] overflow-y-auto">
          ${refStrip ? `<div class="grid grid-cols-2 gap-2">${refStrip}</div>` : ''}
          <div class="space-y-2.5">
            <div class="text-[11px] font-extrabold text-emerald-700 flex items-center justify-between">
              <span>${isCreate ? '신규 작업 내용 입력 (시트 열 순서)' : '비어있는 내용 입력 (시트 열 순서)'}</span>
              <span>${isCreate ? '오더제목(H열) 필수' : `${emptyCount}칸 비어있음`}</span>
            </div>
            ${editFields || '<p class="text-center text-xs text-slate-400 py-4">입력할 빈 칸이 없습니다. 위 [기존 칸도 수정]을 켜면 전체 수정이 가능합니다.</p>'}
          </div>
        </div>`;
    }

    const sheetSelectHtml = isCreate
      ? `<select id="wo-new-sheet-select" class="px-2 py-1 rounded-lg bg-[#188038] text-white text-xs font-extrabold cursor-pointer focus:outline-none">
           ${availableSheets.map((s) => `<option value="${escapeHtml(s)}" ${s === sheetLabel ? 'selected' : ''}>${escapeHtml(s)}</option>`).join('')}
         </select>`
      : `<span class="px-2 py-0.5 rounded-md bg-[#188038] text-white text-xs font-extrabold">${escapeHtml(sheetLabel)}</span>`;

    const syncPillHtml = state.syncingTemplate
      ? `<span id="wo-tpl-sync-pill" class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-50 border border-emerald-200 text-emerald-700 text-[10px] font-bold">
           <span class="w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse"></span>양식 동기화 중
         </span>`
      : '';

    const noteVal = String(state.titleNote || '');
    const noteHasContent = noteVal.trim() !== '';
    const noteDirty = isTitleNoteChanged();
    const showNoteArea = Boolean(state.noteExpanded || noteHasContent);
    const noteSectionHtml = `
      <div class="px-4 py-2.5 border-t border-[#dadce0] ${noteHasContent ? 'bg-amber-50/40' : 'bg-white'}">
        <div class="flex items-center justify-between gap-2">
          <div class="flex items-center gap-1.5 min-w-0">
            <span class="text-xs font-extrabold ${noteHasContent ? 'text-amber-900' : 'text-slate-700'}">📄 작업 상세 메모</span>
            <span class="px-1.5 py-0.5 rounded text-[10px] font-bold ${noteHasContent ? 'bg-amber-100 text-amber-800 border border-amber-200' : 'bg-slate-100 text-slate-500'}">H열 오더제목 셀 메모</span>
            ${noteDirty ? '<span class="px-1.5 py-0.5 rounded text-[10px] font-extrabold bg-emerald-100 text-emerald-700">저장 예정</span>' : ''}
          </div>
          <button type="button" id="wo-toggle-note-btn"
            class="px-2 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-50 text-[11px] font-bold text-slate-600 shrink-0">
            ${showNoteArea ? '접기' : '+ 상세 메모 작성'}
          </button>
        </div>
        ${showNoteArea ? `
          <div class="mt-2">
            <textarea id="wo-title-note-input" rows="4"
              placeholder="대상설비, 작업 상세, 장비임차/자재 내역, 현장 참고사항 등을 입력하면 기존 시트 열을 건드리지 않고 H열(오더제목) 셀 메모로 저장됩니다."
              class="w-full px-3 py-2 rounded-xl border ${noteDirty ? 'border-emerald-400 bg-emerald-50/30' : 'border-amber-200 bg-white'} focus:border-blue-500 focus:outline-none text-xs leading-relaxed text-slate-800 font-medium resize-y">${escapeHtml(noteVal)}</textarea>
          </div>` : ''}
      </div>`;

    const totalEditChanges = changes.length + (noteDirty ? 1 : 0);

    modal.innerHTML = `
      <!-- 구글 시트 상단 타이틀 바 -->
      <div class="px-4 py-2.5 border-b border-[#dadce0] bg-[#f8f9fa] flex flex-wrap items-center justify-between gap-2">
        <div class="flex items-center gap-2.5 min-w-0 flex-1">
          <span class="w-8 h-8 rounded-lg bg-[#188038] text-white flex items-center justify-center text-sm font-black shadow-xs shrink-0" title="Google Sheets 연동">⊞</span>
          <div class="min-w-0 flex-1">
            <div class="flex flex-wrap items-center gap-1.5 text-xs font-extrabold text-slate-700">
              ${sheetSelectHtml}
              ${rowLabel ? `<span id="wo-row-num-pill" class="px-2 py-0.5 rounded-md bg-white border border-slate-200 text-slate-600 text-[11px] font-bold">${escapeHtml(rowLabel)}</span>` : ''}
              <span class="text-slate-900 font-black truncate">${isCreate ? `${escapeHtml((state.options && state.options.deptLabel) || '')} 신규 작업 등록` : `오더 ${escapeHtml(orderLabel)}`}</span>
              ${syncPillHtml}
            </div>
            ${isCreate ? '' : `<p class="text-xs font-bold text-slate-500 truncate mt-0.5">${escapeHtml(titleLabel)}</p>`}
          </div>
        </div>

        <div class="flex items-center gap-1.5 shrink-0">
          <button type="button" id="wo-toggle-view"
            class="px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-[11px] font-bold text-slate-700 hover:bg-slate-100">
            ${effectiveMode === 'table' ? '카드 보기' : '시트 표 보기'}
          </button>
          ${isCreate ? '' : `<button type="button" id="wo-toggle-edit-all"
            class="px-2.5 py-1.5 rounded-lg border text-[11px] font-bold transition-colors ${state.allowEditFilled ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-300 text-slate-700 hover:bg-slate-100'}">
            ${state.allowEditFilled ? '전체 수정 중' : '기존 칸도 수정'}
          </button>`}
          <button type="button" id="wo-close-x" class="w-8 h-8 rounded-full bg-white border border-slate-300 text-slate-500 hover:text-slate-900 font-bold">✕</button>
        </div>
      </div>

      <!-- 시트 본문 -->
      ${bodyHtml}

      <!-- 작업시방 (H열 오더제목 시트 메모) -->
      ${noteSectionHtml}

      <!-- 하단 시트 상태 바 & 등록 버튼 -->
      <div class="px-4 py-2.5 border-t border-[#dadce0] bg-[#f8f9fa] flex flex-wrap items-center justify-between gap-2">
        <div class="flex items-center gap-3 text-xs font-bold text-slate-500">
          <span id="wo-change-summary">
            ${isCreate
              ? `<span class="text-emerald-700">${changes.length}개 셀${noteDirty ? ' + 작업 상세 메모' : ''} 입력됨 · 등록 준비</span>`
              : (totalEditChanges > 0 ? `<span class="text-emerald-700">${totalEditChanges}개 항목${noteDirty ? ' (상세 메모 포함)' : ''} 변경됨 · 저장 준비 완료</span>` : '비어있는 칸을 입력한 뒤 저장하세요')}
          </span>
          <span class="hidden md:inline text-[11px] font-semibold text-slate-400">· Tab / Enter로 옆 칸 이동 · 오더제목(H열) 필수</span>
        </div>
        <div class="flex items-center gap-2 shrink-0 ml-auto">
          <button type="button" id="wo-cancel-btn" class="px-4 py-2 rounded-lg bg-white border border-slate-300 text-slate-700 text-xs md:text-sm font-bold hover:bg-slate-100">취소</button>
          <button type="button" id="wo-save-btn" ${state.saving ? 'disabled' : ''}
            class="px-5 py-2 rounded-lg ${isCreate ? 'bg-[#188038] hover:bg-[#137333]' : 'bg-[#1a73e8] hover:bg-[#1557b0]'} disabled:opacity-60 text-white text-xs md:text-sm font-black shadow-sm flex items-center gap-2 transition-colors">
            ${state.saving
              ? '<span class="w-3.5 h-3.5 border-2 border-white/40 border-t-white rounded-full animate-spin"></span><span>시트 저장 중...</span>'
              : (isCreate ? '신규 작업 등록' : '시트에 저장')}
          </button>
        </div>
      </div>
    `;

    // 기본 버튼 이벤트
    modal.querySelector('#wo-close-x').addEventListener('click', closeEditor);
    modal.querySelector('#wo-cancel-btn').addEventListener('click', closeEditor);
    modal.querySelector('#wo-save-btn').addEventListener('click', saveRowChanges);
    const editAllBtn = modal.querySelector('#wo-toggle-edit-all');
    if (editAllBtn) {
      editAllBtn.addEventListener('click', () => {
        state.allowEditFilled = !state.allowEditFilled;
        renderModal();
      });
    }
    const sheetSelect = modal.querySelector('#wo-new-sheet-select');
    if (sheetSelect) {
      sheetSelect.addEventListener('change', () => {
        openWorkOrderNewRowEditor({ ...state.options, targetSheet: sheetSelect.value, prefillTitleNote: state.titleNote });
      });
    }
    const toggleNoteBtn = modal.querySelector('#wo-toggle-note-btn');
    if (toggleNoteBtn) {
      toggleNoteBtn.addEventListener('click', () => {
        if (state.noteExpanded || String(state.titleNote || '').trim() !== '') {
          // 내용이 있어도 접기 누르면 일시 접기 토글 (단, 비어있을 때만 닫힘 상태 유지)
          state.noteExpanded = !state.noteExpanded;
          const wrap = modal.querySelector('#wo-title-note-input');
          if (wrap) {
            wrap.parentElement.classList.toggle('hidden');
            toggleNoteBtn.textContent = wrap.parentElement.classList.contains('hidden') ? '펼치기' : '접기';
            return;
          }
        }
        state.noteExpanded = true;
        renderModal();
        const ta = document.getElementById('wo-title-note-input');
        if (ta) setTimeout(() => ta.focus(), 30);
      });
    }
    const noteInput = modal.querySelector('#wo-title-note-input');
    if (noteInput) {
      noteInput.addEventListener('input', () => {
        state.titleNote = noteInput.value;
        state.userEditedTitleNote = true;
        const dirtyNow = isTitleNoteChanged();
        noteInput.classList.toggle('border-emerald-400', dirtyNow);
        noteInput.classList.toggle('bg-emerald-50/30', dirtyNow);
        noteInput.classList.toggle('border-amber-200', !dirtyNow);
        refreshChangeSummaryUI();
      });
    }
    modal.querySelector('#wo-toggle-view').addEventListener('click', () => {
      state.viewMode = effectiveMode === 'table' ? 'cards' : 'table';
      renderModal();
    });

    // fx 수식줄 ↔ 셀 양방향 동기화
    const fxInput = modal.querySelector('#wo-fx-input');
    if (fxInput) {
      fxInput.addEventListener('input', () => {
        const col = state.activeCol;
        const cellEl = modal.querySelector(`[data-wo-col="${col}"]`);
        if (cellEl) {
          cellEl.value = fxInput.value;
          cellEl.dispatchEvent(new Event('input'));
        }
      });
    }

    // 셀 입력 + 포커스 + Enter 옆칸 이동
    const editableInputs = Array.from(modal.querySelectorAll('[data-wo-col]'));
    editableInputs.forEach((el, idx) => {
      const col = Number(el.getAttribute('data-wo-col'));
      const handler = () => {
        state.draft[col] = el.value;
        state.userEditedCols.add(col);
        const orig = String(state.original[col] ?? '').trim();
        const cur = String(el.value ?? '').trim();
        const dirty = isCreate ? cur !== '' : cur !== orig;
        const colInfo = cols.find((c) => c.col === col);
        el.classList.toggle('is-dirty', dirty);
        el.classList.toggle('is-empty', Boolean((isCreate ? (cur === '' && col === 8) : (colInfo && colInfo.isEmpty && !dirty))));
        const td = el.closest('td');
        if (td) {
          td.classList.toggle('cell-dirty', dirty);
          td.classList.toggle('cell-empty', Boolean((isCreate ? (cur === '' && col === 8) : (colInfo && colInfo.isEmpty && !dirty))));
        }
        if (fxInput && state.activeCol === col && document.activeElement !== fxInput) {
          fxInput.value = el.value;
        }
        refreshChangeSummaryUI();
      };
      el.addEventListener('input', handler);
      el.addEventListener('change', handler);
      el.addEventListener('focus', () => updateFxBar(col));
      el.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && el.tagName !== 'TEXTAREA') {
          e.preventDefault();
          const next = editableInputs[idx + 1];
          if (next) next.focus();
        }
      });
    });

    // '오늘' 원클릭 버튼
    modal.querySelectorAll('[data-wo-today]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const col = Number(btn.getAttribute('data-wo-today'));
        const today = getTodayISO();
        state.draft[col] = today;
        state.userEditedCols.add(col);
        const inp = modal.querySelector(`[data-wo-col="${col}"]`);
        if (inp) {
          inp.value = today;
          inp.dispatchEvent(new Event('change'));
        }
      });
    });

    // PC에서 첫 번째 주요 입력 칸 자동 포커스 + fx 바 초기화
    if (effectiveMode === 'table') {
      const focusTarget = isCreate
        ? (cols.find((c) => c.col === 6) || cols.find((c) => c.col === 8))
        : (cols.find((c) => c.isEmpty && !c.hasFormula) || cols[0]);
      if (focusTarget) {
        updateFxBar(focusTarget.col);
        if (window.innerWidth >= 768) {
          const target = modal.querySelector(`[data-wo-col="${focusTarget.col}"]`);
          if (target) setTimeout(() => target.focus(), 40);
        }
      }
    }
  }

  // 백그라운드에서 최신 getNewRow가 도착했을 때 사용자가 입력 중인 내용은 보존하며 행번호·드롭다운만 조용히 보강
  function mergeFreshNewRowTemplate(freshData) {
    if (!state.open || state.mode !== 'create' || !freshData || !Array.isArray(freshData.columns)) return;
    const prevWasFallback = Boolean(state.rowData && state.rowData._isFallback);
    state.rowData = freshData;
    state.syncingTemplate = false;

    const modal = document.getElementById('wo-row-editor-modal');
    const activeEl = document.activeElement;
    const activeColBefore = (activeEl && activeEl.getAttribute && activeEl.getAttribute('data-wo-col'))
      ? Number(activeEl.getAttribute('data-wo-col'))
      : null;

    freshData.columns.forEach((c) => {
      if (!state.userEditedCols.has(c.col)) {
        state.draft[c.col] = c.value || '';
      }
    });

    // 사용자가 아직 아무 칸도 입력하지 않았거나, 폴백 템플릿에서 실제 시트 양식으로 업그레이드된 경우 안전 재렌더
    if (prevWasFallback || state.userEditedCols.size === 0) {
      renderModal();
      if (activeColBefore && modal) {
        const target = modal.querySelector(`[data-wo-col="${activeColBefore}"]`);
        if (target) target.focus();
      }
      return;
    }

    // 이미 입력 중이라면 커서를 방해하지 않고 행 번호 · 동기화 배지 · 드롭다운 추천값만 제자리 갱신
    if (modal) {
      const pill = modal.querySelector('#wo-row-num-pill');
      if (pill && freshData.rowNumber) pill.textContent = `${freshData.rowNumber}행`;
      const syncPill = modal.querySelector('#wo-tpl-sync-pill');
      if (syncPill) syncPill.remove();
      const gutterTd = modal.querySelector('td.wo-row-gutter');
      if (gutterTd && freshData.rowNumber) gutterTd.textContent = String(freshData.rowNumber);
      freshData.columns.forEach((c) => {
        if (!state.userEditedCols.has(c.col)) {
          const inp = modal.querySelector(`[data-wo-col="${c.col}"]`);
          if (inp && inp !== document.activeElement && c.value) {
            inp.value = c.value;
          }
        }
      });
      refreshChangeSummaryUI();
    }
  }

  async function saveRowChanges() {
    if (state.saving) return;
    const isCreate = state.mode === 'create';
    const updates = getChangedUpdates();
    const noteChanged = isTitleNoteChanged();

    if (isCreate) {
      const titleVal = String(state.draft[8] || '').trim();
      if (!titleVal) {
        showToast('오더제목(작업명, H열)을 입력해 주세요.');
        const titleEl = document.querySelector('#wo-row-editor-modal [data-wo-col="8"]');
        if (titleEl) titleEl.focus();
        return;
      }
    } else if (updates.length === 0 && !noteChanged) {
      showToast('입력하거나 변경된 내용이 없습니다.');
      return;
    }

    state.saving = true;
    renderModal();

    try {
      const payload = isCreate
        ? {
            action: 'createRow',
            sheet: state.rowData.sheet,
            updates: updates
          }
        : {
            action: 'updateRow',
            sheet: state.rowData.sheet,
            rowNumber: state.rowData.rowNumber,
            orderNo: state.rowData.orderNo,
            title: state.rowData.title,
            updates: updates
          };

      if (noteChanged) {
        payload.titleNote = String(state.titleNote || '').trim();
      }

      const res = await fetch(state.options.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });

      const rawText = await res.text();
      let result;
      try {
        result = JSON.parse(rawText);
      } catch {
        throw new Error('구글 스크립트 응답 형식이 올바르지 않습니다. 최신 Apps Script(v3)로 배포되었는지 확인해 주세요.');
      }

      if (!result || result.success === false) {
        throw new Error((result && result.error) || '저장에 실패했습니다.');
      }

      // 방금 등록된 행 캐시 무효화 (다음 등록 때 새 순번/행번호 반영되도록)
      if (isCreate && state.options && state.options.gasUrl) {
        try { localStorage.removeItem(`${NEW_TPL_CACHE_PREFIX}${state.options.gasUrl}::${result.sheet}`); } catch {}
      } else if (state.options && state.options.gasUrl && result.rowNumber) {
        try { localStorage.removeItem(`${ROW_CACHE_PREFIX}${state.options.gasUrl}::${result.sheet}::${result.rowNumber}`); } catch {}
      }

      const savedMsg = isCreate
        ? `[${result.sheet} · ${result.rowNumber}행] 신규 작업이 시트에 등록되었습니다!`
        : `[${result.sheet} · ${result.rowNumber}행] ${result.updatedCount}개 항목 시트 저장 완료!`;
      state.saving = false;
      closeEditor();
      showToast(savedMsg);

      if (state.options && typeof state.options.onSaved === 'function') {
        state.options.onSaved(result.sheet);
      }
    } catch (err) {
      state.saving = false;
      renderModal();
      alert(`시트 저장 실패: ${err.message}`);
    }
  }

  function closeEditor() {
    state.open = false;
    state.loading = false;
    state.syncingTemplate = false;
    state.saving = false;
    const backdrop = document.getElementById('wo-row-editor-backdrop');
    if (backdrop) backdrop.classList.remove('open');
  }

  function normalizeCellDateVal(raw) {
    const s = String(raw == null ? '' : raw).trim();
    if (!s) return '';
    const norm = s.replace(/\./g, '-').replace(/\//g, '-');
    const m = norm.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
    return s;
  }

  function buildInstantEditRowData(task, opts, cachedRow) {
    const sheetName = (task && task.sheet) || '';
    const rowNum = (task && task.rowNumber) ? Number(task.rowNumber) : null;
    const hasFreshCells = Boolean(task && Array.isArray(task.cells) && task.cells.length >= 8);

    // 1순위: 동일 행의 캐시(드롭다운/수식 포함), 단 오더번호·제목이 일치해야 함
    let base = null;
    if (cachedRow && Array.isArray(cachedRow.columns)) {
      const sameOrder = !task.orderNo || String(cachedRow.orderNo || '').trim() === String(task.orderNo || '').trim();
      const sameTitle = !task.title || String(cachedRow.title || '').trim() === String(task.title || '').trim();
      if (sameOrder && sameTitle) {
        base = JSON.parse(JSON.stringify(cachedRow));
      }
    }

    // 2순위: 부서 신규 양식 캐시(실제 시트 헤더·드롭다운·추천값·수식 보유) -> 3순위: 표준 A~Q 폴백
    if (!base) {
      const tpl = readCachedNewTemplate(opts && opts.gasUrl, sheetName)
        || buildFallbackNewRowTemplate(sheetName, opts && opts.deptLabel);
      base = JSON.parse(JSON.stringify(tpl));
      base.sheet = sheetName;
      base.rowNumber = rowNum;
      base.orderNo = task && task.orderNo != null ? String(task.orderNo).trim() : '';
      base.title = task && task.title ? String(task.title).trim() : '';
      base.titleNote = task && task.titleNote ? String(task.titleNote).trim() : '';
      // 템플릿 기본값(오늘 날짜·순번 등)은 기존 행 편집에 섞이지 않도록 초기화
      base.columns.forEach((c) => {
        c.value = '';
        c.displayValue = '';
        c.isEmpty = true;
      });
    }

    // 대시보드에서 이미 내려받은 최신 A~Q열 값(cells) 또는 요약값으로 즉시 채움
    if (hasFreshCells) {
      base.columns.forEach((c) => {
        const raw = task.cells[c.col - 1];
        let val = raw == null ? '' : String(raw).trim();
        if (c.fieldType === 'date' && val) val = normalizeCellDateVal(val);
        c.value = val;
        c.displayValue = val;
        c.isEmpty = (val === '');
      });
    } else if (!cachedRow) {
      // 구버전(v4 이하) 작업지시서 GAS 호환: 목록에서 알고 있는 6개 핵심 칸 먼저 채우기
      const fallbackMap = {
        4: (task.deadline && task.deadline !== '기한없음') ? normalizeCellDateVal(task.deadline) : '',
        6: task.orderNo != null ? String(task.orderNo).trim() : '',
        8: task.title ? String(task.title).trim() : '',
        13: (task.designer && task.designer !== '미지정') ? String(task.designer).trim() : '',
        16: (task.manHour !== undefined && task.manHour !== null && Number(task.manHour) > 0) ? String(task.manHour) : '',
        17: task.status ? String(task.status).trim() : ''
      };
      base.columns.forEach((c) => {
        if (Object.prototype.hasOwnProperty.call(fallbackMap, c.col)) {
          const val = fallbackMap[c.col];
          c.value = val;
          c.displayValue = val;
          c.isEmpty = (val === '');
        }
      });
    }

    if (task && typeof task.titleNote === 'string' && task.titleNote.trim() !== '') {
      base.titleNote = task.titleNote.trim();
    }
    base._isInstantSnapshot = true;
    return base;
  }

  function mergeFreshEditRowData(data) {
    if (!state.open || state.mode !== 'edit' || !data || !Array.isArray(data.columns)) return;
    const prevEdited = new Set(state.userEditedCols);
    const prevDraft = { ...state.draft };
    const activeEl = document.activeElement;
    const activeColBefore = (activeEl && activeEl.getAttribute && activeEl.getAttribute('data-wo-col'))
      ? Number(activeEl.getAttribute('data-wo-col'))
      : null;
    const isTypingInNote = Boolean(activeEl && activeEl.id === 'wo-title-note-input');

    state.loading = false;
    state.syncingTemplate = false;
    state.rowData = data;
    state.draft = {};
    state.original = {};
    data.columns.forEach((c) => {
      state.original[c.col] = c.value || '';
      state.draft[c.col] = prevEdited.has(c.col) ? prevDraft[c.col] : (c.value || '');
    });

    const freshNote = String(data.titleNote || '').trim();
    state.originalTitleNote = freshNote;
    if (!state.userEditedTitleNote) {
      state.titleNote = freshNote;
      if (freshNote) state.noteExpanded = true;
    }

    // 사용자가 이미 타이핑 중이면 커서를 방해하지 않고 동기화 배지·미수정 칸만 제자리 갱신
    if (prevEdited.size > 0 || state.userEditedTitleNote || isTypingInNote) {
      const modal = document.getElementById('wo-row-editor-modal');
      if (modal) {
        const syncPill = modal.querySelector('#wo-tpl-sync-pill');
        if (syncPill) syncPill.remove();
        data.columns.forEach((c) => {
          if (!prevEdited.has(c.col)) {
            const inp = modal.querySelector(`[data-wo-col="${c.col}"]`);
            if (inp && inp !== document.activeElement) {
              inp.value = c.value || '';
            }
          }
        });
        if (!state.userEditedTitleNote) {
          const noteEl = modal.querySelector('#wo-title-note-input');
          if (noteEl && noteEl !== document.activeElement) noteEl.value = freshNote;
        }
        refreshChangeSummaryUI();
      }
      return;
    }

    renderModal();
    if (activeColBefore) {
      const modal = document.getElementById('wo-row-editor-modal');
      const target = modal && modal.querySelector(`[data-wo-col="${activeColBefore}"]`);
      if (target) target.focus();
    }
  }

  async function openWorkOrderRowEditor(task, options) {
    ensureModalDOM();
    const myToken = ++state.loadToken;
    const opts = options || {};
    const cachedRow = readCachedRow(opts.gasUrl, task.sheet, task.rowNumber);
    // 1. 대시보드 A~Q열 데이터(cells) + 캐시로 로딩 스피너 없이 0.01초 즉시 오픈!
    const instantRow = buildInstantEditRowData(task, opts, cachedRow);
    const initialNote = String(instantRow.titleNote || (task && task.titleNote) || '').trim();

    state = {
      ...state,
      open: true,
      mode: 'edit',
      loading: false,
      syncingTemplate: true,
      saving: false,
      allowEditFilled: false,
      viewMode: 'auto',
      activeCol: 8,
      loadToken: myToken,
      task: task,
      options: opts,
      rowData: instantRow,
      draft: {},
      original: {},
      userEditedCols: new Set(),
      titleNote: initialNote,
      originalTitleNote: initialNote,
      userEditedTitleNote: false,
      noteExpanded: Boolean(initialNote),
      error: null,
      errorHint: null
    };

    instantRow.columns.forEach((c) => {
      state.draft[c.col] = c.value || '';
      state.original[c.col] = c.value || '';
    });

    const backdrop = document.getElementById('wo-row-editor-backdrop');
    backdrop.classList.add('open');
    renderModal();

    // 2. 백그라운드에서 최신 행 데이터(수식·드롭다운·최신 시트값) 조용히 동기화
    try {
      const params = new URLSearchParams({
        action: 'getRow',
        sheet: task.sheet || '',
        row: task.rowNumber ? String(task.rowNumber) : '',
        orderNo: task.orderNo !== undefined && task.orderNo !== null ? String(task.orderNo) : '',
        title: task.title || '',
        _t: String(Date.now())
      });

      const res = await fetch(`${opts.gasUrl}?${params.toString()}`, {
        method: 'GET',
        redirect: 'follow',
        cache: 'no-cache'
      });

      if (!res.ok) throw new Error(`HTTP 오류 (${res.status})`);
      const data = await res.json();
      if (myToken !== state.loadToken || !state.open) return;

      if (data && Array.isArray(data.tasks) && !data.columns) {
        state.loading = false;
        state.syncingTemplate = false;
        state.error = '이 부서 시트의 Apps Script 업데이트가 필요합니다.';
        state.errorHint = '시트의 확장 프로그램 → Apps Script에 work-orders/google_apps_script.js 코드를 반영한 뒤 [배포 관리 → 수정 → 새 버전]으로 배포하면 바로 입력창이 열립니다.';
        renderModal();
        return;
      }

      if (!data || data.success === false || !Array.isArray(data.columns)) {
        throw new Error((data && data.error) || '행 데이터를 불러오지 못했습니다.');
      }

      writeCachedRow(opts.gasUrl, data.sheet || task.sheet, data.rowNumber || task.rowNumber, data);
      mergeFreshEditRowData(data);
    } catch (err) {
      if (myToken !== state.loadToken || !state.open) return;
      state.syncingTemplate = false;
      const syncPill = document.getElementById('wo-tpl-sync-pill');
      if (syncPill) syncPill.remove();
      console.warn('행 데이터 백그라운드 동기화 실패:', err);
    }
  }

  async function openWorkOrderNewRowEditor(options) {
    ensureModalDOM();
    const myToken = ++state.loadToken;
    const opts = options || {};
    const defaultSheet = (opts.targetSheet && opts.targetSheet !== 'ALL')
      ? opts.targetSheet
      : `${new Date().getMonth() + 1}월`;

    // 1. 캐시된 시트 양식 또는 기본 A~Q 표준 양식으로 0.01초 즉시 오픈 (긴 로딩 제거!)
    const instantTemplate = readCachedNewTemplate(opts.gasUrl, defaultSheet)
      || buildFallbackNewRowTemplate(defaultSheet, opts.deptLabel);

    const prefillNote = String((opts && opts.prefillTitleNote) || '').trim();

    state = {
      ...state,
      open: true,
      mode: 'create',
      loading: false,
      syncingTemplate: true,
      saving: false,
      allowEditFilled: true,
      viewMode: 'auto',
      activeCol: 6,
      loadToken: myToken,
      task: { sheet: defaultSheet, orderNo: '신규', title: `${opts.deptLabel || ''} 신규 작업 등록` },
      options: opts,
      rowData: instantTemplate,
      draft: {},
      original: {},
      userEditedCols: new Set(),
      titleNote: prefillNote,
      originalTitleNote: '',
      userEditedTitleNote: Boolean(prefillNote),
      noteExpanded: Boolean(prefillNote),
      error: null,
      errorHint: null
    };

    instantTemplate.columns.forEach((c) => {
      state.draft[c.col] = c.value || '';
      state.original[c.col] = '';
    });

    // 사진 AI 인식 등 사전 입력값(prefillValues)이 있으면 자동 채움 + 백그라운드 양식 동기화 시 유지
    if (opts.prefillValues && typeof opts.prefillValues === 'object') {
      Object.keys(opts.prefillValues).forEach((colKey) => {
        const colNum = Number(colKey);
        const val = String(opts.prefillValues[colKey] == null ? '' : opts.prefillValues[colKey]).trim();
        if (!Number.isNaN(colNum) && val !== '') {
          state.draft[colNum] = val;
          state.userEditedCols.add(colNum);
        }
      });
    }

    const backdrop = document.getElementById('wo-row-editor-backdrop');
    backdrop.classList.add('open');
    renderModal();

    // 2. 백그라운드에서 실제 구글 시트 양식(행번호·드롭다운·추천값) 조용히 동기화
    try {
      const params = new URLSearchParams({
        action: 'getNewRow',
        sheet: defaultSheet,
        _t: String(Date.now())
      });

      const res = await fetch(`${opts.gasUrl}?${params.toString()}`, {
        method: 'GET',
        redirect: 'follow',
        cache: 'no-cache'
      });

      if (!res.ok) throw new Error(`HTTP 오류 (${res.status})`);
      const data = await res.json();
      if (myToken !== state.loadToken || !state.open) return;

      if (data && Array.isArray(data.tasks) && !data.columns) {
        state.syncingTemplate = false;
        state.error = '신규 작업 등록을 사용하려면 Apps Script v3 업데이트가 필요합니다.';
        state.errorHint = '시트의 확장 프로그램 → Apps Script에 최신 work-orders/google_apps_script.js 코드를 덮어쓰고 [배포 관리 → 수정 → 새 버전]으로 배포해 주세요.';
        renderModal();
        return;
      }

      if (!data || data.success === false || !Array.isArray(data.columns)) {
        throw new Error((data && data.error) || '신규 행 양식을 불러오지 못했습니다.');
      }

      writeCachedNewTemplate(opts.gasUrl, defaultSheet, data);
      mergeFreshNewRowTemplate(data);
    } catch (err) {
      if (myToken !== state.loadToken || !state.open) return;
      state.syncingTemplate = false;
      const syncPill = document.getElementById('wo-tpl-sync-pill');
      if (syncPill) syncPill.remove();
      console.warn('신규 행 양식 백그라운드 동기화 실패:', err);
    }
  }

  global.openWorkOrderRowEditor = openWorkOrderRowEditor;
  global.openWorkOrderNewRowEditor = openWorkOrderNewRowEditor;
  global.prefetchWorkOrderNewRowTemplate = prefetchWorkOrderNewRowTemplate;
})(window);
