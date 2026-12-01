/**
 * ONE PLANT 작업지시서 - 엑셀 동일 배치 상단 팝업 입력 모듈
 * - 미완료/전체 작업 카드 클릭 시 페이지 위쪽으로 해당 작업 행의 엑셀(A~Q열) 입력 창을 띄웁니다.
 * - 비어있는 칸은 노란색으로 강조되고, 입력한 변경 칸만 구글 시트 해당 행에 안전하게 저장됩니다.
 * - 수식이 들어있는 셀은 자동 보호(읽기 전용)되어 시트 수식이 깨지지 않습니다.
 */
(function (global) {
  let state = {
    open: false,
    mode: 'edit', // 'edit' | 'create'
    loading: false,
    saving: false,
    allowEditFilled: false,
    viewMode: 'auto', // 'table' | 'cards'
    task: null,
    options: null,
    rowData: null,
    draft: {}, // { [col]: string }
    original: {} // { [col]: string }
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
        align-items: flex-start;
        justify-content: center;
        padding: calc(12px + env(safe-area-inset-top, 0px)) 10px calc(16px + env(safe-area-inset-bottom, 0px));
        overflow-y: auto;
        font-family: 'Pretendard', 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      }
      #wo-row-editor-backdrop.open {
        display: flex;
      }
      #wo-row-editor-modal {
        width: 100%;
        max-width: 1460px;
        background: #ffffff;
        border-radius: 20px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 25px 60px -12px rgba(15, 23, 42, 0.35);
        overflow: hidden;
        animation: woSlideDown 0.22s cubic-bezier(0.22, 1, 0.36, 1);
      }
      @keyframes woSlideDown {
        from { opacity: 0; transform: translateY(-14px); }
        to { opacity: 1; transform: translateY(0); }
      }
      .wo-excel-scroll {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
      }
      .wo-excel-table {
        width: 100%;
        border-collapse: collapse;
        min-width: 1180px;
        table-layout: auto;
      }
      .wo-excel-table th {
        background: #f1f5f9;
        border: 1px solid #cbd5e1;
        padding: 4px 6px;
        font-size: 11px;
        font-weight: 800;
        color: #334155;
        text-align: center;
        white-space: nowrap;
        line-height: 1.25;
      }
      .wo-excel-table th .wo-col-letter {
        display: block;
        font-size: 9px;
        font-weight: 700;
        color: #94a3b8;
        margin-bottom: 1px;
      }
      .wo-excel-table th.is-empty-col {
        background: #fef3c7;
        color: #92400e;
        border-color: #f59e0b;
      }
      .wo-excel-table td {
        border: 1px solid #cbd5e1;
        padding: 0;
        height: 44px;
        vertical-align: middle;
        background: #ffffff;
        position: relative;
        transition: background-color 0.15s, box-shadow 0.15s;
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
        background: #fefce8;
      }
      .wo-excel-table td.cell-dirty {
        background: #ecfdf5;
      }
      .wo-excel-table td:focus-within {
        background: #ffffff;
        box-shadow: inset 0 0 0 2px #2563eb;
        z-index: 2;
      }
      /* 표(엑셀) 뷰 안쪽: 테두리 없는 셀 일체형 입력 */
      .wo-excel-table .wo-cell-wrap {
        display: flex;
        flex-direction: column;
        width: 100%;
        height: 100%;
        min-height: 44px;
      }
      .wo-excel-table .wo-input,
      .wo-excel-table .wo-select,
      .wo-excel-table .wo-textarea {
        width: 100%;
        height: 100%;
        min-height: 44px;
        border: none;
        border-radius: 0;
        padding: 4px 8px;
        font-size: 12.5px;
        font-weight: 600;
        color: #0f172a;
        background: transparent;
        box-sizing: border-box;
        outline: none;
        box-shadow: none;
      }
      .wo-excel-table .wo-input.wo-date-with-today {
        min-height: 26px;
        flex: 1;
        padding: 2px 6px;
      }
      .wo-excel-table .wo-textarea {
        resize: none;
        line-height: 1.3;
      }
      .wo-excel-table .wo-input::placeholder,
      .wo-excel-table .wo-textarea::placeholder {
        color: #b45309;
        opacity: 0.45;
        font-weight: 500;
      }
      .wo-excel-table .wo-today-btn {
        width: 100%;
        border: none;
        border-top: 1px dashed rgba(217, 119, 6, 0.35);
        border-radius: 0;
        background: rgba(254, 243, 199, 0.55);
        color: #92400e;
        font-size: 9.5px;
        font-weight: 800;
        padding: 2px 4px;
        cursor: pointer;
        transition: background-color 0.15s;
      }
      .wo-excel-table .wo-today-btn:hover {
        background: rgba(253, 230, 138, 0.85);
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
        border-color: #2563eb;
        background: #ffffff;
        box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.14);
      }
      .wo-card-view .wo-textarea {
        min-height: 76px;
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
        if (cur !== '') {
          updates.push({ col, value: cur });
        }
        return;
      }
      const orig = String(state.original[col] ?? '').trim();
      if (cur !== orig) {
        updates.push({ col, value: cur });
      }
    });
    return updates;
  }

  function getColumnMinWidth(colInfo) {
    const h = String(colInfo.header || '').replace(/\s+/g, '');
    if (h.indexOf('제목') !== -1 || h.indexOf('작업명') !== -1) return '220px';
    if (h.indexOf('정비내용') !== -1) return '240px';
    if (h.indexOf('설계부서') !== -1) return '110px';
    if (h.indexOf('일') !== -1) return '132px';
    if (h.indexOf('원인') !== -1) return '118px';
    if (h.indexOf('정비원') !== -1 || h.indexOf('설계자') !== -1) return '104px';
    if (h.indexOf('공량') !== -1) return '76px';
    if (h.indexOf('비고') !== -1) return '94px';
    if (h.indexOf('순번') !== -1 || h.indexOf('호기') !== -1) return '58px';
    return '92px';
  }

  function isEditableCol(colInfo) {
    if (colInfo.hasFormula) return false;
    if (state.mode === 'create') return true;
    // 비어있는 칸이거나 '비고' 칸(완료/미완료 전환)은 기본 입력 가능, 채워진 기존 칸은 토글 시 수정 가능
    const h = String(colInfo.header || '').replace(/\s+/g, '');
    if (colInfo.isEmpty || h.indexOf('비고') !== -1) return true;
    return state.allowEditFilled;
  }

  function buildInputHtml(colInfo, idPrefix) {
    const col = colInfo.col;
    const val = state.draft[col] ?? '';
    const orig = state.original[col] ?? '';
    const isDirty = String(val).trim() !== String(orig).trim();
    const emptyCls = colInfo.isEmpty && !isDirty ? 'is-empty' : (isDirty ? 'is-dirty' : '');
    const inputId = `${idPrefix}-col-${col}`;
    const listId = `${idPrefix}-list-${col}`;

    if (colInfo.hasFormula) {
      return `
        <div class="text-center py-1">
          <div class="text-xs font-bold text-slate-600">${escapeHtml(val || '-')}</div>
          <span class="inline-block mt-1 text-[9px] font-bold px-1.5 py-0.5 rounded bg-slate-200 text-slate-500">자동수식</span>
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
      const opts = ['<option value="">선택...</option>']
        .concat(colInfo.options.map((opt) => `<option value="${escapeHtml(opt)}" ${val === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`))
        .join('');
      return `<select id="${inputId}" data-wo-col="${col}" class="wo-select ${emptyCls}">${opts}</select>`;
    }

    if (colInfo.fieldType === 'textarea') {
      return `<textarea rows="2" id="${inputId}" data-wo-col="${col}" class="wo-textarea ${emptyCls}" placeholder="내용 입력">${escapeHtml(val)}</textarea>`;
    }

    if (colInfo.fieldType === 'date') {
      const showToday = colInfo.isEmpty || String(colInfo.header || '').indexOf('실준공') !== -1;
      return `
        <div class="wo-cell-wrap">
          <input type="date" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" class="wo-input ${showToday ? 'wo-date-with-today' : ''} ${emptyCls}" />
          ${showToday ? `<button type="button" data-wo-today="${col}" class="wo-today-btn">오늘 (${getTodayISO().slice(5)})</button>` : ''}
        </div>`;
    }

    if (colInfo.fieldType === 'number') {
      return `<input type="number" step="0.5" min="0" inputmode="decimal" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" class="wo-input text-center ${emptyCls}" placeholder="0" />`;
    }

    const alignCls = (String(colInfo.header || '').match(/순번|호기|오더번호|설비구분|설계자|정비원|비고|원인/)) ? 'text-center' : '';
    return `
      <input type="text" id="${inputId}" data-wo-col="${col}" value="${escapeHtml(val)}" ${listAttr} class="wo-input ${alignCls} ${emptyCls}" placeholder="입력" />
      ${datalistHtml}
    `;
  }

  function resolveEffectiveViewMode() {
    if (state.viewMode === 'table' || state.viewMode === 'cards') return state.viewMode;
    return window.innerWidth >= 768 ? 'table' : 'cards';
  }

  function renderModal() {
    const modal = document.getElementById('wo-row-editor-modal');
    if (!modal) return;

    const task = state.task || {};
    const sheetLabel = (state.rowData && state.rowData.sheet) || task.sheet || '';
    const rowLabel = (state.rowData && state.rowData.rowNumber) ? `${state.rowData.rowNumber}행` : '';
    const orderLabel = (state.rowData && state.rowData.orderNo) || task.orderNo || '-';
    const titleLabel = (state.rowData && state.rowData.title) || task.title || '';

    // 1. 로딩 중 화면
    if (state.loading) {
      modal.innerHTML = `
        <div class="px-5 py-4 border-b border-slate-100 flex items-center justify-between gap-3 bg-slate-50/70">
          <div class="min-w-0">
            <div class="flex items-center gap-2 text-[11px] font-extrabold text-slate-400">
              <span class="px-2 py-0.5 rounded bg-slate-200 text-slate-700">${escapeHtml(sheetLabel)}</span>
              <span>오더 ${escapeHtml(orderLabel)}</span>
            </div>
            <h3 class="text-sm md:text-base font-black text-slate-900 truncate mt-1">${escapeHtml(titleLabel)}</h3>
          </div>
          <button type="button" id="wo-close-x" class="w-8 h-8 rounded-full bg-white border border-slate-200 text-slate-500 hover:text-slate-900 font-bold shrink-0">✕</button>
        </div>
        <div class="p-10 text-center">
          <div class="w-9 h-9 border-4 border-blue-100 border-t-blue-600 rounded-full animate-spin mx-auto mb-3"></div>
          <p class="text-sm font-bold text-slate-700">구글 시트 행 구조를 불러오는 중...</p>
          <p class="text-xs text-slate-400 mt-1">엑셀과 동일한 열 배치를 가져오고 있습니다</p>
        </div>`;
      modal.querySelector('#wo-close-x').addEventListener('click', closeEditor);
      return;
    }

    // 2. 에러 또는 구버전 GAS 안내 화면
    if (state.error) {
      const sheetUrl = state.options && state.options.spreadsheetUrl;
      modal.innerHTML = `
        <div class="px-5 py-4 border-b border-slate-100 flex items-center justify-between gap-3 bg-slate-50/70">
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

    // 3. 정상 엑셀 행 입력 화면 (수정 / 신규 등록 공용)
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
      // PC/태블릿: 엑셀과 완전히 똑같은 1행 가로 표 배치
      const thHtml = cols.map((c) => {
        const isHighlightCol = isCreate ? (c.col === 8 || c.col === 6) : (c.isEmpty && !c.hasFormula);
        return `
        <th class="${isHighlightCol ? 'is-empty-col' : ''}" style="min-width:${getColumnMinWidth(c)};">
          <span class="wo-col-letter">${escapeHtml(c.colLetter)}</span>
          ${escapeHtml(c.header)}${isCreate && c.col === 8 ? ' *' : ''}
        </th>`;
      }).join('');

      const tdHtml = cols.map((c) => {
        const cur = String(state.draft[c.col] ?? '').trim();
        const orig = String(state.original[c.col] ?? '').trim();
        const dirty = isCreate ? cur !== '' : cur !== orig;
        const editable = isEditableCol(c);
        const isYellow = isCreate ? (cur === '' && editable) : (c.isEmpty && editable);
        const cls = !editable ? 'cell-readonly' : (dirty ? 'cell-dirty' : (isYellow ? 'cell-empty' : ''));
        return `<td class="${cls}" style="min-width:${getColumnMinWidth(c)};">${buildInputHtml(c, 'tbl')}</td>`;
      }).join('');

      bodyHtml = `
        <div class="px-3 py-2.5 md:px-4 md:py-3">
          <div class="flex items-center justify-between gap-2 mb-1.5 text-[11px] font-bold">
            <div class="flex items-center gap-3 text-slate-500">
              ${isCreate
                ? `<span class="inline-flex items-center gap-1 text-blue-700">신규 작업 등록 · <strong>오더제목(H열)</strong>은 필수 입력</span>`
                : `<span class="inline-flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-sm bg-amber-200 border border-amber-500 inline-block"></span>비어있는 칸 (${emptyCount}개)</span>`}
              <span class="inline-flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-sm bg-emerald-100 border border-emerald-500 inline-block"></span>입력됨 (${changes.length}개)</span>
              <span class="hidden sm:inline text-slate-400">· 가로 스크롤로 A~Q열 전체 확인</span>
            </div>
          </div>
          <div class="wo-excel-scroll rounded-lg border border-slate-300">
            <table class="wo-excel-table">
              <thead><tr>${thHtml}</tr></thead>
              <tbody><tr>${tdHtml}</tr></tbody>
            </table>
          </div>
        </div>`;
    } else {
      // 모바일: 기존 정보 요약 + 엑셀 순서 그대로 입력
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
        <div class="p-3 rounded-2xl border ${(isReq || c.isEmpty) ? 'bg-amber-50/50 border-amber-200' : 'bg-white border-slate-200'}">
          <div class="flex items-center justify-between mb-1.5">
            <label for="mob-col-${c.col}" class="text-xs font-extrabold ${(isReq || c.isEmpty) ? 'text-amber-800' : 'text-slate-700'}">
              <span class="text-[10px] font-mono text-slate-400 mr-1">${escapeHtml(c.colLetter)}열</span>${escapeHtml(c.header)}${isReq ? ' *' : ''}
            </label>
            ${isReq ? '<span class="text-[10px] font-black px-1.5 py-0.5 rounded bg-rose-100 text-rose-700">필수</span>' : (c.isEmpty && !isCreate ? '<span class="text-[10px] font-black px-1.5 py-0.5 rounded bg-amber-100 text-amber-700">빈 칸</span>' : '')}
          </div>
          ${buildInputHtml(c, 'mob')}
        </div>`;
      }).join('');

      bodyHtml = `
        <div class="wo-card-view p-4 space-y-4 max-h-[64vh] overflow-y-auto">
          ${refStrip ? `<div class="grid grid-cols-2 gap-2">${refStrip}</div>` : ''}
          <div class="space-y-2.5">
            <div class="text-[11px] font-extrabold text-amber-700 flex items-center justify-between">
              <span>${isCreate ? '신규 작업 내용 입력 (엑셀 열 순서)' : '비어있는 내용 입력 (엑셀 열 순서)'}</span>
              <span>${isCreate ? '오더제목 필수' : `${emptyCount}칸 비어있음`}</span>
            </div>
            ${editFields || '<p class="text-center text-xs text-slate-400 py-4">입력할 빈 칸이 없습니다. 위 [기존 칸도 수정]을 켜면 전체 수정이 가능합니다.</p>'}
          </div>
        </div>`;
    }

    const sheetSelectHtml = isCreate
      ? `<select id="wo-new-sheet-select" class="px-2 py-0.5 rounded-md bg-slate-900 text-white text-[11px] font-extrabold cursor-pointer">
           ${availableSheets.map((s) => `<option value="${escapeHtml(s)}" ${s === sheetLabel ? 'selected' : ''}>${escapeHtml(s)}</option>`).join('')}
         </select>`
      : `<span class="px-2 py-0.5 rounded-md bg-slate-900 text-white">${escapeHtml(sheetLabel)}</span>`;

    modal.innerHTML = `
      <!-- Header -->
      <div class="px-4 py-2.5 border-b border-slate-200 bg-slate-50/80 flex flex-wrap items-center justify-between gap-2">
        <div class="min-w-0 flex-1">
          <div class="flex items-center gap-1.5 text-[11px] font-extrabold text-slate-500">
            ${sheetSelectHtml}
            ${rowLabel ? `<span class="px-2 py-0.5 rounded-md ${isCreate ? 'bg-emerald-50 text-emerald-700' : 'bg-blue-50 text-blue-700'}">${escapeHtml(rowLabel)}${isCreate ? ' (자동 배정)' : ''}</span>` : ''}
            ${isCreate ? `<span>${escapeHtml((state.options && state.options.deptLabel) || '')} 신규 작업 등록</span>` : `<span>오더 ${escapeHtml(orderLabel)}</span>`}
          </div>
          ${isCreate ? '' : `<h3 class="text-sm md:text-base font-black text-slate-900 truncate mt-1">${escapeHtml(titleLabel)}</h3>`}
        </div>

        <div class="flex items-center gap-1.5 shrink-0">
          <button type="button" id="wo-toggle-view"
            class="px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white text-[11px] font-bold text-slate-600 hover:bg-slate-100">
            ${effectiveMode === 'table' ? '카드 보기' : '엑셀 표 보기'}
          </button>
          ${isCreate ? '' : `<button type="button" id="wo-toggle-edit-all"
            class="px-2.5 py-1.5 rounded-lg border text-[11px] font-bold transition-colors ${state.allowEditFilled ? 'bg-blue-600 border-blue-600 text-white' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-100'}">
            ${state.allowEditFilled ? '전체 수정 중' : '기존 칸도 수정'}
          </button>`}
          <button type="button" id="wo-close-x" class="w-8 h-8 rounded-full bg-white border border-slate-200 text-slate-500 hover:text-slate-900 font-bold">✕</button>
        </div>
      </div>

      <!-- Body -->
      ${bodyHtml}

      <!-- Footer -->
      <div class="px-4 py-2.5 border-t border-slate-200 bg-slate-50/80 flex items-center justify-between gap-3">
        <div class="text-xs font-bold text-slate-500" id="wo-change-summary">
          ${isCreate
            ? `<span class="text-blue-700">${changes.length}개 항목 입력됨 · 등록 준비</span>`
            : (changes.length > 0 ? `<span class="text-emerald-700">${changes.length}개 항목 변경됨 · 저장 준비 완료</span>` : '비어있는 칸을 입력한 뒤 저장하세요')}
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <button type="button" id="wo-cancel-btn" class="px-4 py-2 rounded-xl bg-white border border-slate-200 text-slate-600 text-xs md:text-sm font-bold hover:bg-slate-100">취소</button>
          <button type="button" id="wo-save-btn" ${state.saving ? 'disabled' : ''}
            class="px-5 py-2 rounded-xl ${isCreate ? 'bg-emerald-600 hover:bg-emerald-700 shadow-emerald-500/20' : 'bg-blue-600 hover:bg-blue-700 shadow-blue-500/20'} disabled:opacity-60 text-white text-xs md:text-sm font-black shadow-md flex items-center gap-2">
            ${state.saving
              ? '<span class="w-3.5 h-3.5 border-2 border-white/40 border-t-white rounded-full animate-spin"></span><span>시트 저장 중...</span>'
              : (isCreate ? '신규 작업 등록' : '시트에 저장')}
          </button>
        </div>
      </div>
    `;

    // Bind events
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
        openWorkOrderNewRowEditor({ ...state.options, targetSheet: sheetSelect.value });
      });
    }
    modal.querySelector('#wo-toggle-view').addEventListener('click', () => {
      state.viewMode = effectiveMode === 'table' ? 'cards' : 'table';
      renderModal();
    });

    // Live draft updates without full re-render (preserves cursor focus!)
    modal.querySelectorAll('[data-wo-col]').forEach((el) => {
      const col = Number(el.getAttribute('data-wo-col'));
      const handler = () => {
        state.draft[col] = el.value;
        const orig = String(state.original[col] ?? '').trim();
        const cur = String(el.value ?? '').trim();
        const dirty = isCreate ? cur !== '' : cur !== orig;
        const colInfo = cols.find((c) => c.col === col);
        el.classList.toggle('is-dirty', dirty);
        el.classList.toggle('is-empty', Boolean((isCreate ? cur === '' : (colInfo && colInfo.isEmpty && !dirty))));
        const td = el.closest('td');
        if (td) {
          td.classList.toggle('cell-dirty', dirty);
          td.classList.toggle('cell-empty', Boolean((isCreate ? cur === '' : (colInfo && colInfo.isEmpty && !dirty))));
        }
        const summary = document.getElementById('wo-change-summary');
        const cnt = getChangedUpdates().length;
        if (summary) {
          summary.innerHTML = isCreate
            ? `<span class="text-blue-700">${cnt}개 항목 입력됨 · 등록 준비</span>`
            : (cnt > 0
              ? `<span class="text-emerald-700">${cnt}개 항목 변경됨 · 저장 준비 완료</span>`
              : '비어있는 칸을 입력한 뒤 저장하세요');
        }
      };
      el.addEventListener('input', handler);
      el.addEventListener('change', handler);
    });

    // '오늘' 날짜 원클릭 버튼
    modal.querySelectorAll('[data-wo-today]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const col = Number(btn.getAttribute('data-wo-today'));
        const today = getTodayISO();
        state.draft[col] = today;
        const inp = modal.querySelector(`[data-wo-col="${col}"]`);
        if (inp) {
          inp.value = today;
          inp.dispatchEvent(new Event('change'));
        }
      });
    });

    // 첫 번째 주요 입력 칸에 자동 포커스 (PC)
    if (window.innerWidth >= 768) {
      const focusTarget = isCreate
        ? (cols.find((c) => c.col === 6) || cols.find((c) => c.col === 8))
        : cols.find((c) => c.isEmpty && !c.hasFormula);
      if (focusTarget) {
        const target = modal.querySelector(`[data-wo-col="${focusTarget.col}"]`);
        if (target) {
          setTimeout(() => target.focus(), 60);
        }
      }
    }
  }

  async function saveRowChanges() {
    if (state.saving) return;
    const isCreate = state.mode === 'create';
    const updates = getChangedUpdates();

    if (isCreate) {
      const titleVal = String(state.draft[8] || '').trim();
      if (!titleVal) {
        showToast('오더제목(작업명, H열)을 입력해 주세요.');
        const titleEl = document.querySelector('#wo-row-editor-modal [data-wo-col="8"]');
        if (titleEl) titleEl.focus();
        return;
      }
    } else if (updates.length === 0) {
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
    state.saving = false;
    const backdrop = document.getElementById('wo-row-editor-backdrop');
    if (backdrop) backdrop.classList.remove('open');
  }

  async function openWorkOrderRowEditor(task, options) {
    ensureModalDOM();
    state = {
      open: true,
      mode: 'edit',
      loading: true,
      saving: false,
      allowEditFilled: false,
      viewMode: 'auto',
      task: task,
      options: options || {},
      rowData: null,
      draft: {},
      original: {},
      error: null,
      errorHint: null
    };

    const backdrop = document.getElementById('wo-row-editor-backdrop');
    backdrop.classList.add('open');
    renderModal();

    try {
      const params = new URLSearchParams({
        action: 'getRow',
        sheet: task.sheet || '',
        row: task.rowNumber ? String(task.rowNumber) : '',
        orderNo: task.orderNo !== undefined && task.orderNo !== null ? String(task.orderNo) : '',
        title: task.title || '',
        _t: String(Date.now())
      });

      const res = await fetch(`${options.gasUrl}?${params.toString()}`, {
        method: 'GET',
        redirect: 'follow',
        cache: 'no-cache'
      });

      if (!res.ok) throw new Error(`HTTP 오류 (${res.status})`);
      const data = await res.json();

      if (data && Array.isArray(data.tasks) && !data.columns) {
        state.loading = false;
        state.error = '이 부서 시트의 Apps Script 업데이트가 필요합니다.';
        state.errorHint = '시트의 확장 프로그램 → Apps Script에 work-orders/google_apps_script.js 코드를 반영한 뒤 [배포 관리 → 수정 → 새 버전]으로 배포하면 바로 입력창이 열립니다.';
        renderModal();
        return;
      }

      if (!data || data.success === false || !Array.isArray(data.columns)) {
        throw new Error((data && data.error) || '행 데이터를 불러오지 못했습니다.');
      }

      state.loading = false;
      state.rowData = data;
      state.draft = {};
      state.original = {};
      data.columns.forEach((c) => {
        state.draft[c.col] = c.value || '';
        state.original[c.col] = c.value || '';
      });
      renderModal();
    } catch (err) {
      state.loading = false;
      state.error = `행 데이터를 불러오지 못했습니다: ${err.message}`;
      state.errorHint = '네트워크 상태 또는 구글 Apps Script 배포 설정을 확인해 주세요.';
      renderModal();
    }
  }

  async function openWorkOrderNewRowEditor(options) {
    ensureModalDOM();
    const opts = options || {};
    const defaultSheet = (opts.targetSheet && opts.targetSheet !== 'ALL')
      ? opts.targetSheet
      : `${new Date().getMonth() + 1}월`;

    state = {
      open: true,
      mode: 'create',
      loading: true,
      saving: false,
      allowEditFilled: true,
      viewMode: 'auto',
      task: { sheet: defaultSheet, orderNo: '신규', title: `${opts.deptLabel || ''} 신규 작업 등록` },
      options: opts,
      rowData: null,
      draft: {},
      original: {},
      error: null,
      errorHint: null
    };

    const backdrop = document.getElementById('wo-row-editor-backdrop');
    backdrop.classList.add('open');
    renderModal();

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

      // 구버전 Apps Script(v1/v2) 감지
      if (data && Array.isArray(data.tasks) && !data.columns) {
        state.loading = false;
        state.error = '신규 작업 등록을 사용하려면 Apps Script v3 업데이트가 필요합니다.';
        state.errorHint = '시트의 확장 프로그램 → Apps Script에 최신 work-orders/google_apps_script.js 코드를 덮어쓰고 [배포 관리 → 수정 → 새 버전]으로 배포해 주세요.';
        renderModal();
        return;
      }

      if (!data || data.success === false || !Array.isArray(data.columns)) {
        throw new Error((data && data.error) || '신규 행 양식을 불러오지 못했습니다.');
      }

      state.loading = false;
      state.rowData = data;
      state.draft = {};
      state.original = {};
      data.columns.forEach((c) => {
        state.draft[c.col] = c.value || '';
        state.original[c.col] = '';
      });
      renderModal();
    } catch (err) {
      state.loading = false;
      state.error = `신규 양식을 불러오지 못했습니다: ${err.message}`;
      state.errorHint = '네트워크 상태 또는 구글 Apps Script 배포 설정을 확인해 주세요.';
      renderModal();
    }
  }

  global.openWorkOrderRowEditor = openWorkOrderRowEditor;
  global.openWorkOrderNewRowEditor = openWorkOrderNewRowEditor;
})(window);
