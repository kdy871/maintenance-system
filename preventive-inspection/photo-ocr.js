/**
 * ONE PLANT 예방점검 - 제어실 모니터 사진 AI 자동입력 모듈
 * - 스마트폰 카메라 촬영 또는 앨범 사진 선택 -> 클라이언트 자동 압축 -> GAS(Gemini Vision) 분석
 * - 바로 시트에 덮어쓰지 않고 검수 팝업에서 확인/수정 후 웹 입력 칸에 반영합니다.
 */
(function (global) {
  let state = {
    open: false,
    step: 'select', // 'select' | 'loading' | 'review' | 'error'
    stoppedPolicy: 'numbers', // 'numbers' | 'skip' | 'label'
    selectedBlock: 'CURRENT', // 'CURRENT' | blockTitle
    previewUrl: '',
    result: null,
    checkedMap: {},
    editedValues: {},
    errorMsg: '',
    needApiKey: false,
    ctx: null
  };

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function ensureDOM() {
    if (document.getElementById('pi-ocr-backdrop')) return;
    const style = document.createElement('style');
    style.textContent = `
      #pi-ocr-backdrop {
        position: fixed;
        inset: 0;
        z-index: 10040;
        background: rgba(15, 23, 42, 0.58);
        -webkit-backdrop-filter: blur(5px);
        backdrop-filter: blur(5px);
        display: none;
        align-items: flex-start;
        justify-content: center;
        padding: calc(14px + env(safe-area-inset-top, 0px)) 12px calc(18px + env(safe-area-inset-bottom, 0px));
        overflow-y: auto;
        font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, sans-serif;
      }
      #pi-ocr-backdrop.open { display: flex; }
      #pi-ocr-modal {
        width: 100%;
        max-width: 680px;
        background: #ffffff;
        border-radius: 22px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 25px 60px -12px rgba(15, 23, 42, 0.35);
        overflow: hidden;
      }
    `;
    document.head.appendChild(style);

    const backdrop = document.createElement('div');
    backdrop.id = 'pi-ocr-backdrop';
    backdrop.innerHTML = `
      <div id="pi-ocr-modal" role="dialog" aria-modal="true" aria-label="제어실 모니터 사진 자동입력"></div>
      <input type="file" id="pi-ocr-file-camera" accept="image/*" capture="environment" style="display:none" />
      <input type="file" id="pi-ocr-file-gallery" accept="image/*" style="display:none" />
    `;
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop && state.step !== 'loading') closeModal();
    });
    document.body.appendChild(backdrop);

    const onFilePicked = (e) => {
      const file = e.target.files && e.target.files[0];
      e.target.value = '';
      if (file) processPhotoFile(file);
    };
    backdrop.querySelector('#pi-ocr-file-camera').addEventListener('change', onFilePicked);
    backdrop.querySelector('#pi-ocr-file-gallery').addEventListener('change', onFilePicked);

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && state.open && state.step !== 'loading') closeModal();
    });
  }

  function compressImageToBase64(file, maxDim = 1600, quality = 0.88) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('사진 파일을 읽을 수 없습니다.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('지원하지 않는 이미지 형식입니다.'));
        img.onload = () => {
          let w = img.width;
          let h = img.height;
          if (w > maxDim || h > maxDim) {
            const ratio = Math.min(maxDim / w, maxDim / h);
            w = Math.round(w * ratio);
            h = Math.round(h * ratio);
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', quality);
          const base64 = dataUrl.split(',')[1];
          resolve({ base64, mimeType: 'image/jpeg', previewUrl: dataUrl });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function getTargetItems() {
    const ctx = state.ctx || {};
    const allItems = Array.isArray(ctx.items) ? ctx.items : [];
    const targetSec = state.selectedBlock === 'CURRENT' ? (ctx.activeSectionTitle || 'ALL') : state.selectedBlock;
    if (targetSec === 'ALL') return allItems;
    return allItems.filter((it) => (it.sectionTitle || it.blockTitle) === targetSec);
  }

  function getUniqueSections() {
    const ctx = state.ctx || {};
    const allItems = Array.isArray(ctx.items) ? ctx.items : [];
    const out = [];
    allItems.forEach((it) => {
      const s = it.sectionTitle || it.blockTitle;
      if (s && out.indexOf(s) === -1) out.push(s);
    });
    return out;
  }

  async function processPhotoFile(file) {
    const targetItems = getTargetItems();
    if (targetItems.length === 0) {
      state.step = 'error';
      state.errorMsg = '매칭할 점검표 항목이 없습니다. 시트를 먼저 불러와 주세요.';
      renderModal();
      return;
    }

    state.step = 'loading';
    state.errorMsg = '';
    state.needApiKey = false;
    renderModal();

    try {
      const compressed = await compressImageToBase64(file);
      state.previewUrl = compressed.previewUrl;
      renderModal();

      const compactItems = targetItems.map((it) => ({
        key: it.key,
        blockTitle: it.blockTitle || it.sectionTitle || '',
        label: it.label || '',
        meta: Array.isArray(it.meta) ? it.meta : [],
        options: Array.isArray(it.options) ? it.options : []
      }));

      const res = await fetch(state.ctx.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'ocrFill',
          sheetName: state.ctx.activeSheet || '',
          stoppedPolicy: state.stoppedPolicy,
          mimeType: compressed.mimeType,
          imageBase64: compressed.base64,
          items: compactItems
        })
      });

      const text = await res.text();
      let data;
      try {
        data = JSON.parse(text);
      } catch {
        throw new Error('Apps Script 응답 형식이 올바르지 않습니다. 최신 예방점검 Apps Script로 배포했는지 확인해 주세요.');
      }

      if (!data || data.success === false) {
        state.needApiKey = Boolean(data && data.needApiKey);
        throw new Error((data && data.error) || '사진 인식에 실패했습니다.');
      }

      const matches = Array.isArray(data.matches) ? data.matches : [];
      state.result = data;
      state.checkedMap = {};
      state.editedValues = {};
      matches.forEach((m) => {
        state.checkedMap[m.key] = true;
        state.editedValues[m.key] = m.value;
      });
      state.step = 'review';
      renderModal();
    } catch (err) {
      state.step = 'error';
      state.errorMsg = err.message || '사진 인식 중 오류가 발생했습니다.';
      renderModal();
    }
  }

  function renderModal() {
    const modal = document.getElementById('pi-ocr-modal');
    if (!modal) return;
    const ctx = state.ctx || {};
    const sections = getUniqueSections();
    const currentScope = state.selectedBlock === 'CURRENT' ? (ctx.activeSectionTitle || 'ALL') : state.selectedBlock;
    const targetCount = getTargetItems().length;

    const headerHtml = `
      <div class="px-5 py-3.5 border-b border-slate-200 bg-slate-900 text-white flex items-center justify-between gap-2">
        <div class="min-w-0">
          <h3 class="text-sm md:text-base font-black truncate">📷 제어실 모니터 사진 자동입력</h3>
          <p class="text-[11px] text-slate-300 font-medium truncate mt-0.5">${escapeHtml(ctx.activeSheet || '예방점검')} · AI 인식 후 확인하고 시트에 저장</p>
        </div>
        <button type="button" id="pi-ocr-close-x" ${state.step === 'loading' ? 'disabled' : ''}
          class="w-8 h-8 rounded-full bg-white/15 hover:bg-white/25 text-white font-bold shrink-0 disabled:opacity-40">✕</button>
      </div>`;

    if (state.step === 'select') {
      const policyBtn = (id, label, desc) => {
        const active = state.stoppedPolicy === id;
        return `
          <button type="button" data-ocr-policy="${id}"
            class="text-left p-2.5 rounded-xl border transition-all ${active
              ? 'bg-blue-50 border-blue-500 text-blue-900 ring-2 ring-blue-500/15'
              : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'}">
            <div class="text-xs font-extrabold">${label}</div>
            <div class="text-[10px] text-slate-500 mt-0.5">${desc}</div>
          </button>`;
      };

      const sectionOptions = [`<option value="ALL" ${currentScope === 'ALL' ? 'selected' : ''}>전체 블록 (${(ctx.items || []).length}개 항목)</option>`]
        .concat(sections.map((s) => `<option value="${escapeHtml(s)}" ${currentScope === s ? 'selected' : ''}>${escapeHtml(s)}</option>`))
        .join('');

      modal.innerHTML = `
        ${headerHtml}
        <div class="p-4 md:p-5 space-y-4">
          <div>
            <label class="block text-[11px] font-extrabold text-slate-500 mb-1.5">1. 매칭할 점검표 블록 선택</label>
            <select id="pi-ocr-block-select"
              class="w-full px-3 py-2.5 rounded-xl bg-slate-50 border border-slate-200 text-xs md:text-sm font-bold text-slate-800 focus:outline-none focus:border-blue-500">
              ${sectionOptions}
            </select>
            <p class="text-[11px] text-slate-400 font-medium mt-1">
              현재 대상: <strong class="text-slate-600">${targetCount}개 항목</strong>${targetCount > 200 ? ' (블록을 좁히면 더 빠르고 정확합니다!)' : ''}
            </p>
          </div>

          <div>
            <label class="block text-[11px] font-extrabold text-slate-500 mb-1.5">2. 정지 설비(0 rpm 등) 입력 방식</label>
            <div class="grid grid-cols-1 sm:grid-cols-3 gap-2">
              ${policyBtn('numbers', '표시 숫자 그대로', '정지 중이어도 화면 수치 입력')}
              ${policyBtn('skip', '운전 설비만 입력', '0 rpm 정지 기기는 건너뜀')}
              ${policyBtn('label', '"정지"로 표기', '정지 기기 칸에 "정지" 입력')}
            </div>
          </div>

          <div class="pt-1">
            <label class="block text-[11px] font-extrabold text-slate-500 mb-2">3. 제어실 모니터 사진 촬영 / 선택</label>
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
              <button type="button" id="pi-ocr-btn-camera"
                class="py-3.5 px-4 rounded-2xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-black shadow-md shadow-blue-500/20 flex items-center justify-center gap-2 active:scale-95 transition-all">
                <span>📷 카메라로 바로 찍기</span>
              </button>
              <button type="button" id="pi-ocr-btn-gallery"
                class="py-3.5 px-4 rounded-2xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-sm font-extrabold flex items-center justify-center gap-2 active:scale-95 transition-all">
                <span>🖼️ 사진 / 앨범에서 선택</span>
              </button>
            </div>
            <p class="text-[11px] text-slate-400 text-center mt-2.5">
              사진을 찍으면 즉시 시트에 저장되지 않고, 인식 결과 검수 후 웹 입력 칸에 채워집니다.
            </p>
          </div>
        </div>`;

      modal.querySelector('#pi-ocr-close-x').addEventListener('click', closeModal);
      modal.querySelector('#pi-ocr-block-select').addEventListener('change', (e) => {
        state.selectedBlock = e.target.value;
        renderModal();
      });
      modal.querySelectorAll('[data-ocr-policy]').forEach((btn) => {
        btn.addEventListener('click', () => {
          state.stoppedPolicy = btn.getAttribute('data-ocr-policy');
          renderModal();
        });
      });
      modal.querySelector('#pi-ocr-btn-camera').addEventListener('click', () => {
        document.getElementById('pi-ocr-file-camera').click();
      });
      modal.querySelector('#pi-ocr-btn-gallery').addEventListener('click', () => {
        document.getElementById('pi-ocr-file-gallery').click();
      });
      return;
    }

    if (state.step === 'loading') {
      modal.innerHTML = `
        ${headerHtml}
        <div class="p-6 md:p-8 text-center space-y-4">
          ${state.previewUrl ? `<img src="${state.previewUrl}" alt="업로드 사진" class="max-h-44 mx-auto rounded-xl border border-slate-200 shadow-sm object-contain" />` : ''}
          <div class="w-10 h-10 border-4 border-blue-100 border-t-blue-600 rounded-full animate-spin mx-auto"></div>
          <div>
            <p class="text-sm font-black text-slate-800">제어실 모니터 숫자를 인식하고 있습니다...</p>
            <p class="text-xs text-slate-400 mt-1">점검표 항목(U/V/W, BRG, VIB, 전류 등)과 1:1 매칭 중 (약 3~7초)</p>
          </div>
        </div>`;
      return;
    }

    if (state.step === 'error') {
      const apiKeyGuide = state.needApiKey ? `
        <div class="text-left bg-slate-50 border border-slate-200 rounded-2xl p-3.5 text-xs text-slate-700 space-y-1.5">
          <div class="font-black text-slate-900">🔑 무료 Gemini API 키 1회 설정 방법</div>
          <p>1. <a href="https://aistudio.google.com/apikey" target="_blank" rel="noopener noreferrer" class="text-blue-600 underline font-bold">Google AI Studio</a>에서 무료 API 키 생성</p>
          <p>2. 예방점검 시트 → <strong>확장 프로그램 → Apps Script</strong> 열기</p>
          <p>3. 좌측 <strong>프로젝트 설정(⚙️) → 스크립트 속성 → 속성 추가</strong></p>
          <p>4. 속성: <code class="bg-slate-200 px-1 rounded font-mono">GEMINI_API_KEY</code> / 값: 복사한 API 키 붙여넣기 → 저장</p>
        </div>` : '';

      modal.innerHTML = `
        ${headerHtml}
        <div class="p-6 text-center space-y-4">
          <div class="w-11 h-11 rounded-2xl bg-rose-50 text-rose-600 font-black text-lg flex items-center justify-center mx-auto">!</div>
          <p class="text-sm font-extrabold text-rose-700 leading-relaxed">${escapeHtml(state.errorMsg)}</p>
          ${apiKeyGuide}
          <div class="flex items-center justify-center gap-2 pt-1">
            <button type="button" id="pi-ocr-retry" class="px-4 py-2.5 rounded-xl bg-blue-600 text-white text-xs font-extrabold hover:bg-blue-700">다시 시도</button>
            <button type="button" id="pi-ocr-close-err" class="px-4 py-2.5 rounded-xl bg-slate-100 text-slate-700 text-xs font-bold hover:bg-slate-200">닫기</button>
          </div>
        </div>`;
      modal.querySelector('#pi-ocr-close-x').addEventListener('click', closeModal);
      modal.querySelector('#pi-ocr-close-err').addEventListener('click', closeModal);
      modal.querySelector('#pi-ocr-retry').addEventListener('click', () => {
        state.step = 'select';
        renderModal();
      });
      return;
    }

    // step === 'review'
    const data = state.result || {};
    const matches = Array.isArray(data.matches) ? data.matches : [];
    const itemByKey = {};
    (ctx.items || []).forEach((it) => { itemByKey[it.key] = it; });

    const checkedCount = matches.filter((m) => state.checkedMap[m.key]).length;

    const rowsHtml = matches.length === 0
      ? `<div class="py-10 text-center text-xs font-bold text-slate-400">현재 선택한 블록과 일치하는 모니터 항목을 찾지 못했습니다.<br/>올바른 호기·블록을 선택한 뒤 다시 촬영해 주세요.</div>`
      : matches.map((m, idx) => {
          const item = itemByKey[m.key] || {};
          const metaStr = Array.isArray(item.meta) ? item.meta.filter(Boolean).join(' · ') : (item.label || m.key);
          const existing = (ctx.workingValues && ctx.workingValues[m.key] && ctx.workingValues[m.key].value) || '';
          const isChecked = Boolean(state.checkedMap[m.key]);
          const val = state.editedValues[m.key] ?? m.value;

          return `
            <div class="flex items-center gap-2.5 p-2.5 rounded-xl border ${isChecked ? 'bg-white border-slate-200' : 'bg-slate-50 border-slate-100 opacity-60'}">
              <input type="checkbox" data-ocr-chk="${idx}" ${isChecked ? 'checked' : ''} class="w-4 h-4 accent-blue-600 shrink-0 cursor-pointer" />
              <div class="flex-1 min-w-0">
                <div class="text-xs font-extrabold text-slate-900 truncate">${escapeHtml(metaStr)}</div>
                <div class="text-[10px] font-medium text-slate-400 truncate">
                  인식: ${escapeHtml(m.sourceLabel || m.value)}${existing ? ` · <span class="text-amber-600 font-bold">기존값: ${escapeHtml(existing)}</span>` : ''}
                </div>
              </div>
              <input type="text" data-ocr-val="${idx}" value="${escapeHtml(val)}"
                class="w-24 px-2.5 py-1.5 rounded-lg border border-blue-200 bg-blue-50/40 text-right text-xs font-black text-blue-900 focus:outline-none focus:border-blue-500 focus:bg-white shrink-0" />
            </div>`;
        }).join('');

    modal.innerHTML = `
      ${headerHtml}
      <div class="p-4 space-y-3">
        <div class="flex items-center gap-3 p-3 rounded-2xl bg-slate-50 border border-slate-200/80">
          ${state.previewUrl ? `<img src="${state.previewUrl}" alt="모니터 사진" class="w-16 h-12 rounded-lg object-cover border border-slate-200 shrink-0" />` : ''}
          <div class="min-w-0 flex-1">
            <div class="text-xs font-black text-slate-900 truncate">${escapeHtml(data.detectedTitle || '모니터 인식 완료')}</div>
            <div class="text-[11px] font-semibold text-blue-700 mt-0.5">${escapeHtml(data.summary || `${matches.length}개 항목 매칭됨`)}</div>
          </div>
          <button type="button" id="pi-ocr-toggle-all" class="px-2.5 py-1.5 rounded-lg bg-white border border-slate-200 text-[11px] font-bold text-slate-600 hover:bg-slate-100 shrink-0">
            ${checkedCount === matches.length && matches.length > 0 ? '전체 해제' : '전체 선택'}
          </button>
        </div>

        <div class="space-y-1.5 max-h-[48vh] overflow-y-auto pr-0.5">
          ${rowsHtml}
        </div>
      </div>

      <div class="px-4 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
        <button type="button" id="pi-ocr-retake" class="px-3.5 py-2.5 rounded-xl bg-white border border-slate-200 text-slate-700 text-xs font-bold hover:bg-slate-100">
          다른 사진
        </button>
        <button type="button" id="pi-ocr-apply" ${checkedCount === 0 ? 'disabled' : ''}
          class="px-5 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white text-xs md:text-sm font-black shadow-md shadow-blue-500/20 active:scale-95 transition-all">
          선택한 ${checkedCount}건 입력 칸에 채우기
        </button>
      </div>`;

    modal.querySelector('#pi-ocr-close-x').addEventListener('click', closeModal);
    modal.querySelector('#pi-ocr-retake').addEventListener('click', () => {
      state.step = 'select';
      renderModal();
    });
    modal.querySelector('#pi-ocr-toggle-all').addEventListener('click', () => {
      const nextVal = !(checkedCount === matches.length && matches.length > 0);
      matches.forEach((m) => { state.checkedMap[m.key] = nextVal; });
      renderModal();
    });
    modal.querySelectorAll('[data-ocr-chk]').forEach((chk) => {
      chk.addEventListener('change', () => {
        const m = matches[Number(chk.getAttribute('data-ocr-chk'))];
        if (m) state.checkedMap[m.key] = chk.checked;
        renderModal();
      });
    });
    modal.querySelectorAll('[data-ocr-val]').forEach((inp) => {
      inp.addEventListener('input', () => {
        const m = matches[Number(inp.getAttribute('data-ocr-val'))];
        if (m) state.editedValues[m.key] = inp.value;
      });
    });
    modal.querySelector('#pi-ocr-apply').addEventListener('click', () => {
      const selected = matches
        .filter((m) => state.checkedMap[m.key])
        .map((m) => ({
          key: m.key,
          value: String(state.editedValues[m.key] ?? m.value).trim()
        }))
        .filter((m) => m.value !== '');

      if (selected.length > 0 && state.ctx && typeof state.ctx.onApply === 'function') {
        state.ctx.onApply(selected);
      }
      closeModal();
    });
  }

  function closeModal() {
    state.open = false;
    const backdrop = document.getElementById('pi-ocr-backdrop');
    if (backdrop) backdrop.classList.remove('open');
  }

  function openPreventivePhotoOcr(ctx) {
    ensureDOM();
    state = {
      open: true,
      step: 'select',
      stoppedPolicy: 'numbers',
      selectedBlock: 'CURRENT',
      previewUrl: '',
      result: null,
      checkedMap: {},
      editedValues: {},
      errorMsg: '',
      needApiKey: false,
      ctx: ctx || {}
    };
    const backdrop = document.getElementById('pi-ocr-backdrop');
    backdrop.classList.add('open');
    renderModal();
  }

  global.openPreventivePhotoOcr = openPreventivePhotoOcr;
})(window);
