/**
 * ONE PLANT 작업지시서 - 사진 AI 자동 등록 모듈 (v3 · 백그라운드 자동등록 지원)
 * - 기본 모드 [🚀 올리고 바로 닫기]: 사진을 1~10장 올리면 1초 만에 서버 대기열에 접수되고,
 *   바로 폰 화면을 꺼도 구글 서버가 AI 인식 → 해당 과 시트 신규 등록 + H열 작업시방 메모 저장까지 자동 처리!
 * - 선택 모드 [👁️ 확인 후 등록]: 화면에서 바로 인식 결과를 보고 [새 작업 등록] 창에서 수정 후 등록
 * - 정비내용(I), 고장원인(J), 실준공일(K), 정비원(L), 공량(P)은 직접 입력 항목으로 자동 추출 제외
 */
(function (global) {
  'use strict';

  const SHARED_AI_GAS_URL = 'https://script.google.com/macros/s/AKfycby5JI00cAiE2VLEvwDnlqBzoz6URpDkjvilPLRD7w7dvi2plk82cOav9GSAeGPEIN5taA/exec';
  const MODE_STORAGE_KEY = 'wo_photo_mode_v1';
  const MAX_IMG_WIDTH = 1200;
  const JPEG_QUALITY = 0.76;

  function readSavedMode() {
    try {
      const m = localStorage.getItem(MODE_STORAGE_KEY);
      if (m === 'queue' || m === 'instant') return m;
    } catch {}
    return 'queue'; // 기본: 올리고 바로 닫기 (폰 꺼도 자동등록)
  }

  function saveMode(m) {
    try { localStorage.setItem(MODE_STORAGE_KEY, m); } catch {}
  }

  const state = {
    open: false,
    mode: readSavedMode(), // 'queue' | 'instant'
    stage: 'upload', // 'upload' | 'multi'
    analyzing: false,
    uploadingQueue: false,
    uploadProgressText: '',
    queuedNotice: '',
    savingBatch: false,
    options: null,
    previewUrl: '',
    errorMsg: '',
    modelUsed: '',
    orders: [], // [{ checked, designDate, dueDate, unit, orderNo, equipType, title, designer, titleNote }]
    targetSheet: ''
  };

  const queueMonitor = {
    timer: null,
    fetching: false,
    prevPending: 0,
    snapshot: null,
    onBadge: null,
    onCompleted: null
  };

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getTodayISO() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function resolveSheetFromOrder(order, fallbackSheet) {
    const raw = (order && order.designDate) || '';
    const m = raw.match(/^\d{4}-(\d{2})-\d{2}$/);
    if (m) {
      const monthNum = parseInt(m[1], 10);
      if (monthNum >= 1 && monthNum <= 12) return `${monthNum}월`;
    }
    if (fallbackSheet && fallbackSheet !== 'ALL') return fallbackSheet;
    return `${new Date().getMonth() + 1}월`;
  }

  function normDupKey(v) {
    return String(v == null ? '' : v).replace(/\s+/g, '').toLowerCase();
  }

  function findDuplicateTask(order, targetSheet, existingTasks) {
    const list = Array.isArray(existingTasks) ? existingTasks : [];
    const kOrder = normDupKey(order && order.orderNo);
    const kTitle = normDupKey(order && order.title);
    if (kOrder) {
      for (let i = 0; i < list.length; i++) {
        if (normDupKey(list[i] && list[i].orderNo) === kOrder) return list[i];
      }
    } else if (kTitle && targetSheet) {
      for (let i = 0; i < list.length; i++) {
        if (String((list[i] && list[i].sheet) || '').trim() === targetSheet && normDupKey(list[i] && list[i].title) === kTitle) {
          return list[i];
        }
      }
    }
    return null;
  }

  function buildPrefillMapFromOrder(order) {
    const prefill = {};
    if (order.designDate) prefill[3] = order.designDate;
    if (order.dueDate) prefill[4] = order.dueDate;
    if (order.unit) prefill[5] = order.unit;
    if (order.orderNo) prefill[6] = order.orderNo;
    if (order.equipType) prefill[7] = order.equipType;
    if (order.title) prefill[8] = order.title;
    if (order.designer) prefill[13] = order.designer;
    // 정비내용(9), 고장원인(10), 실준공일(11), 정비원(12), 공량(16)은 의도적으로 비워둠
    return prefill;
  }

  function compressPhoto(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          const scale = img.width > MAX_IMG_WIDTH ? (MAX_IMG_WIDTH / img.width) : 1;
          const w = Math.round(img.width * scale);
          const h = Math.round(img.height * scale);
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', JPEG_QUALITY);
          resolve({
            dataUrl,
            mimeType: 'image/jpeg',
            base64: dataUrl.split(',')[1],
            fileName: file.name || ''
          });
        };
        img.onerror = () => reject(new Error('이미지를 불러오지 못했습니다.'));
        img.src = reader.result;
      };
      reader.onerror = () => reject(new Error('파일을 읽지 못했습니다.'));
      reader.readAsDataURL(file);
    });
  }

  function applyQueueSnapshot(snap) {
    if (!snap || snap.success === false) return;
    const prev = queueMonitor.prevPending;
    const nextPending = Number(snap.pendingCount || 0);
    queueMonitor.snapshot = snap;
    queueMonitor.prevPending = nextPending;

    if (typeof queueMonitor.onBadge === 'function') {
      try { queueMonitor.onBadge(snap); } catch {}
    }

    // 대기/처리 중이던 항목이 줄어들면 작업지시서 목록 자동 새로고침!
    if (prev > 0 && nextPending < prev) {
      if (typeof queueMonitor.onCompleted === 'function') {
        try { queueMonitor.onCompleted(snap); } catch {}
      }
      if (state.options && typeof state.options.onSaved === 'function') {
        try { state.options.onSaved(); } catch {}
      }
    }

    // 폴링 주기 동적 조절 (진행 중 4초, 완료되면 중단하고 모달 열 때만 조회)
    scheduleNextQueuePoll(nextPending > 0 ? 4000 : 0);

    if (state.open && state.stage === 'upload') {
      renderQueuePanelOnly();
    }
  }

  function scheduleNextQueuePoll(delayMs) {
    if (queueMonitor.timer) {
      clearTimeout(queueMonitor.timer);
      queueMonitor.timer = null;
    }
    if (delayMs > 0) {
      queueMonitor.timer = setTimeout(() => {
        fetchWorkOrderQueueStatus();
      }, delayMs);
    }
  }

  async function fetchWorkOrderQueueStatus() {
    if (queueMonitor.fetching) return queueMonitor.snapshot;
    queueMonitor.fetching = true;
    try {
      const url = `${SHARED_AI_GAS_URL}?action=ocrQueueStatus&scope=work_order&_t=${Date.now()}`;
      const res = await fetch(url, { method: 'GET', redirect: 'follow', cache: 'no-cache' });
      if (!res.ok) return null;
      const data = await res.json();
      if (data && data.success !== false) {
        applyQueueSnapshot(data);
        return data;
      }
    } catch (e) {
      console.warn('WO queue status check failed:', e);
    } finally {
      queueMonitor.fetching = false;
    }
    return null;
  }

  async function runQueueAction(actionName, extra) {
    try {
      const res = await fetch(SHARED_AI_GAS_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(Object.assign({ action: actionName, scope: 'work_order' }, extra || {}))
      });
      const data = await res.json();
      if (data && data.success !== false) {
        applyQueueSnapshot(data);
        return data;
      }
      if (data && data.error) {
        state.errorMsg = data.error;
        renderModal();
      }
    } catch (e) {
      state.errorMsg = `대기열 요청 오류: ${e.message || e}`;
      renderModal();
    }
    return null;
  }

  function ensureModal() {
    let modal = document.getElementById('wo-photo-register-modal');
    if (modal) return modal;

    modal = document.createElement('div');
    modal.id = 'wo-photo-register-modal';
    modal.className = 'hidden fixed inset-0 z-[9500] bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4';
    modal.addEventListener('click', (e) => {
      if (e.target === modal && !state.analyzing && !state.uploadingQueue && !state.savingBatch) {
        closeModal();
      }
    });
    modal.innerHTML = `
      <div class="w-full max-w-2xl bg-white rounded-2xl border border-slate-200 shadow-2xl overflow-hidden flex flex-col max-h-[90dvh]">
        <div class="px-4 py-3 bg-gradient-to-r from-slate-900 via-sky-900 to-blue-900 text-white flex items-center justify-between gap-2 shrink-0">
          <div class="flex items-center gap-2 min-w-0">
            <span class="w-7 h-7 rounded-lg bg-white/15 border border-white/25 flex items-center justify-center text-sm shrink-0">📷</span>
            <div class="min-w-0">
              <h3 id="wo-photo-title" class="text-sm font-black tracking-tight truncate">사진으로 작업지시서 등록</h3>
              <p class="text-[10.5px] text-sky-200/90 font-semibold truncate">설계일정(시작·종료) · 호기 · 오더번호 · 오더제목 · 설계자 + 작업 상세(H열 메모)</p>
            </div>
          </div>
          <button type="button" id="wo-photo-close-btn"
            class="w-7 h-7 rounded-full bg-white/15 hover:bg-white/25 text-white text-xs font-black shrink-0">✕</button>
        </div>
        <div id="wo-photo-body" class="flex-1 overflow-y-auto p-4 space-y-3 bg-slate-50/70"></div>
        <div id="wo-photo-footer" class="px-4 py-3 bg-white border-t border-slate-200 shrink-0"></div>
      </div>`;
    document.body.appendChild(modal);

    document.getElementById('wo-photo-close-btn').addEventListener('click', () => {
      if (state.analyzing || state.uploadingQueue || state.savingBatch) return;
      closeModal();
    });

    return modal;
  }

  async function handleFilesForQueue(fileList) {
    const files = Array.from(fileList || []).filter(Boolean);
    if (files.length === 0 || state.uploadingQueue) return;

    const opts = state.options || {};
    state.uploadingQueue = true;
    state.errorMsg = '';
    state.queuedNotice = '';
    renderModal();

    let okCount = 0;
    const failMsgs = [];

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      state.uploadProgressText = files.length > 1
        ? `${i + 1} / ${files.length}장 서버 대기열에 접수 중…`
        : '사진을 서버 대기열에 접수 중… (1~2초)';
      renderModal();

      try {
        const compressed = await compressPhoto(f);
        state.previewUrl = compressed.dataUrl;

        const res = await fetch(SHARED_AI_GAS_URL, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'enqueueWorkOrderPhoto',
            workOrderGasUrl: opts.gasUrl || '',
            deptLabel: opts.deptLabel || '작업지시서',
            targetSheet: opts.targetSheet || 'AUTO',
            imageBase64: compressed.base64,
            mimeType: compressed.mimeType,
            fileName: compressed.fileName || `사진_${i + 1}`
          })
        });

        const rawText = await res.text();
        let data = null;
        try {
          data = JSON.parse(rawText);
        } catch {
          throw new Error('서버 응답 오류입니다. 예방점검 WebApp.gs를 최신 버전으로 재배포해 주세요.');
        }

        if (!res.ok || !data || data.success === false) {
          throw new Error((data && data.error) || `접수 오류 (HTTP ${res.status})`);
        }
        if (data.isWorkOrderOcr !== true) {
          throw new Error('백그라운드 자동등록 기능이 서버에 아직 반영되지 않았습니다. 예방점검 WebApp.gs를 새 버전으로 배포해 주세요.');
        }
        okCount++;
      } catch (err) {
        failMsgs.push((err && err.message) ? err.message : String(err));
      }
    }

    state.uploadingQueue = false;
    state.uploadProgressText = '';

    if (okCount > 0) {
      const deptName = opts.deptLabel || '작업지시서';
      state.queuedNotice = `✅ ${okCount}장 서버 접수 완료! 지금 화면을 꺼도 구글 서버가 자동으로 인식해 [${deptName}] 시트(+H열 작업 상세 메모)에 등록합니다.`;
      if (typeof opts.onToast === 'function') {
        opts.onToast(`🚀 ${okCount}장 접수 완료! 화면을 꺼도 즉시 자동 등록됩니다.`);
      }
      // [속도 핵심] 예약 트리거(20~50초 대기)를 기다리지 않고 keepalive로 서버 워커 즉시 킥!
      // 화면을 바로 꺼도 서버가 즉시 실행되며, 혹시 끊겨도 예약 트리거가 안전하게 이어받습니다.
      try {
        fetch(SHARED_AI_GAS_URL, {
          method: 'POST',
          keepalive: true,
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'runOcrQueueNow', scope: 'work_order' })
        }).then((r) => r.json()).then((snap) => {
          if (snap && snap.success !== false) applyQueueSnapshot(snap);
        }).catch(() => {});
      } catch {}
      queueMonitor.prevPending = Math.max(queueMonitor.prevPending, okCount);
      fetchWorkOrderQueueStatus();
    }
    if (failMsgs.length > 0) {
      state.errorMsg = failMsgs[0];
    }

    renderModal();
  }

  async function handleFileInstant(file) {
    if (!file || state.analyzing) return;
    state.analyzing = true;
    state.errorMsg = '';
    state.queuedNotice = '';
    renderModal();

    try {
      const compressed = await compressPhoto(file);
      state.previewUrl = compressed.dataUrl;
      renderModal();

      const res = await fetch(SHARED_AI_GAS_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'ocrWorkOrderPhoto',
          imageBase64: compressed.base64,
          mimeType: compressed.mimeType,
          deptLabel: (state.options && state.options.deptLabel) || ''
        })
      });

      const rawText = await res.text();
      let data = null;
      try {
        data = JSON.parse(rawText);
      } catch {
        throw new Error('AI 응답 형식이 올바르지 않습니다. 예방점검 WebApp.gs를 최신 버전으로 재배포해 주세요.');
      }

      if (!res.ok || !data || data.success === false) {
        throw new Error((data && data.error) || `AI 인식 오류 (HTTP ${res.status})`);
      }
      if (data.isWorkOrderOcr !== true) {
        throw new Error('작업지시서 사진 인식 기능이 아직 서버에 반영되지 않았습니다. 예방점검 WebApp.gs를 새 버전으로 배포해 주세요.');
      }

      const orders = Array.isArray(data.orders) ? data.orders : [];
      state.modelUsed = data.modelUsed || '';

      if (orders.length === 0) {
        state.errorMsg = '사진에서 작업지시서 항목(오더번호·작업명)을 찾지 못했습니다. 글자가 선명하게 나오도록 다시 촬영해 주세요.';
        state.analyzing = false;
        renderModal();
        return;
      }

      // 1건 인식 -> 기존 등록 여부 중복 확인 후 [새 작업 등록] 창 연결
      if (orders.length === 1) {
        const single = orders[0];
        const opts = state.options || {};
        const sheetToUse = resolveSheetFromOrder(single, opts.targetSheet);
        const dup = findDuplicateTask(single, sheetToUse, opts.existingTasks);
        if (dup) {
          state.analyzing = false;
          const dupLoc = `${dup.sheet || sheetToUse}${dup.rowNumber ? ` ${dup.rowNumber}행` : ''}`;
          const openExisting = confirm(
            `⚠️ 이미 등록된 작업지시서입니다!\n\n` +
            `• 위치: ${dupLoc}\n` +
            `• 오더번호: ${dup.orderNo || single.orderNo || '-'}\n` +
            `• 제목: ${dup.title || single.title || '-'}\n\n` +
            `[확인] 기존 작업 수정창 열기\n[취소] 중복 등록 취소`
          );
          closeModal();
          if (openExisting && typeof global.openWorkOrderRowEditor === 'function') {
            global.openWorkOrderRowEditor(dup, {
              gasUrl: opts.gasUrl,
              spreadsheetUrl: opts.spreadsheetUrl,
              onSaved: opts.onSaved
            });
          } else if (typeof opts.onToast === 'function') {
            opts.onToast(`이미 등록된 오더(${dupLoc})입니다. 중복 등록을 방지했습니다.`);
          }
          return;
        }

        const prefillValues = buildPrefillMapFromOrder(single);
        state.analyzing = false;
        closeModal();
        if (typeof global.openWorkOrderNewRowEditor === 'function') {
          global.openWorkOrderNewRowEditor({
            gasUrl: opts.gasUrl,
            spreadsheetUrl: opts.spreadsheetUrl,
            deptLabel: opts.deptLabel,
            targetSheet: sheetToUse,
            prefillValues: prefillValues,
            prefillTitleNote: single.titleNote || '',
            onSaved: opts.onSaved
          });
        }
        if (typeof opts.onToast === 'function') {
          opts.onToast(single.titleNote
            ? '사진 인식 완료! 작업 상세(H열 메모)까지 자동 채워졌습니다. 확인 후 [신규 작업 등록]을 눌러주세요.'
            : '사진 인식 완료! 내용을 1초 확인한 뒤 [신규 작업 등록]을 눌러주세요.');
        }
        return;
      }

      // 2건 이상 인식 -> 다건 선택 일괄 등록 화면 (이미 등록된 오더는 자동 체크 해제 + 배지 표시)
      const resolvedMultiSheet = resolveSheetFromOrder(orders[0], state.options && state.options.targetSheet);
      const existingList = (state.options && state.options.existingTasks) || [];
      state.orders = orders.map((o) => {
        const dup = findDuplicateTask(o, resolvedMultiSheet, existingList);
        return {
          checked: !dup,
          duplicateLabel: dup ? `${dup.sheet || ''}${dup.rowNumber ? ` ${dup.rowNumber}행` : ''}` : '',
          designDate: o.designDate || getTodayISO(),
          dueDate: o.dueDate || '',
          unit: o.unit || '',
          orderNo: o.orderNo || '',
          equipType: o.equipType || '',
          title: o.title || '',
          designer: o.designer || '',
          titleNote: o.titleNote || ''
        };
      });
      state.targetSheet = resolvedMultiSheet;
      state.stage = 'multi';
    } catch (err) {
      state.errorMsg = (err && err.message) ? err.message : String(err);
    } finally {
      state.analyzing = false;
      renderModal();
    }
  }

  function openSingleInRowEditor(idx) {
    const o = state.orders[idx];
    if (!o) return;
    const opts = state.options || {};
    const sheetToUse = state.targetSheet || resolveSheetFromOrder(o, opts.targetSheet);
    closeModal();
    if (typeof global.openWorkOrderNewRowEditor === 'function') {
      global.openWorkOrderNewRowEditor({
        gasUrl: opts.gasUrl,
        spreadsheetUrl: opts.spreadsheetUrl,
        deptLabel: opts.deptLabel,
        targetSheet: sheetToUse,
        prefillValues: buildPrefillMapFromOrder(o),
        prefillTitleNote: o.titleNote || '',
        onSaved: opts.onSaved
      });
    }
  }

  async function saveSelectedBatchOrders() {
    if (state.savingBatch) return;
    const opts = state.options || {};
    const selected = state.orders.filter((o) => o.checked && String(o.title || '').trim() !== '');
    if (selected.length === 0) {
      state.errorMsg = '등록할 항목(오더제목이 입력된 체크 항목)을 1건 이상 선택해 주세요.';
      renderModal();
      return;
    }

    const sheetName = state.targetSheet || `${new Date().getMonth() + 1}월`;
    if (!confirm(`[${opts.deptLabel || ''}] ${sheetName} 시트에 선택한 ${selected.length}건의 작업지시서를 일괄 등록할까요?`)) {
      return;
    }

    state.savingBatch = true;
    state.errorMsg = '';
    renderModal();

    let okCount = 0;
    const failList = [];
    for (let i = 0; i < selected.length; i++) {
      const o = selected[i];
      const updates = [
        { col: 3, value: o.designDate || getTodayISO() },
        { col: 17, value: '미완료' }
      ];
      if (o.dueDate) updates.push({ col: 4, value: o.dueDate });
      if (o.unit) updates.push({ col: 5, value: o.unit });
      if (o.orderNo) updates.push({ col: 6, value: o.orderNo });
      if (o.equipType) updates.push({ col: 7, value: o.equipType });
      if (o.title) updates.push({ col: 8, value: o.title });
      if (o.designer) updates.push({ col: 13, value: o.designer });

      const bodyPayload = {
        action: 'createRow',
        sheet: sheetName,
        updates: updates
      };
      if (o.titleNote && String(o.titleNote).trim() !== '') {
        bodyPayload.titleNote = String(o.titleNote).trim();
      }

      try {
        const res = await fetch(opts.gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify(bodyPayload)
        });
        const data = await res.json();
        if (!res.ok || !data || data.success === false) {
          throw new Error((data && data.error) || '저장 실패');
        }
        okCount++;
      } catch (err) {
        failList.push(`${o.orderNo || o.title}: ${err.message || err}`);
      }
    }

    state.savingBatch = false;
    if (failList.length > 0) {
      state.errorMsg = `${okCount}건 등록 완료, ${failList.length}건 실패 (${failList[0]})`;
      renderModal();
      if (okCount > 0 && typeof opts.onSaved === 'function') opts.onSaved(sheetName);
      return;
    }

    closeModal();
    if (typeof opts.onSaved === 'function') opts.onSaved(sheetName);
    if (typeof opts.onToast === 'function') {
      opts.onToast(`${opts.deptLabel || ''} ${sheetName} 시트에 ${okCount}건을 일괄 등록했습니다!`);
    }
  }

  function buildQueuePanelHtml() {
    const snap = queueMonitor.snapshot;
    const jobs = (snap && Array.isArray(snap.jobs)) ? snap.jobs.slice(0, 8) : [];
    const pending = snap ? Number(snap.pendingCount || 0) : 0;
    const stalled = snap && snap.queueHealth === 'stalled';
    const hasFinished = jobs.some((j) => j.status === '완료' || j.status === '오류' || j.status === '취소됨');

    if (jobs.length === 0 && pending === 0) {
      return `
        <div class="rounded-xl bg-white border border-slate-200 px-3 py-2.5 flex items-center justify-between gap-2 text-[11px] text-slate-500">
          <span class="font-bold">📡 백그라운드 자동등록 대기열 · 진행 중인 작업 없음</span>
          <button type="button" id="wo-q-refresh-btn" class="px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-extrabold text-[10.5px]">새로고침</button>
        </div>`;
    }

    const itemsHtml = jobs.map((j) => {
      let badgeCls = 'bg-slate-100 text-slate-600';
      if (j.status === '완료') badgeCls = 'bg-emerald-100 text-emerald-700';
      else if (j.status === '처리중') badgeCls = 'bg-sky-100 text-sky-700 animate-pulse';
      else if (j.status === '대기중' || j.status === '재시도대기') badgeCls = 'bg-amber-100 text-amber-800';
      else if (j.status === '오류' || j.status === '취소됨') badgeCls = 'bg-rose-100 text-rose-700';

      const actionBtns = [];
      if ((j.status === '오류' || j.isStuck) && j.hasChunks) {
        actionBtns.push(`<button type="button" data-wo-q-retry="${escapeHtml(j.jobId)}" class="wo-q-retry-btn px-1.5 py-0.5 rounded bg-blue-50 hover:bg-blue-100 text-blue-700 text-[10px] font-extrabold">재시도</button>`);
      }
      if (j.status === '대기중' || j.status === '재시도대기' || j.status === '처리중') {
        actionBtns.push(`<button type="button" data-wo-q-cancel="${escapeHtml(j.jobId)}" class="wo-q-cancel-btn px-1.5 py-0.5 rounded bg-rose-50 hover:bg-rose-100 text-rose-700 text-[10px] font-extrabold">취소</button>`);
      }

      return `
        <div class="px-2.5 py-2 rounded-lg bg-slate-50 border border-slate-200/80 flex items-start justify-between gap-2 text-[11px]">
          <div class="min-w-0 flex-1">
            <div class="flex items-center gap-1.5 flex-wrap">
              <span class="px-1.5 py-0.5 rounded text-[10px] font-black ${badgeCls}">${escapeHtml(j.status)}</span>
              <span class="font-extrabold text-slate-700 truncate">${escapeHtml(j.sheetName || '')}</span>
              <span class="text-[10px] text-slate-400 font-semibold">${escapeHtml(j.createdAt || '')}</span>
            </div>
            <p class="text-[11px] text-slate-600 font-medium mt-0.5 break-words">${escapeHtml(j.summary || '')}</p>
          </div>
          ${actionBtns.length ? `<div class="flex items-center gap-1 shrink-0">${actionBtns.join('')}</div>` : ''}
        </div>`;
    }).join('');

    return `
      <div class="rounded-xl bg-white border ${pending > 0 ? 'border-sky-300' : 'border-slate-200'} p-3 space-y-2">
        <div class="flex items-center justify-between gap-2 flex-wrap">
          <div class="flex items-center gap-1.5">
            <span class="text-xs font-black text-slate-800">📡 백그라운드 자동등록 현황</span>
            ${pending > 0 ? `<span class="px-1.5 py-0.5 rounded-full bg-sky-100 text-sky-700 text-[10px] font-black">진행 ${pending}건</span>` : ''}
          </div>
          <div class="flex items-center gap-1">
            ${(stalled || pending > 0) ? `<button type="button" id="wo-q-kick-btn" class="px-2 py-1 rounded-lg bg-amber-100 hover:bg-amber-200 text-amber-900 font-extrabold text-[10.5px]">${stalled ? '멈춤 복구' : '지금 바로 처리'}</button>` : ''}
            ${hasFinished ? `<button type="button" id="wo-q-clear-btn" class="px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-600 font-extrabold text-[10.5px]">완료 정리</button>` : ''}
            <button type="button" id="wo-q-refresh-btn" class="px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-extrabold text-[10.5px]">새로고침</button>
          </div>
        </div>
        <div class="space-y-1.5 max-h-[180px] overflow-y-auto">${itemsHtml}</div>
      </div>`;
  }

  function bindQueuePanelEvents(container) {
    if (!container) return;
    const refBtn = container.querySelector('#wo-q-refresh-btn');
    if (refBtn) refBtn.addEventListener('click', () => fetchWorkOrderQueueStatus());
    const kickBtn = container.querySelector('#wo-q-kick-btn');
    if (kickBtn) {
      kickBtn.addEventListener('click', async () => {
        kickBtn.disabled = true;
        kickBtn.textContent = '실행 중…';
        await runQueueAction('runOcrQueueNow', { forceRecover: true });
      });
    }
    const clearBtn = container.querySelector('#wo-q-clear-btn');
    if (clearBtn) {
      clearBtn.addEventListener('click', () => runQueueAction('clearFinishedOcrJobs'));
    }
    container.querySelectorAll('.wo-q-retry-btn').forEach((btn) => {
      btn.addEventListener('click', () => runQueueAction('retryOcrJob', { jobId: btn.getAttribute('data-wo-q-retry') }));
    });
    container.querySelectorAll('.wo-q-cancel-btn').forEach((btn) => {
      btn.addEventListener('click', () => runQueueAction('cancelOcrJob', { jobId: btn.getAttribute('data-wo-q-cancel') }));
    });
  }

  function renderQueuePanelOnly() {
    const slot = document.getElementById('wo-photo-queue-slot');
    if (!slot) return;
    slot.innerHTML = buildQueuePanelHtml();
    bindQueuePanelEvents(slot);
  }

  function renderModal() {
    if (!state.open) return;
    const titleEl = document.getElementById('wo-photo-title');
    const body = document.getElementById('wo-photo-body');
    const footer = document.getElementById('wo-photo-footer');
    if (!body || !footer) return;

    const deptLabel = (state.options && state.options.deptLabel) || '작업지시서';
    if (titleEl) titleEl.textContent = `${deptLabel} · 사진으로 작업지시서 등록`;

    if (state.stage === 'upload') {
      const isQueue = state.mode === 'queue';
      const isBusy = state.analyzing || state.uploadingQueue;

      const modeSwitchHtml = `
        <div class="grid grid-cols-2 gap-1.5 p-1 rounded-xl bg-slate-200/80">
          <button type="button" id="wo-mode-queue-btn" ${isBusy ? 'disabled' : ''}
            class="px-2.5 py-2 rounded-lg text-xs font-black transition-all ${isQueue ? 'bg-emerald-600 text-white shadow-sm' : 'text-slate-600 hover:bg-white/70'}">
            🚀 올리고 바로 닫기 <span class="hidden sm:inline font-bold opacity-90">(폰 꺼도 OK)</span>
          </button>
          <button type="button" id="wo-mode-instant-btn" ${isBusy ? 'disabled' : ''}
            class="px-2.5 py-2 rounded-lg text-xs font-black transition-all ${!isQueue ? 'bg-blue-600 text-white shadow-sm' : 'text-slate-600 hover:bg-white/70'}">
            👁️ 화면에서 확인 후 등록
          </button>
        </div>`;

      const noticeHtml = state.queuedNotice
        ? `<div class="rounded-xl bg-emerald-50 border border-emerald-300 px-3.5 py-3 text-xs font-extrabold text-emerald-900 leading-relaxed space-y-2">
            <div>${escapeHtml(state.queuedNotice)}</div>
            <div class="flex items-center gap-2">
              <button type="button" id="wo-queued-close-now" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-black">바로 닫기</button>
              <span class="text-[11px] font-semibold text-emerald-700">또는 위 버튼으로 한 장 더 촬영하세요.</span>
            </div>
          </div>`
        : '';

      const loadingHtml = isBusy
        ? `<div class="rounded-xl bg-sky-50 border border-sky-200 p-4 text-center space-y-2">
            <div class="w-7 h-7 border-3 border-sky-200 border-t-sky-600 rounded-full animate-spin mx-auto"></div>
            <div class="text-xs font-black text-sky-900">${escapeHtml(state.uploadingQueue ? (state.uploadProgressText || '서버 대기열 접수 중…') : 'AI가 작업지시서 항목을 읽는 중입니다… (2~4초)')}</div>
            <div class="text-[11px] font-semibold text-sky-700">${state.uploadingQueue ? '접수가 끝나면 바로 화면을 끄셔도 됩니다.' : '설계일정 · 호기 · 오더번호 · 오더제목 · 설계자 · 작업 상세 추출 중'}</div>
          </div>`
        : '';

      const previewHtml = (!state.queuedNotice && state.previewUrl)
        ? `<div class="rounded-xl overflow-hidden border border-slate-200 bg-slate-900 max-h-[180px] flex items-center justify-center">
            <img src="${state.previewUrl}" alt="선택한 사진" class="max-h-[180px] w-auto object-contain">
          </div>`
        : '';

      const errHtml = state.errorMsg
        ? `<div class="rounded-xl bg-rose-50 border border-rose-200 px-3 py-2.5 text-xs font-bold text-rose-700 break-words">${escapeHtml(state.errorMsg)}</div>`
        : '';

      body.innerHTML = `
        ${modeSwitchHtml}

        <div class="grid grid-cols-2 gap-2.5">
          <label class="flex flex-col items-center justify-center gap-1.5 py-4 px-3 rounded-2xl ${isQueue ? 'bg-gradient-to-br from-emerald-600 to-teal-600 hover:from-emerald-700 hover:to-teal-700' : 'bg-gradient-to-br from-blue-600 to-sky-600 hover:from-blue-700 hover:to-sky-700'} text-white shadow-sm cursor-pointer transition-all active:scale-95 ${isBusy ? 'opacity-50 pointer-events-none' : ''}">
            <span class="text-2xl leading-none">📷</span>
            <span class="text-xs sm:text-sm font-black">${isQueue ? '찍고 바로 올리기' : '카메라로 촬영'}</span>
            <span class="text-[10px] text-white/85 font-semibold">${isQueue ? '접수 1초 · 바로 폰 꺼도 OK' : '종이 지시서 · 모니터'}</span>
            <input id="wo-photo-camera-inp" type="file" accept="image/*" capture="environment" class="hidden" ${isBusy ? 'disabled' : ''}>
          </label>
          <label class="flex flex-col items-center justify-center gap-1.5 py-4 px-3 rounded-2xl bg-white hover:bg-sky-50 border-2 border-dashed ${isQueue ? 'border-emerald-300 text-emerald-900' : 'border-sky-300 text-sky-900'} cursor-pointer transition-all active:scale-95 ${isBusy ? 'opacity-50 pointer-events-none' : ''}">
            <span class="text-2xl leading-none">🖼️</span>
            <span class="text-xs sm:text-sm font-black">${isQueue ? '앨범 선택 (여러 장 가능)' : '앨범 · 캡처 선택'}</span>
            <span class="text-[10px] text-slate-500 font-semibold">${isQueue ? '한 번에 여러 장 자동등록' : '갤러리 · PC 이미지'}</span>
            <input id="wo-photo-gallery-inp" type="file" accept="image/*" ${isQueue ? 'multiple' : ''} class="hidden" ${isBusy ? 'disabled' : ''}>
          </label>
        </div>

        ${noticeHtml}
        ${loadingHtml}
        ${previewHtml}
        ${errHtml}

        <div id="wo-photo-queue-slot">${buildQueuePanelHtml()}</div>

        <div class="rounded-xl bg-white border border-slate-200 p-3 text-[11px] text-slate-600 space-y-1">
          <div class="font-extrabold text-slate-800">자동 인식 항목 (중부발전 작업지시서 맞춤)</div>
          <div><b class="text-sky-700">설계일</b>(설계일정 시작) · <b class="text-sky-700">준공 예정일</b>(설계일정 종료) · <b class="text-sky-700">호기 · 오더번호 · 오더제목 · 설계자</b></div>
          <div class="text-amber-800 font-bold">📄 대상설비 · 작업 상세 · 장비임차 내역은 시트 열 수정 없이 <u>H열(오더제목) 셀 메모</u>로 자동 저장됩니다.</div>
          <div class="text-slate-400 font-semibold">※ 정비내용 · 고장원인 · 실준공일 · 정비원 · 공량은 직접 입력 항목이므로 자동 인식에서 제외됩니다.</div>
        </div>`;

      const modeQ = document.getElementById('wo-mode-queue-btn');
      const modeI = document.getElementById('wo-mode-instant-btn');
      if (modeQ) modeQ.addEventListener('click', () => { state.mode = 'queue'; saveMode('queue'); state.errorMsg = ''; renderModal(); });
      if (modeI) modeI.addEventListener('click', () => { state.mode = 'instant'; saveMode('instant'); state.errorMsg = ''; state.queuedNotice = ''; renderModal(); });

      const closeNowBtn = document.getElementById('wo-queued-close-now');
      if (closeNowBtn) closeNowBtn.addEventListener('click', closeModal);

      const camInp = document.getElementById('wo-photo-camera-inp');
      const galInp = document.getElementById('wo-photo-gallery-inp');
      if (camInp) {
        camInp.addEventListener('change', (e) => {
          const files = Array.from(e.target.files || []);
          e.target.value = '';
          if (files.length === 0) return;
          if (state.mode === 'queue') handleFilesForQueue(files);
          else handleFileInstant(files[0]);
        });
      }
      if (galInp) {
        galInp.addEventListener('change', (e) => {
          const files = Array.from(e.target.files || []);
          e.target.value = '';
          if (files.length === 0) return;
          if (state.mode === 'queue') handleFilesForQueue(files);
          else handleFileInstant(files[0]);
        });
      }

      bindQueuePanelEvents(document.getElementById('wo-photo-queue-slot'));

      footer.innerHTML = `
        <div class="flex items-center justify-between gap-2">
          <span class="text-[11px] font-bold text-slate-400">${isQueue ? '접수 완료 후 바로 앱/화면을 꺼도 서버가 자동 등록합니다.' : '1건 인식 시 [새 작업 등록] 창으로 바로 연결됩니다.'}</span>
          <button type="button" id="wo-photo-cancel-btn" ${isBusy ? 'disabled' : ''}
            class="px-3.5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-extrabold">닫기</button>
        </div>`;
      const cancelBtn = document.getElementById('wo-photo-cancel-btn');
      if (cancelBtn) cancelBtn.addEventListener('click', closeModal);
      return;
    }

    // Stage: multi (2건 이상 즉시 확인 모드)
    const months = Array.from({ length: 12 }, (_, i) => `${i + 1}월`);
    const selectedCnt = state.orders.filter((o) => o.checked && String(o.title || '').trim()).length;

    const rowsHtml = state.orders.map((o, idx) => `
      <div class="rounded-xl bg-white border ${o.checked ? 'border-sky-300' : 'border-slate-200 opacity-60'} p-3 space-y-2">
        <div class="flex items-center justify-between gap-2">
          <label class="inline-flex items-center gap-2 cursor-pointer select-none flex-wrap">
            <input type="checkbox" data-wo-chk="${idx}" ${o.checked ? 'checked' : ''} class="wo-multi-chk w-4 h-4 rounded accent-sky-600">
            <span class="text-xs font-black text-slate-900">작업 #${idx + 1}</span>
            ${o.orderNo ? `<span class="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-bold">${escapeHtml(o.orderNo)}</span>` : ''}
            ${o.duplicateLabel ? `<span class="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-black">이미 등록됨 (${escapeHtml(o.duplicateLabel)})</span>` : ''}
          </label>
          <button type="button" data-wo-detail="${idx}" class="wo-multi-detail-btn px-2 py-1 rounded-lg bg-sky-50 hover:bg-sky-100 border border-sky-200 text-sky-800 text-[10.5px] font-extrabold">
            상세 편집
          </button>
        </div>
        <div class="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
          <input type="text" data-wo-f="unit" data-wo-i="${idx}" value="${escapeHtml(o.unit)}" placeholder="호기 (#3 등)"
            class="wo-multi-inp px-2 py-1.5 rounded-lg bg-slate-50 border border-slate-200 text-xs font-bold text-slate-800">
          <input type="text" data-wo-f="orderNo" data-wo-i="${idx}" value="${escapeHtml(o.orderNo)}" placeholder="오더번호"
            class="wo-multi-inp px-2 py-1.5 rounded-lg bg-slate-50 border border-slate-200 text-xs font-bold text-slate-800">
          <input type="date" data-wo-f="dueDate" data-wo-i="${idx}" value="${escapeHtml(o.dueDate)}" title="준공 예정일"
            class="wo-multi-inp px-2 py-1.5 rounded-lg bg-slate-50 border border-slate-200 text-xs font-bold text-slate-800">
          <input type="text" data-wo-f="designer" data-wo-i="${idx}" value="${escapeHtml(o.designer)}" placeholder="설계자"
            class="wo-multi-inp px-2 py-1.5 rounded-lg bg-slate-50 border border-slate-200 text-xs font-bold text-slate-800">
        </div>
        <input type="text" data-wo-f="title" data-wo-i="${idx}" value="${escapeHtml(o.title)}" placeholder="오더제목 (필수)"
          class="wo-multi-inp w-full px-2.5 py-1.5 rounded-lg bg-white border border-slate-300 focus:border-sky-600 text-xs font-extrabold text-slate-900 focus:outline-none">
        ${o.titleNote ? `<textarea rows="2" data-wo-f="titleNote" data-wo-i="${idx}" placeholder="작업 상세 (H열 셀 메모)"
          class="wo-multi-inp w-full px-2.5 py-1.5 rounded-lg bg-amber-50/50 border border-amber-200 text-[11px] font-medium text-slate-700 focus:outline-none">${escapeHtml(o.titleNote)}</textarea>` : ''}
      </div>`).join('');

    body.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-2">
        <span class="text-xs font-black text-sky-900">총 ${state.orders.length}건이 인식되었습니다. 확인 후 일괄 등록하세요.</span>
        <label class="inline-flex items-center gap-1.5 text-xs font-extrabold text-slate-700">
          <span>등록 월:</span>
          <select id="wo-multi-sheet-sel" class="px-2 py-1 rounded-lg bg-white border border-slate-300 text-xs font-black text-slate-900">
            ${months.map((m) => `<option value="${m}" ${m === state.targetSheet ? 'selected' : ''}>${m}</option>`).join('')}
          </select>
        </label>
      </div>
      ${state.errorMsg ? `<div class="rounded-xl bg-rose-50 border border-rose-200 px-3 py-2 text-xs font-bold text-rose-700">${escapeHtml(state.errorMsg)}</div>` : ''}
      <div class="space-y-2">${rowsHtml}</div>`;

    const shSel = document.getElementById('wo-multi-sheet-sel');
    if (shSel) shSel.addEventListener('change', () => { state.targetSheet = shSel.value; });

    body.querySelectorAll('.wo-multi-chk').forEach((el) => {
      el.addEventListener('change', () => {
        const i = Number(el.getAttribute('data-wo-chk'));
        if (state.orders[i]) state.orders[i].checked = Boolean(el.checked);
        renderModal();
      });
    });
    body.querySelectorAll('.wo-multi-inp').forEach((el) => {
      el.addEventListener('input', () => {
        const i = Number(el.getAttribute('data-wo-i'));
        const f = el.getAttribute('data-wo-f');
        if (state.orders[i] && f) state.orders[i][f] = el.value;
      });
    });
    body.querySelectorAll('.wo-multi-detail-btn').forEach((el) => {
      el.addEventListener('click', () => openSingleInRowEditor(Number(el.getAttribute('data-wo-detail'))));
    });

    footer.innerHTML = `
      <div class="flex items-center justify-between gap-2">
        <button type="button" id="wo-multi-retry-btn" ${state.savingBatch ? 'disabled' : ''}
          class="px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-extrabold">← 다시 찍기</button>
        <button type="button" id="wo-multi-save-btn" ${state.savingBatch ? 'disabled' : ''}
          class="px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white text-xs font-black shadow-sm active:scale-95 transition-all">
          ${state.savingBatch ? '일괄 등록 중…' : `선택 ${selectedCnt}건 시트에 일괄 등록`}
        </button>
      </div>`;

    const retryBtn = document.getElementById('wo-multi-retry-btn');
    if (retryBtn) retryBtn.addEventListener('click', () => { state.stage = 'upload'; state.errorMsg = ''; renderModal(); });
    const saveBtn = document.getElementById('wo-multi-save-btn');
    if (saveBtn) saveBtn.addEventListener('click', saveSelectedBatchOrders);
  }

  function openModal(options) {
    const modal = ensureModal();
    state.open = true;
    state.stage = 'upload';
    state.analyzing = false;
    state.uploadingQueue = false;
    state.uploadProgressText = '';
    state.queuedNotice = '';
    state.savingBatch = false;
    state.options = options || {};
    state.previewUrl = '';
    state.errorMsg = '';
    state.orders = [];
    state.targetSheet = (options && options.targetSheet && options.targetSheet !== 'ALL')
      ? options.targetSheet
      : `${new Date().getMonth() + 1}월`;
    modal.classList.remove('hidden');
    renderModal();
    fetchWorkOrderQueueStatus();
  }

  function closeModal() {
    state.open = false;
    const modal = document.getElementById('wo-photo-register-modal');
    if (modal) modal.classList.add('hidden');
  }

  function initQueueMonitor(callbacks) {
    if (callbacks) {
      queueMonitor.onBadge = callbacks.onBadge || null;
      queueMonitor.onCompleted = callbacks.onCompleted || null;
    }
    fetchWorkOrderQueueStatus();
  }

  global.openWorkOrderPhotoRegister = openModal;
  global.initWorkOrderPhotoQueueMonitor = initQueueMonitor;
})(window);
