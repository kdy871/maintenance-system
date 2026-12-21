/**
 * ONE PLANT 예방점검 - 제어실 모니터 사진 AI 자동입력 모듈
 * - 촬영/앨범 선택 시 즉시 전송하지 않고 미리보기 장바구니에 담아 확대·삭제·재촬영·추가 가능
 * - [최종 확인] 팝업을 거친 뒤에만 서버로 전송 (실수 업로드 원천 차단)
 * - 모드 1 [올리고 바로 닫기]: 숨김 시트(OCR_대기열)에 접수 -> 폰을 끄거나 웹을 닫아도 구글 서버가 자동 인식·입력
 * - 모드 2 [바로 분석 후 검수]: 즉시 Gemini Vision 분석 -> 검수 팝업에서 확인/수정 후 웹 입력 칸에 반영
 */
(function (global) {
  const MODE_STORAGE_KEY = 'pi_ocr_preferred_mode_v1';
  const MAX_STAGED_PHOTOS = 15;

  let photoUidSeq = 1;
  let historyStackDepth = 0; // 0: 닫힘, 1: #ocr-modal, 2: #ocr-zoom 또는 #ocr-confirm
  let suppressPopstateCount = 0;
  let popstateBound = false;

  function ensurePopstateBound() {
    if (popstateBound) return;
    popstateBound = true;
    window.addEventListener('popstate', handleWindowPopstate);
  }

  function pushOcrHash(hash) {
    try {
      const baseUrl = window.location.pathname + window.location.search;
      window.history.pushState({ piOcrHash: hash }, '', baseUrl + hash);
      historyStackDepth++;
    } catch {}
  }

  function popOcrHash(steps) {
    const n = Math.min(Number(steps || 1), historyStackDepth);
    if (n <= 0) return;
    historyStackDepth -= n;
    suppressPopstateCount++;
    try {
      window.history.go(-n);
    } catch {
      suppressPopstateCount = Math.max(0, suppressPopstateCount - 1);
    }
  }

  function openZoomAt(idx) {
    if (state.zoomPhotoIndex < 0) {
      pushOcrHash('#ocr-zoom');
    }
    state.zoomPhotoIndex = idx;
    renderModal();
  }

  function closeZoomOverlay(fromPopstate) {
    const wasOpen = state.zoomPhotoIndex >= 0;
    state.zoomPhotoIndex = -1;
    if (wasOpen && !fromPopstate && historyStackDepth >= 2) {
      popOcrHash(1);
    }
    renderModal();
  }

  function openConfirmOverlay() {
    if (!state.confirmOpen) {
      pushOcrHash('#ocr-confirm');
    }
    state.confirmOpen = true;
    renderModal();
  }

  function closeConfirmOverlay(fromPopstate) {
    const wasOpen = state.confirmOpen;
    state.confirmOpen = false;
    if (wasOpen && !fromPopstate && historyStackDepth >= 2) {
      popOcrHash(1);
    }
    renderModal();
  }

  function handleWindowPopstate() {
    if (suppressPopstateCount > 0) {
      suppressPopstateCount--;
      return;
    }
    // 0. 전용 백그라운드 현황 모니터 창(#ocr-queue-monitor) -> 뒤로가기 시 모니터만 닫힘
    if (queueMonitor.open) {
      historyStackDepth = Math.max(0, historyStackDepth - 1);
      closeQueueMonitor({ fromPopstate: true });
      return;
    }

    if (!state.open) {
      historyStackDepth = 0;
      return;
    }

    historyStackDepth = Math.max(0, historyStackDepth - 1);

    // 1. 확대 사진 창(#ocr-zoom) -> 뒤로가기 시 #ocr-modal로 자연 복귀 (확대 창만 닫힘)
    if (state.zoomPhotoIndex >= 0) {
      state.zoomPhotoIndex = -1;
      renderModal();
      return;
    }

    // 2. 최종 확인 창(#ocr-confirm) -> 뒤로가기 시 #ocr-modal로 자연 복귀 (확인 창만 닫힘)
    if (state.confirmOpen) {
      state.confirmOpen = false;
      renderModal();
      return;
    }

    // 3. 업로드/분석 진행 중에는 실수 뒤로가기 차단
    if (state.step === 'loading') {
      pushOcrHash('#ocr-modal');
      return;
    }

    // 4. 아직 올리지 않은 사진이 있으면 실수 이탈 확인
    if (state.step === 'select' && state.stagedPhotos.length > 0) {
      if (!confirm(`아직 올리지 않은 사진 ${state.stagedPhotos.length}장이 있습니다. 창을 닫을까요?`)) {
        pushOcrHash('#ocr-modal');
        return;
      }
    }

    // 5. 사진 자동입력 팝업(#ocr-modal)만 닫고 예방점검 화면에 그대로 머무름
    closeModal({ fromPopstate: true });
  }

  let state = {
    open: false,
    mode: 'queue', // 'queue' | 'instant'
    step: 'select', // 'select' | 'loading' | 'queued' | 'review' | 'error'
    stoppedPolicy: 'numbers', // 'numbers' | 'skip' | 'label'
    overwriteExisting: false,
    selectedBlock: 'CURRENT', // 'CURRENT' | 'ALL' | blockTitle
    stagedPhotos: [], // [{ id, name, base64, mimeType, previewUrl, sizeKb }]
    stagingBusy: false,
    confirmOpen: false,
    zoomPhotoIndex: -1,
    previewUrl: '',
    loadingTitle: '',
    loadingSub: '',
    queuedSummary: null,
    queueJobs: [],
    queuePendingCount: 0,
    queueHealth: 'idle',
    queueStuckCount: 0,
    queueLoading: false,
    queueRunningNow: false,
    result: null,
    checkedMap: {},
    editedValues: {},
    errorMsg: '',
    needApiKey: false,
    ctx: null
  };

  let queueMonitor = {
    open: false,
    filter: 'all', // 'all' | 'active' | 'done' | 'error'
    loading: false,
    busyAction: '', // '' | 'run' | 'clear' | 'retry:<jobId>' | 'cancel:<jobId>'
    notice: '',
    noticeType: 'info', // 'info' | 'ok' | 'err'
    lastFetchedAt: '',
    pollTimer: null,
    prevPendingCount: -1,
    snapshot: {
      jobs: [],
      pendingCount: 0,
      waitingCount: 0,
      processingCount: 0,
      completedCount: 0,
      errorCount: 0,
      stuckCount: 0,
      totalCount: 0,
      workerRunning: false,
      activeWorkerJobId: '',
      workerStartedAtMs: 0,
      hasScheduledTrigger: false,
      triggerDelayed: false,
      queueHealth: 'idle',
      serverNowMs: 0,
      serverNowKst: '',
      lastWorkerRunAt: '',
      hasServerDiagnostics: false
    },
    ctx: null
  };

  let lastQueueBadgeCallback = null;

  function parseJobCreatedMsClient(jobId) {
    const m = String(jobId || '').match(/^OCR_(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})/);
    if (!m) return 0;
    return Date.UTC(
      parseInt(m[1], 10),
      parseInt(m[2], 10) - 1,
      parseInt(m[3], 10),
      parseInt(m[4], 10) - 9,
      parseInt(m[5], 10),
      parseInt(m[6], 10)
    );
  }

  function formatElapsedKorean(createdAtMs, nowMs) {
    const base = Number(createdAtMs || 0);
    if (!base) return '';
    const diffSec = Math.max(0, Math.floor(((nowMs || Date.now()) - base) / 1000));
    if (diffSec < 10) return '방금';
    if (diffSec < 60) return `${diffSec}초 경과`;
    const mins = Math.floor(diffSec / 60);
    if (mins < 60) return `${mins}분 경과`;
    const hrs = Math.floor(mins / 60);
    if (hrs < 24) return `${hrs}시간 ${mins % 60}분 경과`;
    return `${Math.floor(hrs / 24)}일 전`;
  }

  function formatTimeShortNow() {
    const d = new Date();
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    const ss = String(d.getSeconds()).padStart(2, '0');
    return `${hh}:${mm}:${ss}`;
  }

  function normalizeQueueSnapshot(data) {
    const nowMs = Number(data && data.serverNowMs) || Date.now();
    const hasServerDiagnostics = Boolean(data && typeof data.queueHealth === 'string');
    const rawJobs = Array.isArray(data && data.jobs) ? data.jobs : [];

    let waitingCount = 0;
    let processingCount = 0;
    let completedCount = 0;
    let errorCount = 0;
    let stuckCount = 0;

    const jobs = rawJobs.map((j) => {
      const st = String((j && j.status) || '').trim();
      const createdAtMs = Number(j && j.createdAtMs) || parseJobCreatedMsClient(j && j.jobId);
      const isActiveWait = (st === '대기중' || st === '재시도대기');
      const isProcessing = (st === '처리중');
      if (isActiveWait) waitingCount++;
      if (isProcessing) processingCount++;
      if (st === '완료') completedCount++;
      if (st === '오류' || st === '취소됨') errorCount++;

      let isStuck = Boolean(j && j.isStuck);
      if (!hasServerDiagnostics && (isActiveWait || isProcessing) && createdAtMs > 0) {
        // 구버전 WebApp.gs 폴백: 3분 넘게 대기/처리중이면 멈춤 의심으로 표시
        if (nowMs - createdAtMs > 180000) isStuck = true;
      }
      if (isStuck) stuckCount++;

      return {
        jobId: String((j && j.jobId) || ''),
        createdAt: String((j && j.createdAt) || ''),
        createdAtMs: createdAtMs,
        sheetName: String((j && j.sheetName) || ''),
        sectionTitle: String((j && j.sectionTitle) || ''),
        dateLabel: String((j && j.dateLabel) || ''),
        status: st,
        summary: String((j && j.summary) || ''),
        retryCount: Number((j && j.retryCount) || 0),
        hasChunks: j && typeof j.hasChunks === 'boolean' ? j.hasChunks : (isActiveWait || isProcessing),
        isStuck: isStuck
      };
    });

    const pendingCount = waitingCount + processingCount;
    let queueHealth = hasServerDiagnostics ? String(data.queueHealth) : 'idle';
    if (!hasServerDiagnostics) {
      if (pendingCount === 0) queueHealth = 'idle';
      else if (stuckCount > 0) queueHealth = 'stalled';
      else if (processingCount > 0) queueHealth = 'running';
      else queueHealth = 'scheduled';
    }

    return {
      jobs: jobs,
      pendingCount: pendingCount,
      waitingCount: waitingCount,
      processingCount: processingCount,
      completedCount: completedCount,
      errorCount: errorCount,
      stuckCount: hasServerDiagnostics ? Number(data.stuckCount || stuckCount) : stuckCount,
      totalCount: jobs.length,
      workerRunning: Boolean(data && data.workerRunning),
      activeWorkerJobId: String((data && data.activeWorkerJobId) || ''),
      workerStartedAtMs: Number((data && data.workerStartedAtMs) || 0),
      hasScheduledTrigger: Boolean(data && data.hasScheduledTrigger),
      triggerDelayed: Boolean(data && data.triggerDelayed),
      queueHealth: queueHealth,
      serverNowMs: nowMs,
      serverNowKst: String((data && data.serverNowKst) || ''),
      lastWorkerRunAt: String((data && data.lastWorkerRunAt) || ''),
      hasServerDiagnostics: hasServerDiagnostics
    };
  }

  function applyQueueSnapshot(data) {
    const snap = normalizeQueueSnapshot(data);
    const prevPending = queueMonitor.prevPendingCount;
    queueMonitor.snapshot = snap;
    queueMonitor.lastFetchedAt = formatTimeShortNow();

    state.queueJobs = snap.jobs;
    state.queuePendingCount = snap.pendingCount;
    state.queueHealth = snap.queueHealth;
    state.queueStuckCount = snap.stuckCount;

    // 진행중이던 항목이 줄어들면(완료됨) 점검표 시트 데이터도 자동 새로고침
    if (prevPending > 0 && snap.pendingCount < prevPending) {
      const refreshCb = (queueMonitor.ctx && queueMonitor.ctx.onQueueRefresh)
        || (state.ctx && state.ctx.onQueueRefresh);
      if (typeof refreshCb === 'function') {
        refreshCb();
      }
    }
    queueMonitor.prevPendingCount = snap.pendingCount;

    if (typeof lastQueueBadgeCallback === 'function') {
      try { lastQueueBadgeCallback(snap); } catch {}
    }
    return snap;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatNowLabel() {
    const d = new Date();
    const y = d.getFullYear();
    const m = d.getMonth() + 1;
    const day = d.getDate();
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    return `${y}년 ${m}월 ${day}일 ${hh}:${mm}`;
  }

  function readPreferredMode() {
    try {
      const m = localStorage.getItem(MODE_STORAGE_KEY);
      if (m === 'queue' || m === 'instant') return m;
    } catch {}
    return 'queue';
  }

  function savePreferredMode(m) {
    try {
      localStorage.setItem(MODE_STORAGE_KEY, m);
    } catch {}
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
        position: relative;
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
      <input type="file" id="pi-ocr-file-gallery-single" accept="image/*" style="display:none" />
      <input type="file" id="pi-ocr-file-gallery-multi" accept="image/*" multiple style="display:none" />
    `;
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop && state.step !== 'loading' && !state.confirmOpen && state.zoomPhotoIndex < 0) {
        tryCloseModal();
      }
    });
    document.body.appendChild(backdrop);

    // 확대 보기·최종 확인 오버레이는 backdrop(backdrop-filter) 밖의 body 최상단에 배치해 겹침/투명 버그 원천 차단
    const overlayRoot = document.createElement('div');
    overlayRoot.id = 'pi-ocr-overlay-root';
    document.body.appendChild(overlayRoot);

    const handlePickedFiles = (fileList) => {
      const files = Array.from(fileList || []).filter(Boolean);
      if (files.length === 0) return;
      addFilesToStaging(files);
    };

    backdrop.querySelector('#pi-ocr-file-camera').addEventListener('change', (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = '';
      handlePickedFiles(files);
    });
    backdrop.querySelector('#pi-ocr-file-gallery-single').addEventListener('change', (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = '';
      handlePickedFiles(files);
    });
    backdrop.querySelector('#pi-ocr-file-gallery-multi').addEventListener('change', (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = '';
      handlePickedFiles(files);
    });

    document.addEventListener('keydown', (e) => {
      if (!state.open || state.step === 'loading') return;
      if (state.zoomPhotoIndex >= 0) {
        if (e.key === 'ArrowLeft' && state.zoomPhotoIndex > 0) {
          state.zoomPhotoIndex--;
          renderOverlays();
          return;
        }
        if (e.key === 'ArrowRight' && state.zoomPhotoIndex < state.stagedPhotos.length - 1) {
          state.zoomPhotoIndex++;
          renderOverlays();
          return;
        }
        if (e.key === 'Escape') {
          closeZoomOverlay(false);
          return;
        }
      }
      if (e.key !== 'Escape') return;
      if (state.confirmOpen) {
        closeConfirmOverlay(false);
        return;
      }
      tryCloseModal();
    });

    // 이전 새로고침 등으로 URL에 남은 #ocr-* 해시 정리
    try {
      if (window.location.hash && window.location.hash.indexOf('#ocr-') === 0) {
        window.history.replaceState(null, '', window.location.pathname + window.location.search);
      }
    } catch {}

    ensurePopstateBound();
  }

  function compressImageToBase64(file, maxDim = 1600, quality = 0.86) {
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
          const sizeKb = Math.max(1, Math.round((base64.length * 3) / 4 / 1024));
          resolve({ base64, mimeType: 'image/jpeg', previewUrl: dataUrl, sizeKb });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  async function addFilesToStaging(files) {
    state.stagingBusy = true;
    state.errorMsg = '';
    renderModal();

    try {
      const quality = state.mode === 'queue' ? 0.78 : 0.80;
      if (state.mode === 'instant') {
        const compressed = await compressImageToBase64(files[0], 1280, quality);
        state.stagedPhotos = [{
          id: photoUidSeq++,
          name: files[0].name || '모니터 사진',
          base64: compressed.base64,
          mimeType: compressed.mimeType,
          previewUrl: compressed.previewUrl,
          sizeKb: compressed.sizeKb
        }];
      } else {
        const remainingSlots = Math.max(0, MAX_STAGED_PHOTOS - state.stagedPhotos.length);
        const toProcess = files.slice(0, remainingSlots);
        for (let i = 0; i < toProcess.length; i++) {
          const f = toProcess[i];
          const compressed = await compressImageToBase64(f, 1280, quality);
          state.stagedPhotos.push({
            id: photoUidSeq++,
            name: f.name || `모니터 사진 ${state.stagedPhotos.length + 1}`,
            base64: compressed.base64,
            mimeType: compressed.mimeType,
            previewUrl: compressed.previewUrl,
            sizeKb: compressed.sizeKb
          });
        }
      }
    } catch (err) {
      alert(err.message || '사진을 불러오는 중 오류가 발생했습니다.');
    } finally {
      state.stagingBusy = false;
      renderModal();
    }
  }

  function getCurrentScope() {
    const ctx = state.ctx || {};
    return state.selectedBlock === 'CURRENT' ? (ctx.activeSectionTitle || 'ALL') : state.selectedBlock;
  }

  function getScopeDisplayName() {
    const scope = getCurrentScope();
    return scope === 'ALL' ? '전체 블록' : scope;
  }

  function getTargetItems() {
    const ctx = state.ctx || {};
    const allItems = Array.isArray(ctx.items) ? ctx.items : [];
    const targetSec = getCurrentScope();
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

  function getQueueSnapshotFingerprint(snap) {
    if (!snap) return '';
    const jobsSig = (snap.jobs || []).map((j) => `${j.jobId}|${j.status}|${j.summary}|${j.isStuck ? 1 : 0}|${j.retryCount || 0}`).join('\n');
    return `${snap.queueHealth}|${snap.pendingCount}|${snap.completedCount}|${snap.errorCount}|${snap.workerRunning ? 1 : 0}|${snap.stuckCount || 0}|${snap.triggerDelayed ? 1 : 0}::${jobsSig}`;
  }

  function patchOcrModalQueueBlockOnly() {
    const modal = document.getElementById('pi-ocr-modal');
    if (!modal || !state.open) return false;
    const wrap = modal.querySelector('#pi-ocr-queue-block-wrap');
    if (!wrap) return false;
    const prevList = wrap.querySelector('#pi-ocr-queue-mini-scroll');
    const prevScroll = prevList ? prevList.scrollTop : 0;
    wrap.innerHTML = renderQueueStatusBlock();
    bindQueueStatusHandlers(wrap);
    const nextList = wrap.querySelector('#pi-ocr-queue-mini-scroll');
    if (nextList && prevScroll > 0) nextList.scrollTop = prevScroll;
    return true;
  }

  async function fetchQueueStatus(silent, customCtx) {
    const ctx = customCtx || queueMonitor.ctx || state.ctx || {};
    if (!ctx.gasUrl) return null;
    const prevSig = getQueueSnapshotFingerprint(queueMonitor.snapshot);
    if (!silent) {
      state.queueLoading = true;
      queueMonitor.loading = true;
      if (state.open && (state.step === 'select' || state.step === 'queued')) {
        if (!patchOcrModalQueueBlockOnly()) renderModal();
      }
      if (queueMonitor.open) renderQueueMonitor();
    }
    let nextSnap = null;
    try {
      const sep = ctx.gasUrl.includes('?') ? '&' : '?';
      const res = await fetch(`${ctx.gasUrl}${sep}action=ocrQueueStatus&t=${Date.now()}`);
      if (!res.ok) return null;
      const data = await res.json();
      if (data && data.success) {
        nextSnap = applyQueueSnapshot(data);
        return nextSnap;
      }
      return null;
    } catch {
      return null;
    } finally {
      state.queueLoading = false;
      queueMonitor.loading = false;
      const nextSig = getQueueSnapshotFingerprint(queueMonitor.snapshot);
      const changed = !silent || prevSig !== nextSig;

      if (changed && state.open && (state.step === 'select' || state.step === 'queued')) {
        if (!patchOcrModalQueueBlockOnly()) renderModal();
      }
      if (queueMonitor.open) {
        if (changed) {
          renderQueueMonitor();
        } else {
          // 변동이 없으면 DOM을 절대 다시 그리지 않고 마지막 조회 시각만 제자리 갱신 (스크롤 튐·깜빡임 0%)
          const timeEl = document.getElementById('pi-qmon-last-time');
          if (timeEl) timeEl.textContent = queueMonitor.lastFetchedAt || '-';
        }
        scheduleQueueMonitorPoll();
      }
    }
  }

  async function triggerRunQueueNow(forceRecover) {
    const ctx = queueMonitor.ctx || state.ctx || {};
    if (!ctx.gasUrl || state.queueRunningNow || queueMonitor.busyAction) return;
    state.queueRunningNow = true;
    queueMonitor.busyAction = 'run';
    queueMonitor.notice = forceRecover
      ? '멈춘 작업을 서버에서 복구 실행 중입니다. 이 창을 닫아도 서버에서 계속 처리됩니다.'
      : '서버에서 대기열 처리를 시작했습니다. 이 창을 닫아도 서버에서 계속 처리됩니다.';
    queueMonitor.noticeType = 'info';
    if (state.open) renderModal();
    if (queueMonitor.open) {
      renderQueueMonitor();
      scheduleQueueMonitorPoll();
    }
    try {
      const res = await fetch(ctx.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'runOcrQueueNow', forceRecover: Boolean(forceRecover) })
      });
      const data = await res.json();
      if (data && data.success) {
        const snap = applyQueueSnapshot(data);
        queueMonitor.notice = snap.pendingCount === 0
          ? '대기 중이던 사진 처리가 모두 완료되었습니다!'
          : `처리를 진행했습니다. (남은 대기/진행 ${snap.pendingCount}건)`;
        queueMonitor.noticeType = 'ok';
        if (typeof ctx.onQueueRefresh === 'function') {
          ctx.onQueueRefresh();
        }
      } else {
        queueMonitor.notice = (data && data.error) || '대기열 실행 요청에 실패했습니다.';
        queueMonitor.noticeType = 'err';
      }
    } catch (err) {
      queueMonitor.notice = '서버 통신 지연 또는 오류: 잠시 후 새로고침으로 결과를 확인해 주세요.';
      queueMonitor.noticeType = 'err';
      fetchQueueStatus(true, ctx);
    } finally {
      state.queueRunningNow = false;
      queueMonitor.busyAction = '';
      if (state.open) renderModal();
      if (queueMonitor.open) {
        renderQueueMonitor();
        scheduleQueueMonitorPoll();
      }
    }
  }

  async function submitConfirmedPhotos() {
    if (state.confirmOpen && historyStackDepth >= 2) {
      popOcrHash(1);
    }
    state.confirmOpen = false;
    state.zoomPhotoIndex = -1;
    const photos = state.stagedPhotos.slice();
    if (photos.length === 0) return;

    if (state.mode === 'queue') {
      await enqueueStagedPhotos(photos);
    } else {
      await processInstantStagedPhoto(photos[0]);
    }
  }

  async function enqueueStagedPhotos(photos) {
    const targetItems = getTargetItems();
    if (targetItems.length === 0) {
      state.step = 'error';
      state.errorMsg = '매칭할 점검표 항목이 없습니다. 시트를 먼저 불러와 주세요.';
      renderModal();
      return;
    }

    const total = photos.length;
    const sectionTitle = getCurrentScope();
    const dateLabel = formatNowLabel();
    const succeeded = [];
    const failed = [];
    let anyTriggerWarning = false;

    state.step = 'loading';
    state.errorMsg = '';
    state.needApiKey = false;
    state.loadingTitle = `사진을 시트 대기열에 올리는 중... (0 / ${total})`;
    state.loadingSub = '사진당 1~2초만 걸리며, 접수 후 바로 폰을 끄셔도 됩니다.';
    renderModal();

    try {
      for (let i = 0; i < total; i++) {
        const photo = photos[i];
        state.loadingTitle = `사진 접수 중 (${i + 1} / ${total}장)`;
        state.loadingSub = `${photo.name} 시트 대기열에 등록 중...`;
        state.previewUrl = photo.previewUrl;
        renderModal();

        const res = await fetch(state.ctx.gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'enqueueOcrPhoto',
            sheetName: state.ctx.activeSheet || '',
            sectionTitle: sectionTitle,
            stoppedPolicy: state.stoppedPolicy,
            overwriteExisting: state.overwriteExisting,
            dateLabel: dateLabel,
            photoName: photo.name,
            mimeType: photo.mimeType,
            imageBase64: photo.base64
          })
        });

        const text = await res.text();
        let data;
        try {
          data = JSON.parse(text);
        } catch {
          throw new Error('Apps Script 응답 형식이 올바르지 않습니다. 최신 예방점검 Apps Script(WebApp.gs)를 배포했는지 확인해 주세요.');
        }

        if (!data || data.success === false) {
          if (data && data.needApiKey) {
            state.needApiKey = true;
            throw new Error(data.error || 'GEMINI_API_KEY가 필요합니다.');
          }
          failed.push(`${photo.name}: ${(data && data.error) || '접수 실패'}`);
        } else {
          succeeded.push(data.jobId);
          if (data.triggerScheduled === false) anyTriggerWarning = true;
        }
      }

      if (succeeded.length === 0 && failed.length > 0) {
        throw new Error(failed[0]);
      }

      // 접수 성공 후 미리보기 장바구니 비우기
      state.stagedPhotos = [];
      state.queuedSummary = {
        count: succeeded.length,
        failed: failed,
        anyTriggerWarning: anyTriggerWarning,
        sheetName: state.ctx.activeSheet || '',
        sectionTitle: sectionTitle
      };
      state.step = 'queued';
      renderModal();
      // [속도 핵심] 예약 트리거(20~50초 지연)를 기다리지 않고 keepalive 즉시 킥 (화면 꺼도 서버 실행 유지!)
      try {
        fetch(state.ctx.gasUrl, {
          method: 'POST',
          keepalive: true,
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'runOcrQueueNow' })
        }).then(() => fetchQueueStatus(true)).catch(() => {});
      } catch {}
      fetchQueueStatus(true);
    } catch (err) {
      state.step = 'error';
      state.errorMsg = err.message || '대기열 접수 중 오류가 발생했습니다.';
      renderModal();
    }
  }

  async function processInstantStagedPhoto(photo) {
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
    state.previewUrl = photo.previewUrl;
    state.loadingTitle = '제어실 모니터 숫자를 인식하고 있습니다...';
    state.loadingSub = '점검표 항목(U/V/W, BRG, VIB, 전류 등)과 1:1 매칭 중 (약 5~10초)';
    renderModal();

    try {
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
          mimeType: photo.mimeType,
          imageBase64: photo.base64,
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
      state.stagedPhotos = [];
      state.step = 'review';
      renderModal();
    } catch (err) {
      state.step = 'error';
      state.errorMsg = err.message || '사진 인식 중 오류가 발생했습니다.';
      renderModal();
    }
  }

  function renderQueueStatusBlock() {
    const snap = queueMonitor.snapshot || {};
    const allJobs = Array.isArray(state.queueJobs) ? state.queueJobs : [];
    const jobs = allJobs.slice(0, 4);
    const health = state.queueHealth || 'idle';

    const statusBadge = (j) => {
      const st = j.status;
      if (j.isStuck) return '<span class="px-1.5 py-0.5 rounded-md bg-rose-100 text-rose-700 text-[10px] font-black shrink-0">멈춤 의심</span>';
      if (st === '완료') return '<span class="px-1.5 py-0.5 rounded-md bg-emerald-100 text-emerald-700 text-[10px] font-black shrink-0">완료</span>';
      if (st === '처리중') return '<span class="px-1.5 py-0.5 rounded-md bg-blue-100 text-blue-700 text-[10px] font-black shrink-0 animate-pulse">처리중</span>';
      if (st === '재시도대기') return '<span class="px-1.5 py-0.5 rounded-md bg-orange-100 text-orange-700 text-[10px] font-black shrink-0">재시도</span>';
      if (st === '오류') return '<span class="px-1.5 py-0.5 rounded-md bg-rose-100 text-rose-700 text-[10px] font-black shrink-0">오류</span>';
      if (st === '취소됨') return '<span class="px-1.5 py-0.5 rounded-md bg-slate-200 text-slate-600 text-[10px] font-black shrink-0">취소</span>';
      return '<span class="px-1.5 py-0.5 rounded-md bg-amber-100 text-amber-800 text-[10px] font-black shrink-0">대기중</span>';
    };

    const healthPill = health === 'stalled'
      ? `<span class="px-1.5 py-0.5 rounded-full bg-rose-600 text-white text-[10px] font-black animate-pulse">멈춤 ${state.queueStuckCount || state.queuePendingCount}</span>`
      : state.queuePendingCount > 0
        ? `<span class="px-1.5 py-0.5 rounded-full bg-blue-600 text-white text-[10px] font-black">진행 ${state.queuePendingCount}</span>`
        : `<span class="px-1.5 py-0.5 rounded-full bg-emerald-100 text-emerald-700 text-[10px] font-black">정상</span>`;

    const listHtml = state.queueLoading && jobs.length === 0
      ? `<div class="text-[11px] text-slate-400 font-medium py-3 text-center">처리 현황 불러오는 중...</div>`
      : jobs.length === 0
        ? `<div class="text-[11px] text-slate-400 font-medium py-2.5 text-center">아직 백그라운드 접수 내역이 없습니다.</div>`
        : `<div id="pi-ocr-queue-mini-scroll" class="divide-y divide-slate-100 max-h-36 overflow-y-auto">
            ${jobs.map((j) => `
              <div class="py-1.5 flex items-start justify-between gap-2">
                <div class="min-w-0 flex-1">
                  <div class="flex items-center gap-1.5">
                    ${statusBadge(j)}
                    <span class="text-[11px] font-extrabold text-slate-800 truncate">${escapeHtml(j.sheetName || '-')}</span>
                    <span class="text-[10px] text-slate-400 font-semibold shrink-0">${escapeHtml(j.createdAt || '')}</span>
                  </div>
                  <p class="text-[10px] text-slate-500 font-medium mt-0.5 leading-snug break-all">${escapeHtml(j.summary || '')}</p>
                </div>
              </div>
            `).join('')}
          </div>`;

    const moreHint = allJobs.length > jobs.length
      ? `<div class="text-[10px] text-slate-500 font-semibold text-center pt-1">외 ${allJobs.length - jobs.length}건 더 있음 · [전체 현황 창]에서 모두 확인</div>`
      : '';

    return `
      <div class="rounded-2xl ${health === 'stalled' ? 'bg-rose-50/70 border-rose-200' : 'bg-slate-50 border-slate-200/80'} border p-3 space-y-2">
        <div class="flex items-center justify-between gap-1.5 flex-wrap">
          <div class="flex items-center gap-1.5 min-w-0">
            <span class="text-[11px] font-black text-slate-700">📋 최근 백그라운드 현황</span>
            ${healthPill}
          </div>
          <div class="flex items-center gap-1 shrink-0">
            ${state.queuePendingCount > 0 ? `
              <button type="button" id="pi-ocr-run-now" ${state.queueRunningNow ? 'disabled' : ''}
                class="px-2 py-1 rounded-lg ${health === 'stalled' ? 'bg-rose-600 hover:bg-rose-700 text-white' : 'bg-blue-50 hover:bg-blue-100 text-blue-700'} text-[10px] font-extrabold disabled:opacity-50">
                ${state.queueRunningNow ? '실행 중...' : (health === 'stalled' ? '🔄 다시 시작' : '⚡ 지금 처리')}
              </button>` : ''}
            <button type="button" id="pi-ocr-open-monitor"
              class="px-2 py-1 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-[10px] font-extrabold">
              전체 현황 창 (${allJobs.length || 0})
            </button>
          </div>
        </div>
        ${health === 'stalled' ? `<p class="text-[10px] font-bold text-rose-700 leading-snug">⚠️ 대기/처리중 항목이 멈춘 것으로 보입니다. [전체 현황 창]에서 상태를 확인하거나 [다시 시작]을 눌러주세요.</p>` : ''}
        ${listHtml}
        ${moreHint}
      </div>`;
  }

  function renderOverlays() {
    const overlayRoot = document.getElementById('pi-ocr-overlay-root');
    if (!overlayRoot) return;
    if (!state.open || state.step !== 'select') {
      overlayRoot.innerHTML = '';
      return;
    }

    let html = '';

    // 1. 썸네일 확대 보기 라이트박스 (100% 불투명 다크 배경 + 좌우 스와이프/화살표 + 간결한 삭제/확인 버튼)
    if (state.zoomPhotoIndex >= 0 && state.stagedPhotos[state.zoomPhotoIndex]) {
      const idx = state.zoomPhotoIndex;
      const total = state.stagedPhotos.length;
      const p = state.stagedPhotos[idx];
      const hasPrev = idx > 0;
      const hasNext = idx < total - 1;
      const arrowBtnStyle = (enabled) => `position:absolute;top:50%;transform:translateY(-50%);z-index:10;width:44px;height:44px;border-radius:9999px;display:flex;align-items:center;justify-content:center;font-size:26px;font-weight:700;line-height:1;background-color:rgba(148,163,184,${enabled ? '0.32' : '0.12'});color:rgba(255,255,255,${enabled ? '0.92' : '0.28'});border:1px solid rgba(255,255,255,${enabled ? '0.22' : '0.08'});cursor:${enabled ? 'pointer' : 'default'};user-select:none;`;

      const arrowsHtml = total > 1 ? `
        <button type="button" id="pi-ocr-zoom-prev" ${hasPrev ? '' : 'disabled'} aria-label="이전 사진"
          style="${arrowBtnStyle(hasPrev)}left:6px;">‹</button>
        <button type="button" id="pi-ocr-zoom-next" ${hasNext ? '' : 'disabled'} aria-label="다음 사진"
          style="${arrowBtnStyle(hasNext)}right:6px;">›</button>
      ` : '';

      const dotsHtml = total > 1 ? `
        <div style="display:flex;align-items:center;justify-content:center;gap:6px;padding-bottom:10px;flex-shrink:0;">
          ${state.stagedPhotos.map((_, dIdx) => `
            <span style="width:${dIdx === idx ? '18px' : '6px'};height:6px;border-radius:9999px;background-color:${dIdx === idx ? '#ffffff' : 'rgba(148,163,184,0.45)'};transition:all 0.2s;"></span>
          `).join('')}
        </div>` : '';

      html += `
        <div id="pi-ocr-zoom-overlay"
          style="position:fixed;inset:0;z-index:20020;background-color:#020617;display:flex;flex-direction:column;padding:calc(16px + env(safe-area-inset-top, 0px)) 16px calc(18px + env(safe-area-inset-bottom, 0px));">
          <div class="flex items-center justify-between gap-3 pb-3 border-b border-slate-800 shrink-0" style="color:#ffffff;">
            <div class="min-w-0">
              <div class="text-sm font-black truncate">사진 확인 (${idx + 1} / ${total})</div>
              <div class="text-[11px] text-slate-300 truncate">${escapeHtml(p.name)} · ${p.sizeKb}KB</div>
            </div>
            <button type="button" id="pi-ocr-zoom-close"
              class="px-3.5 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-600 text-white text-xs font-extrabold shrink-0">닫기</button>
          </div>
          <div id="pi-ocr-zoom-stage"
            style="position:relative;flex:1;min-height:0;display:flex;align-items:center;justify-content:center;overflow:hidden;padding:12px 0;touch-action:pan-y;">
            ${arrowsHtml}
            <img src="${p.previewUrl}" alt="확대 사진" draggable="false"
              style="max-width:100%;max-height:100%;border-radius:12px;object-fit:contain;user-select:none;-webkit-user-drag:none;" />
          </div>
          ${dotsHtml}
          <div class="pt-3 border-t border-slate-800 grid grid-cols-2 gap-2.5 max-w-sm w-full mx-auto shrink-0">
            <button type="button" id="pi-ocr-zoom-delete"
              class="py-3 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-sm font-black active:scale-95 transition-all">
              삭제
            </button>
            <button type="button" id="pi-ocr-zoom-ok"
              class="py-3 rounded-xl bg-white hover:bg-slate-100 text-slate-900 text-sm font-black active:scale-95 transition-all">
              확인
            </button>
          </div>
        </div>`;
    }

    // 2. 최종 업로드 확인 팝업 (불투명 어두운 배경)
    if (state.confirmOpen && state.stagedPhotos.length > 0) {
      const isQueue = state.mode === 'queue';
      const ctx = state.ctx || {};
      const thumbsHtml = state.stagedPhotos.map((p, idx) => `
        <div class="relative w-16 h-12 rounded-lg overflow-hidden border border-slate-200 shrink-0 bg-slate-100">
          <img src="${p.previewUrl}" alt="사진 ${idx + 1}" class="w-full h-full object-cover" />
          <span class="absolute bottom-0.5 left-0.5 px-1 rounded bg-slate-900 text-white text-[9px] font-black">${idx + 1}</span>
        </div>`).join('');

      html += `
        <div id="pi-ocr-confirm-overlay"
          style="position:fixed;inset:0;z-index:20010;background-color:rgba(15,23,42,0.78);display:flex;align-items:center;justify-content:center;padding:16px;">
          <div class="w-full max-w-sm bg-white rounded-2xl border border-slate-200 shadow-2xl overflow-hidden">
            <div class="px-4 py-3 bg-slate-900 text-white">
              <h4 class="text-sm font-black">${isQueue ? '📤 최종 업로드 확인' : '🔍 AI 분석 시작 확인'}</h4>
            </div>
            <div class="p-4 space-y-3">
              <div class="flex items-center gap-1.5 overflow-x-auto pb-1">
                ${thumbsHtml}
              </div>
              <div class="rounded-xl bg-slate-50 border border-slate-200 p-3 text-xs space-y-1.5">
                <div class="flex justify-between gap-2">
                  <span class="text-slate-500 font-semibold">대상 시트</span>
                  <span class="text-slate-900 font-black truncate">${escapeHtml(ctx.activeSheet || '-')}</span>
                </div>
                <div class="flex justify-between gap-2">
                  <span class="text-slate-500 font-semibold">대상 블록</span>
                  <span class="text-slate-800 font-bold truncate">${escapeHtml(getScopeDisplayName())}</span>
                </div>
                <div class="flex justify-between gap-2">
                  <span class="text-slate-500 font-semibold">올릴 사진</span>
                  <span class="text-blue-700 font-black">총 ${state.stagedPhotos.length}장</span>
                </div>
                ${isQueue ? `
                  <div class="flex justify-between gap-2">
                    <span class="text-slate-500 font-semibold">입력 규칙</span>
                    <span class="text-slate-800 font-bold">${state.overwriteExisting ? '기존값 덮어쓰기' : '빈칸만 자동입력'}</span>
                  </div>` : ''}
              </div>
              <p class="text-xs font-bold text-slate-700 text-center">
                ${isQueue
                  ? `선택한 사진 <strong>${state.stagedPhotos.length}장</strong>을 서버에 올리시겠습니까?`
                  : '이 사진으로 AI 숫자 분석을 시작할까요?'}
              </p>
              <div class="grid grid-cols-2 gap-2 pt-1">
                <button type="button" id="pi-ocr-confirm-cancel"
                  class="py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-extrabold">
                  취소 (다시 확인)
                </button>
                <button type="button" id="pi-ocr-confirm-ok"
                  class="py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs font-black shadow-md shadow-blue-500/20">
                  ${isQueue ? '네, 지금 올리기' : '네, 분석 시작'}
                </button>
              </div>
            </div>
          </div>
        </div>`;
    }

    overlayRoot.innerHTML = html;
    bindOverlayHandlers(overlayRoot);
  }

  function bindOverlayHandlers(modal) {
    const zoomClose = modal.querySelector('#pi-ocr-zoom-close');
    const zoomOk = modal.querySelector('#pi-ocr-zoom-ok');
    const zoomDelete = modal.querySelector('#pi-ocr-zoom-delete');
    const zoomPrev = modal.querySelector('#pi-ocr-zoom-prev');
    const zoomNext = modal.querySelector('#pi-ocr-zoom-next');
    const zoomStage = modal.querySelector('#pi-ocr-zoom-stage');

    if (zoomClose) {
      zoomClose.addEventListener('click', () => closeZoomOverlay(false));
    }
    if (zoomOk) {
      zoomOk.addEventListener('click', () => closeZoomOverlay(false));
    }
    if (zoomPrev) {
      zoomPrev.addEventListener('click', () => {
        if (state.zoomPhotoIndex > 0) {
          state.zoomPhotoIndex--;
          renderOverlays();
        }
      });
    }
    if (zoomNext) {
      zoomNext.addEventListener('click', () => {
        if (state.zoomPhotoIndex < state.stagedPhotos.length - 1) {
          state.zoomPhotoIndex++;
          renderOverlays();
        }
      });
    }
    if (zoomStage && state.stagedPhotos.length > 1) {
      let touchStartX = 0;
      let touchStartY = 0;
      zoomStage.addEventListener('touchstart', (e) => {
        if (e.touches && e.touches.length === 1) {
          touchStartX = e.touches[0].clientX;
          touchStartY = e.touches[0].clientY;
        }
      }, { passive: true });
      zoomStage.addEventListener('touchend', (e) => {
        if (!e.changedTouches || e.changedTouches.length !== 1) return;
        const dx = e.changedTouches[0].clientX - touchStartX;
        const dy = e.changedTouches[0].clientY - touchStartY;
        if (Math.abs(dx) >= 40 && Math.abs(dx) > Math.abs(dy) * 1.2) {
          if (dx < 0 && state.zoomPhotoIndex < state.stagedPhotos.length - 1) {
            state.zoomPhotoIndex++;
            renderOverlays();
          } else if (dx > 0 && state.zoomPhotoIndex > 0) {
            state.zoomPhotoIndex--;
            renderOverlays();
          }
        }
      }, { passive: true });
    }
    if (zoomDelete) {
      zoomDelete.addEventListener('click', () => {
        if (state.zoomPhotoIndex >= 0) {
          state.stagedPhotos.splice(state.zoomPhotoIndex, 1);
          if (state.stagedPhotos.length === 0) {
            closeZoomOverlay(false);
            return;
          } else if (state.zoomPhotoIndex >= state.stagedPhotos.length) {
            state.zoomPhotoIndex = state.stagedPhotos.length - 1;
          }
          renderModal();
        }
      });
    }

    const confirmCancel = modal.querySelector('#pi-ocr-confirm-cancel');
    const confirmOk = modal.querySelector('#pi-ocr-confirm-ok');
    if (confirmCancel) {
      confirmCancel.addEventListener('click', () => closeConfirmOverlay(false));
    }
    if (confirmOk) {
      confirmOk.addEventListener('click', () => {
        submitConfirmedPhotos();
      });
    }
  }

  function bindQueueStatusHandlers(modal) {
    const refBtn = modal.querySelector('#pi-ocr-queue-refresh');
    if (refBtn) {
      refBtn.addEventListener('click', () => {
        fetchQueueStatus(false);
        if (state.ctx && typeof state.ctx.onQueueRefresh === 'function') {
          state.ctx.onQueueRefresh();
        }
      });
    }
    const runBtn = modal.querySelector('#pi-ocr-run-now');
    if (runBtn) {
      runBtn.addEventListener('click', () => triggerRunQueueNow(state.queueHealth === 'stalled'));
    }
    const openMonBtn = modal.querySelector('#pi-ocr-open-monitor');
    if (openMonBtn) {
      openMonBtn.addEventListener('click', () => {
        openPreventiveOcrQueueMonitor(state.ctx || {});
      });
    }
  }

  function renderModal() {
    const modal = document.getElementById('pi-ocr-modal');
    if (!modal) return;
    const ctx = state.ctx || {};
    const sections = getUniqueSections();
    const currentScope = getCurrentScope();
    const targetCount = getTargetItems().length;

    const headerHtml = `
      <div class="px-5 py-3.5 border-b border-slate-200 bg-slate-900 text-white flex items-center justify-between gap-2">
        <div class="min-w-0">
          <h3 class="text-sm md:text-base font-black truncate">📷 제어실 모니터 사진 자동입력</h3>
          <p class="text-[11px] text-slate-300 font-medium truncate mt-0.5">${escapeHtml(ctx.activeSheet || '예방점검')} · ${state.mode === 'queue' ? '사진 확인 후 올리면 서버가 자동 입력' : '사진 확인 후 AI 인식 및 검수'}</p>
        </div>
        <button type="button" id="pi-ocr-close-x" ${state.step === 'loading' ? 'disabled' : ''}
          class="w-8 h-8 rounded-full bg-white/15 hover:bg-white/25 text-white font-bold shrink-0 disabled:opacity-40">✕</button>
      </div>`;

    if (state.step === 'select') {
      const isQueue = state.mode === 'queue';
      const stagedCount = state.stagedPhotos.length;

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

      const allItems = Array.isArray(ctx.items) ? ctx.items : [];
      const sectionOptions = [`<option value="ALL" ${currentScope === 'ALL' ? 'selected' : ''}>전체 (${sections.length}개 블록 · 총 ${allItems.length}개 항목)</option>`]
        .concat(sections.map((s, idx) => {
          const cnt = allItems.filter((it) => (it.sectionTitle || it.blockTitle) === s).length;
          return `<option value="${escapeHtml(s)}" ${currentScope === s ? 'selected' : ''}>${idx + 1}. ${escapeHtml(s)} (${cnt}개 항목)</option>`;
        }))
        .join('');

      const stagedTrayHtml = state.stagingBusy
        ? `<div class="rounded-2xl border-2 border-dashed border-blue-300 bg-blue-50/50 p-4 text-center space-y-2">
            <div class="w-6 h-6 border-3 border-blue-200 border-t-blue-600 rounded-full animate-spin mx-auto"></div>
            <p class="text-xs font-bold text-blue-800">사진 미리보기 준비 중...</p>
          </div>`
        : stagedCount > 0
          ? `<div class="rounded-2xl border-2 border-blue-200 bg-blue-50/40 p-3 space-y-2.5">
              <div class="flex items-center justify-between gap-2">
                <div class="flex items-center gap-1.5">
                  <span class="text-xs font-black text-blue-900">📸 첨부된 사진 미리보기 (${stagedCount}장)</span>
                  <span class="text-[10px] font-semibold text-slate-500">· 사진 눌러 크게 보기</span>
                </div>
                <button type="button" id="pi-ocr-clear-staged"
                  class="text-[11px] font-bold text-rose-600 hover:text-rose-700 px-2 py-0.5 rounded-lg hover:bg-rose-50">
                  전체 삭제
                </button>
              </div>
              <div class="grid grid-cols-2 sm:grid-cols-3 gap-2">
                ${state.stagedPhotos.map((p, idx) => `
                  <div class="relative group rounded-xl overflow-hidden border border-slate-200 bg-white shadow-sm">
                    <button type="button" data-ocr-zoom="${idx}" class="block w-full text-left focus:outline-none">
                      <img src="${p.previewUrl}" alt="첨부 사진 ${idx + 1}" class="w-full h-24 object-cover bg-slate-100" />
                      <div class="px-2 py-1 flex items-center justify-between gap-1 bg-white">
                        <span class="text-[10px] font-extrabold text-slate-700 truncate">${idx + 1}. ${escapeHtml(p.name)}</span>
                        <span class="text-[9px] font-bold text-blue-600 shrink-0">확대</span>
                      </div>
                    </button>
                    <button type="button" data-ocr-del="${idx}" title="이 사진 삭제"
                      class="absolute top-1.5 right-1.5 w-6 h-6 rounded-full bg-rose-600/90 hover:bg-rose-700 text-white text-xs font-black flex items-center justify-center shadow">
                      ✕
                    </button>
                  </div>
                `).join('')}
              </div>
            </div>`
          : '';

      modal.innerHTML = `
        ${headerHtml}
        <div class="p-4 md:p-5 space-y-3.5">
          <!-- 입력 방식 선택 탭 -->
          <div class="grid grid-cols-2 gap-1.5 p-1 rounded-2xl bg-slate-100 border border-slate-200/80">
            <button type="button" data-ocr-mode="queue"
              class="py-2 px-2.5 rounded-xl text-xs font-black transition-all ${isQueue
                ? 'bg-slate-900 text-white shadow-sm'
                : 'text-slate-600 hover:text-slate-900'}">
              ⚡ 올리고 바로 닫기
            </button>
            <button type="button" data-ocr-mode="instant"
              class="py-2 px-2.5 rounded-xl text-xs font-black transition-all ${!isQueue
                ? 'bg-slate-900 text-white shadow-sm'
                : 'text-slate-600 hover:text-slate-900'}">
              👀 바로 분석 후 검수
            </button>
          </div>

          ${isQueue ? `
            <div class="rounded-xl bg-blue-50/80 border border-blue-200/80 px-3 py-2 text-[11px] font-semibold text-blue-900 leading-relaxed">
              사진을 찍거나 고르면 <strong>먼저 미리보기에 담깁니다.</strong> 잘못 찍은 사진은 삭제하고, 최종 확인 후 올리시면 폰을 꺼도 자동 입력됩니다.
            </div>` : ''}

          <div>
            <label class="block text-[11px] font-extrabold text-slate-500 mb-1.5">1. 매칭할 점검표 블록 선택</label>
            <select id="pi-ocr-block-select"
              class="w-full px-3 py-2.5 rounded-xl bg-slate-50 border border-slate-200 text-xs md:text-sm font-bold text-slate-800 focus:outline-none focus:border-blue-500">
              ${sectionOptions}
            </select>
            <p class="text-[11px] text-slate-400 font-medium mt-1">
              현재 대상: <strong class="text-slate-600">${currentScope === 'ALL' ? `${sections.length}개 블록 · ` : ''}${targetCount}개 항목</strong>${targetCount > 200 ? ' (블록을 좁히면 더 빠르고 정확합니다!)' : ''}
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

          ${isQueue ? `
            <label class="flex items-center gap-2 px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 cursor-pointer select-none">
              <input type="checkbox" id="pi-ocr-keep-existing" ${!state.overwriteExisting ? 'checked' : ''} class="w-4 h-4 accent-blue-600 shrink-0" />
              <span class="text-xs font-bold text-slate-700">이미 입력된 칸은 유지하고 빈칸만 자동 입력</span>
            </label>` : ''}

          <div class="pt-0.5 space-y-2.5">
            <label class="block text-[11px] font-extrabold text-slate-500">3. 제어실 모니터 사진 촬영 / 선택 (미리보기 확인 후 전송)</label>

            ${stagedTrayHtml}

            <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <button type="button" id="pi-ocr-btn-camera" ${state.stagingBusy ? 'disabled' : ''}
                class="py-3 px-4 rounded-2xl ${stagedCount > 0 ? 'bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-200' : 'bg-blue-600 hover:bg-blue-700 text-white shadow-md shadow-blue-500/20'} text-xs md:text-sm font-black flex items-center justify-center gap-2 active:scale-95 transition-all disabled:opacity-50">
                <span>${stagedCount > 0 ? (isQueue ? '📷 1장 더 찍기' : '📷 다시 찍기') : '📷 카메라로 찍기'}</span>
              </button>
              <button type="button" id="pi-ocr-btn-gallery" ${state.stagingBusy ? 'disabled' : ''}
                class="py-3 px-4 rounded-2xl bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-200 text-xs md:text-sm font-extrabold flex items-center justify-center gap-2 active:scale-95 transition-all disabled:opacity-50">
                <span>${stagedCount > 0 ? (isQueue ? '🖼️ 앨범에서 추가' : '🖼️ 다른 사진 선택') : (isQueue ? '🖼️ 앨범 선택 (여러 장)' : '🖼️ 사진 / 앨범 선택')}</span>
              </button>
            </div>

            ${stagedCount > 0 ? `
              <button type="button" id="pi-ocr-submit-staged" ${state.stagingBusy ? 'disabled' : ''}
                class="w-full py-3.5 px-4 rounded-2xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-black shadow-lg shadow-blue-500/25 flex items-center justify-center gap-2 active:scale-[0.99] transition-all disabled:opacity-50">
                <span>${isQueue ? `✅ 최종 확인 · ${stagedCount}장 서버에 올리기` : '✅ 최종 확인 · 이 사진으로 AI 분석 시작'}</span>
              </button>` : ''}
          </div>

          <div id="pi-ocr-queue-block-wrap">${renderQueueStatusBlock()}</div>
        </div>`;

      modal.querySelector('#pi-ocr-close-x').addEventListener('click', tryCloseModal);
      modal.querySelectorAll('[data-ocr-mode]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const nextMode = btn.getAttribute('data-ocr-mode');
          state.mode = nextMode;
          if (nextMode === 'instant' && state.stagedPhotos.length > 1) {
            state.stagedPhotos = [state.stagedPhotos[0]];
          }
          savePreferredMode(state.mode);
          renderModal();
        });
      });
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
      const keepChk = modal.querySelector('#pi-ocr-keep-existing');
      if (keepChk) {
        keepChk.addEventListener('change', () => {
          state.overwriteExisting = !keepChk.checked;
        });
      }
      modal.querySelectorAll('[data-ocr-del]').forEach((btn) => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const idx = Number(btn.getAttribute('data-ocr-del'));
          if (!isNaN(idx)) {
            state.stagedPhotos.splice(idx, 1);
            renderModal();
          }
        });
      });
      modal.querySelectorAll('[data-ocr-zoom]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const idx = Number(btn.getAttribute('data-ocr-zoom'));
          if (!isNaN(idx)) {
            openZoomAt(idx);
          }
        });
      });
      const clearBtn = modal.querySelector('#pi-ocr-clear-staged');
      if (clearBtn) {
        clearBtn.addEventListener('click', () => {
          state.stagedPhotos = [];
          renderModal();
        });
      }
      modal.querySelector('#pi-ocr-btn-camera').addEventListener('click', () => {
        document.getElementById('pi-ocr-file-camera').click();
      });
      modal.querySelector('#pi-ocr-btn-gallery').addEventListener('click', () => {
        const inputId = isQueue ? 'pi-ocr-file-gallery-multi' : 'pi-ocr-file-gallery-single';
        document.getElementById(inputId).click();
      });
      const submitBtn = modal.querySelector('#pi-ocr-submit-staged');
      if (submitBtn) {
        submitBtn.addEventListener('click', () => openConfirmOverlay());
      }
      bindQueueStatusHandlers(modal);
      renderOverlays();
      return;
    }

    renderOverlays();

    if (state.step === 'loading') {
      modal.innerHTML = `
        ${headerHtml}
        <div class="p-6 md:p-8 text-center space-y-4">
          ${state.previewUrl ? `<img src="${state.previewUrl}" alt="업로드 사진" class="max-h-44 mx-auto rounded-xl border border-slate-200 shadow-sm object-contain" />` : ''}
          <div class="w-10 h-10 border-4 border-blue-100 border-t-blue-600 rounded-full animate-spin mx-auto"></div>
          <div>
            <p class="text-sm font-black text-slate-800">${escapeHtml(state.loadingTitle || '처리 중...')}</p>
            <p class="text-xs text-slate-400 mt-1">${escapeHtml(state.loadingSub || '')}</p>
          </div>
        </div>`;
      return;
    }

    if (state.step === 'queued') {
      const qs = state.queuedSummary || { count: 1, failed: [], anyTriggerWarning: false };
      modal.innerHTML = `
        ${headerHtml}
        <div class="p-5 space-y-4">
          <div class="text-center space-y-2 py-2">
            <div class="w-12 h-12 rounded-2xl bg-emerald-100 text-emerald-600 font-black text-xl flex items-center justify-center mx-auto">✓</div>
            <h4 class="text-base font-black text-slate-900">${qs.count}장 서버 접수 완료!</h4>
            <p class="text-xs font-semibold text-slate-600 leading-relaxed">
              이제 <strong>폰 화면을 끄거나 웹을 닫으셔도</strong><br/>
              구글 서버가 알아서 인식해 <strong>[${escapeHtml(qs.sheetName)}]</strong> 시트에 자동 입력합니다.
            </p>
            ${qs.anyTriggerWarning ? `
              <p class="text-[11px] font-bold text-amber-700 bg-amber-50 border border-amber-200 rounded-xl p-2.5">
                자동 예약 트리거 등록이 제한되어 있습니다. 아래 [⚡ 지금 처리] 버튼을 누르시거나 Apps Script 권한을 확인해 주세요.
              </p>` : ''}
            ${qs.failed && qs.failed.length > 0 ? `
              <p class="text-[11px] font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-xl p-2.5">
                일부 실패: ${escapeHtml(qs.failed.join(', '))}
              </p>` : ''}
          </div>

          <div id="pi-ocr-queue-block-wrap">${renderQueueStatusBlock()}</div>

          <div class="grid grid-cols-2 gap-2 pt-1">
            <button type="button" id="pi-ocr-add-more"
              class="py-2.5 px-4 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-extrabold">
              + 사진 더 올리기
            </button>
            <button type="button" id="pi-ocr-done-close"
              class="py-2.5 px-4 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-black">
              닫기 (폰 꺼도 됨)
            </button>
          </div>
        </div>`;

      modal.querySelector('#pi-ocr-close-x').addEventListener('click', closeModal);
      modal.querySelector('#pi-ocr-add-more').addEventListener('click', () => {
        state.step = 'select';
        renderModal();
      });
      modal.querySelector('#pi-ocr-done-close').addEventListener('click', closeModal);
      bindQueueStatusHandlers(modal);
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
            <button type="button" id="pi-ocr-retry" class="px-4 py-2.5 rounded-xl bg-blue-600 text-white text-xs font-extrabold hover:bg-blue-700">이전으로 (사진 유지)</button>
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

  function tryCloseModal() {
    if (state.step === 'select' && state.stagedPhotos.length > 0) {
      if (!confirm(`아직 올리지 않은 사진 ${state.stagedPhotos.length}장이 있습니다. 창을 닫을까요?`)) {
        return;
      }
    }
    closeModal();
  }

  function closeModal(opts) {
    const fromPopstate = Boolean(opts && opts.fromPopstate === true);
    state.open = false;
    state.confirmOpen = false;
    state.zoomPhotoIndex = -1;
    const backdrop = document.getElementById('pi-ocr-backdrop');
    if (backdrop) backdrop.classList.remove('open');
    const overlayRoot = document.getElementById('pi-ocr-overlay-root');
    if (overlayRoot) overlayRoot.innerHTML = '';

    // 버튼(✕/닫기)으로 닫았을 때 쌓아둔 #ocr-* 히스토리를 깔끔하게 정리
    if (!fromPopstate && historyStackDepth > 0) {
      popOcrHash(historyStackDepth);
    } else if (fromPopstate) {
      historyStackDepth = 0;
    }
  }

  function openPreventivePhotoOcr(ctx) {
    ensureDOM();
    if (ctx && typeof ctx.onBadgeUpdate === 'function') {
      lastQueueBadgeCallback = ctx.onBadgeUpdate;
    }
    const wasAlreadyOpen = state.open;
    state = {
      open: true,
      mode: readPreferredMode(),
      step: 'select',
      stoppedPolicy: 'numbers',
      overwriteExisting: false,
      selectedBlock: 'CURRENT',
      stagedPhotos: [],
      stagingBusy: false,
      confirmOpen: false,
      zoomPhotoIndex: -1,
      previewUrl: '',
      loadingTitle: '',
      loadingSub: '',
      queuedSummary: null,
      queueJobs: queueMonitor.snapshot.jobs || [],
      queuePendingCount: queueMonitor.snapshot.pendingCount || 0,
      queueHealth: queueMonitor.snapshot.queueHealth || 'idle',
      queueStuckCount: queueMonitor.snapshot.stuckCount || 0,
      queueLoading: true,
      queueRunningNow: false,
      result: null,
      checkedMap: {},
      editedValues: {},
      errorMsg: '',
      needApiKey: false,
      ctx: ctx || {}
    };
    const backdrop = document.getElementById('pi-ocr-backdrop');
    backdrop.classList.add('open');
    if (!wasAlreadyOpen && historyStackDepth === 0) {
      pushOcrHash('#ocr-modal');
    }
    renderModal();
    fetchQueueStatus(false);
  }

  /* =========================================================================
   * 전용 백그라운드 처리 현황 모니터 창 (전체 목록 + 워커 생사 진단 + 멈춤 복구)
   * ========================================================================= */
  function ensureQueueMonitorDOM() {
    ensurePopstateBound();
    if (document.getElementById('pi-qmon-backdrop')) return;
    const style = document.createElement('style');
    style.textContent = `
      #pi-qmon-backdrop {
        position: fixed;
        inset: 0;
        z-index: 10055;
        background: rgba(15, 23, 42, 0.62);
        -webkit-backdrop-filter: blur(5px);
        backdrop-filter: blur(5px);
        display: none;
        align-items: flex-start;
        justify-content: center;
        padding: calc(14px + env(safe-area-inset-top, 0px)) 12px calc(18px + env(safe-area-inset-bottom, 0px));
        overflow-y: auto;
        font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, sans-serif;
      }
      #pi-qmon-backdrop.open { display: flex; }
      #pi-qmon-modal {
        position: relative;
        width: 100%;
        max-width: 720px;
        background: #ffffff;
        border-radius: 22px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 25px 60px -12px rgba(15, 23, 42, 0.4);
        overflow: hidden;
      }
    `;
    document.head.appendChild(style);

    const backdrop = document.createElement('div');
    backdrop.id = 'pi-qmon-backdrop';
    backdrop.innerHTML = `<div id="pi-qmon-modal" role="dialog" aria-modal="true" aria-label="백그라운드 처리 현황"></div>`;
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) {
        closeQueueMonitor();
      }
    });
    document.body.appendChild(backdrop);

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && queueMonitor.open) {
        closeQueueMonitor();
      }
    });
  }

  function clearQueueMonitorPoll() {
    if (queueMonitor.pollTimer) {
      clearTimeout(queueMonitor.pollTimer);
      queueMonitor.pollTimer = null;
    }
  }

  function scheduleQueueMonitorPoll() {
    clearQueueMonitorPoll();
    if (!queueMonitor.open) return;
    const snap = queueMonitor.snapshot;
    const allowPoll = !queueMonitor.busyAction || queueMonitor.busyAction === 'run';
    if (snap && (snap.pendingCount > 0 || queueMonitor.busyAction === 'run') && allowPoll) {
      queueMonitor.pollTimer = setTimeout(() => {
        if (queueMonitor.open && (!queueMonitor.busyAction || queueMonitor.busyAction === 'run')) {
          fetchQueueStatus(true);
        }
      }, 5000);
    }
  }

  async function postQueueMonitorAction(actionBody, busyKey, okMsg) {
    const ctx = queueMonitor.ctx || state.ctx || {};
    if (!ctx.gasUrl || queueMonitor.busyAction) return;
    queueMonitor.busyAction = busyKey;
    queueMonitor.notice = '';
    renderQueueMonitor();
    try {
      const res = await fetch(ctx.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(actionBody)
      });
      const data = await res.json();
      if (data && data.success) {
        applyQueueSnapshot(data);
        queueMonitor.notice = okMsg;
        queueMonitor.noticeType = 'ok';
      } else {
        queueMonitor.notice = (data && data.error) || '요청 처리에 실패했습니다. (최신 WebApp.gs 배포 여부를 확인해 주세요)';
        queueMonitor.noticeType = 'err';
      }
    } catch {
      queueMonitor.notice = '서버 요청 중 통신 오류가 발생했습니다.';
      queueMonitor.noticeType = 'err';
    } finally {
      queueMonitor.busyAction = '';
      renderQueueMonitor();
      scheduleQueueMonitorPoll();
    }
  }

  function renderQueueMonitor() {
    const modal = document.getElementById('pi-qmon-modal');
    if (!modal || !queueMonitor.open) return;

    const snap = queueMonitor.snapshot;
    const jobs = Array.isArray(snap.jobs) ? snap.jobs : [];
    const busy = Boolean(queueMonitor.busyAction);
    const isBusyRun = queueMonitor.busyAction === 'run';

    // 필터링
    const filteredJobs = jobs.filter((j) => {
      const st = j.status;
      if (queueMonitor.filter === 'active') return st === '대기중' || st === '처리중' || st === '재시도대기';
      if (queueMonitor.filter === 'done') return st === '완료';
      if (queueMonitor.filter === 'error') return st === '오류' || st === '취소됨';
      return true;
    });

    // 상단 서버 상태 진단 배너
    let bannerHtml = '';
    if (queueMonitor.loading && jobs.length === 0) {
      bannerHtml = `
        <div class="rounded-2xl bg-slate-50 border border-slate-200 p-4 flex items-center gap-3">
          <div class="w-5 h-5 border-2 border-blue-200 border-t-blue-600 rounded-full animate-spin shrink-0"></div>
          <div class="text-xs font-bold text-slate-600">구글 서버 워커 상태와 전체 대기열을 조회하고 있습니다...</div>
        </div>`;
    } else if (snap.queueHealth === 'running') {
      const workerElapsed = snap.workerStartedAtMs ? formatElapsedKorean(snap.workerStartedAtMs, snap.serverNowMs) : '';
      bannerHtml = `
        <div class="rounded-2xl bg-blue-50 border border-blue-200 p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div class="flex items-start gap-2.5 min-w-0">
            <span class="w-2.5 h-2.5 rounded-full bg-blue-600 animate-ping mt-1 shrink-0"></span>
            <div class="min-w-0">
              <div class="text-xs md:text-sm font-black text-blue-900">🟢 서버가 지금 정상 처리 중입니다 (${snap.pendingCount}건 남음)</div>
              <p class="text-[11px] font-semibold text-blue-700 mt-0.5 leading-relaxed">
                구글 서버 워커가 실행 중입니다${workerElapsed ? ` (${workerElapsed})` : ''}. 창을 닫거나 폰을 꺼도 계속 자동 입력됩니다.
              </p>
            </div>
          </div>
          <span class="px-2.5 py-1 rounded-lg bg-white/80 border border-blue-200 text-[10px] font-extrabold text-blue-700 shrink-0 self-start sm:self-center">5초마다 자동 갱신</span>
        </div>`;
    } else if (snap.queueHealth === 'scheduled') {
      bannerHtml = `
        <div class="rounded-2xl bg-indigo-50 border border-indigo-200 p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
          <div class="flex items-start gap-2.5 min-w-0">
            <span class="w-2.5 h-2.5 rounded-full bg-indigo-500 animate-pulse mt-1 shrink-0"></span>
            <div class="min-w-0">
              <div class="text-xs md:text-sm font-black text-indigo-900">🔵 자동 시작 예약됨 (대기 ${snap.pendingCount}건)</div>
              <p class="text-[11px] font-semibold text-indigo-700 mt-0.5 leading-relaxed">
                잠시 후 구글 서버 워커가 자동으로 실행됩니다. 기다리지 않고 바로 돌리려면 우측 버튼을 눌러주세요.
              </p>
            </div>
          </div>
          <button type="button" id="pi-qmon-run-btn" ${busy ? 'disabled' : ''}
            class="px-3 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-black shadow-sm shrink-0 disabled:opacity-50 active:scale-95">
            ${isBusyRun ? '실행 중...' : '⚡ 지금 바로 처리'}
          </button>
        </div>`;
    } else if (snap.queueHealth === 'stalled') {
      const reasonMsg = snap.processingCount > 0
        ? `처리 중 멈춘 항목(${snap.processingCount}건)이 감지되었습니다. 아래 버튼을 누르면 멈춘 항목을 복구해 이어서 처리합니다.`
        : snap.triggerDelayed
          ? '자동 실행 예약이 2분 이상 지연되고 있습니다. 아래 버튼으로 즉시 다시 시작해 주세요.'
          : '대기 중인 항목이 있지만 예약된 서버 워커가 없습니다. 아래 버튼으로 다시 시작해 주세요.';
      bannerHtml = `
        <div class="rounded-2xl bg-rose-50 border-2 border-rose-300 p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div class="flex items-start gap-2.5 min-w-0">
            <span class="w-6 h-6 rounded-full bg-rose-600 text-white text-xs font-black flex items-center justify-center shrink-0 mt-0.5">!</span>
            <div class="min-w-0">
              <div class="text-xs md:text-sm font-black text-rose-900">🟠 멈춤 감지 — 다시 시작이 필요합니다 (미완료 ${snap.pendingCount}건)</div>
              <p class="text-[11px] font-semibold text-rose-700 mt-0.5 leading-relaxed">${escapeHtml(reasonMsg)}</p>
            </div>
          </div>
          <button type="button" id="pi-qmon-run-btn" ${busy ? 'disabled' : ''}
            class="px-3.5 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black shadow-md shadow-rose-500/20 shrink-0 disabled:opacity-50 active:scale-95">
            ${isBusyRun ? '복구 실행 중...' : '🔄 멈춘 작업 다시 시작'}
          </button>
        </div>`;
    } else {
      bannerHtml = `
        <div class="rounded-2xl bg-emerald-50/70 border border-emerald-200 p-3.5 flex items-center justify-between gap-2.5">
          <div class="flex items-center gap-2.5 min-w-0">
            <span class="w-6 h-6 rounded-full bg-emerald-600 text-white text-xs font-black flex items-center justify-center shrink-0">✓</span>
            <div class="min-w-0">
              <div class="text-xs md:text-sm font-black text-emerald-900">⚪ 대기 중인 작업 없음 · 모두 처리 완료</div>
              <p class="text-[11px] font-semibold text-emerald-700 mt-0.5">
                ${snap.lastWorkerRunAt ? `마지막 서버 워커 실행: ${escapeHtml(snap.lastWorkerRunAt)}` : '새 사진을 올리면 이곳에서 실시간으로 진행 상태를 확인할 수 있습니다.'}
              </p>
            </div>
          </div>
        </div>`;
    }

    const noticeHtml = queueMonitor.notice ? `
      <div class="rounded-xl px-3 py-2 text-[11px] font-bold border ${
        queueMonitor.noticeType === 'ok'
          ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
          : queueMonitor.noticeType === 'err'
            ? 'bg-rose-50 border-rose-200 text-rose-700'
            : 'bg-blue-50 border-blue-200 text-blue-800'
      }">${escapeHtml(queueMonitor.notice)}</div>` : '';

    const tabBtn = (id, label, count, colorCls) => {
      const active = queueMonitor.filter === id;
      return `
        <button type="button" data-qmon-filter="${id}"
          class="p-2.5 rounded-xl border text-left transition-all ${active
            ? 'bg-slate-900 text-white border-slate-900 shadow-sm'
            : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'}">
          <div class="text-[10px] font-bold ${active ? 'text-slate-300' : 'text-slate-500'}">${label}</div>
          <div class="text-base font-black mt-0.5 ${active ? 'text-white' : colorCls}">${count}<span class="text-[11px] font-bold ml-0.5">건</span></div>
        </button>`;
    };

    const statusBadge = (j) => {
      const st = j.status;
      if (j.isStuck) {
        return `<span class="px-2 py-0.5 rounded-md bg-rose-600 text-white text-[10px] font-black shrink-0">${st === '처리중' ? '처리중 멈춤' : '대기 멈춤'}</span>`;
      }
      if (st === '완료') return '<span class="px-2 py-0.5 rounded-md bg-emerald-100 text-emerald-700 text-[10px] font-black shrink-0">완료</span>';
      if (st === '처리중') return '<span class="px-2 py-0.5 rounded-md bg-blue-600 text-white text-[10px] font-black shrink-0 animate-pulse">처리중</span>';
      if (st === '재시도대기') return '<span class="px-2 py-0.5 rounded-md bg-orange-100 text-orange-700 text-[10px] font-black shrink-0">재시도대기</span>';
      if (st === '오류') return '<span class="px-2 py-0.5 rounded-md bg-rose-100 text-rose-700 text-[10px] font-black shrink-0">오류</span>';
      if (st === '취소됨') return '<span class="px-2 py-0.5 rounded-md bg-slate-200 text-slate-600 text-[10px] font-black shrink-0">취소됨</span>';
      return '<span class="px-2 py-0.5 rounded-md bg-amber-100 text-amber-800 text-[10px] font-black shrink-0">대기중</span>';
    };

    const listHtml = filteredJobs.length === 0
      ? `<div class="py-10 text-center text-xs font-bold text-slate-400">
          ${jobs.length === 0 ? '아직 백그라운드 사진 접수 내역이 없습니다.' : '선택한 상태에 해당하는 항목이 없습니다.'}
        </div>`
      : `<div class="divide-y divide-slate-100">
          ${filteredJobs.map((j) => {
            const elapsed = formatElapsedKorean(j.createdAtMs, snap.serverNowMs);
            const isPending = j.status === '대기중' || j.status === '처리중' || j.status === '재시도대기';
            const canRetry = j.hasChunks && (j.isStuck || j.status === '오류' || j.status === '재시도대기');
            const canCancel = isPending;
            const scopeLabel = j.sectionTitle && j.sectionTitle !== 'ALL' ? j.sectionTitle : '전체 블록';
            return `
              <div class="p-3 hover:bg-slate-50/70 transition-colors ${j.isStuck ? 'bg-rose-50/40' : ''}">
                <div class="flex items-start justify-between gap-2">
                  <div class="min-w-0 flex-1">
                    <div class="flex items-center gap-1.5 flex-wrap">
                      ${statusBadge(j)}
                      <span class="text-xs font-black text-slate-900 truncate">${escapeHtml(j.sheetName || '-')}</span>
                      <span class="text-[10px] font-bold text-slate-500 bg-slate-100 px-1.5 py-0.5 rounded">${escapeHtml(scopeLabel)}</span>
                    </div>
                    <p class="text-[11px] font-semibold ${j.status === '오류' || j.isStuck ? 'text-rose-700' : 'text-slate-600'} mt-1 leading-relaxed break-words">
                      ${escapeHtml(j.summary || '-')}
                    </p>
                    <div class="flex items-center gap-2 mt-1 text-[10px] font-semibold text-slate-400 flex-wrap">
                      <span>접수: ${escapeHtml(j.createdAt || '-')}</span>
                      ${elapsed ? `<span class="${isPending ? 'text-blue-600 font-bold' : ''}">· ${escapeHtml(elapsed)}</span>` : ''}
                      ${j.retryCount > 0 ? `<span class="text-orange-600 font-bold">· 재시도 ${j.retryCount}회</span>` : ''}
                    </div>
                  </div>
                  ${(canRetry || canCancel) ? `
                    <div class="flex flex-col gap-1 shrink-0">
                      ${canRetry ? `
                        <button type="button" data-qmon-retry="${escapeHtml(j.jobId)}" ${busy ? 'disabled' : ''}
                          class="px-2 py-1 rounded-lg bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 text-[10px] font-extrabold disabled:opacity-50">
                          ${queueMonitor.busyAction === 'retry:' + j.jobId ? '요청중...' : '재시도'}
                        </button>` : ''}
                      ${canCancel ? `
                        <button type="button" data-qmon-cancel="${escapeHtml(j.jobId)}" ${busy ? 'disabled' : ''}
                          class="px-2 py-1 rounded-lg bg-white hover:bg-rose-50 text-rose-600 border border-slate-200 hover:border-rose-200 text-[10px] font-bold disabled:opacity-50">
                          ${queueMonitor.busyAction === 'cancel:' + j.jobId ? '취소중...' : '취소'}
                        </button>` : ''}
                    </div>` : ''}
                </div>
              </div>`;
          }).join('')}
        </div>`;

    const finishedTotal = snap.completedCount + snap.errorCount;
    const prevBackdrop = document.getElementById('pi-qmon-backdrop');
    const prevBackdropScroll = prevBackdrop ? prevBackdrop.scrollTop : 0;
    const prevListEl = document.getElementById('pi-qmon-list-scroll');
    const prevListScroll = prevListEl ? prevListEl.scrollTop : 0;

    modal.innerHTML = `
      <div class="px-5 py-3.5 border-b border-slate-200 bg-slate-900 text-white flex items-center justify-between gap-2">
        <div class="min-w-0">
          <h3 class="text-sm md:text-base font-black truncate">📋 백그라운드 처리 현황</h3>
          <p class="text-[11px] text-slate-300 font-medium truncate mt-0.5">
            ${snap.pendingCount > 0 ? '자동 갱신 · ' : ''}마지막 조회 <span id="pi-qmon-last-time">${escapeHtml(queueMonitor.lastFetchedAt || '-')}</span> · 최근 ${snap.totalCount}건
          </p>
        </div>
        <button type="button" id="pi-qmon-close-x"
          class="w-8 h-8 rounded-full bg-white/15 hover:bg-white/25 text-white font-bold shrink-0">✕</button>
      </div>

      <div class="p-4 space-y-3">
        ${bannerHtml}
        ${noticeHtml}

        <div class="grid grid-cols-4 gap-2">
          ${tabBtn('all', '전체', snap.totalCount, 'text-slate-900')}
          ${tabBtn('active', '대기·진행', snap.pendingCount, snap.queueHealth === 'stalled' ? 'text-rose-600' : 'text-blue-600')}
          ${tabBtn('done', '완료', snap.completedCount, 'text-emerald-600')}
          ${tabBtn('error', '오류·취소', snap.errorCount, 'text-rose-600')}
        </div>

        <div class="rounded-2xl border border-slate-200 bg-white overflow-hidden">
          <div id="pi-qmon-list-scroll" class="max-h-[46vh] overflow-y-auto">
            ${listHtml}
          </div>
        </div>
      </div>

      <div class="px-4 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2 flex-wrap">
        <div class="flex items-center gap-1.5">
          <button type="button" id="pi-qmon-refresh" ${busy && !isBusyRun ? 'disabled' : ''}
            class="px-3 py-2 rounded-xl bg-white border border-slate-200 hover:bg-slate-100 text-slate-700 text-xs font-extrabold disabled:opacity-50">
            ${queueMonitor.loading ? '조회 중...' : '↻ 새로고침'}
          </button>
          ${finishedTotal > 0 ? `
            <button type="button" id="pi-qmon-clear-done" ${busy ? 'disabled' : ''}
              class="px-3 py-2 rounded-xl bg-white border border-slate-200 hover:bg-rose-50 hover:text-rose-600 hover:border-rose-200 text-slate-600 text-xs font-bold disabled:opacity-50">
              ${queueMonitor.busyAction === 'clear' ? '정리 중...' : '완료·오류 정리'}
            </button>` : ''}
        </div>
        <div class="flex items-center gap-1.5">
          ${snap.pendingCount > 0 ? `
            <button type="button" id="pi-qmon-footer-run" ${busy ? 'disabled' : ''}
              class="px-3.5 py-2 rounded-xl ${snap.queueHealth === 'stalled' ? 'bg-rose-600 hover:bg-rose-700' : 'bg-blue-600 hover:bg-blue-700'} text-white text-xs font-black disabled:opacity-50">
              ${isBusyRun ? '실행 중...' : (snap.queueHealth === 'stalled' ? '🔄 다시 시작' : '⚡ 지금 처리')}
            </button>` : ''}
          <button type="button" id="pi-qmon-close-btn"
            class="px-4 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-black">
            ${isBusyRun ? '닫기 (백그라운드 계속)' : '닫기'}
          </button>
        </div>
      </div>`;

    modal.querySelector('#pi-qmon-close-x').addEventListener('click', () => closeQueueMonitor());
    modal.querySelector('#pi-qmon-close-btn').addEventListener('click', () => closeQueueMonitor());
    modal.querySelector('#pi-qmon-refresh').addEventListener('click', () => {
      queueMonitor.notice = '';
      fetchQueueStatus(false);
      const refreshCb = (queueMonitor.ctx && queueMonitor.ctx.onQueueRefresh) || (state.ctx && state.ctx.onQueueRefresh);
      if (typeof refreshCb === 'function') refreshCb();
    });

    const runBtn = modal.querySelector('#pi-qmon-run-btn');
    const footerRunBtn = modal.querySelector('#pi-qmon-footer-run');
    const onRunClick = () => triggerRunQueueNow(snap.queueHealth === 'stalled');
    if (runBtn) runBtn.addEventListener('click', onRunClick);
    if (footerRunBtn) footerRunBtn.addEventListener('click', onRunClick);

    const clearDoneBtn = modal.querySelector('#pi-qmon-clear-done');
    if (clearDoneBtn) {
      clearDoneBtn.addEventListener('click', () => {
        if (!confirm(`완료·오류·취소 기록 ${finishedTotal}건을 목록에서 정리할까요?\n(대기·진행 중인 항목은 그대로 유지됩니다)`)) return;
        postQueueMonitorAction({ action: 'clearFinishedOcrJobs' }, 'clear', '완료·오류 기록을 깔끔하게 정리했습니다.');
      });
    }

    modal.querySelectorAll('[data-qmon-filter]').forEach((btn) => {
      btn.addEventListener('click', () => {
        queueMonitor.filter = btn.getAttribute('data-qmon-filter') || 'all';
        const listBox = document.getElementById('pi-qmon-list-scroll');
        if (listBox) listBox.scrollTop = 0;
        renderQueueMonitor();
      });
    });

    modal.querySelectorAll('[data-qmon-retry]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const jobId = btn.getAttribute('data-qmon-retry');
        if (!jobId) return;
        postQueueMonitorAction({ action: 'retryOcrJob', jobId: jobId }, 'retry:' + jobId, '재시도 대기열에 등록했습니다. 잠시 후 자동 실행됩니다.');
      });
    });

    modal.querySelectorAll('[data-qmon-cancel]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const jobId = btn.getAttribute('data-qmon-cancel');
        if (!jobId) return;
        if (!confirm('이 대기 작업을 취소할까요?')) return;
        postQueueMonitorAction({ action: 'cancelOcrJob', jobId: jobId }, 'cancel:' + jobId, '작업을 취소했습니다.');
      });
    });

    // 스크롤 위치 완전 복원 (자동 갱신 시 화면 튐·스크롤 초기화 방지)
    const nextListEl = document.getElementById('pi-qmon-list-scroll');
    if (nextListEl && prevListScroll > 0) nextListEl.scrollTop = prevListScroll;
    if (prevBackdrop && prevBackdropScroll > 0) prevBackdrop.scrollTop = prevBackdropScroll;
  }

  function closeQueueMonitor(opts) {
    const fromPopstate = Boolean(opts && opts.fromPopstate === true);
    const wasOpen = queueMonitor.open;
    queueMonitor.open = false;
    clearQueueMonitorPoll();
    const backdrop = document.getElementById('pi-qmon-backdrop');
    if (backdrop) backdrop.classList.remove('open');
    if (wasOpen && !fromPopstate && historyStackDepth > 0) {
      popOcrHash(1);
    }
  }

  function openPreventiveOcrQueueMonitor(ctx) {
    ensureQueueMonitorDOM();
    if (ctx && ctx.onBadgeUpdate) {
      lastQueueBadgeCallback = ctx.onBadgeUpdate;
    }
    const wasAlreadyOpen = queueMonitor.open;
    queueMonitor.open = true;
    queueMonitor.ctx = Object.assign({}, queueMonitor.ctx || {}, ctx || {});
    queueMonitor.notice = '';
    if (!wasAlreadyOpen) {
      pushOcrHash('#ocr-queue-monitor');
    }
    const backdrop = document.getElementById('pi-qmon-backdrop');
    backdrop.classList.add('open');
    renderQueueMonitor();
    fetchQueueStatus(false, queueMonitor.ctx);
  }

  async function pollPreventiveOcrQueueBadge(ctx) {
    if (!ctx || !ctx.gasUrl) return null;
    if (typeof ctx.onBadgeUpdate === 'function') {
      lastQueueBadgeCallback = ctx.onBadgeUpdate;
    }
    queueMonitor.ctx = Object.assign({}, queueMonitor.ctx || {}, ctx);
    return fetchQueueStatus(true, ctx);
  }

  global.openPreventivePhotoOcr = openPreventivePhotoOcr;
  global.openPreventiveOcrQueueMonitor = openPreventiveOcrQueueMonitor;
  global.pollPreventiveOcrQueueBadge = pollPreventiveOcrQueueBadge;
})(window);
