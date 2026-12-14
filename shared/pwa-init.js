/**
 * ONE PLANT PWA 초기화 스크립트
 * - Service Worker 자동 등록 (HTTPS / localhost 환경)
 * - 오프라인 상태 감지 배너
 * - 스마트폰(안드로이드/아이폰/카카오톡·네이버 인앱) 자동 감지 하단 앱 설치 배너
 * - 모바일 하단 퀵 네비게이션 바 (자체 하단 바가 있는 페이지 제외)
 */
(function () {
  const scriptEl = document.currentScript;
  const rootPrefix = (scriptEl && scriptEl.getAttribute('data-root')) || './';
  const activeTab = (scriptEl && scriptEl.getAttribute('data-active')) || '';
  const hideBottomNav = scriptEl && scriptEl.getAttribute('data-hide-bottom-nav') === 'true';
  const disableInstallBanner = scriptEl && scriptEl.getAttribute('data-install-prompt') === 'false';

  function resolvePath(rel) {
    return rootPrefix.replace(/\/?$/, '/') + rel.replace(/^\.?\//, '');
  }

  // 1. Service Worker 등록 (http/https 환경에서만 동작, file:// 로컬 열기 시 조용히 무시)
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1')) {
    window.addEventListener('load', () => {
      navigator.serviceWorker
        .register(resolvePath('sw.js'), { scope: resolvePath('') })
        .catch((err) => console.warn('[ONE PLANT PWA] SW registration skipped:', err.message));
    });
  }

  // 2. 오프라인 / 온라인 상태 배너
  function initOfflineBanner() {
    if (document.getElementById('op-offline-banner')) return;
    const banner = document.createElement('div');
    banner.id = 'op-offline-banner';
    banner.innerHTML = '<span class="op-dot"></span><span>오프라인 상태입니다 · 저장된 캐시 데이터를 표시합니다</span>';
    document.body.appendChild(banner);

    const syncStatus = () => {
      if (navigator.onLine) {
        banner.classList.remove('show');
      } else {
        banner.classList.add('show');
      }
    };
    window.addEventListener('online', syncStatus);
    window.addEventListener('offline', syncStatus);
    syncStatus();
  }

  // 3. 모바일 앱 스타일 하단 퀵 네비게이션
  function initBottomNav() {
    if (hideBottomNav || document.getElementById('op-bottom-nav')) return;

    const navItems = [
      {
        id: 'home',
        label: '홈',
        href: resolvePath('index.html'),
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V20a1 1 0 0 0 1 1h4v-6h4v6h4a1 1 0 0 0 1-1V9.5"/></svg>'
      },
      {
        id: 'work-orders',
        label: '지시서',
        href: resolvePath('work-orders/selector.html'),
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><rect width="8" height="4" x="8" y="2" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="M9 12h6"/><path d="M9 16h6"/></svg>'
      },
      {
        id: 'preventive',
        label: '예방점검',
        href: resolvePath('preventive-inspection/index.html'),
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/></svg>'
      },
      {
        id: 'brush',
        label: '브러쉬',
        href: resolvePath('brush-status/inspector.html'),
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M13 2 3 14h9l-1 8 10-12h-9l1-8z"/></svg>'
      },
      {
        id: 'ep',
        label: 'EP설비',
        href: 'https://3-ep-smps-pnl.netlify.app/',
        external: true,
        svg: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><rect width="16" height="16" x="4" y="4" rx="2"/><rect width="6" height="6" x="9" y="9" rx="1"/><path d="M15 2v2M15 20v2M2 15h2M2 9h2M20 15h2M20 9h2M9 2v2M9 20v2"/></svg>'
      }
    ];

    const nav = document.createElement('nav');
    nav.id = 'op-bottom-nav';
    nav.setAttribute('aria-label', '빠른 메뉴');
    nav.innerHTML =
      '<div class="op-nav-inner">' +
      navItems
        .map(
          (item) =>
            `<a href="${item.href}"${item.external ? ' target="_blank" rel="noopener noreferrer"' : ''} class="op-nav-item ${activeTab === item.id ? 'active' : ''}">${item.svg}<span>${item.label}</span></a>`
        )
        .join('') +
      '</div>';

    document.body.appendChild(nav);
    document.body.classList.add('op-has-bottom-nav');
  }

  // 4. 스마트폰 앱 설치 안내 배너 (안드로이드 · 아이폰 · 인앱 브라우저 전체 대응)
  const DISMISS_KEY = 'oneplant_install_dismissed_until_v2';
  let deferredInstallPrompt = null;

  function isStandalone() {
    return (
      window.matchMedia('(display-mode: standalone)').matches ||
      window.matchMedia('(display-mode: fullscreen)').matches ||
      window.navigator.standalone === true
    );
  }

  function isIOS() {
    const ua = window.navigator.userAgent || '';
    return /iphone|ipad|ipod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  }

  function isInAppBrowser() {
    const ua = window.navigator.userAgent || '';
    return /kakaotalk|naver|instagram|fban|fbav|line\/|band\//i.test(ua);
  }

  function isSamsungBrowser() {
    const ua = window.navigator.userAgent || '';
    return /samsungbrowser/i.test(ua);
  }

  function isMobileDevice() {
    const ua = window.navigator.userAgent || '';
    return /android|iphone|ipad|ipod|mobile|kakaotalk|naver/i.test(ua) || window.innerWidth < 1024;
  }

  function isDismissed() {
    try {
      const until = Number(localStorage.getItem(DISMISS_KEY) || '0');
      return Date.now() < until;
    } catch {
      return false;
    }
  }

  function dismissForHours(hours) {
    try {
      localStorage.setItem(DISMISS_KEY, String(Date.now() + hours * 60 * 60 * 1000));
    } catch {}
    const el = document.getElementById('op-install-banner');
    if (el) el.remove();
  }

  function openInstallGuideModal() {
    const existing = document.getElementById('op-ios-guide-modal');
    if (existing) existing.remove();

    const inApp = isInAppBrowser();
    const ios = isIOS();
    const samsung = isSamsungBrowser();

    let title = 'ONE PLANT 앱으로 설치하기';
    let subtitle = '홈 화면에 아이콘을 추가해 전체화면 앱처럼 사용하세요';
    let step1Title = '';
    let step1Desc = '';
    let step2Title = '';
    let step2Desc = '';

    if (inApp) {
      title = '외부 브라우저로 열어 앱 설치하기';
      subtitle = '카카오톡·네이버 안에서는 바로 설치가 제한됩니다';
      step1Title = '우측 상단/하단 메뉴(⋮)에서 외부 브라우저로 열기';
      step1Desc = ios
        ? '‘Safari로 열기’ 또는 ‘기본 브라우저로 열기’를 선택해 주세요.'
        : '‘다른 브라우저로 열기’ 또는 ‘Chrome으로 열기’를 선택해 주세요.';
      step2Title = ios ? 'Safari 하단 공유(⬆️) → ‘홈 화면에 추가’' : '브라우저 메뉴(⋮) → ‘앱 설치’ 또는 ‘홈 화면에 추가’';
      step2Desc = '홈 화면에 <strong>ONE PLANT</strong> 앱 아이콘이 생성되어 주소창 없이 바로 실행됩니다.';
    } else if (ios) {
      title = '아이폰에 앱으로 설치하기';
      subtitle = '앱스토어 없이 10초 만에 전체화면 앱 실행';
      step1Title = 'Safari 하단의 공유(⬆️) 버튼 누르기';
      step1Desc = '네모에서 위쪽 화살표가 나온 아이콘을 터치하세요.';
      step2Title = '‘홈 화면에 추가’ 선택 후 오른쪽 위 ‘추가’';
      step2Desc = '홈 화면에 <strong>ONE PLANT</strong> 앱 아이콘이 생성되며 주소창 없이 전체화면으로 실행됩니다.';
    } else if (samsung) {
      title = '갤럭시(삼성 인터넷) 앱 설치하기';
      subtitle = '홈 화면에 추가해 현장 앱처럼 빠르게 실행';
      step1Title = '하단 메뉴(≡) 또는 주소창의 다운로드(↓) 아이콘 누르기';
      step1Desc = '삼성 인터넷 우측 하단 <strong>≡ 메뉴</strong>를 눌러주세요.';
      step2Title = '‘현재 페이지 추가’ → ‘홈 화면’ (또는 ‘앱 설치’) 선택';
      step2Desc = '홈 화면에 <strong>ONE PLANT</strong> 앱 아이콘이 생성됩니다.';
    } else {
      title = '안드로이드(Chrome) 앱 설치하기';
      subtitle = '앱스토어 없이 5초 만에 홈 화면 앱 설치';
      step1Title = '브라우저 오른쪽 위 메뉴(⋮) 버튼 누르기';
      step1Desc = 'Chrome 주소창 오른쪽 끝의 점 세 개(⋮)를 터치하세요.';
      step2Title = '‘앱 설치’ 또는 ‘홈 화면에 추가’ 선택';
      step2Desc = '홈 화면에 <strong>ONE PLANT</strong> 앱 아이콘이 생성되어 일반 앱처럼 실행됩니다.';
    }

    const modal = document.createElement('div');
    modal.id = 'op-ios-guide-modal';
    modal.innerHTML = `
      <div class="op-guide-sheet" role="dialog" aria-modal="true" aria-label="앱 설치 안내">
        <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;">
          <div style="display:flex;align-items:center;gap:10px;">
            <img src="${resolvePath('icons/icon-180.png')}" alt="ONE PLANT" style="width:42px;height:42px;border-radius:12px;border:1px solid #e2e8f0;" />
            <div>
              <div style="font-size:15px;font-weight:900;color:#0f172a;">${title}</div>
              <div style="font-size:11px;font-weight:600;color:#64748b;">${subtitle}</div>
            </div>
          </div>
          <button type="button" id="op-ios-close-x" style="border:none;background:#f1f5f9;color:#475569;width:32px;height:32px;border-radius:9999px;font-weight:800;cursor:pointer;">✕</button>
        </div>

        <div class="op-step">
          <div class="op-step-num">1</div>
          <div>
            <div style="font-size:13px;font-weight:800;color:#0f172a;">${step1Title}</div>
            <div style="font-size:11px;color:#64748b;margin-top:2px;">${step1Desc}</div>
          </div>
        </div>

        <div class="op-step">
          <div class="op-step-num">2</div>
          <div>
            <div style="font-size:13px;font-weight:800;color:#0f172a;">${step2Title}</div>
            <div style="font-size:11px;color:#64748b;margin-top:2px;">${step2Desc}</div>
          </div>
        </div>

        <button type="button" id="op-ios-close-btn" style="margin-top:16px;width:100%;border:none;border-radius:14px;background:#0f172a;color:#ffffff;font-size:13px;font-weight:800;padding:12px;cursor:pointer;">
          확인했습니다
        </button>
      </div>
    `;

    document.body.appendChild(modal);
    const close = () => modal.classList.remove('open');
    modal.addEventListener('click', (e) => {
      if (e.target === modal) close();
    });
    modal.querySelector('#op-ios-close-x').addEventListener('click', close);
    modal.querySelector('#op-ios-close-btn').addEventListener('click', close);
    requestAnimationFrame(() => modal.classList.add('open'));
    return modal;
  }

  function renderInstallBanner() {
    if (disableInstallBanner || isStandalone() || !isMobileDevice()) return;

    const existing = document.getElementById('op-install-banner');
    if (existing) {
      // 이미 표시 중인 배너가 있는데 native prompt가 도착한 경우 문구만 자연스럽게 업그레이드
      const btn = existing.querySelector('#op-inst-action');
      if (btn && deferredInstallPrompt) {
        btn.textContent = '앱 바로 설치';
      }
      return;
    }

    const banner = document.createElement('div');
    banner.id = 'op-install-banner';
    if (hideBottomNav) {
      banner.classList.add('op-above-custom-bar');
    }

    const btnText = deferredInstallPrompt ? '앱 바로 설치' : '앱 설치하기';
    const desc = isInAppBrowser()
      ? '앱으로 설치해 사용하면 주소창 없이 훨씬 편해요'
      : '홈 화면에 앱으로 설치해 바로 사용하세요';

    banner.innerHTML = `
      <div class="op-inst-compact">
        <img class="op-inst-icon" src="${resolvePath('icons/icon-180.png')}" alt="ONE PLANT" />
        <div style="flex:1;min-width:0;">
          <p class="op-inst-title">ONE PLANT 앱 설치해서 사용하기</p>
          <p class="op-inst-desc">${desc}</p>
        </div>
        <button type="button" class="op-btn-primary" id="op-inst-action">${btnText}</button>
        <button type="button" class="op-btn-close" id="op-inst-later" aria-label="닫기" title="오늘 하루 보지 않기">✕</button>
      </div>
    `;

    document.body.appendChild(banner);
    banner.querySelector('#op-inst-later').addEventListener('click', () => dismissForHours(24));
    banner.querySelector('#op-inst-action').addEventListener('click', async () => {
      if (deferredInstallPrompt) {
        deferredInstallPrompt.prompt();
        try {
          const choice = await deferredInstallPrompt.userChoice;
          if (choice && choice.outcome === 'accepted') {
            banner.remove();
          }
        } catch {}
        deferredInstallPrompt = null;
      } else {
        openInstallGuideModal();
      }
    });
  }

  // 외부 버튼(메인 포털 헤더 등)에서 수동으로 설치 가이드를 열 수 있도록 공개
  window.openOnePlantInstallGuide = async function () {
    if (isStandalone()) {
      alert('이미 ONE PLANT 앱 모드로 실행 중입니다.');
      return;
    }
    if (deferredInstallPrompt) {
      deferredInstallPrompt.prompt();
      try {
        await deferredInstallPrompt.userChoice;
      } catch {}
      deferredInstallPrompt = null;
      return;
    }
    openInstallGuideModal();
  };

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredInstallPrompt = e;
    if (!disableInstallBanner && !isStandalone() && !isDismissed() && isMobileDevice()) {
      renderInstallBanner();
    }
  });

  window.addEventListener('appinstalled', () => {
    deferredInstallPrompt = null;
    const el = document.getElementById('op-install-banner');
    if (el) el.remove();
  });

  // 5. 원클릭 앱 캐시 · 서비스워커 · 임시저장 완전 초기화 (구글 시트 원본 데이터는 100% 안전)
  window.resetOnePlantAppCache = async function (askConfirm) {
    if (askConfirm !== false) {
      const ok = window.confirm(
        '앱 캐시와 브라우저 임시 데이터를 초기화하고 최신 버전으로 다시 불러올까요?\n(구글 시트에 저장된 점검·작업지시서 데이터는 안전하게 유지됩니다.)'
      );
      if (!ok) return;
    }

    // 초기화 진행 오버레이 표시
    try {
      const overlay = document.createElement('div');
      overlay.id = 'op-reset-overlay';
      overlay.style.cssText =
        'position:fixed;inset:0;z-index:99999;background:rgba(15,23,42,0.72);backdrop-filter:blur(4px);display:flex;align-items:center;justify-content:center;padding:24px;font-family:Pretendard,-apple-system,sans-serif;';
      overlay.innerHTML =
        '<div style="background:#fff;border-radius:20px;padding:24px 28px;text-align:center;max-width:300px;width:100%;box-shadow:0 20px 50px rgba(0,0,0,0.25);">' +
        '<div style="width:36px;height:36px;border:4px solid #e2e8f0;border-top-color:#2563eb;border-radius:9999px;margin:0 auto 12px;animation:opSpin 0.8s linear infinite;"></div>' +
        '<p style="margin:0;font-size:14px;font-weight:800;color:#0f172a;">앱 캐시 초기화 중...</p>' +
        '<p style="margin:6px 0 0;font-size:12px;font-weight:600;color:#64748b;">최신 버전을 새로 불러옵니다.</p>' +
        '</div>' +
        '<style>@keyframes opSpin{to{transform:rotate(360deg)}}</style>';
      if (document.body) document.body.appendChild(overlay);
    } catch {}

    // 1) 모든 Service Worker 등록 해제
    try {
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map((r) => r.unregister().catch(() => false)));
      }
    } catch {}

    // 2) 모든 Cache Storage 삭제
    try {
      if ('caches' in window) {
        const keys = await caches.keys();
        await Promise.all(keys.map((k) => caches.delete(k).catch(() => false)));
      }
    } catch {}

    // 3) 로컬/세션 임시 캐시 삭제
    try { localStorage.clear(); } catch {}
    try { sessionStorage.clear(); } catch {}

    // 4) 캐시 무효화 쿼리로 깔끔하게 새로고침
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.delete('reset');
      nextUrl.searchParams.set('_fresh', String(Date.now()));
      window.location.replace(nextUrl.toString());
    } catch {
      window.location.reload();
    }
  };

  // 긴급 복구 URL 지원: 어느 페이지든 주소 뒤에 ?reset=1 을 붙여 접속하면 자동 초기화 후 재시작
  try {
    const curParams = new URLSearchParams(window.location.search);
    if (curParams.get('reset') === '1') {
      window.resetOnePlantAppCache(false);
      return;
    }
    // 초기화 직후 붙은 임시 _fresh 파라미터를 주소창에서 깔끔하게 정리
    if (curParams.has('_fresh') && window.history && window.history.replaceState) {
      const cleanUrl = new URL(window.location.href);
      cleanUrl.searchParams.delete('_fresh');
      window.history.replaceState({}, '', cleanUrl.toString());
    }
  } catch {}

  document.addEventListener('DOMContentLoaded', () => {
    initOfflineBanner();
    initBottomNav();

    // 스마트폰 웹 브라우저 접속 시 beforeinstallprompt 여부와 관계없이 하단 설치 안내 배너 표시
    if (!disableInstallBanner && !isStandalone() && !isDismissed() && isMobileDevice()) {
      setTimeout(() => renderInstallBanner(), 700);
    }
  });
})();
