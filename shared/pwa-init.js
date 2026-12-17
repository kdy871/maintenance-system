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

  // 0. 전역 시즌 · 기념일 배경 테마 엔진 (모든 페이지 배경 자동 적용 · 카드/표 가독성 유지)
  const THEME_STORAGE_KEY = 'oneplant_bg_theme_cfg_v1';
  const OP_THEMES = [
    {
      id: 'default',
      name: '기본 (ONE PLANT)',
      badge: '기본',
      emoji: '💠',
      desc: '깔끔한 기본 스카이 · 민트 그라데이션 배경',
      previewCss: 'linear-gradient(135deg, #e0f2fe 0%, #f8fafc 50%, #dcfce7 100%)',
      accent: '#0284c7',
      fxType: 'none'
    },
    {
      id: 'christmas',
      name: '크리스마스',
      badge: '12월 시즌',
      emoji: '🎄',
      desc: '포근한 에버그린 · 크림슨 · 골드 글로우 & 은은한 눈송이',
      previewCss: 'linear-gradient(135deg, #fee2e2 0%, #dcfce7 52%, #fef9c3 100%)',
      accent: '#dc2626',
      fxType: 'christmas'
    },
    {
      id: 'spring',
      name: '봄 · 벚꽃',
      badge: '3~5월',
      emoji: '🌸',
      desc: '화사한 벚꽃 핑크 · 연보라 파스텔 & 흩날리는 꽃잎',
      previewCss: 'linear-gradient(135deg, #fce7f3 0%, #f3e8ff 55%, #dcfce7 100%)',
      accent: '#db2777',
      fxType: 'spring'
    },
    {
      id: 'summer',
      name: '여름 · 보령 바다',
      badge: '6~8월',
      emoji: '🌊',
      desc: '청량한 서해 아쿠아 · 스카이 · 에메랄드 바다빛',
      previewCss: 'linear-gradient(135deg, #bae6fd 0%, #cffafe 50%, #99f6e4 100%)',
      accent: '#0284c7',
      fxType: 'summer'
    },
    {
      id: 'autumn',
      name: '가을 · 단풍',
      badge: '9~11월',
      emoji: '🍁',
      desc: '따뜻한 앰버 · 살구 · 단풍빛 그라데이션 & 낙엽',
      previewCss: 'linear-gradient(135deg, #ffedd5 0%, #fef3c7 55%, #ffe4e6 100%)',
      accent: '#ea580c',
      fxType: 'autumn'
    },
    {
      id: 'winter',
      name: '겨울 · 설경',
      badge: '12~2월',
      emoji: '❄️',
      desc: '차분한 아이스블루 · 실버 설원 & 고요한 눈송이',
      previewCss: 'linear-gradient(135deg, #dbeafe 0%, #f8fafc 50%, #e0e7ff 100%)',
      accent: '#2563eb',
      fxType: 'winter'
    },
    {
      id: 'independence',
      name: '독립기념일 · 광복절',
      badge: '3·1 / 8·15',
      emoji: '🇰🇷',
      desc: '품격 있는 태극 청·홍 · 순백 애국 테마 배경',
      previewCss: 'linear-gradient(135deg, #fee2e2 0%, #ffffff 50%, #dbeafe 100%)',
      accent: '#1d4ed8',
      fxType: 'independence'
    },
    {
      id: 'newyear',
      name: '새해 · 일출',
      badge: '1월 신정',
      emoji: '🌅',
      desc: '희망찬 일출 골드 · 피치 · 맑은 여명 배경',
      previewCss: 'linear-gradient(135deg, #fed7aa 0%, #fef9c3 50%, #e0f2fe 100%)',
      accent: '#d97706',
      fxType: 'newyear',
      group: 'season'
    },
    {
      id: 'rain',
      name: '호우 · 비 오는 날',
      badge: '강수 100% / 호우',
      emoji: '🌧️',
      desc: '강수확률 100% · 시간당 3mm↑ 호우 시 자동 적용되는 레인 배경',
      previewCss: 'linear-gradient(135deg, #cbd5e1 0%, #bae6fd 52%, #e2e8f0 100%)',
      accent: '#0369a1',
      fxType: 'rain',
      group: 'weather'
    },
    {
      id: 'heatwave',
      name: '폭염 · 온열질환 주의',
      badge: '체감·기온 33℃↑',
      emoji: '🔥',
      desc: '보령시 기온·체감온도 33℃ 이상 온열질환 위험 시 자동 적용',
      previewCss: 'linear-gradient(135deg, #fecaca 0%, #fed7aa 50%, #fde68a 100%)',
      accent: '#dc2626',
      fxType: 'heatwave',
      group: 'weather'
    },
    {
      id: 'heavysnow',
      name: '대설 · 폭설 주의',
      badge: '강설 1cm/h↑ · 폭설',
      emoji: '🌨️',
      desc: '기준치 이상 강설(1.0cm/h↑) 또는 폭설 특보 시 자동 적용',
      previewCss: 'linear-gradient(135deg, #bfdbfe 0%, #f1f5f9 50%, #c7d2fe 100%)',
      accent: '#2563eb',
      fxType: 'heavysnow',
      group: 'weather'
    }
  ];

  const WEATHER_CACHE_KEY = 'oneplant_bg_theme_weather_v1';
  const WEATHER_TTL_MS = 15 * 60 * 1000;

  function readCachedThemeWeather() {
    try {
      const raw = localStorage.getItem(WEATHER_CACHE_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && parsed.fetchedAt) return parsed;
    } catch {}
    return null;
  }

  // 충남 보령시 기준치 초과 기상 판정 (약한 비·약한 눈 제외, 특보급 기준만 발동)
  function evaluateWeatherTheme(w) {
    if (!w || typeof w !== 'object') return { themeId: null, reason: '' };
    const temp = Number(w.temp);
    const apparent = Number(w.apparent);
    const precipProb = Number(w.precipProb);
    const precip = Number(w.precipitation);
    const snowfall = Number(w.snowfall);
    const code = Number(w.code);

    // 1. 온열질환 한계 온도 (기온 또는 체감온도 33℃ 이상)
    if ((Number.isFinite(apparent) && apparent >= 33) || (Number.isFinite(temp) && temp >= 33)) {
      const peak = Math.max(Number.isFinite(apparent) ? apparent : -99, Number.isFinite(temp) ? temp : -99);
      return { themeId: 'heatwave', reason: `폭염·온열질환 주의 (${peak.toFixed(1)}℃)` };
    }
    // 2. 기준치 이상 눈 (시간당 강설 1.0cm 이상 또는 WMO 폭설 코드 75/86)
    if ((Number.isFinite(snowfall) && snowfall >= 1.0) || code === 75 || code === 86) {
      return { themeId: 'heavysnow', reason: `대설 주의 (강설 ${Number.isFinite(snowfall) ? snowfall.toFixed(1) : '-'}cm/h)` };
    }
    // 3. 강수확률 100% 또는 시간당 3.0mm 이상 호우 / 뇌우(65, 82, 95, 96, 99)
    const isHeavyRainCode = code === 65 || code === 82 || code === 95 || code === 96 || code === 99;
    if ((Number.isFinite(precipProb) && precipProb >= 100) || (Number.isFinite(precip) && precip >= 3.0) || isHeavyRainCode) {
      const detail = (Number.isFinite(precipProb) && precipProb >= 100)
        ? '강수확률 100%'
        : (Number.isFinite(precip) && precip >= 3.0 ? `강수 ${precip.toFixed(1)}mm/h` : '호우·뇌우');
      return { themeId: 'rain', reason: `호우 자동 적용 (${detail})` };
    }
    return { themeId: null, reason: '' };
  }

  function resolveSeasonThemeId(dateObj) {
    const d = dateObj || new Date();
    const m = d.getMonth() + 1;
    const day = d.getDate();
    if (m === 12 && day >= 10 && day <= 27) return 'christmas';
    if (m === 1 && day <= 7) return 'newyear';
    if ((m === 3 && day === 1) || (m === 8 && day >= 14 && day <= 16)) return 'independence';
    if (m >= 3 && m <= 5) return 'spring';
    if (m >= 6 && m <= 8) return 'summer';
    if (m >= 9 && m <= 11) return 'autumn';
    return 'winter';
  }

  function resolveAutoThemeId(dateObj, includeWeather) {
    if (includeWeather !== false) {
      const cachedW = readCachedThemeWeather();
      if (cachedW && (Date.now() - cachedW.fetchedAt) < 2 * 60 * 60 * 1000) {
        const wEval = evaluateWeatherTheme(cachedW);
        if (wEval.themeId) return wEval.themeId;
      }
    }
    return resolveSeasonThemeId(dateObj);
  }

  function getThemeConfig() {
    try {
      const raw = localStorage.getItem(THEME_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') {
          const mode = parsed.mode === 'manual' ? 'manual' : 'auto';
          const validIds = OP_THEMES.map((t) => t.id);
          const themeId = validIds.includes(parsed.themeId) ? parsed.themeId : 'christmas';
          return {
            mode: mode,
            themeId: themeId,
            fxEnabled: parsed.fxEnabled !== false,
            weatherAuto: parsed.weatherAuto !== false
          };
        }
      }
    } catch {}
    // 최초 접속 기본값: 자동 모드 ON + 기상 특보 자동 ON + 효과 켜기 ON
    return { mode: 'auto', themeId: resolveSeasonThemeId(), fxEnabled: true, weatherAuto: true };
  }

  function resolveActiveThemeId(cfg) {
    const c = cfg || getThemeConfig();
    if (c.mode === 'auto') {
      return resolveAutoThemeId(new Date(), c.weatherAuto !== false);
    }
    return c.themeId;
  }

  async function refreshThemeWeather(force) {
    const cached = readCachedThemeWeather();
    if (!force && cached && (Date.now() - cached.fetchedAt) < WEATHER_TTL_MS) {
      return cached;
    }
    try {
      const url = 'https://api.open-meteo.com/v1/forecast?latitude=36.3334&longitude=126.6129&current=temperature_2m,apparent_temperature,precipitation,rain,snowfall,weather_code&hourly=precipitation_probability&forecast_days=1&timezone=Asia%2FSeoul';
      const res = await fetch(url, { cache: 'no-store' });
      if (!res.ok) return cached;
      const data = await res.json();
      const cur = data && data.current ? data.current : {};
      let precipProb = null;
      if (data && data.hourly && Array.isArray(data.hourly.time) && Array.isArray(data.hourly.precipitation_probability)) {
        const curHourPrefix = String(cur.time || '').slice(0, 13);
        let idx = data.hourly.time.findIndex((t) => String(t).slice(0, 13) === curHourPrefix);
        if (idx < 0) {
          const hNow = new Date().getHours();
          idx = Math.min(hNow, data.hourly.precipitation_probability.length - 1);
        }
        if (idx >= 0) precipProb = Number(data.hourly.precipitation_probability[idx]);
      }
      const next = {
        temp: Number(cur.temperature_2m),
        apparent: Number(cur.apparent_temperature),
        precipitation: Number(cur.precipitation || 0),
        snowfall: Number(cur.snowfall || 0),
        code: Number(cur.weather_code || 0),
        precipProb: Number.isFinite(precipProb) ? precipProb : 0,
        fetchedAt: Date.now()
      };
      try { localStorage.setItem(WEATHER_CACHE_KEY, JSON.stringify(next)); } catch {}
      applyTheme();
      return next;
    } catch {
      return cached;
    }
  }

  function renderThemeFxLayer(themeId, fxEnabled) {
    if (!document.body) return;
    let layer = document.getElementById('op-theme-fx');
    if (!fxEnabled || themeId === 'default') {
      if (layer) layer.remove();
      return;
    }

    const theme = OP_THEMES.find((t) => t.id === themeId);
    if (!theme || theme.fxType === 'none') {
      if (layer) layer.remove();
      return;
    }

    if (!layer) {
      layer = document.createElement('div');
      layer.id = 'op-theme-fx';
      layer.setAttribute('aria-hidden', 'true');
      document.body.insertBefore(layer, document.body.firstChild);
    }

    if (layer.getAttribute('data-rendered-theme') === themeId) return;
    layer.setAttribute('data-rendered-theme', themeId);

    const frag = document.createDocumentFragment();
    const isMobile = window.innerWidth < 768;
    const count = isMobile ? 12 : 20;

    if (themeId === 'christmas' || themeId === 'winter' || themeId === 'heavysnow') {
      const isHeavy = themeId === 'heavysnow';
      const snowCount = isHeavy ? (isMobile ? 22 : 34) : count;
      const symbols = themeId === 'christmas'
        ? ['❄', '❅', '✦', '❄', '•']
        : (isHeavy ? ['❄', '❅', '❆', '❄', '●'] : ['❄', '❅', '❆', '•']);
      const colors = themeId === 'christmas'
        ? ['#dc2626', '#15803d', '#d97706', '#60a5fa', '#94a3b8']
        : (isHeavy ? ['#3b82f6', '#60a5fa', '#93c5fd', '#6366f1'] : ['#60a5fa', '#93c5fd', '#94a3b8', '#818cf8']);
      for (let i = 0; i < snowCount; i++) {
        const el = document.createElement('span');
        el.className = 'op-fx-item';
        el.textContent = symbols[i % symbols.length];
        el.style.left = ((i * 100) / snowCount + (i % 3) * 1.6) % 98 + '%';
        el.style.fontSize = (isHeavy ? (12 + (i % 4) * 5) : (10 + (i % 4) * 4)) + 'px';
        el.style.color = colors[i % colors.length];
        el.style.setProperty('--op-fx-alpha', isHeavy ? '0.58' : (themeId === 'christmas' ? '0.42' : '0.45'));
        el.style.setProperty('--op-fx-drift', ((i % 2 === 0 ? 1 : -1) * (16 + (i % 4) * 10)) + 'px');
        el.style.setProperty('--op-fx-rot', (120 + (i % 3) * 90) + 'deg');
        el.style.animationDuration = (isHeavy ? (6.5 + (i % 5) * 1.5) : (11 + (i % 6) * 2.4)) + 's';
        el.style.animationDelay = (-(i * 0.9)) + 's';
        frag.appendChild(el);
      }
    } else if (themeId === 'rain') {
      const rainCount = isMobile ? 20 : 34;
      for (let i = 0; i < rainCount; i++) {
        const drop = document.createElement('span');
        drop.className = 'op-fx-raindrop';
        drop.style.left = ((i * 100) / rainCount + (i % 3) * 1.3) % 99 + '%';
        drop.style.height = (18 + (i % 4) * 8) + 'px';
        drop.style.animationDuration = (1.1 + (i % 5) * 0.25) + 's';
        drop.style.animationDelay = (-(i * 0.17)) + 's';
        frag.appendChild(drop);
      }
    } else if (themeId === 'spring') {
      const colors = ['#f472b6', '#f9a8d4', '#fbcfe8', '#c084fc'];
      for (let i = 0; i < count; i++) {
        const el = document.createElement('span');
        el.className = 'op-fx-item';
        el.textContent = i % 3 === 0 ? '🌸' : '✿';
        el.style.left = ((i * 100) / count + (i % 4) * 1.5) % 97 + '%';
        el.style.fontSize = (10 + (i % 3) * 4) + 'px';
        el.style.color = colors[i % colors.length];
        el.style.setProperty('--op-fx-alpha', '0.42');
        el.style.setProperty('--op-fx-drift', (24 + (i % 4) * 12) + 'px');
        el.style.setProperty('--op-fx-rot', (180 + (i % 3) * 60) + 'deg');
        el.style.animationDuration = (10 + (i % 5) * 2.2) + 's';
        el.style.animationDelay = (-(i * 1.1)) + 's';
        frag.appendChild(el);
      }
    } else if (themeId === 'autumn') {
      const symbols = ['🍁', '🍂', '•'];
      const colors = ['#ea580c', '#d97706', '#dc2626', '#b45309'];
      for (let i = 0; i < count; i++) {
        const el = document.createElement('span');
        el.className = 'op-fx-item';
        el.textContent = symbols[i % symbols.length];
        el.style.left = ((i * 100) / count + (i % 3) * 2) % 97 + '%';
        el.style.fontSize = (11 + (i % 3) * 4) + 'px';
        el.style.color = colors[i % colors.length];
        el.style.setProperty('--op-fx-alpha', '0.40');
        el.style.setProperty('--op-fx-drift', ((i % 2 === 0 ? 1 : -1) * (20 + (i % 3) * 14)) + 'px');
        el.style.setProperty('--op-fx-rot', (200 + (i % 3) * 70) + 'deg');
        el.style.animationDuration = (11 + (i % 5) * 2.5) + 's';
        el.style.animationDelay = (-(i * 1.4)) + 's';
        frag.appendChild(el);
      }
    } else {
      // summer / independence / newyear / heatwave: 은은한 빛 입자 반짝임
      const paletteMap = {
        summer: ['#38bdf8', '#22d3ee', '#2dd4bf', '#60a5fa'],
        independence: ['#dc2626', '#2563eb', '#ef4444', '#1d4ed8'],
        newyear: ['#f59e0b', '#fb923c', '#facc15', '#38bdf8'],
        heatwave: ['#ef4444', '#f97316', '#f59e0b', '#fb7185']
      };
      const cols = paletteMap[themeId] || paletteMap.summer;
      for (let i = 0; i < count; i++) {
        const dot = document.createElement('span');
        dot.className = 'op-fx-sparkle';
        const sz = 6 + (i % 4) * 4;
        dot.style.width = sz + 'px';
        dot.style.height = sz + 'px';
        dot.style.left = ((i * 100) / count + (i % 5) * 1.7) % 96 + '%';
        dot.style.top = ((i * 37) % 92) + '%';
        dot.style.background = cols[i % cols.length];
        dot.style.animationDuration = (3.4 + (i % 5) * 1.1) + 's';
        dot.style.animationDelay = (-(i * 0.6)) + 's';
        frag.appendChild(dot);
      }
    }

    layer.innerHTML = '';
    layer.appendChild(frag);
  }

  function applyTheme(cfgOverride) {
    const cfg = cfgOverride || getThemeConfig();
    const activeId = resolveActiveThemeId(cfg);
    document.documentElement.setAttribute('data-op-theme', activeId);
    if (document.body) {
      renderThemeFxLayer(activeId, cfg.fxEnabled);
    }
    try {
      window.dispatchEvent(new CustomEvent('oneplant-theme-changed', {
        detail: { activeId: activeId, config: cfg }
      }));
    } catch {}
    return activeId;
  }

  function setThemeConfig(nextCfg) {
    const cur = getThemeConfig();
    const merged = {
      mode: nextCfg && nextCfg.mode ? (nextCfg.mode === 'manual' ? 'manual' : 'auto') : cur.mode,
      themeId: nextCfg && nextCfg.themeId ? nextCfg.themeId : cur.themeId,
      fxEnabled: nextCfg && typeof nextCfg.fxEnabled === 'boolean' ? nextCfg.fxEnabled : cur.fxEnabled,
      weatherAuto: nextCfg && typeof nextCfg.weatherAuto === 'boolean' ? nextCfg.weatherAuto : cur.weatherAuto
    };
    try {
      localStorage.setItem(THEME_STORAGE_KEY, JSON.stringify(merged));
    } catch {}
    applyTheme(merged);
    if (merged.mode === 'auto' && merged.weatherAuto) {
      refreshThemeWeather(false);
    }
    return merged;
  }

  window.OnePlantTheme = {
    THEMES: OP_THEMES,
    STORAGE_KEY: THEME_STORAGE_KEY,
    getConfig: getThemeConfig,
    setConfig: setThemeConfig,
    resolveSeasonThemeId: resolveSeasonThemeId,
    resolveAutoThemeId: resolveAutoThemeId,
    resolveActiveThemeId: resolveActiveThemeId,
    getWeatherSnapshot: readCachedThemeWeather,
    evaluateWeatherTheme: evaluateWeatherTheme,
    refreshWeather: refreshThemeWeather,
    applyTheme: applyTheme
  };

  // 페이지 로드 직후 즉시 배경 적용 (깜빡임 방지)
  applyTheme();
  if (getThemeConfig().mode === 'auto' && getThemeConfig().weatherAuto) {
    setTimeout(() => refreshThemeWeather(false), 600);
  }

  window.addEventListener('storage', (e) => {
    if (e && e.key === THEME_STORAGE_KEY) {
      applyTheme();
    }
  });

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
    applyTheme();
    initOfflineBanner();
    initBottomNav();

    // 스마트폰 웹 브라우저 접속 시 beforeinstallprompt 여부와 관계없이 하단 설치 안내 배너 표시
    if (!disableInstallBanner && !isStandalone() && !isDismissed() && isMobileDevice()) {
      setTimeout(() => renderInstallBanner(), 700);
    }
  });
})();
