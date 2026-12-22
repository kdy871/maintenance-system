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
      name: '국경일 · 태극기 게양일',
      badge: '3·1 / 현충 / 광복 / 개천 / 한글',
      emoji: '🇰🇷',
      desc: '3·1절·현충일·제헌절·광복절·개천절·한글날 등 국경일에 은은한 대형 태극기 배경 적용',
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
      name: '비 오는 날 · 비 예보',
      badge: '비 / 강수 40%↑',
      emoji: '🌧️',
      desc: '보령시 비 예보(강수확률 40%↑) 또는 비가 내릴 때 자동 적용되는 레인 배경',
      previewCss: 'linear-gradient(135deg, #cbd5e1 0%, #bae6fd 52%, #e2e8f0 100%)',
      accent: '#0369a1',
      fxType: 'rain',
      group: 'weather'
    },
    {
      id: 'heatwave',
      name: '폭염 · 온열질환 주의',
      badge: '체감·기온 31℃↑',
      emoji: '🔥',
      desc: '보령시 기온·체감온도 31℃ 이상 온열질환 주의 시 자동 적용',
      previewCss: 'linear-gradient(135deg, #fecaca 0%, #fed7aa 50%, #fde68a 100%)',
      accent: '#dc2626',
      fxType: 'heatwave',
      group: 'weather'
    },
    {
      id: 'heavysnow',
      name: '눈 오는 날 · 눈 예보',
      badge: '눈 소식 · 강설',
      emoji: '🌨️',
      desc: '보령시 눈 예보 또는 눈이 조금이라도 내릴 때 자동 적용되는 설원 배경',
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

  // 대한민국 국경일 · 태극기 게양일 판정 (3·1절, 현충일, 제헌절, 광복절, 국군의 날, 개천절, 한글날)
  function isNationalFlagDay(dateObj) {
    const d = dateObj || new Date();
    const m = d.getMonth() + 1;
    const day = d.getDate();
    if (m === 3 && day === 1) return true; // 3·1절
    if (m === 6 && day === 6) return true; // 현충일
    if (m === 7 && day === 17) return true; // 제헌절
    if (m === 8 && day >= 14 && day <= 16) return true; // 광복절
    if (m === 10 && (day === 1 || day === 3 || day === 9)) return true; // 국군의 날 · 개천절 · 한글날
    return false;
  }

  // 충남 보령시 실전 기상 판정 (비·눈 소식이 조금이라도 있으면 자동 반영 + 폭염 31℃↑)
  function evaluateWeatherTheme(w) {
    if (!w || typeof w !== 'object') return { themeId: null, reason: '' };
    const temp = Number(w.temp);
    const apparent = Number(w.apparent);
    const precipProb = Number(w.precipProb || 0);
    const maxProb12h = Number(w.maxProb12h != null ? w.maxProb12h : precipProb);
    const precip = Number(w.precipitation || 0);
    const snowfall = Number(w.snowfall || 0);
    const snowSum12h = Number(w.snowSum12h || 0);
    const rainSum12h = Number(w.rainSum12h || 0);
    const code = Number(w.code || 0);

    // 1. 온열질환 주의 (기온 또는 체감온도 31℃ 이상)
    if ((Number.isFinite(apparent) && apparent >= 31) || (Number.isFinite(temp) && temp >= 31)) {
      const peak = Math.max(Number.isFinite(apparent) ? apparent : -99, Number.isFinite(temp) ? temp : -99);
      return { themeId: 'heatwave', reason: `폭염·온열질환 주의 (${peak.toFixed(1)}℃)` };
    }
    // 2. 눈 소식 (현재 눈 코드 71~77/85~86, 강설 > 0, 향후 12시간 눈 예보, 또는 강수확률 40%↑ & 기온 1℃ 이하)
    const isSnowCode = (code >= 71 && code <= 77) || code === 85 || code === 86;
    if (isSnowCode || snowfall > 0 || snowSum12h > 0 || (maxProb12h >= 40 && Number.isFinite(temp) && temp <= 1)) {
      const snowReason = snowfall > 0
        ? `강설 ${snowfall.toFixed(1)}cm/h`
        : (snowSum12h > 0 ? `오늘 눈 예보 (${snowSum12h.toFixed(1)}cm)` : (isSnowCode ? '눈 내림' : `눈 가능성 ${Math.round(maxProb12h)}%`));
      return { themeId: 'heavysnow', reason: `눈 테마 자동 적용 (${snowReason})` };
    }
    // 3. 비 소식 (현재 비/이슬비/소나기/뇌우 코드, 현재 강수 > 0, 향후 12시간 비 예보, 또는 강수확률 40%↑)
    const isRainCode = (code >= 51 && code <= 67) || (code >= 80 && code <= 82) || (code >= 95 && code <= 99);
    if (isRainCode || precip > 0 || rainSum12h >= 0.1 || maxProb12h >= 40) {
      const detail = precip > 0
        ? `강수 ${precip.toFixed(1)}mm/h`
        : (isRainCode ? '비 내림' : `강수확률 ${Math.round(maxProb12h)}%`);
      return { themeId: 'rain', reason: `비 테마 자동 적용 (${detail})` };
    }
    return { themeId: null, reason: '' };
  }

  function resolveSeasonThemeId(dateObj) {
    const d = dateObj || new Date();
    const m = d.getMonth() + 1;
    const day = d.getDate();
    if (isNationalFlagDay(d)) return 'independence';
    if (m === 12 && day >= 10 && day <= 27) return 'christmas';
    if (m === 1 && day <= 7) return 'newyear';
    if (m >= 3 && m <= 5) return 'spring';
    if (m >= 6 && m <= 8) return 'summer';
    if (m >= 9 && m <= 11) return 'autumn';
    return 'winter';
  }

  function resolveAutoThemeId(dateObj, includeWeather) {
    const d = dateObj || new Date();
    // 국경일 · 태극기 게양일은 날씨보다 우선해 품격 있는 태극기 배경 유지
    if (isNationalFlagDay(d)) return 'independence';
    if (includeWeather !== false) {
      const cachedW = readCachedThemeWeather();
      if (cachedW && (Date.now() - cachedW.fetchedAt) < 2 * 60 * 60 * 1000) {
        const wEval = evaluateWeatherTheme(cachedW);
        if (wEval.themeId) return wEval.themeId;
      }
    }
    return resolveSeasonThemeId(d);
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
      const url = 'https://api.open-meteo.com/v1/forecast?latitude=36.3334&longitude=126.6129&current=temperature_2m,apparent_temperature,precipitation,rain,snowfall,weather_code&hourly=precipitation_probability,snowfall,rain&forecast_days=1&timezone=Asia%2FSeoul';
      const res = await fetch(url, { cache: 'no-store' });
      if (!res.ok) return cached;
      const data = await res.json();
      const cur = data && data.current ? data.current : {};
      let precipProb = null;
      let maxProb12h = 0;
      let snowSum12h = 0;
      let rainSum12h = 0;
      if (data && data.hourly && Array.isArray(data.hourly.time) && Array.isArray(data.hourly.precipitation_probability)) {
        const curHourPrefix = String(cur.time || '').slice(0, 13);
        let idx = data.hourly.time.findIndex((t) => String(t).slice(0, 13) === curHourPrefix);
        if (idx < 0) {
          const hNow = new Date().getHours();
          idx = Math.min(hNow, data.hourly.precipitation_probability.length - 1);
        }
        if (idx >= 0) {
          precipProb = Number(data.hourly.precipitation_probability[idx]);
          const endIdx = Math.min(data.hourly.precipitation_probability.length, idx + 12);
          for (let h = idx; h < endIdx; h++) {
            const p = Number(data.hourly.precipitation_probability[h] || 0);
            if (Number.isFinite(p) && p > maxProb12h) maxProb12h = p;
            if (Array.isArray(data.hourly.snowfall)) {
              const s = Number(data.hourly.snowfall[h] || 0);
              if (Number.isFinite(s) && s > 0) snowSum12h += s;
            }
            if (Array.isArray(data.hourly.rain)) {
              const r = Number(data.hourly.rain[h] || 0);
              if (Number.isFinite(r) && r > 0) rainSum12h += r;
            }
          }
        }
      }
      const next = {
        temp: Number(cur.temperature_2m),
        apparent: Number(cur.apparent_temperature),
        precipitation: Number(cur.precipitation || 0),
        snowfall: Number(cur.snowfall || 0),
        code: Number(cur.weather_code || 0),
        precipProb: Number.isFinite(precipProb) ? precipProb : 0,
        maxProb12h: Number.isFinite(maxProb12h) ? maxProb12h : 0,
        snowSum12h: Number(snowSum12h.toFixed(2)),
        rainSum12h: Number(rainSum12h.toFixed(2)),
        fetchedAt: Date.now()
      };
      try { localStorage.setItem(WEATHER_CACHE_KEY, JSON.stringify(next)); } catch {}
      applyTheme();
      return next;
    } catch {
      return cached;
    }
  }

  // 대한민국 공식 태극기 방송급 3D WebGL 천 웨이브 엔진 (초선명 1536×1024 텍스처 · 대각선 3D 천 주름·빛·그림자 · 좌측 20도 배치)
  let taegeukgiRafId = null;
  let taegeukgiResizeHandler = null;
  let taegeukgiSourceCanvas = null;

  function stopTaegeukgiWave() {
    if (taegeukgiRafId) {
      cancelAnimationFrame(taegeukgiRafId);
      taegeukgiRafId = null;
    }
    if (taegeukgiResizeHandler) {
      window.removeEventListener('resize', taegeukgiResizeHandler);
      taegeukgiResizeHandler = null;
    }
  }

  function getHighResTaegeukgiSource() {
    if (taegeukgiSourceCanvas) return taegeukgiSourceCanvas;
    const W = 1536;
    const H = 1024; // 정식 3:2 비율 초고해상도
    const c = document.createElement('canvas');
    c.width = W;
    c.height = H;
    const ctx = c.getContext('2d');

    // 고급 실크/면 깃발 바탕 + 미세 직물결
    const bgGrad = ctx.createLinearGradient(0, 0, W, H);
    bgGrad.addColorStop(0, '#ffffff');
    bgGrad.addColorStop(0.55, '#fafcff');
    bgGrad.addColorStop(1, '#f3f6fb');
    ctx.fillStyle = bgGrad;
    ctx.fillRect(0, 0, W, H);

    const unit = W / 72;
    const angle = Math.atan2(2, 3); // 33.6900675 deg

    ctx.save();
    ctx.translate(W / 2, H / 2);
    ctx.scale(unit, unit);

    // 1. 대각선 1 (좌상 건☰ · 우하 곤☷ + 중앙 태극)
    ctx.save();
    ctx.rotate(angle);

    // 태극 (상단 양-홍색 #CD2E3A / 하단 음-청색 #0047A0)
    ctx.beginPath();
    ctx.arc(0, 0, 12, Math.PI, 0, false);
    ctx.closePath();
    ctx.fillStyle = '#CD2E3A';
    ctx.fill();

    ctx.beginPath();
    ctx.arc(0, 0, 12, 0, Math.PI, false);
    ctx.closePath();
    ctx.fillStyle = '#0047A0';
    ctx.fill();

    ctx.beginPath();
    ctx.arc(-6, 0, 6, 0, Math.PI * 2);
    ctx.fillStyle = '#CD2E3A';
    ctx.fill();

    ctx.beginPath();
    ctx.arc(6, 0, 6, 0, Math.PI * 2);
    ctx.fillStyle = '#0047A0';
    ctx.fill();

    // 건 (☰ 좌상단: 양효 3개)
    ctx.fillStyle = '#111827';
    [-20, -23, -26].forEach((bx) => {
      ctx.fillRect(bx, -6, 2, 12);
    });
    // 곤 (☷ 우하단: 음효 3개)
    [18, 21, 24].forEach((bx) => {
      ctx.fillRect(bx, -6, 2, 5.5);
      ctx.fillRect(bx, 0.5, 2, 5.5);
    });
    ctx.restore();

    // 2. 대각선 2 (우상 감☵ · 좌하 리☲)
    ctx.save();
    ctx.rotate(-angle);
    ctx.fillStyle = '#111827';
    // 감 (☵ 우상단: 음-양-음)
    ctx.fillRect(18, -6, 2, 5.5); ctx.fillRect(18, 0.5, 2, 5.5);
    ctx.fillRect(21, -6, 2, 12);
    ctx.fillRect(24, -6, 2, 5.5); ctx.fillRect(24, 0.5, 2, 5.5);
    // 리 (☲ 좌하단: 양-음-양)
    ctx.fillRect(-20, -6, 2, 12);
    ctx.fillRect(-23, -6, 2, 5.5); ctx.fillRect(-23, 0.5, 2, 5.5);
    ctx.fillRect(-26, -6, 2, 12);
    ctx.restore();

    ctx.restore();
    taegeukgiSourceCanvas = c;
    return c;
  }

  // 방송용 실감 3D WebGL 천 메쉬(56×38 정점) 태극기 렌더러
  function startTaegeukgiWebGLWave(canvas, shouldAnimate) {
    const gl = canvas.getContext('webgl', { alpha: true, antialias: true, premultipliedAlpha: true })
      || canvas.getContext('experimental-webgl', { alpha: true, antialias: true, premultipliedAlpha: true });
    if (!gl) return false;

    const vsSrc = `
      attribute vec2 aUV;
      uniform float uTime;
      uniform float uAspect;
      uniform float uScale;
      uniform vec2 uOffset;
      varying vec2 vUV;
      varying vec3 vNormal;

      // 대각선 천 물결 물리 높이 함수 (깃대쪽 u=0 고정 -> 우측 끝 u=1 웅장한 3D 주름)
      float flagZ(float u, float v, float t) {
        float env = pow(clamp(u, 0.0, 1.0), 1.15);
        float w1 = sin(u * 6.4 - v * 2.5 - t * 2.35) * 0.23;
        float w2 = sin(u * 10.8 + v * 3.4 - t * 3.65) * 0.085;
        float w3 = sin(u * 3.2 - v * 1.6 - t * 1.25) * 0.095;
        float flutter = sin(u * 17.5 - v * 5.2 - t * 5.4) * 0.024 * u;
        return (w1 + w2 + w3 + flutter) * env;
      }

      vec3 clothPos(float u, float v, float t) {
        float W = 2.76;
        float H = 1.84;
        float z = flagZ(u, v, t);
        float env = pow(clamp(u, 0.0, 1.0), 1.15);
        // 천이 접히면서 가로/세로로 자연스럽게 당겨지는 실제 원단 수축 효과
        float pullX = -0.10 * env * (0.5 + 0.5 * cos(u * 6.4 - v * 2.5 - t * 2.35));
        float pullY = sin(u * 5.0 - v * 1.2 - t * 2.1) * 0.055 * env;
        float x = (u - 0.5) * W + pullX;
        float y = (0.5 - v) * H + pullY;
        return vec3(x, y, z);
      }

      void main() {
        vUV = aUV;
        float eps = 0.008;
        vec3 p = clothPos(aUV.x, aUV.y, uTime);
        vec3 pu = clothPos(aUV.x + eps, aUV.y, uTime) - p;
        vec3 pv = clothPos(aUV.x, aUV.y + eps, uTime) - p;
        // 화면 앞쪽(+Z) 향하는 정확한 천 표면 법선 벡터
        vec3 n = normalize(cross(pv, pu));

        // 1) 20도 사선(좌하 -> 우상) + 미세 돌풍 기울기
        float tiltZ = 0.349065 + sin(uTime * 0.85) * 0.022;
        float cz = cos(tiltZ), sz = sin(tiltZ);
        vec3 p1 = vec3(p.x * cz - p.y * sz, p.x * sz + p.y * cz, p.z);
        vec3 n1 = vec3(n.x * cz - n.y * sz, n.x * sz + n.y * cz, n.z);

        // 2) 방송 카메라처럼 입체감 있는 Y축 3D 시점 회전 (-16도)
        float yawY = -0.28;
        float cy = cos(yawY), sy = sin(yawY);
        vec3 p2 = vec3(p1.x * cy + p1.z * sy, p1.y, -p1.x * sy + p1.z * cy);
        vec3 n2 = vec3(n1.x * cy + n1.z * sy, n1.y, -n1.x * sy + n1.z * cy);

        // 3) 원근 투영 + 좌측 대형 배치
        float camDist = 3.25;
        float depth = camDist - p2.z;
        float persp = 2.05 / max(0.8, depth);
        vec2 ndc = vec2((p2.x * uScale * persp) / uAspect + uOffset.x, p2.y * uScale * persp + uOffset.y);

        vNormal = normalize(n2);
        gl_Position = vec4(ndc, p2.z * 0.1, 1.0);
      }
    `;

    const fsSrc = `
      #ifdef GL_FRAGMENT_PRECISION_HIGH
      precision highp float;
      #else
      precision mediump float;
      #endif
      uniform sampler2D uTex;
      varying vec2 vUV;
      varying vec3 vNormal;

      void main() {
        vec4 texColor = texture2D(uTex, vUV);
        vec3 N = normalize(vNormal);
        // 키 라이트(좌상단 태양광) + 보조 반사광
        vec3 L1 = normalize(vec3(-0.38, 0.58, 0.72));
        vec3 L2 = normalize(vec3(0.52, -0.25, 0.82));
        vec3 V = vec3(0.0, 0.0, 1.0);

        float diff1 = max(dot(N, L1), 0.0);
        float diff2 = max(dot(N, L2), 0.0);
        // 실크 천 주름 광택(스페큘러)
        vec3 H1 = normalize(L1 + V);
        float spec = pow(max(dot(N, H1), 0.0), 22.0) * 0.24;

        // 입체 주름 명암: 깊은 골은 부드럽게 어둡고(0.62), 마루는 화사하게 빛남(1.12)
        float light = 0.56 + diff1 * 0.44 + diff2 * 0.14;
        // 미세 직물결 표현
        float weave = 0.985 + 0.015 * sin(vUV.x * 260.0) * sin(vUV.y * 180.0);
        vec3 finalRgb = clamp(texColor.rgb * light * weave + vec3(spec), 0.0, 1.0);

        // 가장자리 살짝 부드럽게 안티앨리어싱
        float edgeX = smoothstep(0.0, 0.008, vUV.x) * smoothstep(1.0, 0.992, vUV.x);
        float edgeY = smoothstep(0.0, 0.012, vUV.y) * smoothstep(1.0, 0.988, vUV.y);
        float alpha = texColor.a * edgeX * edgeY;
        gl_FragColor = vec4(finalRgb * alpha, alpha);
      }
    `;

    function compile(type, src) {
      const sh = gl.createShader(type);
      gl.shaderSource(sh, src);
      gl.compileShader(sh);
      if (!gl.getShaderParameter(sh, gl.COMPILE_STATUS)) {
        gl.deleteShader(sh);
        return null;
      }
      return sh;
    }

    const vs = compile(gl.VERTEX_SHADER, vsSrc);
    const fs = compile(gl.FRAGMENT_SHADER, fsSrc);
    if (!vs || !fs) return false;

    const prog = gl.createProgram();
    gl.attachShader(prog, vs);
    gl.attachShader(prog, fs);
    gl.linkProgram(prog);
    if (!gl.getProgramParameter(prog, gl.LINK_STATUS)) return false;
    gl.useProgram(prog);

    // 56 x 38 고밀도 천 메쉬 생성
    const cols = 56;
    const rows = 38;
    const uvs = [];
    const indices = [];
    for (let r = 0; r <= rows; r++) {
      for (let c = 0; c <= cols; c++) {
        uvs.push(c / cols, r / rows);
      }
    }
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const a = r * (cols + 1) + c;
        const b = a + 1;
        const d = a + (cols + 1);
        const e = d + 1;
        indices.push(a, d, b, b, d, e);
      }
    }

    const uvBuf = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, uvBuf);
    gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(uvs), gl.STATIC_DRAW);
    const aUVLoc = gl.getAttribLocation(prog, 'aUV');
    gl.enableVertexAttribArray(aUVLoc);
    gl.vertexAttribPointer(aUVLoc, 2, gl.FLOAT, false, 0, 0);

    const idxBuf = gl.createBuffer();
    gl.bindBuffer(gl.ELEMENT_ARRAY_BUFFER, idxBuf);
    gl.bufferData(gl.ELEMENT_ARRAY_BUFFER, new Uint16Array(indices), gl.STATIC_DRAW);

    // 초고해상도 1536×1024 태극기 텍스처 바인딩 (선형 필터링)
    const srcCanvas = getHighResTaegeukgiSource();
    const tex = gl.createTexture();
    gl.activeTexture(gl.TEXTURE0);
    gl.bindTexture(gl.TEXTURE_2D, tex);
    gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, false);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
    gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
    gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, srcCanvas);
    gl.uniform1i(gl.getUniformLocation(prog, 'uTex'), 0);

    const uTimeLoc = gl.getUniformLocation(prog, 'uTime');
    const uAspectLoc = gl.getUniformLocation(prog, 'uAspect');
    const uScaleLoc = gl.getUniformLocation(prog, 'uScale');
    const uOffsetLoc = gl.getUniformLocation(prog, 'uOffset');

    gl.enable(gl.BLEND);
    gl.blendFunc(gl.ONE, gl.ONE_MINUS_SRC_ALPHA);
    gl.clearColor(0, 0, 0, 0);

    const syncViewport = () => {
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const w = Math.max(1, Math.round(window.innerWidth * dpr));
      const h = Math.max(1, Math.round(window.innerHeight * dpr));
      if (canvas.width !== w || canvas.height !== h) {
        canvas.width = w;
        canvas.height = h;
      }
      gl.viewport(0, 0, canvas.width, canvas.height);
    };
    syncViewport();

    const drawGlFrame = (tSec) => {
      syncViewport();
      const aspect = Math.max(0.4, canvas.width / Math.max(1, canvas.height));
      const isMob = window.innerWidth < 640;
      // 좌측 중심 초대형 배치 (가장자리가 시원하게 잘리며 화면 왼쪽을 가득 채움)
      const scale = isMob ? 0.92 : 1.18;
      const offsetX = isMob ? -0.18 : -0.34;
      const offsetY = isMob ? 0.04 : -0.02;

      gl.clear(gl.COLOR_BUFFER_BIT);
      gl.uniform1f(uTimeLoc, tSec);
      gl.uniform1f(uAspectLoc, aspect);
      gl.uniform1f(uScaleLoc, scale);
      gl.uniform2f(uOffsetLoc, offsetX, offsetY);
      gl.drawElements(gl.TRIANGLES, indices.length, gl.UNSIGNED_SHORT, 0);
    };

    // 사용자의 [효과 켜기] 설정을 그대로 존중 (윈도우 시스템 애니메이션 절약 설정 때문에 강제 정지되지 않도록 함)
    const animate = Boolean(shouldAnimate);

    taegeukgiResizeHandler = () => {
      if (!animate) drawGlFrame(1.4);
    };
    window.addEventListener('resize', taegeukgiResizeHandler);

    if (!animate) {
      drawGlFrame(1.4); // 정지 상태에서도 입체적으로 우아하게 휘날리는 순간 포착
      return true;
    }

    let startTs = 0;
    const loop = (ts) => {
      if (!document.body.contains(canvas)) {
        stopTaegeukgiWave();
        return;
      }
      if (!document.hidden) {
        if (!startTs) startTs = ts;
        drawGlFrame((ts - startTs) / 1000);
      }
      taegeukgiRafId = requestAnimationFrame(loop);
    };
    taegeukgiRafId = requestAnimationFrame(loop);
    return true;
  }

  function startTaegeukgiCanvasFallback(wm, shouldAnimate) {
    // WebGL 비활성 PC에서도 새 2D 캔버스로 150분할 물리 휘날림 애니메이션 그대로 작동!
    const canvas = document.createElement('canvas');
    canvas.className = 'op-taegeukgi-canvas is-2d-fallback';
    wm.innerHTML = '';
    wm.appendChild(canvas);

    const src = getHighResTaegeukgiSource();
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const logicalW = 1200;
    const logicalH = 1040;
    const padY = 120;
    const flagH = 800;
    canvas.width = Math.round(logicalW * dpr);
    canvas.height = Math.round(logicalH * dpr);
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.scale(dpr, dpr);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';

    const strips = 150;
    const srcStep = src.width / strips;
    const drawFrame = (phase) => {
      ctx.clearRect(0, 0, logicalW, logicalH);
      let cursorX = 0;
      for (let i = 0; i < strips; i++) {
        const t = i / (strips - 1);
        const env = Math.pow(t, 1.25);
        const k1 = t * 7.6 - phase * 2.55;
        const k2 = t * 14.2 - phase * 4.1;
        const gust = 0.9 + 0.2 * Math.sin(phase * 0.9);
        const waveVal = (Math.sin(k1) + 0.24 * Math.sin(k2)) * gust;
        const slopeVal = (Math.cos(k1) * 0.82 + 0.32 * Math.cos(k2)) * gust;
        const dy = waveVal * 96 * env;
        const stripDrawW = srcStep * (1 - Math.abs(slopeVal) * 0.08 * env);
        const drawH = flagH * (1 + slopeVal * 0.025 * env);
        const drawY = padY + dy - (drawH - flagH) * 0.5;
        ctx.drawImage(src, i * srcStep, 0, srcStep + 0.8, src.height, cursorX, drawY, stripDrawW + 0.9, drawH);
        const shade = slopeVal * env;
        if (shade > 0.04) {
          ctx.fillStyle = `rgba(255,255,255,${Math.min(0.4, shade * 0.36).toFixed(3)})`;
          ctx.fillRect(cursorX, drawY, stripDrawW + 0.9, drawH);
        } else if (shade < -0.04) {
          ctx.fillStyle = `rgba(15,23,42,${Math.min(0.28, -shade * 0.24).toFixed(3)})`;
          ctx.fillRect(cursorX, drawY, stripDrawW + 0.9, drawH);
        }
        cursorX += stripDrawW;
      }
    };

    if (!shouldAnimate) {
      drawFrame(0.85);
      return;
    }
    let startTs = 0;
    const loop = (ts) => {
      if (!document.body.contains(canvas)) {
        stopTaegeukgiWave();
        return;
      }
      if (!document.hidden) {
        if (!startTs) startTs = ts;
        drawFrame((ts - startTs) / 1000);
      }
      taegeukgiRafId = requestAnimationFrame(loop);
    };
    taegeukgiRafId = requestAnimationFrame(loop);
  }

  function renderThemeWatermarkLayer(themeId, fxEnabled) {
    if (!document.body) return;
    let wm = document.getElementById('op-theme-watermark');
    if (themeId !== 'independence') {
      stopTaegeukgiWave();
      if (wm) wm.remove();
      return;
    }
    const wantAnimate = fxEnabled !== false;
    let canvas = wm ? wm.querySelector('canvas.op-taegeukgi-canvas') : null;
    if (!wm || !canvas) {
      if (wm) wm.remove();
      wm = document.createElement('div');
      wm.id = 'op-theme-watermark';
      wm.setAttribute('aria-hidden', 'true');
      canvas = document.createElement('canvas');
      canvas.className = 'op-taegeukgi-canvas';
      wm.appendChild(canvas);
      document.body.insertBefore(wm, document.body.firstChild);
    }
    const modeKey = wantAnimate ? 'wave' : 'still';
    if (wm.getAttribute('data-wave-mode') !== modeKey) {
      wm.setAttribute('data-wave-mode', modeKey);
      stopTaegeukgiWave();
      const okGl = startTaegeukgiWebGLWave(canvas, wantAnimate);
      if (!okGl) startTaegeukgiCanvasFallback(wm, wantAnimate);
    }
  }

  function renderThemeFxLayer(themeId, fxEnabled) {
    if (!document.body) return;
    renderThemeWatermarkLayer(themeId, fxEnabled);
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
