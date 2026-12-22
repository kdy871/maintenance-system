/**
 * ONE PLANT PWA Service Worker
 * - Google Apps Script / Google Sheets 요청은 절대 가로채지 않음 (시트 데이터 입출력 100% 무간섭)
 * - 동일 출처 정적 파일(HTML/JS/CSS/아이콘)은 2초 타임아웃 Network-First로 약전계에서도 즉시 열림 + 백그라운드 최신화
 * - 외부 정적 CDN(폰트/아이콘/Tailwind)은 Cache-First로 재방문 시 즉시 로딩
 */

const CACHE_NAME = 'oneplant-shell-v156';
const CDN_CACHE_NAME = 'oneplant-cdn-v2';
const NETWORK_TIMEOUT_MS = 2000;

const APP_SHELL_URLS = [
  './',
  './index.html',
  './theme.html',
  './manifest.json',
  './logo.png',
  './icons/icon-180.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './shared/config.js',
  './shared/pwa.css',
  './shared/pwa-init.js',
  './work-orders/selector.html',
  './work-orders/row-editor.js',
  './work-orders/photo-register.js',
  './work-orders/total_stats.html',
  './work-orders/history_analysis.html',
  './preventive-inspection/index.html',
  './preventive-inspection/review.html',
  './preventive-inspection/trend.html',
  './preventive-inspection/schedule.html',
  './preventive-inspection/schedule-engine.js',
  './preventive-inspection/manual.html',
  './preventive-inspection/photo-ocr.js',
  './preventive-inspection/ep-ocr.js',
  './brush-status/inspector.html',
  './brush-status/index.html',
  './brush-status/dashboard.html',
  './brush-status/monthly_stats.html',
  './soot-blower-app/index.html',
  './dues-app/index.html'
];

const STATIC_CDN_HOSTS = [
  'cdn.jsdelivr.net',
  'unpkg.com',
  'fonts.googleapis.com',
  'fonts.gstatic.com'
];

function isStaticCdnHost(hostname) {
  return STATIC_CDN_HOSTS.some((h) => hostname === h || hostname.endsWith('.' + h));
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      // 개별 항목 실패가 설치 전체를 막지 않도록 안전하게 캐싱
      return Promise.allSettled(
        APP_SHELL_URLS.map((url) =>
          cache.add(new Request(url, { cache: 'reload' })).catch(() => null)
        )
      );
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME && key !== CDN_CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;

  // 1. POST/PUT/DELETE 등 쓰기 요청은 절대 가로채지 않음
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // 2. Google Apps Script / Sheets / 사내·외부 API 요청은 100% 브라우저 직접 통신
  if (
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('script.googleusercontent.com') ||
    url.hostname.includes('docs.google.com') ||
    url.hostname.includes('komipo.co.kr') ||
    url.hostname.includes('open-meteo.com')
  ) {
    return;
  }

  // 3. 외부 정적 CDN(폰트·아이콘·CSS): Cache-First (약전계 즉시 로딩 + 오프라인 지원)
  if (url.origin !== self.location.origin && isStaticCdnHost(url.hostname)) {
    event.respondWith(
      caches.open(CDN_CACHE_NAME).then((cache) =>
        cache.match(req).then((cached) => {
          if (cached) return cached;
          return fetch(req).then((networkRes) => {
            if (networkRes && (networkRes.status === 200 || networkRes.type === 'opaque')) {
              cache.put(req, networkRes.clone()).catch(() => {});
            }
            return networkRes;
          });
        })
      )
    );
    return;
  }

  // 4. 동일 출처(우리 앱 파일들): 2초 타임아웃 Network-First + 캐시 폴백 + 백그라운드 캐시 최신화
  if (url.origin === self.location.origin) {
    event.respondWith(
      new Promise((resolve) => {
        let settled = false;
        const finish = (res) => {
          if (!settled) {
            settled = true;
            resolve(res);
          }
        };

        const serveFromCache = () =>
          caches.match(req, { ignoreSearch: true }).then((cached) => {
            if (cached) return cached;
            if (req.mode === 'navigate') {
              return caches.match('./index.html');
            }
            return null;
          });

        // 전파가 약할 때 2초 이상 응답이 없으면 캐시에서 즉시 화면 표시
        const timeoutId = setTimeout(() => {
          serveFromCache().then((cached) => {
            if (cached) finish(cached);
          });
        }, NETWORK_TIMEOUT_MS);

        fetch(req)
          .then((networkRes) => {
            clearTimeout(timeoutId);
            if (networkRes && networkRes.status === 200 && networkRes.type === 'basic') {
              const cloned = networkRes.clone();
              caches.open(CACHE_NAME).then((cache) => cache.put(req, cloned)).catch(() => {});
            }
            finish(networkRes);
          })
          .catch(() => {
            clearTimeout(timeoutId);
            serveFromCache().then((cached) => {
              finish(cached || Response.error());
            });
          });
      })
    );
  }
});
