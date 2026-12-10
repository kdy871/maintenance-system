/**
 * ONE PLANT PWA Service Worker
 * - Google Apps Script / Google Sheets 요청은 절대 가로채지 않음 (시트 데이터 입출력 100% 무간섭)
 * - 동일 출처 정적 파일(HTML/JS/CSS/아이콘)은 Network-First 전략으로 최신화 유지 + 오프라인 캐시 폴백
 */

const CACHE_NAME = 'oneplant-shell-v76';

const APP_SHELL_URLS = [
  './',
  './index.html',
  './manifest.json',
  './logo.png',
  './icons/icon-180.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './shared/config.js',
  './shared/pwa.css',
  './shared/pwa-init.js',
  './work-orders/selector.html',
  './work-orders/index.html',
  './work-orders/boiler.html',
  './work-orders/power.html',
  './work-orders/electronics.html',
  './work-orders/desulfurization.html',
  './work-orders/row-editor.js',
  './work-orders/total_stats.html',
  './work-orders/history_analysis.html',
  './preventive-inspection/index.html',
  './preventive-inspection/review.html',
  './preventive-inspection/trend.html',
  './preventive-inspection/manual.html',
  './preventive-inspection/photo-ocr.js',
  './brush-status/inspector.html',
  './brush-status/index.html',
  './brush-status/dashboard.html',
  './brush-status/monthly_stats.html',
  './soot-blower-app/index.html',
  './dues-app/index.html'
];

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
          .filter((key) => key !== CACHE_NAME)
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

  // 2. Google Apps Script / Sheets / 외부 API 요청은 100% 브라우저 직접 통신
  if (
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('script.googleusercontent.com') ||
    url.hostname.includes('docs.google.com') ||
    url.hostname.includes('komipo.co.kr')
  ) {
    return;
  }

  // 3. 동일 출처(우리 앱 파일들): Network-First + 캐시 폴백
  if (url.origin === self.location.origin) {
    event.respondWith(
      fetch(req)
        .then((networkRes) => {
          if (networkRes && networkRes.status === 200 && networkRes.type === 'basic') {
            const cloned = networkRes.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, cloned)).catch(() => {});
          }
          return networkRes;
        })
        .catch(() =>
          caches.match(req, { ignoreSearch: true }).then((cached) => {
            if (cached) return cached;
            if (req.mode === 'navigate') {
              return caches.match('./index.html');
            }
            return Response.error();
          })
        )
    );
  }
});
