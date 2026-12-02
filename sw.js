// 홈 화면 바로가기 설치를 위한 최소 서비스 워커입니다. 모든 요청은 네트워크를 그대로 사용합니다.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', event => event.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
