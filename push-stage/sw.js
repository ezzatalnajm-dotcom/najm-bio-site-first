self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('push', e => {
  let d = {}; try { d = e.data.json(); } catch (x) {}
  e.waitUntil(self.registration.showNotification(d.title || 'منصة النجم', { body: d.body || '', icon: '/icon-192.png', data: { url: d.url || '/' }, dir: 'rtl', lang: 'ar', tag: 'najm-' + Date.now(), renotify: true, silent: false, vibrate: [200, 100, 200] }));
});
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const u = (e.notification.data && e.notification.data.url) || '/';
  e.waitUntil(clients.matchAll({ type: 'window', includeUncontrolled: true }).then(l => { for (const c of l) { if ('focus' in c) { c.navigate(u); return c.focus(); } } return clients.openWindow(u); }));
});
