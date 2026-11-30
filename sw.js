// Service Worker بسيط — مطلوب من المتصفح عشان يعتبر الموقع "تطبيق قابل للتثبيت"
self.addEventListener('install', (e) => {
    self.skipWaiting();
});

self.addEventListener('activate', (e) => {
    self.clients.claim();
});

self.addEventListener('fetch', (e) => {
    // مفيش تخزين مؤقت (cache) حاليًا — بس وجود هذا الحدث كافٍ لتفعيل خاصية التثبيت
});

// ===== إشعارات فورية (push) =====
self.addEventListener('push', (e) => {
    let d = {};
    try { d = e.data.json(); } catch (x) {}
    e.waitUntil(self.registration.showNotification(d.title || 'منصة النجم', {
        body: d.body || '',
        data: { url: d.url || '/' },
        dir: 'rtl',
        lang: 'ar',
        tag: 'najm-' + Date.now(),
        renotify: true,
        silent: false,
        vibrate: [200, 100, 200],
        requireInteraction: false
    }));
});

self.addEventListener('notificationclick', (e) => {
    e.notification.close();
    const u = (e.notification.data && e.notification.data.url) || '/';
    e.waitUntil(clients.matchAll({ type: 'window', includeUncontrolled: true }).then((list) => {
        for (const c of list) { if ('focus' in c) return c.focus(); }
        return clients.openWindow(u);
    }));
});
