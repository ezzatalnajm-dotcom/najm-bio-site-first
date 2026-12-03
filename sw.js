// Service Worker بسيط — مطلوب من المتصفح عشان يعتبر الموقع "تطبيق قابل للتثبيت"
self.addEventListener('install', (e) => {
    self.skipWaiting();
});

self.addEventListener('activate', (e) => {
    self.clients.claim();
});

// ===== زر الرجوع: يُضاف لصفحات الاختبارات والمحتوى (غير الرئيسية) =====
const NAJM_BACK_SNIPPET = "<script>(function(){try{if(window.top!==window||document.getElementById('najmBackBtn'))return;var b=document.createElement('button');b.id='najmBackBtn';b.type='button';b.textContent='\\u2190 \\u0631\\u062c\\u0648\\u0639';b.setAttribute('aria-label','\\u0631\\u062c\\u0648\\u0639');b.style.cssText='position:fixed;bottom:calc(env(safe-area-inset-bottom,0px) + 16px);left:10px;z-index:2147483000;background:rgba(15,43,61,.9);color:#fff;border:1px solid rgba(255,255,255,.4);border-radius:999px;padding:6px 12px;font:700 12px Cairo,sans-serif;cursor:pointer;box-shadow:0 2px 8px rgba(0,0,0,.3)';b.onclick=function(){if(history.length>1){history.back();}else{location.href='/';}};(document.body||document.documentElement).appendChild(b);if(history.length<=1){history.pushState({najmBack:1},'',location.href);addEventListener('popstate',function(){location.replace('/');});}}catch(e){}})();</script>";

function najmWantsBack(req) {
    try {
        if (req.mode !== 'navigate' || req.method !== 'GET') return false;
        const u = new URL(req.url);
        if (u.origin !== self.location.origin) return false;
        const p = decodeURIComponent(u.pathname);
        if (!/\.html$/i.test(p)) return false;
        if (/(^|\/)index\.html$/i.test(p)) return false;
        return true;
    } catch (x) { return false; }
}

self.addEventListener('fetch', (e) => {
    if (!najmWantsBack(e.request)) return;
    e.respondWith((async () => {
        try {
            const r = await fetch(e.request);
            const ct = r.headers.get('content-type') || '';
            if (!r.ok || r.status !== 200 || ct.indexOf('text/html') === -1) return r;
            const t = await r.text();
            const i = t.toLowerCase().lastIndexOf('</body>');
            if (i < 0) return new Response(t, { status: r.status, statusText: r.statusText, headers: r.headers });
            const h = new Headers(r.headers);
            h.delete('content-length'); h.delete('content-encoding');
            return new Response(t.slice(0, i) + NAJM_BACK_SNIPPET + t.slice(i), { status: 200, statusText: 'OK', headers: h });
        } catch (x) {
            return fetch(e.request);
        }
    })());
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
