/* تواصَوا — عامل الخلفية
 * ١) يحفظ ملفات التطبيق على الجهاز ليفتح فوراً (وحتى بدون إنترنت)
 * ٢) يستقبل الإشعارات ويعرضها، ويسجّل «نعم» من الإشعار نفسه
 */
const SHELL = 'tawasaw-shell-v5';
const CFG_CACHE = 'tawasaw-cfg';
const ASSETS = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(ASSETS.map(a => new Request(a, { cache: 'reload' })))).catch(() => {}).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k !== SHELL && k !== CFG_CACHE).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});

/* الشبكة أولاً للصفحة (لتصل التحديثات)، مع الرجوع للنسخة المحفوظة عند البطء أو انقطاع الإنترنت */
async function networkFirst(req) {
  const cache = await caches.open(SHELL);
  try {
    const res = await Promise.race([
      fetch(req, { cache: 'no-cache' }),   // تجاوز ذاكرة المتصفح: يجلب أحدث نسخة دائماً
      new Promise((_, rej) => setTimeout(() => rej(new Error('slow')), 6000)),
    ]);
    if (res && res.ok) cache.put(req, res.clone());
    return res;
  } catch (e) {
    return (await cache.match(req, { ignoreSearch: true })) || (await cache.match('index.html')) || Response.error();
  }
}
/* المحفوظ أولاً للأيقونات والخطوط، مع تحديثه في الخلفية */
async function staleWhileRevalidate(req) {
  const cache = await caches.open(SHELL);
  const hit = await cache.match(req);
  const net = fetch(req).then(res => { if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone()); return res; }).catch(() => hit);
  return hit || net;
}
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin === location.origin) {
    if (req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname.endsWith('/')) e.respondWith(networkFirst(req));
    else if (!url.pathname.endsWith('sw.js')) e.respondWith(staleWhileRevalidate(req));
  } else if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(staleWhileRevalidate(req));
  }
});

/* ===== الإشعارات ===== */
async function cfg() {
  const c = await caches.open(CFG_CACHE);
  const r = await c.match('/__tawasaw_cfg');
  return r ? r.json() : null;
}
async function api(action, payload) {
  const c = await cfg();
  if (!c || !c.api || !c.token) throw new Error('no-config');
  const res = await fetch(c.api, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ token: c.token, action, payload: payload || {} }),
  });
  const j = await res.json();
  if (!j.ok) throw new Error(j.error);
  return j.data;
}

self.addEventListener('push', e => e.waitUntil((async () => {
  let items = null;
  try { items = (await api('pending')).items; } catch (err) { items = null; }
  if (items === null) items = [{ title: 'تواصَوا', body: 'لديك تذكير جديد — اضغط للفتح', tag: 'generic' }];
  if (!items.length) return;
  await Promise.all(items.map(n => self.registration.showNotification(n.title, {
    body: n.body,
    tag: n.tag || n.id,
    renotify: true,
    dir: 'rtl',
    lang: 'ar',
    icon: 'icon-192.png',
    badge: 'icon-192.png',
    requireInteraction: (n.priority || 3) >= 4,
    vibrate: (n.priority || 3) >= 4 ? [200, 100, 200, 100, 300] : [150],
    data: { taskId: n.taskId || '', link: n.link || '' },
    actions: !n.taskId ? []
      : n.link ? [{ action: 'yes', title: '✅ نعم' }, { action: 'open', title: '▶️ افتح الرابط' }]
      : n.weekly ? [{ action: 'yes', title: '✅ أتممتها' }, { action: 'later', title: '⏭ ليس بعد' }]
      : [{ action: 'yes', title: '✅ نعم' }, { action: 'no', title: '❌ لا' }],
  })));
  const wins = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
  wins.forEach(w => w.postMessage({ type: 'refresh' }));
})()));

self.addEventListener('notificationclick', e => {
  const n = e.notification;
  const taskId = (n.data || {}).taskId, link = (n.data || {}).link;
  n.close();
  if (e.action === 'open' && /^https?:\/\//i.test(link || '')) {
    e.waitUntil(self.clients.openWindow(link));
    return;
  }
  if (taskId && e.action === 'later') {
    e.waitUntil(api('snooze', { taskId }).then(() => self.registration.showNotification('حسناً، نذكّرك غداً 🤍', {
      body: 'لا تذكير لهذه المهمة بقية اليوم', tag: 'ack', silent: true, dir: 'rtl', lang: 'ar', icon: 'icon-192.png',
    })).catch(() => openApp()));
    return;
  }
  if (taskId && (e.action === 'yes' || e.action === 'no')) {
    e.waitUntil((async () => {
      try {
        await api('answer', { taskId, value: e.action });
        await self.registration.showNotification(e.action === 'yes' ? 'بارك الله فيك ✅' : 'سُجّلت إجابتك 🤍', {
          body: 'توقّف التذكير لهذا اليوم', tag: 'ack', silent: true, dir: 'rtl', lang: 'ar', icon: 'icon-192.png',
        });
        setTimeout(() => self.registration.getNotifications({ tag: 'ack' }).then(l => l.forEach(x => x.close())), 4000);
        const wins = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
        wins.forEach(w => w.postMessage({ type: 'refresh' }));
      } catch (err) {
        await openApp();
      }
    })());
    return;
  }
  e.waitUntil(openApp());
});

async function openApp() {
  const wins = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
  for (const w of wins) {
    if ('focus' in w) { w.postMessage({ type: 'refresh' }); return w.focus(); }
  }
  return self.clients.openWindow(self.registration.scope);
}
