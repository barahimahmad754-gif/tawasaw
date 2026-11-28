/* تواصَوا — عامل الخلفية: يستقبل الإشعارات ويعرضها ويسجّل «نعم/لا» من الإشعار نفسه */
const CFG_CACHE = 'tawasaw-cfg';

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));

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
      : [{ action: 'yes', title: '✅ نعم' }, { action: 'no', title: '❌ لا' }],
  })));
})()));

self.addEventListener('notificationclick', e => {
  const n = e.notification;
  const taskId = (n.data || {}).taskId, link = (n.data || {}).link;
  n.close();
  if (e.action === 'open' && /^https?:\/\//i.test(link || '')) {
    e.waitUntil(self.clients.openWindow(link));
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
