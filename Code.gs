/**
 * تواصَوا — مهام وتذكيرات بين الأصحاب
 * «وَتَوَاصَوْا بِالْحَقِّ وَتَوَاصَوْا بِالصَّبْرِ»
 *
 * الخادم: Google Apps Script (مجاني، يعمل على حسابك في Google)
 * الإشعارات: Web Push من داخل التطبيق نفسه (بدون تطبيقات إضافية)
 * البيانات: ملف Google Sheets يُنشأ تلقائياً عند تشغيل setup
 */

const CONFIG = {
  TZ: 'Asia/Riyadh',
  APP_NAME: 'تواصَوا',
  PAGE_URL: 'https://barahimahmad754-gif.github.io/tawasaw/',       // رابط الواجهة على GitHub Pages (مثل https://name.github.io/tawasaw/) — اتركه فارغاً لاستخدام رابط Google
  TICK_MINUTES: 5,      // كل كم دقيقة يفحص الخادم المهام (1، 5، 10، 15، 30)
  HISTORY_DAYS: 60,     // كم يوماً من السجل يُرسل للواجهة
  KEEP_DAYS: 400,       // السجل الأقدم من هذا يُنقل إلى ورقة «Archive» ليبقى التطبيق سريعاً
  QUEUE_MS: 3 * 3600000, // الإشعار الذي لم يصل خلال ٣ ساعات لا فائدة منه
};

const SHEETS = {
  Users: ['id', 'json'],
  Tasks: ['id', 'json'],
  Responses: ['date', 'taskId', 'userId', 'value', 'ts'],
};

const COLORS = ['#0f766e', '#b45309', '#7c3aed', '#be123c', '#1d4ed8', '#4d7c0f'];
const INTERVALS = [0, 15, 30, 60, 120, 180, 240];

/* ============================================================
 * ١) الإعداد — شغّل هذه الدالة مرة واحدة من المحرر
 * ============================================================ */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(CONFIG.APP_NAME + ' — البيانات');
    props.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(SHEETS).forEach(function (name) {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.getRange('A:C').setNumberFormat('@'); // نص صريح حتى لا تتحول التواريخ
    sh.setFrozenRows(1);
  });
  ss.getSheets().forEach(function (s) { if (!SHEETS[s.getName()]) ss.deleteSheet(s); });

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(CONFIG.TICK_MINUTES).create();
  Logger.log('✅ تم الإعداد. قاعدة البيانات: ' + ss.getUrl());
}

/* ============================================================
 * ٢) نقطة دخول تطبيق الويب
 * ============================================================ */
/** فتح رابط Google مباشرة يحوّل إلى التطبيق على GitHub */
function doGet() {
  const url = pageUrl_();
  return HtmlService.createHtmlOutput('<meta charset="utf-8"><p style="font:18px sans-serif;text-align:center;margin-top:40px">'
    + '<a href="' + esc_(url) + '" target="_top">افتح تطبيق ' + CONFIG.APP_NAME + '</a></p>'
    + '<script>top.location.href=' + JSON.stringify(url) + '</script>').setTitle(CONFIG.APP_NAME);
}

/** واجهة GitHub Pages تتصل من هنا (POST بنص JSON) */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = api(b.token, b.action, b.payload);
  } catch (err) {
    out = JSON.stringify({ ok: false, error: String((err && err.message) || err) });
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/** الواجهة تستدعي هذه الدالة فقط */
function api(token, action, payload) {
  try {
    return JSON.stringify({ ok: true, data: handle_(String(token || ''), String(action || ''), payload || {}) });
  } catch (err) {
    const m = String((err && err.message) || err);
    // أخطاء مؤقتة من Google (ازدحام/مهلة): الواجهة تعيد المحاولة تلقائياً بدل أن تضيع الإجابة
    const retry = /lock|timed? ?out|timeout|Service|Exceeded|try again|temporar/i.test(m);
    return JSON.stringify({ ok: false, error: retry ? 'الخادم مشغول — سيُعاد الإرسال تلقائياً' : m, retry: retry });
  }
}

function handle_(token, action, p) {
  if (action === 'status') {
    const ready = !!PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    return { ready: ready, initialized: ready ? readTable_('Users').length > 0 : false, appName: CONFIG.APP_NAME };
  }
  // القراءة لا تحتاج قفلاً (أسرع)، والكتابة فقط تنتظر دورها
  const needLock = !/^(boot|login|pending)$/.test(action);
  const lock = LockService.getScriptLock();
  if (needLock) lock.waitLock(20000);
  try {
    const users = readTable_('Users');
    // الدخول: الاسم + رمز سري من ٤ أرقام (لا تُعرض قائمة الأسماء لأحد)
    if (action === 'login') {
      const name = String(p.name || '').trim();
      const u = users.filter(function (x) { return sameName_(x.name, name); })[0];
      const cache = CacheService.getScriptCache();
      const fk = 'fail|' + (u ? u.id : name);
      const fails = Number(cache.get(fk) || 0);
      if (fails >= 5) throw new Error('محاولات كثيرة — انتظر ربع ساعة ثم حاول');
      if (!u || !u.pinHash || u.pinHash !== pinHash_(u, p.pin)) {
        cache.put(fk, String(fails + 1), 900);
        if (u && !u.pinHash) throw new Error('هذا الحساب لم يضع رمزاً سرياً بعد — ادخل من جهازه المعتاد وضع الرمز');
        throw new Error('الاسم أو الرمز غير صحيح');
      }
      cache.remove(fk);
      return { token: u.token };
    }
    if (action === 'join' || action === 'init') {
      if (users.length >= 20) throw new Error('وصلت للحد الأعلى من الأشخاص');
      const name = cleanName_(p.name);
      if (users.some(function (u) { return sameName_(u.name, name); })) throw new Error('هذا الاسم مستخدم — اختر اسماً آخر أو ادخل من «دخول»');
      validPin_(p.pin);
      const u = newUser_(name, users.length === 0, users.length);
      u.pinSalt = rid_(16); u.pinHash = pinHash_(u, p.pin);
      users.push(u);
      writeTable_('Users', users);
      // أضِف الشخص الجديد تلقائياً إلى المهام الجماعية («الجميع»)
      const tasks = readTable_('Tasks');
      let changed = false;
      tasks.forEach(function (t) {
        const legacyShared = !t.private && t.everyone === undefined && t.assignees.length === 1 && t.assignees[0] === t.owner;
        if (t.everyone || legacyShared) {
          t.everyone = true;
          if (t.assignees.indexOf(u.id) < 0) { t.assignees.push(u.id); changed = true; }
        }
      });
      if (changed) writeTable_('Tasks', tasks);
      return { token: u.token };
    }
    const me = users.filter(function (u) { return u.token === token; })[0];
    if (!me) throw new Error('اختر اسمك من جديد');

    switch (action) {
      case 'boot': return boot_(me);
      case 'answer': answerCore_(me, p); return boot_(me);
      case 'saveTask': saveTask_(me, p); return boot_(me);
      case 'toggleTask': {
        const tasks = readTable_('Tasks');
        const t = findTask_(tasks, p.id, me, true);
        t.active = !!p.active; t.updated = Date.now();
        writeTable_('Tasks', tasks);
        return boot_(me);
      }
      case 'deleteTask': {
        const tasks = readTable_('Tasks');
        findTask_(tasks, p.id, me, true);
        writeTable_('Tasks', tasks.filter(function (t) { return t.id !== p.id; }));
        return boot_(me);
      }
      case 'updateMe': {
        const nm = cleanName_(p.name);
        if (users.some(function (u) { return u.id !== me.id && sameName_(u.name, nm); })) throw new Error('هذا الاسم مستخدم عند شخص آخر — اختر اسماً مختلفاً');
        me.name = nm;
        me.quietStart = validTime_(p.quietStart, '');
        me.quietEnd = validTime_(p.quietEnd, '');
        me.paused = !!p.paused;
        if (COLORS.indexOf(p.color) >= 0) me.color = p.color;
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'setPin': {
        if (me.pinHash && me.pinHash !== pinHash_(me, p.oldPin)) throw new Error('الرمز الحالي غير صحيح');
        validPin_(p.pin);
        me.pinSalt = rid_(16); me.pinHash = pinHash_(me, p.pin);
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'deleteMe': {
        if (me.pinHash && me.pinHash !== pinHash_(me, p.pin)) throw new Error('الرمز السري غير صحيح');
        if (me.admin && users.length > 1) throw new Error('أنت المشرف — لا يمكن حذف حسابك وأصحابك ما زالوا فيه');
        removeUser_(users, me.id);
        return { deleted: true };
      }
      case 'removeUser': {
        if (!me.admin) throw new Error('هذه الصلاحية لصاحب التطبيق فقط');
        if (p.id === me.id) throw new Error('لا يمكنك حذف نفسك');
        removeUser_(users, p.id);
        return boot_(me);
      }
      case 'testNotify': {
        if (!(me.subs || []).length) throw new Error('فعّل الإشعارات على جهازك أولاً');
        const ok = push_(me, {
          title: '🔔 ' + CONFIG.APP_NAME + ' يعمل!',
          body: 'أهلاً ' + me.name + '، الإشعارات وصلت بنجاح ✨',
          priority: 4, tag: 'test',
        });
        if (!ok) throw new Error('تعذّر إرسال الإشعار — جرّب إعادة تفعيل الإشعارات');
        return { sent: true };
      }
      case 'pending': {
        // كل جهاز يطلب ما وصل بعد آخر إشعار عرضه (since) — فلا يسرق جهازٌ إشعارات جهاز آخر
        const q = JSON.parse(PropertiesService.getScriptProperties().getProperty('PQ_' + me.id) || '[]');
        const cutoff = Date.now() - CONFIG.QUEUE_MS, since = Number(p.since) || 0;
        const fresh = q.filter(function (m) { return m.ts > cutoff; });
        return { items: fresh.filter(function (m) { return m.ts > since; }), last: fresh[fresh.length - 1] || null };
      }
      case 'subscribe': {
        const ep = String(p.endpoint || '');
        if (!/^https:\/\/[^\s]{10,800}$/.test(ep)) throw new Error('اشتراك غير صالح');
        me.subs = (me.subs || []).filter(function (s) { return s.endpoint !== ep; });
        me.subs.push({ endpoint: ep, ts: Date.now() });
        if (me.subs.length > 5) me.subs = me.subs.slice(-5);
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'unsubscribe': {
        me.subs = (me.subs || []).filter(function (s) { return s.endpoint !== String(p.endpoint || ''); });
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'testTask': {
        if (!(me.subs || []).length) throw new Error('فعّل الإشعارات على جهازك أولاً من الإعدادات');
        const tasks = readTable_('Tasks');
        const t = findTask_(tasks, p.taskId, me, false);
        const msg = reminderMsg_(t, me, 0, users, answeredMap_(tasks, now_()));
        msg.title = '🔔 تجربة: ' + msg.title;
        if (!push_(me, msg)) throw new Error('تعذّر إرسال الإشعار — جرّب إعادة تفعيل الإشعارات');
        return { sent: true };
      }
      case 'snooze': {
        // «ليس بعد»: لا تذكير لهذه المهمة بقية اليوم (يعود غداً)
        const t = findTask_(readTable_('Tasks'), p.taskId, me, false);
        snoozeCore_(t, me, p.date);
        return boot_(me);
      }
      case 'nudge': {
        const tasks = readTable_('Tasks');
        const t = findTask_(tasks, p.taskId, me, false);
        const to = users.filter(function (u) { return u.id === p.userId; })[0];
        if (!to || t.assignees.indexOf(to.id) < 0 || to.id === me.id) throw new Error('لا يمكن التنبيه');
        if (!(to.subs || []).length) throw new Error(to.name + ' لم يفعّل الإشعارات بعد — اطلب منه تفعيلها من الإعدادات');
        if (to.paused || inQuiet_(to, now_().mins)) throw new Error(to.name + ' في وقت الهدوء الآن — نبّهه لاحقاً');
        const cache = CacheService.getScriptCache();
        const key = ['nudge', me.id, to.id, t.id].join('|');
        if (cache.get(key)) throw new Error('نبّهته قبل قليل، أمهله ربع ساعة 🙂');
        const sent = push_(to, {
          title: '👋 ' + me.name + ' يذكّرك',
          body: t.emoji + ' ' + (t.question || t.title) + '\n«الدالّ على الخير كفاعله»',
          priority: 4, taskId: t.id, tag: 'task-' + t.id, link: t.link || '', weekly: !!t.weekly,
        });
        if (!sent) throw new Error('تعذّر الوصول لجهاز ' + to.name + ' — قد يحتاج إعادة تفعيل الإشعارات');
        cache.put(key, '1', 900);
        return { sent: true };
      }
      default: throw new Error('إجراء غير معروف');
    }
  } finally {
    if (needLock) lock.releaseLock();
  }
}

/* ============================================================
 * ٣) المحرّك — يعمل تلقائياً كل بضع دقائق
 * ============================================================ */
function tick() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const n = now_();
    try { maintain_(n); } catch (e) { console.error('maintain', e); }
    const users = readTable_('Users');
    // ١) المهام التي حان وقت تذكيرها الآن فقط (في الليل غالباً لا شيء ← ينتهي فوراً)
    const due = [];
    readTable_('Tasks').forEach(function (t0) {
      if (t0.active === false) return;
      // الأسبوعية: تذكير واحد يومياً عند وقتها حتى تُنجز
      const t = t0.weekly ? Object.assign({}, t0, { end: '23:59', interval: 0 }) : t0;
      if (!inWindow_(t, n.mins)) return;
      const td = taskNow_(t, n);   // نوافذ الليل (مثل الوتر) تُحسب لليوم الذي بدأت فيه
      if (t.days.indexOf(td.dow) < 0) return;
      if ((t.from && td.date < t.from) || (t.until && td.date > t.until)) return;
      due.push({ t: t, td: td });
    });
    if (!due.length) return;
    const state = loadState_(n);
    const answered = answeredMap_(due.map(function (x) { return x.t; }), n);
    const toPush = {};
    let changed = false;

    due.forEach(function (x) {
      const t = x.t, td = x.td;
      t.assignees.forEach(function (uid) {
        const u = users.filter(function (x) { return x.id === uid; })[0];
        if (!u || u.paused || inQuiet_(u, n.mins)) return;
        const key = t.id + '|' + uid;
        if (answered[key]) return;
        const s = state.m[key] && state.m[key].d === td.date ? state.m[key] : { c: 0, l: 0, d: td.date };
        if (s.z) return;
        if (t.interval === 0 && s.c >= 1) return;
        if (t.maxPerDay && s.c >= t.maxPerDay) return;
        if (s.l && n.d.getTime() - s.l < t.interval * 60000 - 90000) return;
        if (!(u.subs || []).length) return;
        enqueue_(u, reminderMsg_(t, u, s.c, users, answered));
        toPush[u.id] = u;
        s.c += 1; s.l = n.d.getTime(); state.m[key] = s;
        changed = true;
      });
    });
    if (changed || state.legacy) saveState_(state);
    Object.keys(toPush).forEach(function (id) { webPush_(toPush[id]); });
  } finally {
    lock.releaseLock();
  }
}

function reminderMsg_(t, u, count, users, answered) {
  let msg = t.question || ('هل أنجزت: ' + t.title + '؟');
  const partners = t.assignees.filter(function (id) { return id !== u.id; }).map(function (id) {
    const p = users.filter(function (x) { return x.id === id; })[0];
    if (!p) return '';
    const v = answered[t.id + '|' + id];
    return (v === 'yes' ? '✅ ' : v === 'no' ? '❌ ' : '⏳ ') + p.name;
  }).filter(String);
  if (partners.length) msg += '\n' + partners.join('   ');
  if (count > 0) msg += '\n🔁 التذكير رقم ' + (count + 1);
  let pr = t.priority || 3;
  if (t.escalate) pr = Math.min(5, pr + Math.floor(count / 2));
  return { title: t.emoji + ' ' + t.title, body: msg, priority: pr, taskId: t.id, tag: 'task-' + t.id, link: t.link || '', weekly: !!t.weekly };
}

/* ============================================================
 * ٣-ب) الإشعارات من داخل التطبيق (Web Push)
 * الخادم يرسل «تنبيهاً فارغاً» موقّعاً (VAPID)، فيستيقظ التطبيق على الجوال
 * ويجلب نص الإشعار من الطابور (pending) ثم يعرضه.
 * ============================================================ */
function push_(u, msg) {
  if (!u || !(u.subs || []).length) return false;
  enqueue_(u, msg);
  return webPush_(u);
}

function enqueue_(u, msg) {
  const props = PropertiesService.getScriptProperties();
  const key = 'PQ_' + u.id, cutoff = Date.now() - CONFIG.QUEUE_MS;
  let q = [];
  try { q = JSON.parse(props.getProperty(key) || '[]'); } catch (e) { q = []; }
  const lastTs = q.length ? q[q.length - 1].ts : 0;
  q = q.filter(function (m) { return m.ts > cutoff && (!msg.tag || m.tag !== msg.tag); });
  // ts يزيد دائماً حتى يعرف كل جهاز ما الجديد عليه
  q.push(Object.assign({ id: rid_(8), ts: Math.max(Date.now(), lastTs + 1) }, msg));
  props.setProperty(key, JSON.stringify(q.slice(-10)));   // حدّ الحجم: خاصية Google ≤ ٩ كيلوبايت
}

function webPush_(u) {
  const subs = (u.subs || []).slice();
  if (!subs.length) return false;
  const keys = vapidKeys_();
  let ok = false, dead = [];
  subs.forEach(function (s) {
    try {
      const aud = s.endpoint.match(/^https:\/\/[^\/]+/)[0];
      const r = UrlFetchApp.fetch(s.endpoint, {
        method: 'post', muteHttpExceptions: true,
        headers: { Authorization: 'vapid t=' + vapidJwt_(aud, keys) + ', k=' + keys.pub, TTL: String(CONFIG.QUEUE_MS / 1000), Urgency: 'high' },
      });
      const code = r.getResponseCode();
      if (code === 404 || code === 410) dead.push(s.endpoint);
      else if (code < 300) ok = true;
      else console.error('push', code, r.getContentText().slice(0, 300));
    } catch (e) { console.error(e); }
  });
  if (dead.length) {
    const users = readTable_('Users');
    const me = users.filter(function (x) { return x.id === u.id; })[0];
    if (me) {
      me.subs = (me.subs || []).filter(function (s) { return dead.indexOf(s.endpoint) < 0; });
      u.subs = me.subs;
      writeTable_('Users', users);
    }
  }
  return ok;
}

function vapidKeys_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('VAPID');
  if (saved) return JSON.parse(saved);
  let d = BigInt(0);
  while (d === BigInt(0)) d = EC_.mod(EC_.bytesToBig(sha256Bytes_(Utilities.getUuid() + Utilities.getUuid() + Date.now())), EC_.N);
  const pub = EC_.publicKey(d);
  const keys = { d: d.toString(16), pub: b64url_([4].concat(pub)) };
  props.setProperty('VAPID', JSON.stringify(keys));
  return keys;
}

function vapidJwt_(aud, keys) {
  const cache = CacheService.getScriptCache();
  const ck = 'jwt|' + aud;
  const hit = cache.get(ck);
  if (hit) return hit;
  const enc = function (o) { return b64url_(Utilities.newBlob(JSON.stringify(o)).getBytes()); };
  const input = enc({ typ: 'JWT', alg: 'ES256' }) + '.' +
    enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: pageUrl_() || 'mailto:noreply@example.com' });
  const d = BigInt('0x' + keys.d);
  const hash = sha256Bytes_(input);
  const sig = EC_.sign(hash, d, function (counter) {
    return unsigned_(Utilities.computeHmacSha256Signature(signed_(hash.concat([counter])), signed_(EC_.bigToBytes(d))));
  });
  const jwt = input + '.' + b64url_(sig);
  cache.put(ck, jwt, 10 * 3600);
  return jwt;
}

function sha256Bytes_(s) { return unsigned_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function unsigned_(a) { return Array.prototype.map.call(a, function (b) { return b & 255; }); }
function signed_(a) { return a.map(function (b) { return b > 127 ? b - 256 : b; }); }
function b64url_(bytes) { return Utilities.base64EncodeWebSafe(signed_(bytes)).replace(/=+$/, ''); }

/** منحنى P-256 والتوقيع ES256 (بلا مكتبات) */
const EC_ = (function () {
  const B = function (x) { return BigInt(x); };
  const ZERO = B(0), ONE = B(1), TWO = B(2), THREE = B(3), FOUR = B(4), EIGHT = B(8);
  const P = B('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
  const N = B('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
  const G = [B('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
             B('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5'), ONE];
  function mod(a, m) { const r = a % m; return r < ZERO ? r + m : r; }
  function modPow(b, e, m) { let r = ONE; b = mod(b, m); while (e > ZERO) { if (e & ONE) r = (r * b) % m; b = (b * b) % m; e >>= ONE; } return r; }
  function inv(a, m) { return modPow(mod(a, m), m - TWO, m); }
  function dbl(p) {
    if (!p || p[1] === ZERO) return null;
    const X = p[0], Y = p[1], Z = p[2];
    const delta = mod(Z * Z, P), gamma = mod(Y * Y, P), beta = mod(X * gamma, P);
    const alpha = mod(THREE * (X - delta) * (X + delta), P);
    const X3 = mod(alpha * alpha - EIGHT * beta, P);
    const Z3 = mod((Y + Z) * (Y + Z) - gamma - delta, P);
    const Y3 = mod(alpha * (FOUR * beta - X3) - EIGHT * gamma * gamma, P);
    return [X3, Y3, Z3];
  }
  function add(p, q) {
    if (!p) return q; if (!q) return p;
    const Z1Z1 = mod(p[2] * p[2], P), Z2Z2 = mod(q[2] * q[2], P);
    const U1 = mod(p[0] * Z2Z2, P), U2 = mod(q[0] * Z1Z1, P);
    const S1 = mod(p[1] * q[2] * Z2Z2, P), S2 = mod(q[1] * p[2] * Z1Z1, P);
    if (U1 === U2) return S1 === S2 ? dbl(p) : null;
    const H = mod(U2 - U1, P), R = mod(S2 - S1, P), HH = mod(H * H, P), HHH = mod(H * HH, P);
    const X3 = mod(R * R - HHH - TWO * U1 * HH, P);
    const Y3 = mod(R * (U1 * HH - X3) - S1 * HHH, P);
    return [X3, Y3, mod(H * p[2] * q[2], P)];
  }
  function mul(k, pt) { let r = null, a = pt; while (k > ZERO) { if (k & ONE) r = add(r, a); a = dbl(a); k >>= ONE; } return r; }
  function affine(p) { const zi = inv(p[2], P), zi2 = mod(zi * zi, P); return [mod(p[0] * zi2, P), mod(p[1] * zi2 * zi, P)]; }
  function bigToBytes(x) { const h = x.toString(16).padStart(64, '0'); const out = []; for (let i = 0; i < 64; i += 2) out.push(parseInt(h.substr(i, 2), 16)); return out; }
  function bytesToBig(a) { return B('0x' + (a.map(function (b) { return (b & 255).toString(16).padStart(2, '0'); }).join('') || '0')); }
  function publicKey(d) { const q = affine(mul(d, G)); return bigToBytes(q[0]).concat(bigToBytes(q[1])); }
  /** hash: مصفوفة بايتات SHA-256 — kFn(counter): بايتات عشوائية حتمية لكل محاولة */
  function sign(hash, d, kFn) {
    const e = mod(bytesToBig(hash), N);
    for (let c = 0; c < 50; c++) {
      const k = mod(bytesToBig(kFn(c)), N);
      if (k === ZERO) continue;
      const r = mod(affine(mul(k, G))[0], N);
      if (r === ZERO) continue;
      const s = mod(inv(k, N) * (e + r * d), N);
      if (s === ZERO) continue;
      return bigToBytes(r).concat(bigToBytes(s));
    }
    throw new Error('فشل التوقيع');
  }
  return { N: N, mod: mod, sign: sign, publicKey: publicKey, bigToBytes: bigToBytes, bytesToBig: bytesToBig };
})();

/* ============================================================
 * ٤) تسجيل الإجابات
 * ============================================================ */
function answerCore_(me, p) {
  const tasks = readTable_('Tasks');
  const t = findTask_(tasks, p.taskId, me, false);
  if (t.assignees.indexOf(me.id) < 0) throw new Error('هذه المهمة ليست لك');
  let value = p.value === 'yes' || p.value === 'no' ? p.value : '';
  const n = now_();
  const day = validDate_(p.date) && p.date <= n.date && p.date >= addDays_(n.date, -8) ? p.date : taskNow_(t, n).date;
  // المهمة الأسبوعية ليس فيها «لا»: تعني «ليس بعد» (يعود التذكير غداً)
  if (t.weekly && value === 'no') { snoozeCore_(t, me, day); return { task: t, value: '', date: keyDate_(t, day) }; }
  const date = keyDate_(t, day);
  const prev = readResponses_(date).filter(function (r) { return r.date === date && r.taskId === t.id && r.userId === me.id; })[0];
  setResponse_(date, t.id, me.id, value, prev);
  if (date === keyDate_(t, taskNow_(t, n).date) && value && (!prev || prev.value !== value)) notifyPartners_(t, me, value);
  return { task: t, value: value, date: date };
}

/** «ليس بعد»: يوقف تذكير هذه المهمة لهذا الشخص بقية يومها */
function snoozeCore_(t, me, date) {
  const n = now_();
  const td = validDate_(date) && date <= n.date && date >= addDays_(n.date, -1) ? date : taskNow_(t, n).date;
  const m = loadUserState_(me.id, n);
  const key = t.id + '|' + me.id;
  const cur = m[key] && m[key].d === td ? m[key] : { c: 0, l: 0 };
  m[key] = Object.assign(cur, { z: 1, d: td });
  PropertiesService.getScriptProperties().setProperty('NS_' + me.id, JSON.stringify(m));
}

function notifyPartners_(t, me, value) {
  if (!t.notifyPartner || t.private) return;
  const users = readTable_('Users');
  const mins = now_().mins;
  const ids = {};
  t.assignees.concat([t.owner]).forEach(function (id) { if (id !== me.id) ids[id] = 1; });
  const kd = keyDate_(t, taskNow_(t, now_()).date);
  const done = {};
  readResponses_(kd).forEach(function (r) { if (r.date === kd && r.taskId === t.id) done[r.userId] = 1; });
  Object.keys(ids).forEach(function (id) {
    const u = users.filter(function (x) { return x.id === id; })[0];
    if (!u || u.paused || inQuiet_(u, mins)) return;
    const own = t.assignees.indexOf(u.id) >= 0 && !done[u.id];
    push_(u, value === 'yes'
      ? { title: '✅ ' + me.name + ' أنجز', body: t.emoji + ' ' + t.title + '\nبارك الله فيه' + (own ? ' — وأنت؟ 💪' : ''), priority: 2, taskId: own ? t.id : '', tag: 'p-' + t.id + '-' + me.id, weekly: !!t.weekly }
      : { title: '🤍 ' + me.name + (t.weekly ? ' لم يُنجز هذا الأسبوع' : ' لم يُنجز اليوم'), body: t.emoji + ' ' + t.title + '\nشجّعه وادعُ له بالتوفيق', priority: 2, tag: 'p-' + t.id + '-' + me.id });
  });
}

/* ============================================================
 * ٥) المهام
 * ============================================================ */
function saveTask_(me, p) {
  const tasks = readTable_('Tasks');
  const users = readTable_('Users');
  const old = p.id ? findTask_(tasks, p.id, me, true) : null;
  // نفس الطلب وصل مرتين (إعادة إرسال بعد انقطاع الإنترنت) ← لا تُنشئ نسخة ثانية
  const cid = String(p.cid || '').slice(0, 40);
  if (!old && cid) { const dup = tasks.filter(function (x) { return x.cid === cid; })[0]; if (dup) return dup; }
  const title = String(p.title || '').trim().slice(0, 80);
  if (!title) throw new Error('اكتب عنوان المهمة');
  const isPrivate = !!p.private;
  const everyone = !isPrivate && !!p.everyone;
  const owner = old ? old.owner : me.id;
  const assignees = isPrivate ? [owner] : everyone ? users.map(function (u) { return u.id; }) : (p.assignees || []).filter(function (id, i, a) {
    return a.indexOf(id) === i && users.some(function (u) { return u.id === id; });
  });
  if (!assignees.length) throw new Error('اختر شخصاً واحداً على الأقل');
  const days = (p.days || []).map(Number).filter(function (d, i, a) { return d >= 0 && d <= 6 && a.indexOf(d) === i; }).sort();
  if (!days.length) throw new Error('اختر يوماً واحداً على الأقل');
  const start = validTime_(p.start, '05:00'), end = p.weekly ? '23:59' : validTime_(p.end, '22:00');
  const from = validDate_(p.from), until = validDate_(p.until);
  if (from && until && until < from) throw new Error('تاريخ النهاية قبل تاريخ البداية');
  if (!p.weekly && toMin_(end) === toMin_(start)) throw new Error('وقت البداية والنهاية متساويان');
  const interval = p.weekly ? 0 : INTERVALS.indexOf(Number(p.interval)) >= 0 ? Number(p.interval) : 60;
  const t = {
    id: old ? old.id : 't' + rid_(10),
    cid: old ? (old.cid || '') : cid,
    owner: owner,
    title: title,
    question: String(p.question || '').trim().slice(0, 200),
    link: cleanLink_(p.link),
    emoji: Array.from(String(p.emoji || '🔔')).slice(0, 2).join(''),
    private: isPrivate,
    everyone: everyone,
    assignees: assignees,
    days: days,
    weekly: !!p.weekly,
    from: from,
    until: until,
    start: start,
    end: end,
    interval: interval,
    maxPerDay: Math.max(0, Math.min(50, Number(p.maxPerDay) || 0)),
    priority: Math.max(1, Math.min(5, Number(p.priority) || 3)),
    escalate: !!p.escalate,
    notifyPartner: p.notifyPartner !== false,
    active: p.active !== false,
    created: old ? old.created : Date.now(),
    updated: Date.now(),
  };
  if (old) tasks[tasks.indexOf(old)] = t; else tasks.push(t);
  writeTable_('Tasks', tasks);
  return t;
}

/** حذف شخص: مهامه الخاصة تُحذف، ومهامه المشتركة تنتقل للمشرف حتى لا تضيع على الباقين، وسجلّه يُمسح */
function removeUser_(users, id) {
  const admin = users.filter(function (u) { return u.admin && u.id !== id; })[0];
  writeTable_('Users', users.filter(function (u) { return u.id !== id; }));
  const tasks = readTable_('Tasks').map(function (t) {
    t.assignees = t.assignees.filter(function (a) { return a !== id; });
    if (t.owner === id) {
      if (t.private || !admin || !t.assignees.length) return null;
      t.owner = admin.id;
    }
    return t;
  }).filter(function (t) { return t && t.assignees.length; });
  writeTable_('Tasks', tasks);
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('PQ_' + id);
  props.deleteProperty('NS_' + id);
  compactResponses_(now_());
}

function findTask_(tasks, id, me, forEdit) {
  const t = tasks.filter(function (x) { return x.id === id; })[0];
  if (!t || !canSee_(t, me)) throw new Error('المهمة غير موجودة');
  if (forEdit && !canEdit_(t, me)) throw new Error('لا تملك صلاحية تعديل هذه المهمة');
  return t;
}
function canSee_(t, me) { return t.owner === me.id || t.assignees.indexOf(me.id) >= 0 || (me.admin && !t.private); }
function canEdit_(t, me) { return t.owner === me.id || (me.admin && !t.private); }

function boot_(me) {
  const users = readTable_('Users');
  const tasks = readTable_('Tasks').filter(function (t) { return canSee_(t, me); });
  const n = now_();
  const ids = {};
  tasks.forEach(function (t) { ids[t.id] = 1; });
  const responses = readResponses_(addDays_(n.date, -CONFIG.HISTORY_DAYS))
    .filter(function (r) { return ids[r.taskId]; })
    .map(function (r) { return [r.date, r.taskId, r.userId, r.value]; });
  const mine = loadUserState_(me.id, n);
  const notif = {};
  Object.keys(mine).forEach(function (k) { if (ids[k.split('|')[0]]) notif[k] = mine[k]; });
  return {
    appName: CONFIG.APP_NAME, tz: CONFIG.TZ, tick: CONFIG.TICK_MINUTES,
    appUrl: pageUrl_(), today: n.date, dow: n.dow, mins: n.mins, serverNow: n.d.getTime(),
    me: { id: me.id, name: me.name, color: me.color, admin: !!me.admin, paused: !!me.paused,
      quietStart: me.quietStart || '', quietEnd: me.quietEnd || '', token: me.token,
      devices: (me.subs || []).map(function (s) { return s.endpoint; }), hasPin: !!me.pinHash },
    vapidKey: vapidKeys_().pub,
    users: users.map(function (u) {
      // on: هل فعّل الإشعارات على جهاز واحد على الأقل (حتى تعرف أن تذكيراتك تصله)
      return { id: u.id, name: u.name, color: u.color, admin: !!u.admin, on: (u.subs || []).length > 0, paused: !!u.paused };
    }),
    tasks: tasks, responses: responses, notif: notif,
  };
}

/* ============================================================
 * ٦) أدوات مساعدة
 * ============================================================ */
const MEMO_ = {};
function ss_() {
  if (MEMO_.ss) return MEMO_.ss;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('لم يتم الإعداد بعد: شغّل الدالة setup من محرر السكربت أولاً');
  return (MEMO_.ss = SpreadsheetApp.openById(id));
}
function sheet_(n) { return ss_().getSheetByName(n); }
function readTable_(name) {
  if (MEMO_[name]) return MEMO_[name];
  const sh = sheet_(name), n = sh.getLastRow();
  const rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, 2).getValues();
  return (MEMO_[name] = rows.filter(function (r) { return r[0] !== '' && r[1] !== ''; }).map(function (r) { return JSON.parse(r[1]); }));
}
function writeTable_(name, items) {
  const sh = sheet_(name), n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, 2).clearContent();
  if (items.length) sh.getRange(2, 1, items.length, 2).setValues(items.map(function (i) { return [String(i.id), JSON.stringify(i)]; }));
  MEMO_[name] = items;
}
function normDate_(v) { return v instanceof Date ? Utilities.formatDate(v, CONFIG.TZ, 'yyyy-MM-dd') : String(v); }
/** السجل يُقرأ من الورقة مرة واحدة لكل طلب، ثم يُحدَّث في الذاكرة مع كل كتابة */
function allResponses_() {
  if (MEMO_.resp) return MEMO_.resp;
  const sh = sheet_('Responses'), n = sh.getLastRow();
  const rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, 5).getValues().map(function (r, i) {
    return { row: i + 2, date: normDate_(r[0]), taskId: String(r[1]), userId: String(r[2]), value: String(r[3]), ts: Number(r[4]) || 0 };
  });
  return (MEMO_.resp = rows);
}
function readResponses_(since) {
  return allResponses_().filter(function (r) { return r.date && r.value && (!since || r.date >= since); });
}
function setResponse_(date, taskId, userId, value, prev) {
  const sh = sheet_('Responses'), all = allResponses_(), ts = Date.now();
  if (prev) {
    if (!value) {
      // تفريغ الصف أسرع وأأمن من حذفه، والتنظيف اليومي يزيل الفراغات
      sh.getRange(prev.row, 1, 1, 5).clearContent();
      prev.date = ''; prev.value = '';
    } else {
      sh.getRange(prev.row, 4, 1, 2).setValues([[value, ts]]);
      prev.value = value; prev.ts = ts;
    }
  } else if (value) {
    sh.appendRow([date, taskId, userId, value, ts]);
    all.push({ row: sh.getLastRow(), date: date, taskId: taskId, userId: userId, value: value, ts: ts });
  }
}
/** تنظيف يومي: يحذف سجل المهام والأشخاص المحذوفين والتكرار، وينقل القديم جداً إلى «Archive» */
function compactResponses_(n) {
  const sh = sheet_('Responses'), last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, 5).getValues();
  const tasks = {}, users = {};
  readTable_('Tasks').forEach(function (t) { tasks[t.id] = 1; });
  readTable_('Users').forEach(function (u) { users[u.id] = 1; });
  const cutoff = addDays_(n.date, -CONFIG.KEEP_DAYS), keep = {}, old = [];
  rows.forEach(function (r) {
    const row = [normDate_(r[0]), String(r[1]), String(r[2]), String(r[3]), Number(r[4]) || 0];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(row[0]) || !row[3] || !tasks[row[1]] || !users[row[2]]) return;
    if (row[0] < cutoff) { old.push(row); return; }
    const k = row[0] + '|' + row[1] + '|' + row[2];
    if (!keep[k] || keep[k][4] <= row[4]) keep[k] = row;
  });
  const out = Object.keys(keep).map(function (k) { return keep[k]; })
    .sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[4] - b[4]; });
  if (!old.length && out.length === rows.length) return;   // لا شيء يحتاج تنظيفاً
  if (old.length) {
    const ss = ss_(), ar = ss.getSheetByName('Archive') || ss.insertSheet('Archive');
    if (ar.getLastRow() === 0) { ar.getRange(1, 1, 1, 5).setValues([SHEETS.Responses]).setFontWeight('bold'); ar.getRange('A:C').setNumberFormat('@'); }
    ar.getRange(ar.getLastRow() + 1, 1, old.length, 5).setValues(old);
  }
  // كتابة واحدة للنطاق كله (السجل الجديد ثم صفوف فارغة) حتى لا يُقرأ فارغاً في منتصف العملية
  while (out.length < rows.length) out.push(['', '', '', '', '']);
  sh.getRange(2, 1, rows.length, 5).setValues(out);
  delete MEMO_.resp;
}
function maintain_(n) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MAINT') === n.date) return;
  props.setProperty('MAINT', n.date);
  compactResponses_(n);
  saveState_(loadState_(n));   // يحذف حالات التذكير القديمة
}
function newUser_(name, admin, i) {
  return { id: 'u' + rid_(8), name: name, token: rid_(24), subs: [],
    admin: !!admin, paused: false, quietStart: '', quietEnd: '', color: COLORS[i % COLORS.length], created: Date.now() };
}
/** رابط Google (/exec) — تُرسل إليه إجابات أزرار الإشعار */
function execUrl_() {
  const saved = PropertiesService.getScriptProperties().getProperty('APP_URL');
  if (saved) return saved;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}
/** رابط الواجهة التي يفتحها المستخدم */
function pageUrl_() { return CONFIG.PAGE_URL || execUrl_(); }
function now_() {
  const d = new Date();
  const f = function (p) { return Utilities.formatDate(d, CONFIG.TZ, p); };
  return { d: d, date: f('yyyy-MM-dd'), dow: Number(f('u')) % 7, mins: Number(f('H')) * 60 + Number(f('m')) };
}
function toMin_(s) { const a = String(s || '0:0').split(':').map(Number); return a[0] * 60 + (a[1] || 0); }
function validDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) ? String(s) : ''; }
function validTime_(s, def) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s || '')) ? String(s) : def; }
/** بداية الأسبوع (الأحد) — المهام الأسبوعية تُسجَّل مرة واحدة تحت هذا التاريخ */
function weekStart_(dateStr) {
  const d = new Date(dateStr + 'T12:00:00Z');
  return addDays_(dateStr, -d.getUTCDay());
}
function keyDate_(t, dateStr) { return t.weekly ? weekStart_(dateStr) : dateStr; }
/** إجابات «الفترة الحالية» لكل مهمة: اليوم للمهام اليومية، والأسبوع للأسبوعية */
/** اليوم الفعلي للمهمة: نافذة تمتد بعد منتصف الليل (٨:٣٠ م ← ٥ ص) تتبع مساء اليوم الذي بدأت فيه */
function taskNow_(t, n) {
  const s = toMin_(t.start), e = toMin_(t.end);
  if (e < s && n.mins <= e) return { date: addDays_(n.date, -1), dow: (n.dow + 6) % 7 };
  return { date: n.date, dow: n.dow };
}
function inWindow_(t, mins) {
  const s = toMin_(t.start), e = toMin_(t.end);
  return e >= s ? (mins >= s && mins <= e) : (mins >= s || mins <= e);
}
/** حالة التذكيرات لكل مهمة/شخص {c: العدد، l: آخر إرسال، z: مؤجلة، d: يوم المهمة}
 *  تُحفظ لكل شخص في خاصية مستقلة NS_<id> (حد Google ٩ كيلوبايت للخاصية الواحدة) */
function loadState_(n) {
  const all = PropertiesService.getScriptProperties().getProperties();
  const m = {}, yest = addDays_(n.date, -1);
  const merge = function (obj) {
    Object.keys(obj || {}).forEach(function (k) { const s = obj[k]; if (s && s.d && s.d >= yest) m[k] = s; });
  };
  if (all.NOTIFY_STATE) { try { merge(JSON.parse(all.NOTIFY_STATE).m); } catch (e) {} }   // الصيغة القديمة
  const keys = Object.keys(all).filter(function (k) { return k.indexOf('NS_') === 0; });
  keys.forEach(function (k) { try { merge(JSON.parse(all[k])); } catch (e) {} });
  return { m: m, legacy: !!all.NOTIFY_STATE, keys: keys };
}
function saveState_(state) {
  const props = PropertiesService.getScriptProperties();
  const by = {}, out = {};
  (state.keys || []).forEach(function (k) { by[k] = {}; });
  Object.keys(state.m).forEach(function (k) { const pk = 'NS_' + k.split('|')[1]; (by[pk] = by[pk] || {})[k] = state.m[k]; });
  Object.keys(by).forEach(function (pk) { out[pk] = JSON.stringify(by[pk]); });
  if (Object.keys(out).length) props.setProperties(out);
  if (state.legacy) props.deleteProperty('NOTIFY_STATE');
}
function loadUserState_(uid, n) {
  const props = PropertiesService.getScriptProperties();
  const m = {}, yest = addDays_(n.date, -1);
  const merge = function (obj) {
    Object.keys(obj || {}).forEach(function (k) { const s = obj[k]; if (k.split('|')[1] === uid && s && s.d && s.d >= yest) m[k] = s; });
  };
  const legacy = props.getProperty('NOTIFY_STATE');
  if (legacy) { try { merge(JSON.parse(legacy).m); } catch (e) {} }
  try { merge(JSON.parse(props.getProperty('NS_' + uid) || '{}')); } catch (e) {}
  return m;
}
function answeredMap_(tasks, n) {
  const byId = {};
  tasks.forEach(function (t) { byId[t.id] = t; });
  const out = {};
  readResponses_(weekStart_(addDays_(n.date, -1))).forEach(function (r) {
    const t = byId[r.taskId];
    if (t && r.date === keyDate_(t, taskNow_(t, n).date)) out[r.taskId + '|' + r.userId] = r.value;
  });
  return out;
}
function addDays_(dateStr, n) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}
function inQuiet_(u, mins) {
  if (!u.quietStart || !u.quietEnd || u.quietStart === u.quietEnd) return false;
  const s = toMin_(u.quietStart), e = toMin_(u.quietEnd);
  return s < e ? (mins >= s && mins < e) : (mins >= s || mins < e);
}
function cleanName_(s) {
  const n = String(s || '').trim().slice(0, 30);
  if (!n) throw new Error('اكتب الاسم');
  return n;
}
function cleanLink_(s) {
  s = String(s || '').trim();
  if (!s) return '';
  if (!/^https?:\/\//i.test(s)) s = 'https://' + s;
  if (!/^https?:\/\/[^\s<>"']+\.[^\s<>"']+$/i.test(s) || s.length > 500) throw new Error('الرابط غير صحيح');
  return s;
}
function sameName_(a, b) { return String(a).trim().toLowerCase() === String(b).trim().toLowerCase(); }
/** يحوّل الأرقام العربية (١٢٣) والفارسية (۱۲۳) إلى 123 */
function digits_(s) {
  return String(s == null ? '' : s).trim()
    .replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 0x660); })
    .replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 0x6F0); });
}
function validPin_(pin) { if (!/^\d{4}$/.test(digits_(pin))) throw new Error('الرمز السري ٤ أرقام'); }
function pinHash_(u, pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, (u.pinSalt || '') + '|' + digits_(pin) + '|' + u.id, Utilities.Charset.UTF_8));
}
function rid_(n) { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, n || 12); }
function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}
