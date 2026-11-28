/**
 * تواصَوا — مهام وتذكيرات بين الأصحاب
 * «وَتَوَاصَوْا بِالْحَقِّ وَتَوَاصَوْا بِالصَّبْرِ»
 *
 * الخادم: Google Apps Script (مجاني، يعمل على حسابك في Google)
 * الإشعارات: ntfy.sh (تطبيق مجاني على الجوال، بلا حساب)
 * البيانات: ملف Google Sheets يُنشأ تلقائياً عند تشغيل setup
 */

const CONFIG = {
  TZ: 'Asia/Riyadh',
  APP_NAME: 'تواصَوا',
  NTFY_SERVER: 'https://ntfy.sh',
  PAGE_URL: 'https://barahimahmad754-gif.github.io/tawasaw/',       // رابط الواجهة على GitHub Pages (مثل https://name.github.io/tawasaw/) — اتركه فارغاً لاستخدام رابط Google
  TICK_MINUTES: 5,      // كل كم دقيقة يفحص الخادم المهام (1، 5، 10، 15، 30)
  HISTORY_DAYS: 60,     // كم يوماً من السجل يُرسل للواجهة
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
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'ans') return answerFromLink_(p);
  try {
    const url = ScriptApp.getService().getUrl();
    if (url && /\/exec$/.test(url)) PropertiesService.getScriptProperties().setProperty('APP_URL', url);
  } catch (err) { /* تجاهل */ }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setFaviconUrl('https://fonts.gstatic.com/s/e/notoemoji/latest/1f54c/512.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** واجهة GitHub Pages تتصل من هنا (POST بنص JSON) */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action === 'init') throw new Error('افتح رابط Google للتطبيق لإنشاء أول حساب');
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
    return JSON.stringify({ ok: false, error: String((err && err.message) || err) });
  }
}

function handle_(token, action, p) {
  if (action === 'status') {
    const ready = !!PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    return { ready: ready, initialized: ready ? readTable_('Users').length > 0 : false, appName: CONFIG.APP_NAME };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const users = readTable_('Users');
    if (action === 'init') {
      if (users.length) throw new Error('التطبيق مُهيّأ مسبقاً. اطلب رابطك من صاحب التطبيق.');
      const name = cleanName_(p.name);
      const u = newUser_(name, true, 0);
      writeTable_('Users', [u]);
      return { token: u.token, link: appLink_(u) };
    }
    const me = users.filter(function (u) { return u.token === token; })[0];
    if (!me) throw new Error('الرابط غير صالح. اطلب رابطك الخاص من صاحب التطبيق.');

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
        me.name = cleanName_(p.name);
        me.quietStart = validTime_(p.quietStart, '');
        me.quietEnd = validTime_(p.quietEnd, '');
        me.paused = !!p.paused;
        if (COLORS.indexOf(p.color) >= 0) me.color = p.color;
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'addUser': {
        if (!me.admin) throw new Error('هذه الصلاحية لصاحب التطبيق فقط');
        if (users.length >= 20) throw new Error('وصلت للحد الأعلى من الأعضاء');
        users.push(newUser_(cleanName_(p.name), false, users.length));
        writeTable_('Users', users);
        return boot_(me);
      }
      case 'removeUser': {
        if (!me.admin) throw new Error('هذه الصلاحية لصاحب التطبيق فقط');
        if (p.id === me.id) throw new Error('لا يمكنك حذف نفسك');
        writeTable_('Users', users.filter(function (u) { return u.id !== p.id; }));
        const tasks = readTable_('Tasks')
          .filter(function (t) { return t.owner !== p.id; })
          .map(function (t) { t.assignees = t.assignees.filter(function (a) { return a !== p.id; }); return t; })
          .filter(function (t) { return t.assignees.length; });
        writeTable_('Tasks', tasks);
        return boot_(me);
      }
      case 'testNotify': {
        const ok = push_(me, {
          title: '🔔 ' + CONFIG.APP_NAME + ' يعمل!',
          message: 'أهلاً ' + me.name + '، الإشعارات وصلت بنجاح ✨\nجرّب الأزرار بالأسفل.',
          priority: 4,
          click: appLink_(me),
          actions: [{ action: 'view', label: 'فتح التطبيق', url: appLink_(me) }],
        });
        if (!ok) throw new Error('تعذّر الإرسال إلى خادم الإشعارات، حاول لاحقاً');
        return { sent: true };
      }
      case 'nudge': {
        const tasks = readTable_('Tasks');
        const t = findTask_(tasks, p.taskId, me, false);
        const to = users.filter(function (u) { return u.id === p.userId; })[0];
        if (!to || t.assignees.indexOf(to.id) < 0 || to.id === me.id) throw new Error('لا يمكن التنبيه');
        const cache = CacheService.getScriptCache();
        const key = ['nudge', me.id, to.id, t.id].join('|');
        if (cache.get(key)) throw new Error('نبّهته قبل قليل، أمهله ربع ساعة 🙂');
        cache.put(key, '1', 900);
        push_(to, {
          title: '👋 ' + me.name + ' يذكّرك',
          message: t.emoji + ' ' + (t.question || t.title) + '\n«الدالّ على الخير كفاعله»',
          priority: 4,
          click: appLink_(to),
          actions: answerActions_(to, t),
        });
        return { sent: true };
      }
      default: throw new Error('إجراء غير معروف');
    }
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================
 * ٣) المحرّك — يعمل تلقائياً كل بضع دقائق
 * ============================================================ */
function tick() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const users = readTable_('Users');
    const tasks = readTable_('Tasks').filter(function (t) { return t.active !== false; });
    if (!tasks.length) return;
    const n = now_();
    const props = PropertiesService.getScriptProperties();
    let state = JSON.parse(props.getProperty('NOTIFY_STATE') || '{}');
    if (state.date !== n.date) state = { date: n.date, m: {} };

    const answered = {};
    readResponses_(n.date).forEach(function (r) { answered[r.taskId + '|' + r.userId] = r.value; });

    tasks.forEach(function (t) {
      if (t.days.indexOf(n.dow) < 0) return;
      if (n.mins < toMin_(t.start) || n.mins > toMin_(t.end)) return;
      t.assignees.forEach(function (uid) {
        const u = users.filter(function (x) { return x.id === uid; })[0];
        if (!u || u.paused || inQuiet_(u, n.mins)) return;
        const key = t.id + '|' + uid;
        if (answered[key]) return;
        const s = state.m[key] || { c: 0, l: 0 };
        if (t.interval === 0 && s.c >= 1) return;
        if (t.maxPerDay && s.c >= t.maxPerDay) return;
        if (s.l && n.d.getTime() - s.l < t.interval * 60000 - 90000) return;
        if (sendReminder_(t, u, s.c, users, answered)) {
          s.c += 1; s.l = n.d.getTime(); state.m[key] = s;
        }
      });
    });
    props.setProperty('NOTIFY_STATE', JSON.stringify(state));
  } finally {
    lock.releaseLock();
  }
}

function sendReminder_(t, u, count, users, answered) {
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
  return push_(u, {
    title: t.emoji + ' ' + t.title,
    message: msg,
    priority: pr,
    click: appLink_(u),
    actions: answerActions_(u, t),
  });
}

function answerActions_(u, t) {
  const base = execUrl_() + '?a=ans&u=' + encodeURIComponent(u.token) + '&t=' + encodeURIComponent(t.id) + '&v=';
  return [
    { action: 'http', label: '✅ نعم', url: base + 'yes', method: 'GET', clear: true },
    { action: 'http', label: '❌ لا', url: base + 'no', method: 'GET', clear: true },
    { action: 'view', label: 'فتح', url: appLink_(u) },
  ];
}

function push_(u, msg) {
  if (!u || !u.topic) return false;
  const body = Object.assign({ topic: u.topic }, msg);
  try {
    const r = UrlFetchApp.fetch(CONFIG.NTFY_SERVER, {
      method: 'post', contentType: 'application/json; charset=utf-8',
      payload: JSON.stringify(body), muteHttpExceptions: true,
    });
    if (r.getResponseCode() >= 300) console.error('ntfy', r.getResponseCode(), r.getContentText());
    return r.getResponseCode() < 300;
  } catch (e) {
    console.error(e);
    return false;
  }
}

/* ============================================================
 * ٤) تسجيل الإجابات
 * ============================================================ */
function answerCore_(me, p) {
  const tasks = readTable_('Tasks');
  const t = findTask_(tasks, p.taskId, me, false);
  if (t.assignees.indexOf(me.id) < 0) throw new Error('هذه المهمة ليست لك');
  const value = p.value === 'yes' || p.value === 'no' ? p.value : '';
  const n = now_();
  const date = p.date && /^\d{4}-\d{2}-\d{2}$/.test(p.date) && p.date <= n.date && p.date >= addDays_(n.date, -2) ? p.date : n.date;
  const prev = readResponses_(date).filter(function (r) { return r.taskId === t.id && r.userId === me.id; })[0];
  setResponse_(date, t.id, me.id, value, prev);
  if (date === n.date && value && (!prev || prev.value !== value)) notifyPartners_(t, me, value);
  return { task: t, value: value, date: date };
}

function notifyPartners_(t, me, value) {
  if (!t.notifyPartner || t.private) return;
  const users = readTable_('Users');
  const mins = now_().mins;
  const ids = {};
  t.assignees.concat([t.owner]).forEach(function (id) { if (id !== me.id) ids[id] = 1; });
  Object.keys(ids).forEach(function (id) {
    const u = users.filter(function (x) { return x.id === id; })[0];
    if (!u || u.paused || inQuiet_(u, mins)) return;
    push_(u, value === 'yes'
      ? { title: '✅ ' + me.name + ' أنجز', message: t.emoji + ' ' + t.title + '\nبارك الله فيه — وأنت؟ 💪', priority: 2, click: appLink_(u) }
      : { title: '🤍 ' + me.name + ' لم يُنجز اليوم', message: t.emoji + ' ' + t.title + '\nشجّعه وادعُ له بالتوفيق', priority: 2, click: appLink_(u) });
  });
}

function answerFromLink_(p) {
  let ok = false, title = '', sub = '', link = '';
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const me = readTable_('Users').filter(function (u) { return u.token === String(p.u || ''); })[0];
    if (!me) throw new Error('الرابط غير صالح');
    const r = answerCore_(me, { taskId: String(p.t || ''), value: String(p.v || '') });
    ok = true;
    link = appLink_(me);
    title = r.value === 'yes' ? 'سُجّل: نعم ✅' : 'سُجّل: لا';
    sub = r.task.emoji + ' ' + r.task.title + (r.value === 'yes' ? ' — بارك الله فيك' : ' — لعل غداً أفضل بإذن الله');
  } catch (e) {
    title = 'تعذّر التسجيل'; sub = String(e.message || e);
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* */ }
  }
  const html = '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
    + '<style>body{margin:0;min-height:100vh;display:grid;place-items:center;background:#0f5e56;color:#fff;font:18px system-ui,sans-serif;text-align:center}'
    + 'div{padding:32px}h1{font-size:28px;margin:0 0 8px}p{opacity:.85}a{color:#f3d38b}</style></head><body><div>'
    + '<div style="font-size:56px">' + (ok ? '🌿' : '⚠️') + '</div><h1>' + esc_(title) + '</h1><p>' + esc_(sub) + '</p>'
    + (ok ? '<p><a href="' + esc_(link) + '" target="_top">فتح التطبيق</a></p>' : '')
    + '</div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(CONFIG.APP_NAME).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ============================================================
 * ٥) المهام
 * ============================================================ */
function saveTask_(me, p) {
  const tasks = readTable_('Tasks');
  const users = readTable_('Users');
  const old = p.id ? findTask_(tasks, p.id, me, true) : null;
  const title = String(p.title || '').trim().slice(0, 80);
  if (!title) throw new Error('اكتب عنوان المهمة');
  const isPrivate = !!p.private;
  const owner = old ? old.owner : me.id;
  const assignees = isPrivate ? [owner] : (p.assignees || []).filter(function (id, i, a) {
    return a.indexOf(id) === i && users.some(function (u) { return u.id === id; });
  });
  if (!assignees.length) throw new Error('اختر شخصاً واحداً على الأقل');
  const days = (p.days || []).map(Number).filter(function (d, i, a) { return d >= 0 && d <= 6 && a.indexOf(d) === i; }).sort();
  if (!days.length) throw new Error('اختر يوماً واحداً على الأقل');
  const start = validTime_(p.start, '05:00'), end = validTime_(p.end, '22:00');
  if (toMin_(end) <= toMin_(start)) throw new Error('وقت النهاية يجب أن يكون بعد وقت البداية');
  const interval = INTERVALS.indexOf(Number(p.interval)) >= 0 ? Number(p.interval) : 60;
  const t = {
    id: old ? old.id : 't' + rid_(10),
    owner: owner,
    title: title,
    question: String(p.question || '').trim().slice(0, 200),
    emoji: Array.from(String(p.emoji || '🔔')).slice(0, 2).join(''),
    private: isPrivate,
    assignees: assignees,
    days: days,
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
  const state = JSON.parse(PropertiesService.getScriptProperties().getProperty('NOTIFY_STATE') || '{}');
  const notif = {};
  if (state.date === n.date) Object.keys(state.m).forEach(function (k) { if (ids[k.split('|')[0]]) notif[k] = state.m[k]; });
  return {
    appName: CONFIG.APP_NAME, tz: CONFIG.TZ, tick: CONFIG.TICK_MINUTES, ntfy: CONFIG.NTFY_SERVER,
    appUrl: pageUrl_(), today: n.date, dow: n.dow, mins: n.mins, serverNow: n.d.getTime(),
    me: { id: me.id, name: me.name, color: me.color, admin: !!me.admin, paused: !!me.paused,
      quietStart: me.quietStart || '', quietEnd: me.quietEnd || '', topic: me.topic, token: me.token },
    users: users.map(function (u) {
      const o = { id: u.id, name: u.name, color: u.color, admin: !!u.admin };
      if (me.admin) o.token = u.token;
      return o;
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
function readResponses_(since) {
  const sh = sheet_('Responses'), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 5).getValues().map(function (r, i) {
    return { row: i + 2, date: normDate_(r[0]), taskId: String(r[1]), userId: String(r[2]), value: String(r[3]), ts: Number(r[4]) || 0 };
  }).filter(function (r) { return r.date && r.value && (!since || r.date >= since); });
}
function setResponse_(date, taskId, userId, value, prev) {
  const sh = sheet_('Responses');
  if (prev) {
    if (!value) sh.deleteRow(prev.row);
    else sh.getRange(prev.row, 4, 1, 2).setValues([[value, Date.now()]]);
  } else if (value) {
    sh.appendRow([date, taskId, userId, value, Date.now()]);
  }
}
function newUser_(name, admin, i) {
  return { id: 'u' + rid_(8), name: name, token: rid_(24), topic: 'tawasaw-' + rid_(16).toLowerCase(),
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
function appLink_(u) { return pageUrl_() + '?u=' + encodeURIComponent(u.token); }
function now_() {
  const d = new Date();
  const f = function (p) { return Utilities.formatDate(d, CONFIG.TZ, p); };
  return { d: d, date: f('yyyy-MM-dd'), dow: Number(f('u')) % 7, mins: Number(f('H')) * 60 + Number(f('m')) };
}
function toMin_(s) { const a = String(s || '0:0').split(':').map(Number); return a[0] * 60 + (a[1] || 0); }
function validTime_(s, def) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s || '')) ? String(s) : def; }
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
function rid_(n) { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, n || 12); }
function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}
