/* SMT Ledger phone app engine.
 * The phone keeps its own copy of every sheet (IndexedDB) and runs the ledger's own Code.gs on it, so the app works
 * with no internet. Every change is recorded (function, arguments, the new ids it made, the time) and sent to the
 * Google Sheet when there is internet; the server runs it again the same way, then sends back a fresh copy of all
 * the sheets (which also brings in what other phones added). Loaded before the app's own script. */
(function () {
  'use strict';
  var WRITES = ['savePerson', 'deletePerson', 'saveKhata', 'deleteKhata', 'saveKhataSplit', 'saveCash', 'deleteCash', 'saveSettings', 'saveSignature', 'saveCategories',
    'saveWorker', 'deleteWorker', 'saveRates', 'saveWork', 'saveLabourPay', 'deleteLabour', 'saveJali', 'restoreDeleted', 'saveAccount', 'deleteAccount', 'saveMove', 'deleteMove'];
  var ONLINE = ['personStatementPdf', 'cashStatementPdf', 'duesPdf', 'labourStatementPdf'];
  var DB = 'smt-ledger', ST = 'kv';
  var conf = null, outbox = [], errors = [], last = 0, syncing = null, readyRes, ready = new Promise(function (r) { readyRes = r; });

  /* ---------- tiny IndexedDB key-value store ---------- */
  function idb() {
    return new Promise(function (res, rej) {
      var q = indexedDB.open(DB, 1);
      q.onupgradeneeded = function () { q.result.createObjectStore(ST); };
      q.onsuccess = function () { res(q.result); }; q.onerror = function () { rej(q.error); };
    });
  }
  var dbp = null;
  function kv(mode, fn) {
    dbp = dbp || idb();
    return dbp.then(function (db) {
      return new Promise(function (res, rej) {
        var t = db.transaction(ST, mode), s = t.objectStore(ST), r = fn(s);
        t.oncomplete = function () { res(r && 'result' in r ? r.result : undefined); }; t.onerror = function () { rej(t.error); };
      });
    });
  }
  function get(k) { return kv('readonly', function (s) { return s.get(k); }); }
  function put(k, v) { return kv('readwrite', function (s) { s.put(v, k); }); }
  function del(k) { return kv('readwrite', function (s) { s.delete(k); }); }

  /* ---------- the local copy of the sheets ---------- */
  function sheetsNow() { var o = {}; __SS.sheets.forEach(function (sh) { o[sh.name] = sh.d; }); return o; }
  function loadSheets(dump) {
    __SS.sheets.length = 0;
    Object.keys(dump).forEach(function (n) { var sh = __SS.insertSheet(n); sh.d = dump[n].map(function (r) { return r.slice(); }); });
    // forget what Code.gs remembered about the old copy
    [SH_, MEMO_, LIVE_].forEach(function (o) { Object.keys(o).forEach(function (k) { delete o[k]; }); });
    SS_ = null; setupDone_ = false; __sp.setupSig = '';
  }
  function save() { return Promise.all([put('sheets', sheetsNow()), put('outbox', outbox), put('meta', { last: last, errors: errors })]); }
  var saveQ = Promise.resolve();
  function saveSoon() { saveQ = saveQ.then(save, save); return saveQ; }

  function clone(v) { return v === undefined ? v : JSON.parse(JSON.stringify(v)); }
  function opId() { return (conf.device || 'phone').replace(/\W+/g, '').slice(0, 8) + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8); }

  /* run one Code.gs function on the local copy */
  function runLocal(fn, args, replay) {
    ID_LOG_ = replay ? null : []; ID_Q_ = replay ? replay.ids.slice() : null; NOW_ = replay ? replay.at : null; USER_ = conf.device || '';
    try { var r = window[fn].apply(null, clone(args)); return { r: clone(r), ids: ID_LOG_ || [] }; }
    finally { ID_LOG_ = null; ID_Q_ = null; NOW_ = null; USER_ = ''; }
  }

  /* ---------- talking to the server ---------- */
  function post(body) {
    body.key = conf.key;
    return fetch(conf.url, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) })
      .then(function (r) { if (!r.ok) throw new Error('The server answered ' + r.status + '.'); return r.text(); })
      .then(function (t) { var o; try { o = JSON.parse(t); } catch (e) { throw new Error('The link does not look like the ledger web app. Check the link (it ends in /exec).'); } if (!o.ok) throw new Error(o.error || 'The server refused.'); return o; });
  }

  /* send waiting changes, then take the server's fresh copy; changes made meanwhile are put back on top */
  function sync() {
    if (syncing) return syncing;
    if (!navigator.onLine) { status(); return Promise.resolve(false); }
    var sending = outbox.slice();
    status('busy');
    syncing = post(sending.length ? { action: 'ops', ops: sending, device: conf.device } : { action: 'dump' }).then(function (o) {
      var done = {};
      (o.results || []).forEach(function (r) { done[r.opId] = true; if (!r.ok) errors.push({ at: Date.now(), text: r.error, opId: r.opId }); });
      var later = outbox.filter(function (op) { return !done[op.opId]; });
      setRole(o.role);
      loadSheets(o.dump);
      later.forEach(function (op) { try { runLocal(op.fn, op.args, op); } catch (e) { /* the server will say what is wrong */ } });
      outbox = later; last = Date.now();
      return saveSoon().then(function () { syncing = null; status(); if (window.__refresh) window.__refresh(); return true; });
    }, function (e) {
      syncing = null; status('err', e.message); throw e;
    });
    return syncing;
  }
  var timer = null;
  function syncSoon(ms) { clearTimeout(timer); timer = setTimeout(function () { sync().catch(function () {}); }, ms || 800); }
  window.addEventListener('online', function () { syncSoon(300); });
  window.addEventListener('offline', function () { status(); });
  document.addEventListener('visibilitychange', function () { if (!document.hidden && conf) syncSoon(300); });
  setInterval(function () { if (conf && outbox.length && navigator.onLine) syncSoon(10); }, 60000);

  /* view-only phones (opened with the view-only key) can look but not add, change or delete */
  function setRole(r) {
    if (!conf || !r || conf.role === r) { applyRole(); return; }
    conf.role = r; put('conf', conf); applyRole();
  }
  function applyRole() { document.documentElement.classList.toggle('viewonly', !!(conf && conf.role === 'view')); }
  function status(state, msg) {
    if (!window.__syncStatus) return;
    var n = outbox.length;
    if (state === 'busy') window.__syncStatus({ cls: '', text: 'Syncing…' });
    else if (state === 'err') window.__syncStatus({ cls: 'err', text: n ? n + ' waiting' : 'Not synced', title: msg });
    else if (!navigator.onLine) window.__syncStatus({ cls: n ? 'wait' : '', text: n ? 'Offline · ' + n + ' waiting' : 'Offline' });
    else if (n) window.__syncStatus({ cls: 'wait', text: n + ' waiting' });
    else window.__syncStatus({ cls: 'ok', text: errors.length ? 'Synced · check' : 'Synced' });
  }

  /* ---------- google.script.run for the app: runs on the phone ---------- */
  function callFn(fn, args) {
    return ready.then(function () {
      if (conf && conf.role === 'view' && (ONLINE.indexOf(fn) > -1 || WRITES.indexOf(fn) > -1)) throw new Error('This phone is view-only. It can look at the ledger but not add, change, delete or make PDFs.');
      if (ONLINE.indexOf(fn) > -1) {
        if (!navigator.onLine) throw new Error('PDFs are made in Google Drive, so they need internet. Try again when you are online.');
        return sync().catch(function () {}).then(function () { return post({ action: 'call', fn: fn, args: clone(args) }); }).then(function (o) { return o.pdf ? { url: o.result, name: o.pdf.name, data: o.pdf.data } : o.result; });
      }
      if (fn === 'phoneAppKey') return conf.key;
      var out = runLocal(fn, args);
      if (WRITES.indexOf(fn) > -1) {
        outbox.push({ opId: opId(), fn: fn, args: clone(args), ids: out.ids, at: new Date().toISOString(), device: conf.device });
        saveSoon(); status(); syncSoon();
      }
      return out.r;
    });
  }
  window.google = { script: { get run() {
    var ok, fail, o = new Proxy({}, { get: function (t, k) {
      if (k === 'withSuccessHandler') return function (f) { ok = f; return o; };
      if (k === 'withFailureHandler') return function (f) { fail = f; return o; };
      return function () { var a = [].slice.call(arguments); callFn(k, a).then(function (r) { ok && ok(r); }, function (e) { fail && fail(e instanceof Error ? e : new Error(String(e))); }); };
    } });
    return o;
  } } };

  /* ---------- what the Settings screen shows ---------- */
  window.__PHONE = {
    syncNow: function () { return sync(); },
    waiting: function () { return outbox.length; },
    info: function () { return { device: conf && conf.device, viewOnly: !!(conf && conf.role === 'view'), waiting: outbox.length, last: last, errors: errors,
      // for the Settings screen: is it opened from the Home Screen, and are the app's files kept on the phone?
      standalone: !!(window.navigator.standalone || (window.matchMedia && matchMedia('(display-mode: standalone)').matches)),
      offlineReady: !!(navigator.serviceWorker && navigator.serviceWorker.controller) }; },
    clearErrors: function () { errors = []; saveSoon(); status(); },
    disconnect: function () { return Promise.all([del('conf'), del('sheets'), del('outbox'), del('meta')]).then(function () { location.reload(); return {}; }); }
  };

  /* ---------- start: saved copy, or first-time setup ---------- */
  function start() {
    Promise.all([get('conf'), get('sheets'), get('outbox'), get('meta')]).then(function (v) {
      if (!v[0] || !v[1]) return setup();
      conf = v[0]; outbox = v[2] || []; last = (v[3] || {}).last || 0; errors = (v[3] || {}).errors || [];
      applyRole(); loadSheets(v[1]); readyRes(); status(); syncSoon(400);
    }, function () { setup(); });
  }
  function setup() {
    var p = new URLSearchParams(location.hash.slice(1));
    var box = document.createElement('div');
    box.id = 'phSetup';
    box.innerHTML = '<div class="phs"><div class="phs-mk">S</div><h2>Connect your ledger</h2>' +
      '<p>Paste the web app link and the phone app key. You find both in the ledger on your computer: <b>Settings → Phone app</b>.</p>' +
      '<label>Web app link<input id="phU" placeholder="https://script.google.com/macros/s/…/exec" autocomplete="off" autocapitalize="off"></label>' +
      '<label>Phone app key (or view-only key)<input id="phK" autocomplete="off" autocapitalize="off" spellcheck="false"></label>' +
      '<label>Name of this phone<input id="phD" placeholder="e.g. Abdullah iPhone"></label>' +
      '<p class="phs-err" id="phE"></p><button id="phGo">Connect</button></div>';
    document.body.appendChild(box);
    var u = document.getElementById('phU'), k = document.getElementById('phK'), d = document.getElementById('phD'), go = document.getElementById('phGo'), er = document.getElementById('phE');
    u.value = p.get('s') || ''; k.value = p.get('k') || '';
    go.onclick = function () {
      var c = { url: u.value.trim(), key: k.value.trim(), device: d.value.trim() || 'Phone' };
      if (!/^https:\/\/script\.google(usercontent)?\.com\/.+/.test(c.url)) { er.textContent = 'The link should start with https://script.google.com/macros/s/ and end in /exec.'; return; }
      if (!c.key) { er.textContent = 'Paste the phone app key.'; return; }
      go.disabled = true; go.textContent = 'Connecting…'; er.textContent = '';
      conf = c;
      post({ action: 'dump' }).then(function (o) {
        c.role = o.role || 'full'; applyRole();
        loadSheets(o.dump); last = Date.now(); outbox = []; errors = [];
        return Promise.all([put('conf', c), save()]);
      }).then(function () { box.remove(); history.replaceState(null, '', location.pathname); readyRes(); status(); },
        function (e) { conf = null; go.disabled = false; go.textContent = 'Connect'; er.textContent = navigator.onLine ? e.message : 'You are offline. Connect to the internet for the first setup.'; });
    };
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();

/* ---------------- App lock: a PIN (and Face ID / Touch ID where the phone has it) each time the app is opened ----------------
   Kept only on this phone (localStorage). The PIN is stored as a SHA-256 hash, never as the number itself. */
(function () {
  var KEY = 'smtLock', AFTER = 60 * 1000;   // locks again after one minute in the background
  function cfg() { try { return JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { return null; } }
  function saveCfg(c) { try { if (c) localStorage.setItem(KEY, JSON.stringify(c)); else localStorage.removeItem(KEY); } catch (e) { /* private mode */ } }
  function hex(buf) { return [].map.call(new Uint8Array(buf), function (b) { return ('0' + b.toString(16)).slice(-2); }).join(''); }
  function b64(buf) { return btoa(String.fromCharCode.apply(null, new Uint8Array(buf))); }
  function unb64(s) { return Uint8Array.from(atob(s), function (c) { return c.charCodeAt(0); }); }
  function rnd(n) { var a = new Uint8Array(n); crypto.getRandomValues(a); return a; }
  function hash(pin, salt) { return crypto.subtle.digest('SHA-256', new TextEncoder().encode(salt + ':' + pin)).then(hex); }
  function bioOk() { return window.PublicKeyCredential && PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable ? PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable().catch(function () { return false; }) : Promise.resolve(false); }
  function bioCheck(c) {
    return navigator.credentials.get({ publicKey: { challenge: rnd(32), allowCredentials: [{ type: 'public-key', id: unb64(c.cred), transports: ['internal'] }], userVerification: 'required', timeout: 60000 } });
  }
  var st = document.createElement('style');
  st.textContent = 'html.smt-locked body>*:not(#smtLock){visibility:hidden}' +
    '#smtLock{position:fixed;inset:0;z-index:99999;background:var(--bg,#f5f5f7);color:var(--ink,#000);display:flex;align-items:center;justify-content:center;padding:calc(24px + env(safe-area-inset-top)) 24px calc(24px + env(safe-area-inset-bottom));font-family:-apple-system,system-ui,sans-serif}' +
    '#smtLock .lk{width:100%;max-width:320px;display:grid;gap:18px;justify-items:center;text-align:center}' +
    '#smtLock .mk{width:56px;height:56px;border-radius:16px;background:var(--ink,#000);color:var(--card,#fff);display:grid;place-items:center;font:800 26px/1 -apple-system,system-ui}' +
    '#smtLock h2{margin:0;font-size:20px;font-weight:700;letter-spacing:-.02em}#smtLock p{margin:0;font-size:14px;color:var(--mute,#6e6e73);min-height:20px}#smtLock p.bad{color:var(--bad,#c4261d)}' +
    '#smtLock .dots{display:flex;gap:14px}#smtLock .dots i{width:14px;height:14px;border-radius:50%;border:2px solid var(--ink,#000)}#smtLock .dots i.f{background:var(--ink,#000)}' +
    '#smtLock .pad{display:grid;grid-template-columns:repeat(3,72px);gap:14px}#smtLock .pad button{width:72px;height:72px;border-radius:50%;border:0;background:var(--card,#fff);color:var(--ink,#000);font:500 28px/1 -apple-system,system-ui;cursor:pointer}' +
    '#smtLock .pad button:active{background:var(--soft,#e8e8ed)}#smtLock .pad .t{background:none;font-size:15px;font-weight:600}#smtLock .pad button:focus-visible,#smtLock .lb:focus-visible{outline:3px solid var(--ink,#000);outline-offset:2px}' +
    '#smtLock .lb{border:0;background:none;color:var(--ink,#000);font:600 15px -apple-system,system-ui;min-height:44px;padding:0 12px;cursor:pointer}#smtLock .bio{background:var(--ink,#000);color:var(--card,#fff);border-radius:999px;padding:0 22px}' +
    '#smtLock .fid{display:flex;align-items:center;justify-content:center;gap:10px;width:100%;max-width:260px;height:56px;border:0;border-radius:999px;background:var(--ink,#000);color:var(--card,#fff);font:600 17px -apple-system,system-ui;cursor:pointer}#smtLock .fid svg{width:26px;height:26px}#smtLock .fid:active{opacity:.8}#smtLock .fid:focus-visible{outline:3px solid var(--ink,#000);outline-offset:3px}#smtLock .or{font-size:13px;color:var(--mute,#6e6e73);margin-top:-4px}' +
    '@keyframes smtShake{0%,100%{transform:none}25%{transform:translateX(-8px)}75%{transform:translateX(8px)}}#smtLock .dots.sh{animation:smtShake .3s}' +
    '@media (prefers-reduced-motion:reduce){#smtLock .dots.sh{animation:none}}';
  document.head.appendChild(st);
  var locked = false, hiddenAt = 0, box = null, fails = 0, waitUntil = 0;
  function lock() {
    var c = cfg(); if (!c || locked) return;
    locked = true; document.documentElement.classList.add('smt-locked');
    if (document.body) show(); else document.addEventListener('DOMContentLoaded', show);
  }
  function unlock() { locked = false; fails = 0; document.documentElement.classList.remove('smt-locked'); if (box) { box.remove(); box = null; } }
  function show() {
    var c = cfg(); if (!c || box) return; var pin = '';
    box = document.createElement('div'); box.id = 'smtLock'; box.setAttribute('role', 'dialog'); box.setAttribute('aria-label', 'SMT Ledger is locked');
    box.innerHTML = '<div class="lk"><div class="mk">S</div><h2 id="lkH">Enter your PIN</h2>' +
      '<button type="button" class="fid" data-k="bio" id="lkBig" hidden><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 8V6a2 2 0 0 1 2-2h2M16 4h2a2 2 0 0 1 2 2v2M20 16v2a2 2 0 0 1-2 2h-2M8 20H6a2 2 0 0 1-2-2v-2M9 9.5v1M15 9.5v1M12 9.5v3.5h-1M9.5 16c1.5 1.2 3.5 1.2 5 0"/></svg>Unlock with Face ID</button><div class="or" id="lkOr" hidden>or enter your PIN</div><div class="dots" aria-hidden="true"></div><p id="lkM" aria-live="polite"></p>' +
      '<div class="pad">' + [1, 2, 3, 4, 5, 6, 7, 8, 9].map(function (n) { return '<button type="button" data-k="' + n + '">' + n + '</button>'; }).join('') +
      '<span></span><button type="button" data-k="0">0</button><button type="button" class="t" data-k="del" aria-label="Delete last digit">Delete</button></div>' +
      '<button type="button" class="lb" id="lkF">Forgot PIN?</button></div>';
    document.body.appendChild(box);
    var dots = box.querySelector('.dots'), m = box.querySelector('#lkM');
    function draw() { dots.innerHTML = Array.from({ length: c.len || 4 }, function (x, i) { return '<i class="' + (i < pin.length ? 'f' : '') + '"></i>'; }).join(''); }
    function bio() { m.className = ''; m.textContent = ''; bioCheck(c).then(function () { unlock(); }, function () { m.className = ''; m.textContent = 'Face ID did not work. Tap to try again, or enter your PIN.'; }); }
    function fid(ok) { box.querySelector('#lkBig').hidden = box.querySelector('#lkOr').hidden = !ok; box.querySelector('#lkH').textContent = ok ? 'SMT Ledger is locked' : 'Enter your PIN'; }
    if (c.cred) { fid(true); bioOk().then(fid); }
    function key(k) {
      if (k === 'bio') return bio();
      if (Date.now() < waitUntil) { m.className = 'bad'; m.textContent = 'Too many wrong tries. Wait ' + Math.ceil((waitUntil - Date.now()) / 1000) + ' seconds.'; return; }
      if (k === 'del') { pin = pin.slice(0, -1); draw(); return; }
      if (pin.length >= (c.len || 4)) return;
      pin += k; draw();
      if (pin.length === (c.len || 4)) hash(pin, c.salt).then(function (h) {
        if (h === c.pin) return unlock();
        fails++; pin = ''; dots.classList.remove('sh'); void dots.offsetWidth; dots.classList.add('sh'); draw();
        m.className = 'bad'; m.textContent = fails >= 5 ? 'Too many wrong tries. Wait 30 seconds.' : 'Wrong PIN. Try again.';
        if (fails >= 5) { waitUntil = Date.now() + 30000; fails = 0; }
      });
    }
    box.addEventListener('click', function (e) { var b = e.target.closest('[data-k]'); if (b) key(b.dataset.k); });
    document.addEventListener('keydown', function kd(e) { if (!box) { document.removeEventListener('keydown', kd); return; } if (/^\d$/.test(e.key)) key(e.key); else if (e.key === 'Backspace') key('del'); });
    box.querySelector('#lkF').onclick = function () {
      var P = window.__PHONE, w = P ? P.waiting() : 0;
      m.className = '';
      if (box.querySelector('#lkF').dataset.sure) {
        m.textContent = 'Sending changes…';
        (P ? P.syncNow().catch(function () {}) : Promise.resolve()).then(function () {
          if (P && P.waiting()) { m.className = 'bad'; m.textContent = 'Connect to the internet first: ' + P.waiting() + ' change(s) on this phone are not sent yet.'; return; }
          saveCfg(null); if (P) P.disconnect(); else location.reload();
        });
        return;
      }
      box.querySelector('#lkF').dataset.sure = '1'; box.querySelector('#lkF').textContent = 'Yes, disconnect this phone';
      m.textContent = 'Without the PIN, the only way in is to disconnect this phone and connect it again with the web app link and key.' + (w ? ' Your ' + w + ' unsent change(s) are sent first.' : '');
    };
    draw();
    // Face ID starts only from a tap on the button: started on its own, iOS first shows its "Sign in… Use Passkey" sheet
  }
  document.addEventListener('visibilitychange', function () {
    if (document.hidden) hiddenAt = Date.now(); else if (hiddenAt && Date.now() - hiddenAt > AFTER) lock();
  });
  window.addEventListener('pagehide', function () { hiddenAt = Date.now(); });
  if (cfg()) lock();   // straight away, before anything shows

  /* for Settings */
  window.__LOCK = {
    status: function () { var c = cfg(); return bioOk().then(function (ok) { return { on: !!c, faceId: !!(c && c.cred), canFaceId: !!ok }; }); },
    setPin: function (pin) {
      if (!/^\d{4}$/.test(pin)) return Promise.reject(new Error('The PIN must be 4 digits.'));
      var c = cfg() || {}, salt = hex(rnd(16));
      return hash(pin, salt).then(function (h) { c.pin = h; c.salt = salt; c.len = 4; saveCfg(c); return true; });
    },
    check: function (pin) { var c = cfg(); if (!c) return Promise.resolve(true); return hash(pin, c.salt).then(function (h) { return h === c.pin; }); },
    faceIdOn: function () {
      var c = cfg(); if (!c) return Promise.reject(new Error('Set a PIN first.'));
      return navigator.credentials.create({ publicKey: { challenge: rnd(32), rp: { name: 'SMT Ledger' }, user: { id: rnd(16), name: 'smt-ledger', displayName: 'SMT Ledger' },
        pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }], authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } })
        .then(function (cr) { c.cred = b64(cr.rawId); saveCfg(c); return true; });
    },
    faceIdOff: function () { var c = cfg(); if (c) { delete c.cred; saveCfg(c); } },
    off: function () { saveCfg(null); },
    lockNow: function () { lock(); }
  };
})();
