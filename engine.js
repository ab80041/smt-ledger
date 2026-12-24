/* SMT Ledger phone app engine.
 * The phone keeps its own copy of every sheet (IndexedDB) and runs the ledger's own Code.gs on it, so the app works
 * with no internet. Every change is recorded (function, arguments, the new ids it made, the time) and sent to the
 * Google Sheet when there is internet; the server runs it again the same way, then sends back a fresh copy of all
 * the sheets (which also brings in what other phones added). Loaded before the app's own script. */
(function () {
  'use strict';
  var WRITES = ['savePerson', 'deletePerson', 'saveKhata', 'deleteKhata', 'saveKhataSplit', 'saveCash', 'deleteCash', 'saveSettings', 'saveSignature', 'saveCategories',
    'saveWorker', 'deleteWorker', 'saveRates', 'saveWork', 'saveLabourPay', 'deleteLabour'];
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
    info: function () { return { device: conf && conf.device, waiting: outbox.length, last: last, errors: errors,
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
      loadSheets(v[1]); readyRes(); status(); syncSoon(400);
    }, function () { setup(); });
  }
  function setup() {
    var p = new URLSearchParams(location.hash.slice(1));
    var box = document.createElement('div');
    box.id = 'phSetup';
    box.innerHTML = '<div class="phs"><div class="phs-mk">S</div><h2>Connect your ledger</h2>' +
      '<p>Paste the web app link and the phone app key. You find both in the ledger on your computer: <b>Settings → Phone app</b>.</p>' +
      '<label>Web app link<input id="phU" placeholder="https://script.google.com/macros/s/…/exec" autocomplete="off" autocapitalize="off"></label>' +
      '<label>Phone app key<input id="phK" autocomplete="off" autocapitalize="off" spellcheck="false"></label>' +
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
        loadSheets(o.dump); last = Date.now(); outbox = []; errors = [];
        return Promise.all([put('conf', c), save()]);
      }).then(function () { box.remove(); history.replaceState(null, '', location.pathname); readyRes(); status(); },
        function (e) { conf = null; go.disabled = false; go.textContent = 'Connect'; er.textContent = navigator.onLine ? e.message : 'You are offline. Connect to the internet for the first setup.'; });
    };
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
