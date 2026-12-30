/**
 * SMT Ledger: Khata (money people owe you, paid back at once or in instalments) and Cash book
 * (money set aside and the expenses paid from it). Google Apps Script web app bound to a Google Sheet.
 * Version 1.1: reference number and screenshot for bank / JazzCash / Easypaisa / cheque payments.
 * Version 1.2: RMB as well as PKR. Each person's khata is kept in one currency; each cash book entry has its own
 *   currency. PKR and RMB are never added together: each has its own balance and its own statements.
 * Version 1.3: a rupee khata can be paid back (or given) in RMB at that day's rate. The RMB amount and rate are
 *   kept with the entry; the rupee value (RMB × rate) is what counts in the khata, and the RMB goes to the RMB cash book.
 * Version 1.4: one person can owe in PKR and in RMB at the same time (two balances). Each entry says which balance
 *   it counts in. RMB can be taken off the PKR balance at a rate, or off the RMB balance. Opening balances for both
 *   currencies can be set and changed from the person's Edit screen.
 * Version 1.5: a third balance, Alipay (RMB kept in Alipay), next to PKR and RMB cash. It has its own khata balance
 *   and its own cash book. RMB from cash or Alipay can still be taken off the rupee balance at a rate.
 * Version 1.6: one RMB payment can be split across balances (e.g. part off RMB cash, part off Alipay, the rest off
 *   rupees at a rate). Each part is its own khata row; the parts share a group id and show as one cash book line.
 * Version 1.9: new account statement PDF design with its own page layout (headers repeated, sections and totals
 *   kept together, page numbers, three signature boxes). Figures and calculations unchanged.
 * Version 1.10: statement PDF as a compact printed ledger: small header (no issue date), balances on one line, one
 *   bordered table filling the page, bold given amounts, a total row per currency, page numbers in the footer.
 * Version 2.0: phone app that works offline. The phone keeps its own copy of the sheet, runs this same code on it,
 *   and sends its changes here when it has internet (doPost API). See "Phone app (offline) API" below.
 * Version 2.1: Labour (karigar): families who make products from our material are paid per piece. Pieces received
 *   x rate = what we owe them; payments (also in the cash book) bring it to nil. One rate list for everyone.
 *
 * Sheets are made automatically. Columns are only ever added at the end, never renamed or moved,
 * so updates never break old data. Dates are stored as text yyyy-MM-dd.
 */

const SHEETS = {
  People: ['id', 'name', 'phone', 'note', 'active', 'createdAt', 'currency'],
  Khata: ['id', 'date', 'personId', 'type', 'amount', 'note', 'method', 'inCash', 'user', 'createdAt', 'updatedAt', 'ref', 'proofUrl', 'fxAmount', 'fxRate', 'currency', 'kind', 'fxIn', 'grp', 'account'],
  Cash: ['id', 'date', 'type', 'category', 'party', 'amount', 'method', 'note', 'receiptUrl', 'user', 'createdAt', 'updatedAt', 'ref', 'currency', 'account'],
  Accounts: ['id', 'name', 'kind', 'device', 'opening', 'active', 'createdAt', 'note'],   // bank accounts and staff petty cash, in rupees
  Moves: ['id', 'date', 'from', 'to', 'amount', 'note', 'ref', 'user', 'createdAt', 'updatedAt'],   // money moved between cash in hand, accounts and petty cash
  Categories: ['name', 'active'],
  Settings: ['key', 'value'],
  Workers: ['id', 'name', 'phone', 'note', 'active', 'createdAt'],
  Rates: ['product', 'rate', 'active'],
  Labour: ['id', 'date', 'workerId', 'type', 'product', 'qty', 'rate', 'amount', 'method', 'note', 'inCash', 'user', 'createdAt', 'updatedAt', 'ref', 'grp', 'account'],
  Deleted: ['id', 'deletedAt', 'user', 'what', 'sheet', 'summary', 'data', 'restoredAt'],   // a copy of every deleted entry, so it can be seen and restored
  Sync: ['opId', 'at', 'fn', 'device', 'result']   // changes received from the phone app (so a change is never applied twice)
};
const DEFAULTS = {
  name: 'SMT', phone: '', address: '', signName: '',
  reminder: 'Assalam o Alaikum {name}, your balance with {business} is {amount} as of {date}. Kindly pay at your earliest. Thank you.'
};
/** Balances / wallets. ALIPAY is RMB kept in Alipay: same money unit as RMB, but its own balance. */
const CURS = ['PKR', 'RMB', 'ALIPAY'];
const CUR_NAME = { PKR: 'PKR (Pakistani rupee)', RMB: 'RMB cash (Chinese yuan)', ALIPAY: 'RMB in Alipay (Chinese yuan)' };
function unit_(c) { return c === 'PKR' ? 'Rs' : 'RMB'; }
/** Old rows have no currency: they are PKR. */
function cur_(v) { const c = String(v || '').toUpperCase(); return c === 'RMB' || c === 'ALIPAY' ? c : 'PKR'; }
const CATS = ['Transport', 'Driver pay', 'Labour / unloading', 'Fuel', 'Food', 'Rent', 'Utilities', 'Miscellaneous'];

/* ---------------- Web app ---------------- */

let ID_Q_ = null, ID_LOG_ = null, NOW_ = null, USER_ = '', PDF_WANT_ = false, PDF_LAST_ = null;   // set while a phone change is made or replayed

function doGet() {
  // The phone app needs a deployment open to anyone (the key protects its data). Nobody signed out may open the
  // full app through that address: only the owner, signed in, gets the app there.
  let who = '';
  try { who = Session.getActiveUser().getEmail() || ''; } catch (e) { who = ''; }
  if (!who) return HtmlService.createHtmlOutput('<p style="font:16px -apple-system,Arial;padding:32px">This address is for the SMT Ledger phone app. Open the app on your phone instead.</p>').setTitle('SMT Ledger');
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SMT Ledger')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** Run once from the editor to make the sheets and approve permissions. */
function setup() { ensureSetup_(); }

/* ---------------- Sheet helpers (each sheet read once per save; any write makes later reads fresh) ---------------- */

let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.getActiveSpreadsheet()); }
const SH_ = {}, MEMO_ = {}, LIVE_ = {};
function rawSheet_(name) {
  let sh = SH_[name];
  if (!sh) {
    sh = ss_().getSheetByName(name);
    if (!sh && setupDone_) {   // a sheet was deleted by hand: run the full setup again
      setupDone_ = false;
      try { PropertiesService.getScriptProperties().deleteProperty('setupSig'); } catch (e) { /* ignore */ }
      ensureSetup_();
      sh = ss_().getSheetByName(name);
    }
    if (sh) SH_[name] = sh;
  }
  return sh;
}
function sheet_(name) { delete MEMO_[name]; LIVE_[name] = true; return rawSheet_(name); }
function read_(name) {
  if (LIVE_[name]) return readFresh_(name);
  if (!MEMO_[name]) MEMO_[name] = readFresh_(name);
  return MEMO_[name].map(function (o) { return Object.assign({}, o); });
}
function readFresh_(name) {
  const values = rawSheet_(name).getDataRange().getValues();
  const keys = SHEETS[name];
  const out = [];
  for (let r = 1; r < values.length; r++) {
    const o = { _row: r + 1 };
    let any = false;
    keys.forEach(function (k, i) { const v = values[r][i]; o[k] = v === undefined || v === null ? '' : v; if (o[k] !== '') any = true; });
    if (any) out.push(o);
  }
  return out;
}
function appendRows_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}
function setRow_(name, row, values) { sheet_(name).getRange(row, 1, 1, values.length).setValues([values]); }
function setCell_(name, row, col, val) { sheet_(name).getRange(row, SHEETS[name].indexOf(col) + 1).setValue(val); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

let setupDone_ = false;
function setupSig_() { return '2|' + JSON.stringify(SHEETS); }
function ensureSetup_() {
  if (setupDone_) return;
  let props = null;
  try { props = PropertiesService.getScriptProperties(); } catch (e) { /* ignore */ }
  if (props && props.getProperty('setupSig') === setupSig_()) { setupDone_ = true; return; }
  ensureSetupFull_();
  if (props) props.setProperty('setupSig', setupSig_());
}
function ensureSetupFull_() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(function (n) {
    let sh = ss.getSheetByName(n);
    if (!sh) {
      sh = ss.insertSheet(n);
      sh.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1);
      if (n === 'Categories') sh.getRange(2, 1, CATS.length, 2).setValues(CATS.map(function (c) { return [c, 'yes']; }));
    } else {
      const have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
      const missing = SHEETS[n].filter(function (k) { return have.indexOf(k) < 0; });
      if (missing.length) { sh.getRange(1, SHEETS[n].length - missing.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold'); delete MEMO_[n]; LIVE_[n] = true; }
    }
    SH_[n] = sh;
  });
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  setupDone_ = true;
}

/* ---------------- Small helpers ---------------- */

function tz_() { return ss_().getSpreadsheetTimeZone(); }
function today_() { return Utilities.formatDate(now_(), tz_(), 'yyyy-MM-dd'); }
function now_() { return NOW_ ? new Date(NOW_) : new Date(); }
function user_() { if (USER_) return USER_; try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; } }
function txt_(v) { v = v == null ? '' : String(v); return v === '' ? '' : "'" + v; }  // keep as text (dates, phone numbers)
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function r2_(n) { return Math.round(num_(n) * 100) / 100; }
function nid_() {
  if (ID_Q_ && ID_Q_.length) return ID_Q_.shift();   // replaying a phone change: use the ids the phone made
  const v = now_().getTime().toString(36) + Math.floor(Math.random() * 1296).toString(36);
  if (ID_LOG_) ID_LOG_.push(v);                       // on the phone: remember the ids made, so the server makes the same
  return v;
}
function ymd_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : ''; }
function str_(v) { return String(v == null ? '' : v).trim(); }
function at_(v) { const t = v ? new Date(v).getTime() : 0; return isFinite(t) ? t : 0; }

/* ---------------- Settings ---------------- */

function settings_() {
  const s = {};
  Object.keys(DEFAULTS).forEach(function (k) { s[k] = DEFAULTS[k]; });
  const sign = [];
  read_('Settings').forEach(function (r) {
    const k = String(r.key), m = /^sign_(\d+)$/.exec(k);
    if (m) sign[+m[1]] = String(r.value);
    else if (k) s[k] = String(r.value);
  });
  s.signImg = sign.join('');
  return s;
}
function setSetting_(key, value) {
  const r = read_('Settings').find(function (x) { return String(x.key) === key; });
  if (r) setCell_('Settings', r._row, 'value', txt_(value));
  else appendRows_('Settings', [[key, txt_(value)]]);
}
function saveSettings(s) {
  return withLock_(function () {
    ['name', 'phone', 'address', 'reminder'].forEach(function (k) { if (s[k] !== undefined) setSetting_(k, str_(s[k])); });
    if (!str_(s.name)) setSetting_('name', 'SMT');
    return part_({ settings: settings_() });
  });
}
/** Your signature picture (transparent PNG, made in the app) and the name under it, printed on statements. */
function saveSignature(dataUrl, name) {
  return withLock_(function () {
    if (dataUrl !== null && dataUrl !== undefined) {
      dataUrl = String(dataUrl);
      if (dataUrl && !/^data:image\/png;base64,/.test(dataUrl)) throw new Error('Please choose a picture of your signature.');
      if (dataUrl.length > 200000) throw new Error('This picture is too large. Please use a smaller one.');
      const sh = sheet_('Settings');
      read_('Settings').filter(function (r) { return /^sign_\d+$/.test(String(r.key)); })
        .map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
      const rows = [];
      for (let i = 0; i * 40000 < dataUrl.length; i++) rows.push(['sign_' + i, txt_(dataUrl.slice(i * 40000, (i + 1) * 40000))]);
      appendRows_('Settings', rows);
    }
    if (name !== undefined && name !== null) setSetting_('signName', str_(name));
    return part_({ settings: settings_() });
  });
}

/* ---------------- Data for the app ---------------- */

function part_(o) { o.partial = true; o.today = today_(); return o; }

function getData() {
  ensureSetup_();
  const k = khataData_();
  const l = labourData_();
  const all = moneyLines_(k.khata, k.people), ac = accountsData_(all);
  return { settings: settings_(), people: k.people, khata: k.khata, cash: all.filter(function (c) { return !c.account; }), accounts: ac.accounts, money: ac.money, categories: categories_(), today: today_(),
    workers: l.workers, labour: l.labour, rates: l.rates, deleted: deletedList_() };
}

/* ---------------- Khata ---------------- */

function people_() {
  return read_('People').map(function (p) {
    return { _row: p._row, id: String(p.id), name: String(p.name), phone: String(p.phone || ''), note: String(p.note || ''), active: String(p.active) !== 'no', createdAt: at_(p.createdAt), currency: cur_(p.currency) };
  });
}
function person_(id) {
  const p = people_().find(function (x) { return x.id === String(id); });
  if (!p) throw new Error('Person not found. Please reload.');
  return p;
}
function khataRows_() {
  const pc = {};
  people_().forEach(function (p) { pc[p.id] = p.currency; });
  return read_('Khata').map(function (e) {
    return { _row: e._row, id: String(e.id), date: String(e.date), personId: String(e.personId), type: String(e.type) === 'got' ? 'got' : 'gave',
      amount: num_(e.amount), note: String(e.note || ''), method: String(e.method || ''), inCash: String(e.inCash) === 'yes', user: String(e.user || ''), at: at_(e.createdAt),
      ref: String(e.ref || ''), proofUrl: String(e.proofUrl || ''), fx: num_(e.fxAmount), rate: num_(e.fxRate),
      currency: e.currency ? cur_(e.currency) : (pc[String(e.personId)] || 'PKR'),
      opening: String(e.kind) === 'opening' || (!e.kind && String(e.note) === 'Old balance'),
      fxIn: String(e.fxIn) === 'ALIPAY' ? 'ALIPAY' : 'RMB',   // where the RMB of a converted entry came from / went
      grp: String(e.grp || ''), account: String(e.account || '') };
  });
}
/** "RMB 1,000 at 39.5" for entries paid in RMB, '' otherwise. */
function fxText_(e) { return e.fx > 0 ? rs2_(e.fx, e.fxIn) + ' at ' + (+e.rate) : ''; }
/** Oldest first; on the same day the opening balance first, then in the order they were added. */
function byDate_(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (b.opening ? 1 : 0) - (a.opening ? 1 : 0) || a.at - b.at; }   // an opening balance comes first on its day

/** People with their totals and balance (more than 0: they owe you), and all khata entries newest first. */
function khataData_() {
  const people = people_(), rows = khataRows_(), by = {};
  people.forEach(function (p) { p.gaveBy = { PKR: 0, RMB: 0, ALIPAY: 0 }; p.gotBy = { PKR: 0, RMB: 0, ALIPAY: 0 }; p.count = 0; p.last = ''; by[p.id] = p; delete p._row; });
  rows.forEach(function (e) {
    const p = by[e.personId];
    if (!p) return;
    if (e.type === 'gave') p.gaveBy[e.currency] += e.amount; else p.gotBy[e.currency] += e.amount;
    p.count++;
    if (e.date > p.last) p.last = e.date;
    e.person = p.name;
  });
  people.forEach(function (p) {
    p.bal = {}; p.curs = [];
    CURS.forEach(function (C) {
      p.gaveBy[C] = r2_(p.gaveBy[C]); p.gotBy[C] = r2_(p.gotBy[C]); p.bal[C] = r2_(p.gaveBy[C] - p.gotBy[C]);
      if (C === p.currency || p.gaveBy[C] || p.gotBy[C]) p.curs.push(C);   // currencies this khata uses
    });
    if (p.curs.indexOf(p.currency) > 0) { p.curs.splice(p.curs.indexOf(p.currency), 1); p.curs.unshift(p.currency); }   // main currency first
    p.gave = p.gaveBy[p.currency]; p.got = p.gotBy[p.currency]; p.balance = p.bal[p.currency];
  });
  const khata = rows.filter(function (e) { return by[e.personId]; }).sort(byDate_).reverse().map(function (e) { delete e._row; return e; });
  return { people: people.sort(function (a, b) { return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1; }), khata: khata };
}
function khataPart_(extra) {
  const k = khataData_();
  const all = moneyLines_(k.khata, k.people), ac = accountsData_(all);
  return part_(Object.assign({ people: k.people, khata: k.khata, cash: all.filter(function (c) { return !c.account; }), accounts: ac.accounts, money: ac.money }, extra || {}));
}

function savePerson(p) {
  return withLock_(function () {
    const name = str_(p.name);
    if (!name) throw new Error('Enter the name.');
    const all = people_();
    const same = all.find(function (x) { return x.active && x.id !== String(p.id || '') && x.name.toLowerCase() === name.toLowerCase(); });
    if (same) throw new Error('There is already someone called ' + same.name + '. Use a different name, e.g. add the area or shop.');
    // opening balances: { PKR: n, RMB: n, ALIPAY: n } (more than 0: they owe you; less than 0: you owe them). Old apps send oldBalance.
    const open = p.opening || (p.oldBalance !== undefined ? { [cur_(p.currency)]: p.oldBalance } : {});
    let id;
    if (p.id) {
      const x = person_(p.id);
      setRow_('People', x._row, [x.id, name, txt_(str_(p.phone)), str_(p.note), 'yes']);
      id = x.id;
    } else {
      id = 'P' + nid_().toUpperCase();
      appendRows_('People', [[id, name, txt_(str_(p.phone)), str_(p.note), 'yes', new Date(), cur_(p.currency)]]);
    }
    setOpenings_(id, open, ymd_(p.oldDate));
    return khataPart_({ savedPerson: id });
  });
}
/** Creates, changes or removes each currency's "Old balance" entry. A currency not in `open` is left alone. */
function setOpenings_(pid, open, date) {
  const rows = khataRows_(), gone = [];
  CURS.forEach(function (C) {
    if (open[C] === undefined || open[C] === null || String(open[C]).trim() === '') {
      if (!(C in open)) return;
    }
    const v = r2_(open[C]);
    const ex = rows.filter(function (e) { return e.personId === pid && e.opening && e.currency === C; }).sort(byDate_)[0];
    if (!v) { if (ex) gone.push(ex._row); return; }
    const d = date || (ex ? ex.date : today_());
    const row = [ex ? ex.id : 'K' + nid_().toUpperCase(), txt_(d), pid, v > 0 ? 'gave' : 'got', Math.abs(v), 'Old balance', '', '', ex ? ex.user : user_(),
      ex && ex.at ? new Date(ex.at) : new Date(), ex ? new Date() : '', ex ? txt_(ex.ref) : '', ex ? ex.proofUrl : '', '', '', C, 'opening', '', ''];
    if (ex) setRow_('Khata', ex._row, row); else appendRows_('Khata', [row]);
  });
  gone.sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Khata').deleteRow(r); });
}
/** A person with entries is archived (hidden, history kept); a person with none is removed. */
function deletePerson(id, restore) {
  return withLock_(function () {
    const x = person_(id);
    if (restore) { setCell_('People', x._row, 'active', 'yes'); return khataPart_(); }
    const used = khataRows_().some(function (e) { return e.personId === x.id; });
    if (used) setCell_('People', x._row, 'active', 'no');
    else sheet_('People').deleteRow(x._row);
    return khataPart_({ archived: used });
  });
}

function saveKhata(e) {
  return withLock_(function () {
    const p = person_(e.personId);
    const type = e.type === 'got' ? 'got' : 'gave';
    const currency = e.currency ? cur_(e.currency) : p.currency;   // the balance this entry counts in
    // paid in RMB, taken off the rupee balance: rupee value = RMB × rate (rate = rupees for 1 RMB, that day)
    const fx = currency === 'PKR' ? r2_(e.fx) : 0, fxIn = e.fxIn === 'ALIPAY' ? 'ALIPAY' : 'RMB', rate = fx > 0 ? Math.round(num_(e.rate) * 10000) / 10000 : 0;
    if (fx > 0 && !(rate > 0)) throw new Error('Enter the RMB rate (rupees for 1 RMB).');
    const amount = fx > 0 ? r2_(fx * rate) : r2_(e.amount);
    if (!(amount > 0)) throw new Error('Enter the amount.');
    const date = ymd_(e.date) || today_();
    const old = e.id ? khataRows_().find(function (x) { return x.id === String(e.id); }) : null;
    if (e.id && !old) throw new Error('Entry not found. Please reload.');
    const id = old ? old.id : 'K' + nid_().toUpperCase();
    const url = proof_(e, old ? old.proofUrl : '', 'Ledger screenshots', 'Khata ' + date + ' ' + p.name + ' ' + rs_(amount, currency));
    const row = [id, txt_(date), p.id, type, amount, str_(e.note), str_(e.method) || (type === 'got' ? 'Cash' : ''), e.inCash ? 'yes' : '', old ? old.user : user_(),
      old && old.at ? new Date(old.at) : new Date(), old ? new Date() : '', txt_(str_(e.ref)), url, fx > 0 ? fx : '', fx > 0 ? rate : '', currency, old && old.opening ? 'opening' : '', fx > 0 ? fxIn : '', '', e.inCash && currency === 'PKR' && !(fx > 0) ? acct_(e.account) : ''];
    if (old) setRow_('Khata', old._row, row); else appendRows_('Khata', [row]);
    return khataPart_({ savedKhata: row[0] });
  });
}
function deleteKhata(id) {
  return withLock_(function () {
    const all = khataRows_(), x = all.find(function (r) { return r.id === String(id); });
    if (!x) throw new Error('Entry not found. Please reload.');
    const rows = x.grp ? all.filter(function (r) { return r.grp === x.grp; }) : [x];   // a split payment goes as a whole
    const p = people_().find(function (q) { return q.id === x.personId; }), tot = rows.reduce(function (a, r) { return a + (r.fx > 0 ? r.fx : r.amount); }, 0);
    binPut_('Khata', 'Khata', rows, [p ? p.name : 'Khata', (x.type === 'gave' ? 'Given ' : 'Paid back ') + rs2_(tot, x.grp ? x.fxIn || 'RMB' : x.fx > 0 ? x.fxIn || 'RMB' : x.currency), x.grp ? 'split payment' : '', date_(x.date)].filter(Boolean).join(' · '));
    if (x.proofUrl) trashFile_(x.proofUrl);
    rows.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Khata').deleteRow(r); });
    return khataPart_({ deleted: deletedList_() });
  });
}

/** One RMB (cash or Alipay) payment split across balances.
 *  e = { grp (when editing), personId, type, date, pay: 'RMB'|'ALIPAY', rate, parts: { RMB: n, ALIPAY: n, PKR: n },
 *        note, method, inCash, ref, proof, removeProof }
 *  Every part is in RMB (the money that changed hands). The PKR part is converted at the rate and taken off the
 *  rupee balance; RMB and ALIPAY parts come off those balances one for one. */
function saveKhataSplit(e) {
  return withLock_(function () {
    const p = person_(e.personId), type = e.type === 'gave' ? 'gave' : 'got';
    const pay = cur_(e.pay);
    if (pay === 'PKR') throw new Error('Only RMB or Alipay payments can be split.');
    const parts = CURS.map(function (C) { return { C: C, v: r2_((e.parts || {})[C]) }; }).filter(function (x) { return x.v > 0; });
    if (CURS.some(function (C) { return r2_((e.parts || {})[C]) < 0; })) throw new Error('A part can\'t be less than 0.');
    if (parts.length < 1) throw new Error('Enter how much comes off each balance.');
    const rate = Math.round(num_(e.rate) * 10000) / 10000;
    if (parts.some(function (x) { return x.C === 'PKR'; }) && !(rate > 0)) throw new Error('Enter the RMB rate (rupees for 1 RMB).');
    const total = r2_(parts.reduce(function (a, x) { return a + x.v; }, 0));
    if (e.total !== undefined && e.total !== '' && Math.abs(r2_(e.total) - total) > 0.001) throw new Error('The parts add up to ' + rs2_(total, pay) + ', not ' + rs2_(r2_(e.total), pay) + '.');
    const date = ymd_(e.date) || today_();
    const all = khataRows_(), old = e.grp ? all.filter(function (r) { return r.grp === String(e.grp); }) : [];
    if (e.grp && !old.length) throw new Error('Entry not found. Please reload.');
    const grp = old.length ? old[0].grp : 'G' + nid_().toUpperCase();
    const url = proof_(e, old.length ? old[0].proofUrl : '', 'Ledger screenshots', 'Khata ' + date + ' ' + p.name + ' ' + rs_(total, pay) + ' split');
    const user = old.length ? old[0].user : user_(), at = old.length && old[0].at ? new Date(old[0].at) : new Date();
    const rows = parts.map(function (x, i) {
      const fx = x.C === 'PKR';
      return ['K' + nid_().toUpperCase() + i, txt_(date), p.id, type, fx ? r2_(x.v * rate) : x.v, str_(e.note), str_(e.method) || 'Cash', e.inCash ? 'yes' : '', user, at,
        old.length ? new Date() : '', txt_(str_(e.ref)), url, fx ? x.v : '', fx ? rate : '', x.C, '', pay, grp, ''];
    });
    old.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Khata').deleteRow(r); });
    appendRows_('Khata', rows);
    return khataPart_({ savedGroup: grp });
  });
}

/** One person's account for a period: opening (everything before "from"), entries oldest first with the
 *  balance after each, totals, closing. Without dates: from the first entry to today. */
function personStatement(id, from, to, currency) {
  const p = person_(id), d = period_(from, to, true), cur = currency ? cur_(currency) : p.currency;
  const rows = khataRows_().filter(function (e) { return e.personId === p.id && e.currency === cur; }).sort(byDate_);
  if (!ymd_(from)) d.from = rows.length && rows[0].date < d.to ? rows[0].date : d.to;   // no "from": since the first entry
  let opening = 0, gave = 0, got = 0;
  const list = [];
  rows.forEach(function (e) {
    const v = e.type === 'gave' ? e.amount : -e.amount;
    if (e.date < d.from) opening = r2_(opening + v);
    else if (e.date <= d.to) { list.push(e); if (e.type === 'gave') gave = r2_(gave + e.amount); else got = r2_(got + e.amount); }
  });
  let bal = opening;
  list.forEach(function (e) { bal = r2_(bal + (e.type === 'gave' ? e.amount : -e.amount)); e.balance = bal; delete e._row; });
  delete p._row;
  return { currency: cur, person: p, from: d.from, to: d.to, opening: opening, rows: list, gave: gave, got: got, closing: bal };
}

/* ---------------- Cash book ---------------- */

function categories_() {
  return read_('Categories').filter(function (c) { return String(c.active) !== 'no' && str_(c.name); }).map(function (c) { return String(c.name); });
}
function saveCategories(list) {
  return withLock_(function () {
    const names = [];
    (list || []).forEach(function (n) { n = str_(n); if (n && names.map(function (x) { return x.toLowerCase(); }).indexOf(n.toLowerCase()) < 0) names.push(n); });
    if (!names.length) throw new Error('Keep at least one category.');
    const rows = read_('Categories'), sh = sheet_('Categories');
    const n = Math.max(rows.length ? rows[rows.length - 1]._row - 1 : 0, names.length);
    const vals = [];
    for (let i = 0; i < n; i++) vals.push(i < names.length ? [names[i], 'yes'] : ['', '']);
    sh.getRange(2, 1, n, 2).setValues(vals);
    return part_({ categories: names });
  });
}

function cashRows_() {
  return read_('Cash').map(function (c) {
    return { _row: c._row, id: String(c.id), date: String(c.date), type: String(c.type) === 'in' ? 'in' : 'out', category: String(c.category || ''), party: String(c.party || ''),
      amount: num_(c.amount), method: String(c.method || ''), note: String(c.note || ''), receiptUrl: String(c.receiptUrl || ''), user: String(c.user || ''), at: at_(c.createdAt), source: 'cash', ref: String(c.ref || ''), currency: cur_(c.currency), account: String(c.account || '') };
  });
}
/** Cash book entries newest first: typed in the cash book, plus khata entries ticked "also in cash book"
 *  (read from the khata each time, so changing the khata entry changes the cash book too). */
function cashBook_(khata, people) { return moneyLines_(khata, people).filter(function (c) { return !c.account; }); }
/** Every money line: cash in hand (account '') and each bank account / petty cash (account = its id). */
function moneyLines_(khata, people) {
  const out = cashRows_().map(function (c) { delete c._row; return c; });
  const names = {}, curs = {};
  (people || []).forEach(function (p) { names[p.id] = p.name; curs[p.id] = p.currency; });
  const groups = {};
  (khata || []).forEach(function (e) {
    if (!e.inCash) return;
    if (e.grp) {   // split payment: one cash line for the whole amount
      const g = groups[e.grp];
      const part = e.fx > 0 ? rs2_(e.fx, e.fxIn) + ' off Rs balance at ' + (+e.rate) : rs2_(e.amount, e.fxIn) + ' off ' + (e.currency === 'ALIPAY' ? 'Alipay' : e.currency === 'RMB' ? 'RMB cash' : 'Rs') + ' balance';
      if (g) { g.amount = r2_(g.amount + (e.fx > 0 ? e.fx : e.amount)); g.parts.push(part); return; }
      groups[e.grp] = { id: 'g:' + e.grp, date: e.date, type: e.type === 'got' ? 'in' : 'out', category: e.type === 'got' ? 'Khata payment' : 'Khata (given)',
        party: names[e.personId] || '', amount: e.fx > 0 ? e.fx : e.amount, method: e.method, note0: e.note, parts: [part], receiptUrl: e.proofUrl, user: e.user, at: e.at,
        source: 'khata', ref: e.ref, personId: e.personId, currency: e.fxIn, grp: e.grp, account: '' };
      return;
    }
    out.push({ id: 'k:' + e.id, date: e.date, type: e.type === 'got' ? 'in' : 'out', category: e.type === 'got' ? 'Khata payment' : 'Khata (given)',
      party: names[e.personId] || '', amount: e.fx > 0 ? e.fx : e.amount, method: e.method, note: e.fx > 0 ? [e.note, rs2_(e.amount, 'PKR') + ' at ' + (+e.rate) + ' (taken off Rs balance)'].filter(Boolean).join(' · ') : e.note,
      receiptUrl: e.proofUrl, user: e.user, at: e.at, source: 'khata', ref: e.ref, personId: e.personId, currency: e.fx > 0 ? e.fxIn : e.currency, fx: e.fx, rate: e.rate, fxIn: e.fxIn, account: e.account });
  });
  Object.keys(groups).forEach(function (k) {
    const g = groups[k];
    g.note = [g.note0, 'Split: ' + g.parts.join(' + ')].filter(Boolean).join(' · ');
    delete g.note0; delete g.parts; out.push(g);
  });
  // labour payments taken from the cash book
  const wn = {};
  workers_().forEach(function (w) { wn[w.id] = w.name; });
  labourRows_().forEach(function (e) {
    if (e.type !== 'pay' || !e.inCash) return;
    out.push({ id: 'l:' + e.id, date: e.date, type: 'out', category: 'Labour (karigar)', party: wn[e.workerId] || '', amount: e.amount, method: e.method, note: e.note,
      receiptUrl: '', user: e.user, at: e.at, source: 'labour', ref: e.ref, workerId: e.workerId, currency: 'PKR', account: e.account });
  });
  // money moved between cash in hand, accounts and petty cash: one line out of the first, one line into the second
  const an = {}; accounts_().forEach(function (a) { an[a.id] = a.name; });
  const nameOf = function (id) { return id ? an[id] || 'Account' : 'Cash in hand'; };
  movesRows_().forEach(function (m) {
    const base = { date: m.date, amount: m.amount, method: 'Transfer', note: m.note, receiptUrl: '', user: m.user, at: m.at, source: 'move', ref: m.ref, currency: 'PKR', moveId: m.id, from: m.from, to: m.to };
    out.push(Object.assign({}, base, { id: 'm:' + m.id, type: 'out', category: 'Moved', party: 'To ' + nameOf(m.to), account: m.from }));
    out.push(Object.assign({}, base, { id: 'n:' + m.id, type: 'in', category: 'Moved', party: 'From ' + nameOf(m.from), account: m.to }));
  });
  return out.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.at - a.at; });
}
/* ---------------- Bank accounts and staff petty cash (rupees) ---------------- */
function accounts_() {
  return read_('Accounts').map(function (a) {
    return { _row: a._row, id: String(a.id), name: String(a.name || ''), kind: String(a.kind) === 'staff' ? 'staff' : 'bank', device: String(a.device || ''),
      opening: num_(a.opening), active: String(a.active) !== 'no', note: String(a.note || '') };
  });
}
/** '' (cash in hand) or the id of an account that is still in use. */
function acct_(id) {
  id = String(id || ''); if (!id) return '';
  const a = accounts_().find(function (x) { return x.id === id; });
  if (!a) throw new Error('That account was not found. Please reload.');
  if (!a.active) throw new Error(a.name + ' was removed. Choose another account.');
  return a.id;
}
function movesRows_() {
  return read_('Moves').map(function (m) {
    return { _row: m._row, id: String(m.id), date: String(m.date), from: String(m.from || ''), to: String(m.to || ''), amount: num_(m.amount), note: String(m.note || ''),
      ref: String(m.ref || ''), user: String(m.user || ''), at: at_(m.createdAt) };
  });
}
/** Accounts with their balance (opening + money in − money out), and every account line newest first. */
function accountsData_(lines) {
  const list = accounts_(), by = {};
  list.forEach(function (a) { a.balance = a.opening; a.inn = 0; a.out = 0; a.count = 0; a.last = ''; by[a.id] = a; delete a._row; });
  const own = (lines || []).filter(function (l) { return l.account && by[l.account]; });
  own.forEach(function (l) { const a = by[l.account]; a.count++; if (l.date > a.last) a.last = l.date; if (l.type === 'in') { a.inn += l.amount; a.balance += l.amount; } else { a.out += l.amount; a.balance -= l.amount; } });
  list.forEach(function (a) { a.balance = r2_(a.balance); a.inn = r2_(a.inn); a.out = r2_(a.out); });
  return { accounts: list, money: own };
}
function moneyPart_(extra) {
  const k = khataData_(), all = moneyLines_(k.khata, k.people), a = accountsData_(all);
  return part_(Object.assign({ cash: all.filter(function (c) { return !c.account; }), accounts: a.accounts, money: a.money }, extra || {}));
}
/** Adds or edits an account: { id, name, kind: 'bank' | 'staff', device (staff: the phone they use), opening, note }. */
function saveAccount(e) {
  return withLock_(function () {
    const name = str_(e.name); if (!name) throw new Error('Enter the account name.');
    const all = accounts_(), old = e.id ? all.find(function (a) { return a.id === String(e.id); }) : null;
    if (e.id && !old) throw new Error('Account not found. Please reload.');
    if (all.some(function (a) { return a.active && a.id !== (old && old.id) && a.name.toLowerCase() === name.toLowerCase(); })) throw new Error('There is already an account called ' + name + '.');
    const kind = e.kind === 'staff' ? 'staff' : 'bank';
    const row = [old ? old.id : 'A' + nid_().toUpperCase(), name, kind, kind === 'staff' ? str_(e.device) : '', r2_(e.opening) || 0, 'yes', old ? '' : new Date(), str_(e.note)];
    if (old) { ['name', 'kind', 'device', 'opening', 'note'].forEach(function (k, i) { setCell_('Accounts', old._row, k, [row[1], row[2], row[3], row[4], row[7]][i]); }); } else appendRows_('Accounts', [row]);
    return moneyPart_({ savedAccount: row[0] });
  });
}
/** Removes an account. One with entries is kept hidden (its entries stay); restore = true brings it back. */
function deleteAccount(id, restore) {
  return withLock_(function () {
    const a = accounts_().find(function (x) { return x.id === String(id); });
    if (!a) throw new Error('Account not found. Please reload.');
    if (restore) { setCell_('Accounts', a._row, 'active', 'yes'); return moneyPart_(); }
    const k = khataData_(), used = moneyLines_(k.khata, k.people).some(function (l) { return l.account === a.id || l.from === a.id || l.to === a.id; });
    if (used) setCell_('Accounts', a._row, 'active', 'no'); else sheet_('Accounts').deleteRow(a._row);
    return moneyPart_({ removedAccount: used ? 'hidden' : 'deleted' });
  });
}
/** Moves money: { id (editing), date, from, to, amount, note, ref }. '' = cash in hand. */
function saveMove(e) {
  return withLock_(function () {
    const from = acct_(e.from), to = acct_(e.to), amount = r2_(e.amount);
    if (from === to) throw new Error('Choose two different places to move the money between.');
    if (!(amount > 0)) throw new Error('Enter the amount.');
    const old = e.id ? movesRows_().find(function (m) { return m.id === String(e.id); }) : null;
    if (e.id && !old) throw new Error('Entry not found. Please reload.');
    const row = [old ? old.id : 'M' + nid_().toUpperCase(), txt_(ymd_(e.date) || today_()), from, to, amount, str_(e.note), txt_(str_(e.ref)), old ? old.user : user_(), old && old.at ? new Date(old.at) : new Date(), old ? new Date() : ''];
    if (old) setRow_('Moves', old._row, row); else appendRows_('Moves', [row]);
    return moneyPart_({ savedMove: row[0] });
  });
}
function deleteMove(id) {
  return withLock_(function () {
    const m = movesRows_().find(function (x) { return x.id === String(id); });
    if (!m) throw new Error('Entry not found. Please reload.');
    const an = {}; accounts_().forEach(function (a) { an[a.id] = a.name; });
    binPut_('Money moved', 'Moves', [m], ['Moved ' + rs2_(m.amount, 'PKR'), (an[m.from] || 'Cash in hand') + ' to ' + (an[m.to] || 'Cash in hand'), date_(m.date)].join(' · '));
    sheet_('Moves').deleteRow(m._row);
    return moneyPart_({ deleted: deletedList_() });
  });
}
function cashPart_(extra) { return moneyPart_(extra); }

function saveCash(e) {
  return withLock_(function () {
    const type = e.type === 'in' ? 'in' : 'out';
    const amount = r2_(e.amount);
    if (!(amount > 0)) throw new Error('Enter the amount.');
    const date = ymd_(e.date) || today_();
    const currency = cur_(e.currency);
    const category = type === 'in' ? 'Received' : str_(e.category);
    if (type === 'out' && !category) throw new Error('Choose what the money was spent on.');
    const party = str_(e.party);
    if (type === 'in' && !party) throw new Error('Enter who gave the money.');
    const old = e.id ? cashRows_().find(function (x) { return x.id === String(e.id); }) : null;
    if (e.id && !old) throw new Error('Entry not found. Please reload.');
    const url = proof_({ proof: e.receipt, removeProof: e.removeReceipt }, old ? old.receiptUrl : '', 'Ledger receipts', 'Receipt ' + date + ' ' + (party || category) + ' ' + rs_(amount, currency));
    // a new category typed in the form is kept for next time
    if (type === 'out' && categories_().map(function (c) { return c.toLowerCase(); }).indexOf(category.toLowerCase()) < 0) appendRows_('Categories', [[category, 'yes']]);
    const row = [old ? old.id : 'C' + nid_().toUpperCase(), txt_(date), type, category, party, amount, str_(e.method) || 'Cash', str_(e.note), url, old ? old.user : user_(),
      old && old.at ? new Date(old.at) : new Date(), old ? new Date() : '', txt_(str_(e.ref)), currency, currency === 'PKR' ? acct_(e.account) : ''];
    if (old) setRow_('Cash', old._row, row); else appendRows_('Cash', [row]);
    const r = cashPart_();
    r.categories = categories_();
    return r;
  });
}
function deleteCash(id) {
  return withLock_(function () {
    const c = cashRows_().find(function (x) { return x.id === String(id); });
    if (!c) throw new Error('Entry not found. Please reload.');
    binPut_('Cash book', 'Cash', [c], [(c.type === 'in' ? 'Received ' : 'Spent ') + rs2_(c.amount, c.currency), c.party || c.category, date_(c.date)].filter(Boolean).join(' · '));
    if (c.receiptUrl) trashFile_(c.receiptUrl);
    sheet_('Cash').deleteRow(c._row);
    return cashPart_({ deleted: deletedList_() });
  });
}
/** Saves a screenshot or receipt photo sent from the phone (already shrunk there) and gives its Drive link.
 *  e.proof: new picture (data URL); e.removeProof: take the old one away. Replaced or removed pictures go to the Drive bin. */
function proof_(e, oldUrl, folder, name) {
  if (e.proof && /^data:image\/(jpeg|png|webp);base64,/.test(e.proof)) {
    const m = e.proof.match(/^data:(image\/[a-z]+);base64,(.*)$/);
    const bytes = Utilities.base64Decode(m[2]);
    if (bytes.length > 3 * 1024 * 1024) throw new Error('The picture is too large.');
    const url = folder_(folder).createFile(Utilities.newBlob(bytes, m[1], name.replace(/[\\/:*?"<>|]/g, '') + '.jpg')).getUrl();
    if (oldUrl) trashFile_(oldUrl);
    return url;
  }
  if (e.removeProof && oldUrl) { trashFile_(oldUrl); return ''; }
  return oldUrl || '';
}
/* ---------------- Daily backup: a full copy of this sheet every night, the newest 15 kept ---------------- */
const BACKUP_KEEP_ = 15, BACKUP_FOLDER_ = 'SMT Ledger backups';
/** Run this once from the Apps Script editor (choose it in the list at the top, press Run, allow access).
 *  It makes the first backup now and then one every night at about 2 am. */
function turnOnDailyBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(2).create();
  PropertiesService.getScriptProperties().setProperty('backupOn', 'yes');
  return dailyBackup();
}
/** Stops the nightly backup (the copies already made stay in Drive). */
function turnOffDailyBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t); });
  PropertiesService.getScriptProperties().setProperty('backupOn', 'no');
  return backupStatus();
}
/** Makes one copy now and moves copies older than the newest 15 to the Drive bin. */
function dailyBackup() {
  const ss = ss_(), folder = folder_(BACKUP_FOLDER_), tz = tz_();
  const name = 'SMT Ledger backup ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH-mm');
  DriveApp.getFileById(ss.getId()).makeCopy(name, folder);
  const files = [], it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (String(f.getName()).indexOf('SMT Ledger backup ') === 0 && !f.isTrashed()) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  files.slice(BACKUP_KEEP_).forEach(function (f) { f.setTrashed(true); });
  const props = PropertiesService.getScriptProperties();
  props.setProperty('backupLast', String(Date.now())); props.setProperty('backupCount', String(Math.min(files.length, BACKUP_KEEP_)));
  props.setProperty('backupFolder', folder.getUrl());
  return backupStatus();
}
function backupNow() { return dailyBackup(); }
function backupStatus() {
  const p = PropertiesService.getScriptProperties();
  return { on: p.getProperty('backupOn') === 'yes', last: +p.getProperty('backupLast') || 0, count: +p.getProperty('backupCount') || 0, folderUrl: p.getProperty('backupFolder') || '', keep: BACKUP_KEEP_ };
}

/* ---------------- Deleted entries: a copy is kept before anything is deleted, so it can be seen and put back ---------------- */
function binPut_(what, sheet, rows, summary) {
  const raw = {}; read_(sheet).forEach(function (r) { raw[r._row] = r; });   // the rows exactly as they are in the sheet
  const data = rows.map(function (r) { const o = Object.assign({}, raw[r._row]); delete o._row; Object.keys(o).forEach(function (k) { if (o[k] instanceof Date) o[k] = o[k].toISOString(); }); return o; });
  appendRows_('Deleted', [['D' + nid_().toUpperCase(), now_(), user_(), what, sheet, summary, JSON.stringify(data), '']]);
}
function deletedList_() {
  return read_('Deleted').map(function (r, i) {
    return { id: String(r.id), at: at_(r.deletedAt), user: String(r.user || ''), what: String(r.what || ''), summary: String(r.summary || ''), restored: at_(r.restoredAt), i: i };
  }).sort(function (a, b) { return b.at - a.at || b.i - a.i; }).slice(0, 300).map(function (r) { delete r.i; return r; });
}
/** Puts a deleted entry back as it was (same ids). Its screenshot or receipt comes back from the Drive bin if it is still there. */
function restoreDeleted(id) {
  return withLock_(function () {
    const d = read_('Deleted').find(function (r) { return String(r.id) === String(id); });
    if (!d) throw new Error('Not found. Please reload.');
    if (at_(d.restoredAt)) throw new Error('This entry was already restored.');
    const name = String(d.sheet), head = SHEETS[name], rows = JSON.parse(String(d.data) || '[]');
    if (!head || !rows.length) throw new Error('This entry cannot be restored.');
    const have = {}; read_(name).forEach(function (r) { have[String(r.id)] = 1; });
    if (rows.some(function (r) { return have[String(r.id)]; })) throw new Error('This entry is already in the app.');
    if (name === 'Khata' && !people_().some(function (p) { return p.id === String(rows[0].personId); })) throw new Error('The person of this entry was deleted. Add them again first.');
    if (name === 'Moves' && rows.some(function (r) { return [r.from, r.to].some(function (x) { return x && !accounts_().some(function (a) { return a.id === String(x); }); }); })) throw new Error('An account of this entry was deleted. Add it again first.');
    if (name === 'Labour' && !workers_().some(function (w) { return w.id === String(rows[0].workerId); })) throw new Error('The family of this entry was deleted. Add them again first.');
    appendRows_(name, rows.map(function (r) {
      return head.map(function (k) {
        const v = r[k] == null ? '' : r[k];
        if (k === 'date' || k === 'phone' || k === 'ref') return txt_(String(v).replace(/^'/, ''));
        if ((k === 'createdAt' || k === 'updatedAt') && v && typeof v === 'string' && /^\d{4}-\d\d-\d\dT/.test(v)) return new Date(v);
        return v;
      });
    }));
    rows.forEach(function (r) { [r.proofUrl, r.receiptUrl].forEach(function (u) { if (u) { try { const m = String(u).match(/[-\w]{25,}/); if (m) DriveApp.getFileById(m[0]).setTrashed(false); } catch (e) { /* gone for good */ } } }); });
    setCell_('Deleted', d._row, 'restoredAt', now_());
    const out = getData(); out.restoredSheet = name; return out;
  });
}
function trashFile_(url) {
  try { const m = String(url).match(/[-\w]{25,}/); if (m) DriveApp.getFileById(m[0]).setTrashed(true); } catch (err) { /* already gone */ }
}

/** Cash book for a period, oldest first: opening (everything before "from"), entries with the balance after each,
 *  totals, spending by category, closing. On the same day money in comes before money out. */
function cashStatement(from, to, currency) {
  const d = period_(from, to), cur = cur_(currency);
  const k = khataData_();
  const all = cashBook_(k.khata, k.people).filter(function (c) { return c.currency === cur; }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.type === b.type ? a.at - b.at : a.type === 'in' ? -1 : 1); });
  let opening = 0, inn = 0, out = 0;
  const rows = [], cats = {};
  all.forEach(function (c) {
    if (c.date < d.from) opening = r2_(opening + (c.type === 'in' ? c.amount : -c.amount));
    else if (c.date <= d.to) rows.push(c);
  });
  let bal = opening;
  rows.forEach(function (c) {
    if (c.type === 'in') inn = r2_(inn + c.amount); else { out = r2_(out + c.amount); cats[c.category] = r2_((cats[c.category] || 0) + c.amount); }
    bal = r2_(bal + (c.type === 'in' ? c.amount : -c.amount));
    c.balance = bal;
  });
  const byCat = Object.keys(cats).map(function (x) { return { category: x, amount: cats[x] }; }).sort(function (a, b) { return b.amount - a.amount; });
  return { currency: cur, from: d.from, to: d.to, month: d.month, opening: opening, rows: rows, received: inn, spent: out, closing: bal, byCategory: byCat };
}

/** Checks a period. "2026-12" means that whole month. No dates: this month (or, for a person, everything). */
function period_(from, to, all) {
  if (/^\d{4}-\d{2}$/.test(from || '') && !to) {
    const m = new Date(from + '-01T00:00:00');
    to = Utilities.formatDate(new Date(m.getFullYear(), m.getMonth() + 1, 0), tz_(), 'yyyy-MM-dd');
    from = from + '-01';
  }
  from = ymd_(from) || (all ? '0000-01-01' : today_().slice(0, 7) + '-01');
  to = ymd_(to) || today_();
  if (from > to) throw new Error('The "From" date is after the "To" date.');
  const f = new Date(from + 'T00:00:00');
  const last = from > '0000-01-01' ? Utilities.formatDate(new Date(f.getFullYear(), f.getMonth() + 1, 0), tz_(), 'yyyy-MM-dd') : '';
  return { from: from, to: to, month: from.slice(8) === '01' && to === last ? from.slice(0, 7) : '' };
}

/* ---------------- PDFs ---------------- */

const GREEN = '#1e7a4c', RED = '#c4170c';

function folder_(name) {
  const f = DriveApp.getFoldersByName(name);
  return f.hasNext() ? f.next() : DriveApp.createFolder(name);
}
function e_(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function sym_(cur) { return cur === 'ALIPAY' ? 'Alipay RMB ' : cur === 'RMB' ? 'RMB ' : 'Rs '; }
/* money the Pakistani way: 1,000 · 10,000 · 45,00,000 · 4,56,00,000 */
function grpL_(i) { return i.length > 3 ? i.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' + i.slice(-3) : i; }
function rs2_(n, cur) { const v = Math.round(n * 100) / 100; const p = Math.abs(v).toFixed(2).replace(/\.00$/, '').split('.'); return (v < 0 ? '−' : '') + sym_(cur) + grpL_(p[0]) + (p[1] ? '.' + p[1] : ''); }
function rs_(n, cur) { return sym_(cur) + (Math.round(n) < 0 ? '-' : '') + grpL_(String(Math.abs(Math.round(n)))); }
function n_(n) { return rs2_(Math.abs(n), 'PKR').replace('Rs ', ''); }   // plain number for table columns; the heading says Rs or RMB
function date_(s) {
  const d = String(s).split('-'), m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return d.length === 3 ? (+d[2]) + ' ' + m[+d[1] - 1] + ' ' + d[0] : String(s);
}
function monthName_(ym) { return Utilities.formatDate(new Date(ym + '-01T00:00:00'), tz_(), 'MMMM yyyy'); }

function docCss_() {
  return '<style>@page{margin:0}body{font-family:Arial,Helvetica,sans-serif;color:#1a1a1a;font-size:12px;margin:0;padding:34px 38px}' +
    'table{font-size:12px;width:100%;border-collapse:collapse}.r{text-align:right}.c{text-align:center}.m{color:#6b6b6b}.nw{white-space:nowrap}' +
    '.top td{vertical-align:top;padding:0}.co{font-size:20px;font-weight:bold;color:#1d1d1f}' +
    '.title{font-size:28px;font-weight:bold;letter-spacing:1px;color:#1d1d1f;line-height:1.1;white-space:nowrap}' +
    '.meta td{padding:2px 0;font-size:12px}.meta .k{color:#6b6b6b;padding-right:12px}' +
    '.lbl{font-size:9px;letter-spacing:1px;color:#6b6b6b;margin-bottom:4px;font-weight:bold}' +
    '.info{margin-top:18px}.info td{border:1px solid #e3e3e3;padding:10px 12px;vertical-align:top;width:33%}' +
    '.items{margin-top:16px}.items th{background:#1d1d1f;color:#fff;font-size:10px;font-weight:bold;padding:9px 8px;text-align:left;letter-spacing:.5px}.items th.r{text-align:right}' +
    '.items td{padding:8px;border-bottom:1px solid #ececec;vertical-align:top}.items tr:nth-child(even) td{background:#f7f7f8}' +
    '.sum td{padding:5px 10px}.sum .g td{font-size:15px;font-weight:bold;background:#f0f0f2;padding:9px 10px}' +
    '.sbox{border:1px solid #dcdcdc;border-radius:8px;padding:10px 12px;vertical-align:top}' +
    '.items tr{page-break-inside:avoid}.items thead{display:table-header-group}.keep{page-break-inside:avoid}.sect{page-break-after:avoid}' +
    '.foot{margin-top:26px;padding-top:10px;border-top:1px solid #ececec;font-size:10px;color:#6b6b6b}</style>';
}
function docHead_(s, title, no, extraRows) {
  return '<table class="top"><tr><td style="width:52%"><div class="co">' + e_(s.name) + '</div>' +
    (s.address ? '<div class="m">' + e_(s.address) + '</div>' : '') + (s.phone ? '<div class="m">Phone: ' + e_(s.phone) + '</div>' : '') + '</td>' +
    '<td class="r"><div class="title">' + title + '</div><table class="meta" style="width:auto;margin:8px 0 0 auto">' +
    '<tr><td class="k">Number</td><td class="r"><b>' + e_(no) + '</b></td></tr><tr><td class="k">Date</td><td class="r">' + date_(today_()) + '</td></tr>' +
    (extraRows || '') + '</table></td></tr></table><div style="height:3px;background:#1d1d1f;margin-top:14px"></div>';
}
function signs_(s, other) {
  return '<table style="margin-top:28px;border-collapse:separate;border-spacing:12px 0"><tr>' +
    '<td class="sbox" style="width:50%"><div class="lbl">PREPARED BY</div>' +
    (s.signImg ? '<div style="height:62px;margin-top:4px"><img src="' + s.signImg + '" style="max-height:62px;max-width:230px"></div>' : '<div style="height:62px"></div>') +
    '<div style="border-top:1px solid #bbb;padding-top:5px;font-size:11px"><b>' + e_(s.signName || '') + '</b><span class="m" style="float:right">Date: ' + date_(today_()) + '</span></div></td>' +
    '<td class="sbox" style="width:50%;height:104px"><div class="lbl">' + other + '</div></td></tr></table>' +
    '<div class="foot c">' + e_(s.name) + (s.phone ? ' · ' + e_(s.phone) : '') + '</div>';
}
function pdf_(html, name, folder) {
  const blob = Utilities.newBlob(html, 'text/html', 'doc.html').getAs('application/pdf').setName(name.replace(/[\\/:*?"<>|]/g, '') + '.pdf');
  if (PDF_WANT_) PDF_LAST_ = { name: blob.getName(), data: Utilities.base64Encode(blob.getBytes()) };   // the phone app gets the file itself
  return folder_(folder).createFile(blob).getUrl();
}
function balWords_(v) { return v > 0 ? 'Left to pay' : v < 0 ? 'Paid extra (you owe them)' : 'Settled'; }

/** Statement of every balance the person has (Rupees, RMB cash, Alipay) for one period, one section each. */
function personStatementAll(id, from, to) {
  const p = person_(id), d = period_(from, to, true);
  const mine = khataRows_().filter(function (e) { return e.personId === p.id; });
  if (!ymd_(from)) d.from = mine.reduce(function (a, e) { return e.date < a ? e.date : a; }, d.to);   // since the first entry
  const curs = CURS.filter(function (C) { return C === p.currency || mine.some(function (e) { return e.currency === C; }); });
  if (curs.indexOf(p.currency) > 0) { curs.splice(curs.indexOf(p.currency), 1); curs.unshift(p.currency); }
  delete p._row;
  // a currency with nothing in this period and nothing owed is left out (no empty "Settled" tables)
  let secs = curs.map(function (C) { return personStatement(id, d.from, d.to, C); });
  const used = secs.filter(function (x) { return x.rows.length || x.opening || x.closing; });
  secs = used.length ? used : secs.slice(0, 1);
  return { person: p, from: d.from, to: d.to, sections: secs };
}
function stDetails_(e) {
  return [e.type === 'gave' ? 'Given' : 'Paid back', e.fx > 0 ? 'in ' + fxText_(e) : '', e.grp && !(e.fx > 0) ? 'in ' + (e.fxIn === 'ALIPAY' ? 'Alipay' : 'RMB cash') : '', e.grp ? 'part of a split payment' : '', e.note, e.method && e.method !== 'Cash' ? e.method : '', e.ref ? 'Ref ' + e.ref : ''].filter(Boolean).join(' · ');
}
/* ===================== Account statement PDF (v1.10: compact ledger layout) =====================
 * Layout only. The figures come unchanged from personStatement() / personStatementAll() (and combine_()).
 * A compact header, then one bordered ledger table that fills the page, like a printed ledger. Each currency is a
 * grey band inside the table with its own "Total" row. Pages are laid out here, not by the PDF converter (Google's
 * HTML-to-PDF step ignores page-break rules): every page is its own block, column titles are repeated on each page,
 * and heights are estimated against the smaller of A4 and Letter with room to spare, so nothing overflows. */
const ST_ = {
  pageH: 1036,     // one page, px at 96 dpi (Letter 1056, A4 1123), with a safety margin
  pad: 30,         // top margin
  head: 92,        // document header, first page
  headCont: 34,    // slim header on later pages
  strip: 30,       // one line of balances under the header
  thead: 26,       // column titles
  band: 24,        // currency band
  row: 23,         // one row (one line of details)
  rowLine: 13,     // each extra wrapped line of details
  total: 44,       // total bar of a currency + the gap after it
  signs: 84,       // signature lines
  foot: 30,        // page number line
  chars: 62,       // characters of details per line (kept low so long text is never under-counted)
  minRows: 3       // a currency band never ends a page with fewer rows than this under it
};
const STC_ = { ink: '#111111', soft: '#4a4c50', mute: '#7d8086', line: '#c9cacd', band: '#ececee', head: '#dcdde0', red: '#a8201a', green: '#17683f' };

function stCss_() {
  return '<style>@page{margin:0}*{box-sizing:border-box}body{margin:0;font-family:Inter,"Helvetica Neue",Helvetica,Arial,sans-serif;color:' + STC_.ink + ';font-size:10.5px;line-height:1.3}' +
    '.pg{padding:' + ST_.pad + 'px 34px 0}.pb{page-break-before:always}table{border-collapse:collapse;width:100%}td,th{padding:0;vertical-align:top}' +
    '.brand{font-size:20px;font-weight:bold}.ttl{font-size:17px;font-weight:bold;letter-spacing:2px;text-align:right}' +
    '.hd td{vertical-align:bottom}.k{color:' + STC_.mute + '}.sub{color:' + STC_.soft + '}' +
    '.strip{margin-top:8px;border-top:1.5px solid ' + STC_.ink + ';padding:6px 0 0;font-size:10.5px}.strip b{font-size:11.5px}.strip .s{color:' + STC_.mute + ';padding:0 8px}' +
    '.tx{margin-top:8px;border:1px solid ' + STC_.ink + '}.tx th,.tx td{border:1px solid ' + STC_.line + ';padding:4px 6px}' +
    '.tx th{background:' + STC_.head + ';font-size:9.5px;font-weight:bold;text-align:left;border-color:#b9babd;border-bottom:1px solid ' + STC_.ink + '}' +
    '.tx th.r,.tx td.r{text-align:right}.tx td.r{white-space:nowrap}.tx .d{white-space:nowrap}' +
    '.tx .gv{color:' + STC_.red + ';font-weight:bold}.tx .gt{color:' + STC_.green + '}.tx .bl{font-weight:bold}' +
    '.tx .bd td{background:' + STC_.band + ';font-weight:bold;font-size:10px;letter-spacing:.6px;border-top:1px solid ' + STC_.ink + '}.tx .bd .u{font-weight:normal;color:' + STC_.mute + ';letter-spacing:0}' +
    '.tx .bf td{color:' + STC_.soft + ';font-style:italic}.tx .tt td{background:' + STC_.band + ';font-weight:bold;border-top:1px solid ' + STC_.ink + '}.tx .tt td.big{font-size:11.5px}' +
    '.tx .note{color:' + STC_.mute + '}.ok{color:' + STC_.green + '}' +
    '.sg{margin-top:34px}.sg td{width:33.3%;padding-right:22px}.sg td:last-child{padding-right:0}.sg .ln{border-top:1px solid ' + STC_.ink + ';padding-top:4px;font-size:9.5px;color:' + STC_.soft + '}' +
    '.ft{position:relative;margin-top:12px;border-top:1px solid ' + STC_.line + ';padding:5px 0 0;font-size:9px;color:' + STC_.mute + '}' +
    // "soft rounded" look: light rounded frame around the table, balances on a soft grey bar, a small marker per currency
    '.brand{font-size:22px;letter-spacing:1px}.ttl{color:#8a8d93;font-weight:normal;letter-spacing:5px}' +
    '.strip{border-top:0;background:#f1f1f3;border-radius:10px;padding:0;margin-top:10px}' +
    '.tx{border:1px solid #dcdcdf;border-radius:10px;border-collapse:separate;border-spacing:0;overflow:hidden}.tx th,.tx td{border:0;border-bottom:1px solid #ededef}' +
    '.tx th{background:#ececef;color:#55575c;border-bottom:1px solid #dcdcdf;text-transform:uppercase;letter-spacing:.8px;font-size:8.5px}' +
    '.tx .bd td{background:#fff;border-top:0;color:' + STC_.ink + ';padding-top:9px}.tx .bd .mk{display:inline-block;width:4px;height:11px;background:' + STC_.ink + ';margin-right:7px;vertical-align:-1px;border-radius:2px}' +
    '.tx .tt td{background:#e1e1e5;color:' + STC_.ink + ';border:0;border-top:1px solid #c9cacd;padding:7px 6px;font-weight:bold;font-size:10px;letter-spacing:.6px}.tx .tt td.big{font-size:13px;letter-spacing:0}' +
    '.tx .tt .tg{color:' + STC_.red + '}.tx .tt .tr{color:' + STC_.green + '}.tx .gap td{border:0;background:#fff;height:12px;padding:0}' +
    '.fx{color:' + STC_.red + '}</style>';
}

/** Puts every RMB / Alipay mention in a row's details in its own colour, so they can be spotted at a glance. */
function fxMark_(html) {   // only the RMB amount itself is coloured: "in RMB 8,200 at 44.1" -> 8,200
  return html.replace(/(in (?:Alipay )?RMB |(?:RMB cash|Alipay) RMB )([\d,.]+)(?= (?:at|×) )/g, '$1<span class="fx">$2</span>');
}
/** Builds the statement document from statement sections. Figures are taken as they are. */
function stDoc_(s, p, sections, from, to, no, opt) {
  opt = opt || {};
  const NAME = { PKR: 'RUPEES', RMB: 'RMB CASH', ALIPAY: 'ALIPAY', ALL: 'ALL CURRENCIES IN RUPEES' };
  const UNIT = { PKR: 'amounts in Rs', RMB: 'amounts in RMB', ALIPAY: 'amounts in RMB', ALL: 'amounts in Rs · RMB at ' + opt.rate };
  const money = function (v, C) { return rs2_(Math.abs(v), C === 'ALIPAY' ? 'RMB' : C === 'ALL' ? 'PKR' : C); };
  // words: a khata statement (customer owes us) or a labour statement (we owe the family for their work)
  const W = opt.labour ? { title: 'LABOUR STATEMENT', short: 'Labour statement', who: 'Family', c1: 'Work done', c2: 'Paid', due: 'we owe', extra: 'advance paid', tDue: 'WE OWE', tExtra: 'ADVANCE', sign: 'Family signature' }
    : { title: 'ACCOUNT STATEMENT', short: 'Account statement', who: 'Customer', c1: 'Given', c2: 'Received', due: 'to pay', extra: 'paid extra', tDue: 'LEFT TO PAY', tExtra: 'PAID EXTRA', sign: 'Customer signature' };
  const state = function (v) { return v > 0 ? W.due : v < 0 ? W.extra : 'settled'; };
  const lines = function (t) { return Math.max(1, Math.ceil(String(t).length / ST_.chars)); };
  const signed = function (v) { return (v < 0 ? '−' : '') + n_(v); };

  const header = function (first) {
    if (!first) return '<table class="hd"><tr><td><b style="font-size:13px">' + e_(s.name) + '</b> <span class="sub">· ' + W.short + ' · ' + e_(p.name) + '</span></td>' +
      '<td style="text-align:right" class="sub">' + e_(no) + '</td></tr></table>';
    return '<table class="hd"><tr><td><div class="brand">' + e_(s.name) + '</div></td><td><div class="ttl">' + W.title + '</div></td></tr>' +
      '<tr><td style="padding-top:8px"><span class="k">' + W.who + ' </span><b style="font-size:12.5px">' + e_(p.name) + '</b>' + (p.phone ? ' <span class="sub">· ' + e_(p.phone) + '</span>' : '') + '</td>' +
      '<td style="padding-top:8px;text-align:right"><span class="k">Statement no. </span><b>' + e_(no) + '</b> &nbsp; <span class="k">Period </span><b>' + date_(from) + ' – ' + date_(to) + '</b></td></tr></table>' +
      // one line of balances instead of boxes
      '<table class="strip" bgcolor="#f1f1f3"><tr><td bgcolor="#f1f1f3" style="padding:7px 12px"><span class="k">Balance </span>' + (opt.overview || sections).concat(opt.overview ? sections : []).map(function (x) {
        const C = x.currency; return (C === 'ALL' ? '<span class="k">Total in Rs </span>' : C === 'PKR' ? '' : '<span class="k">' + (C === 'RMB' ? 'RMB cash' : 'Alipay') + ' </span>') +
          (x.closing ? '<b style="color:' + (x.closing > 0 ? STC_.red : STC_.ink) + '">' + money(x.closing, C) + '</b> <span class="k">' + state(x.closing) + '</span>' : '<b class="ok">Settled</b>');
      }).join('<span class="s">|</span>') + '</td></tr></table>' + (opt.note ? '<div class="sub" style="margin-top:3px;font-size:9.5px">' + e_(opt.note) + '</div>' : '');
  };
  const G1 = '#ececef', G2 = '#e1e1e5';   // header grey, total grey (also as bgcolor: Google's PDF converter ignores CSS backgrounds)
  const thead = '<tr bgcolor="' + G1 + '"><th bgcolor="' + G1 + '" style="width:74px">Date</th><th bgcolor="' + G1 + '">Details</th><th bgcolor="' + G1 + '" class="r" style="width:92px">' + W.c1 + '</th><th bgcolor="' + G1 + '" class="r" style="width:92px">' + W.c2 + '</th><th bgcolor="' + G1 + '" class="r" style="width:100px">Balance</th></tr>';
  const band = function (x, cont) { return '<tr class="bd"><td colspan="5"><span class="mk"></span>' + NAME[x.currency] + (cont ? ' (continued)' : '') + ' <span class="u">· ' + UNIT[x.currency] + '</span></td></tr>'; };
  const rowHtml = function (r) {
    if (r.empty) return '<tr><td colspan="5" class="note" style="text-align:center">No entries in this period.</td></tr>';
    if (r.bf) return '<tr class="bf"><td class="d">' + date_(r.date) + '</td><td>Balance brought forward</td><td></td><td></td><td class="r bl">' + signed(r.balance) + '</td></tr>';
    return '<tr><td class="d">' + date_(r.date) + '</td><td>' + fxMark_(e_(r.det)) + (r.proof ? ' <span class="note">(screenshot)</span>' : '') + '</td>' +
      '<td class="r gv">' + (r.gave ? n_(r.amount) : '') + '</td><td class="r gt">' + (r.gave ? '' : n_(r.amount)) + '</td><td class="r bl">' + signed(r.balance) + '</td></tr>';
  };
  const totalRow = function (x) {
    return '<tr class="tt" bgcolor="' + G2 + '"><td bgcolor="' + G2 + '">' + (!showBand ? '' : x.currency === 'ALL' ? 'ALL' : NAME[x.currency]) + '</td><td bgcolor="' + G2 + '">' + (x.closing > 0 ? W.tDue : x.closing < 0 ? W.tExtra : 'TOTAL') + '</td><td bgcolor="' + G2 + '" class="r tg">' + n_(x.gave) + '</td>' +
      '<td bgcolor="' + G2 + '" class="r tr">' + n_(x.got) + '</td><td bgcolor="' + G2 + '" class="r big">' + (x.closing ? money(x.closing, x.currency) : 'Settled') + '</td></tr><tr class="gap"><td colspan="5"></td></tr>';
  };
  const signs = '<table class="sg"><tr>' + ['Prepared by', 'Received / checked by', W.sign].map(function (l, i) {
    return '<td>' + (i === 0 && s.signImg ? '<img src="' + s.signImg + '" style="max-height:40px;max-width:160px;display:block;margin:-40px 0 0">' : '') +
      '<div class="ln">' + l + (i === 0 && s.signName ? ' · ' + e_(s.signName) : '') + '<span style="float:right">Date: ' + (i === 0 ? date_(today_()) : '__________') + '</span></div></td>';
  }).join('') + '</tr></table>';
  const foot = function (i, n) {
    return '<div class="ft"><table><tr><td>' + e_([s.name, s.phone, s.address].filter(Boolean).join('  ·  ')) + '</td><td style="text-align:right"><b style="color:' + STC_.ink + '">Page ' + i + ' of ' + n + '</b></td></tr></table></div>';
  };

  const secs = sections.map(function (x) {
    const rows = [];
    if (x.opening) rows.push({ bf: true, date: x.from, balance: x.opening, h: ST_.row });
    x.rows.forEach(function (e) {
      const det = e.lab ? e.lab : e.cvt ? stDetails_(e).split(' · ').reduce(function (a, y, i) { return a.concat(i === 1 ? [e.cvt, y] : [y]); }, []).concat(stDetails_(e).indexOf(' · ') < 0 ? [e.cvt] : []).join(' · ') : stDetails_(e);
      rows.push({ date: e.date, det: det, proof: !!e.proofUrl, gave: e.type === 'gave', amount: e.amount, balance: e.balance, h: ST_.row + (lines(det) - 1) * ST_.rowLine });
    });
    if (!rows.length) rows.push({ empty: true, h: ST_.row });
    return { x: x, rows: rows };
  });
  const showBand = sections.length > 1 || sections[0].currency !== 'PKR';

  // ---- pages: each page is a header + one table (column titles at the top) + footer ----
  const pages = [];
  let body = null, used = 0;
  const limit = ST_.pageH - ST_.foot;
  const room = function () { return limit - used; };
  const newPage = function () { body = []; pages.push({ body: body, tail: '' }); used = ST_.pad + (pages.length === 1 ? ST_.head + ST_.strip + (opt.note ? 14 : 0) : ST_.headCont) + ST_.thead + 8; };
  newPage();
  secs.forEach(function (S, si) {
    const last = si === secs.length - 1;
    const hs = S.rows.map(function (r) { return r.h; }), sum = function (i, j) { return hs.slice(i, j).reduce(function (a, h) { return a + h; }, 0); };
    const end = ST_.total + (last ? ST_.signs : 0);   // what must follow the last row: the total, and at the very end the signatures
    const whole = (showBand ? ST_.band : 0) + sum(0) + end;
    // a short section (up to 10 rows) is never split: if it does not fit here, it moves to the next page whole
    if (S.rows.length <= 10 && whole > room() && whole <= limit - ST_.pad - ST_.headCont - ST_.thead - 8) newPage();
    // a longer one starts here only with its title and a few rows
    else if ((showBand ? ST_.band : 0) + sum(0, ST_.minRows) > room()) newPage();
    if (showBand) { body.push(band(S.x, false)); used += ST_.band; }
    S.rows.forEach(function (r, i) {
      // the last few rows go together with the total (and signatures), so they are never left alone on a page
      const left = S.rows.length - i;
      const need = left <= ST_.minRows ? sum(i) + end : r.h;
      if (need > room()) { newPage(); if (showBand) { body.push(band(S.x, true)); used += ST_.band; } }
      body.push(rowHtml(r)); used += r.h;
    });
    body.push(totalRow(S.x)); used += ST_.total;
  });
  pages[pages.length - 1].tail = signs;

  const n = pages.length;
  return '<!DOCTYPE html><html><head><meta charset="utf-8">' + stCss_() + '</head><body>' +
    pages.map(function (pg, i) {
      return '<div class="pg' + (i ? ' pb' : '') + '">' + header(i === 0) + '<table class="tx"><thead>' + thead + '</thead><tbody>' + pg.body.join('') + '</tbody></table>' + pg.tail + foot(i + 1, n) + '</div>';
    }).join('') + '</body></html>';
}
/** All balances as one rupee statement: RMB / Alipay figures × rate, rows merged by date, running balance in Rs. */
function combine_(secs, rate) {
  const cv = function (v, C) { return C === 'PKR' ? v : r2_(v * rate); };
  const LBL = { RMB: 'RMB cash', ALIPAY: 'Alipay' };
  let rows = [];
  secs.forEach(function (x) {
    x.rows.forEach(function (e) {
      const r = Object.assign({}, e);
      if (x.currency !== 'PKR') { r.amount = cv(e.amount, x.currency); r.cvt = LBL[x.currency] + ' RMB ' + n_(e.amount) + ' × ' + rate; }
      rows.push(r);
    });
  });
  rows.sort(byDate_);
  const opening = r2_(secs.reduce(function (a, x) { return a + cv(x.opening, x.currency); }, 0));
  let bal = opening, gave = 0, got = 0;
  rows.forEach(function (r) { if (r.type === 'gave') { bal += r.amount; gave += r.amount; } else { bal -= r.amount; got += r.amount; } r.balance = r2_(bal); });
  return { currency: 'ALL', from: secs[0].from, to: secs[0].to, opening: opening, rows: rows, gave: r2_(gave), got: r2_(got), closing: r2_(bal) };
}
/** PDF statement. With a currency: that balance only. Without: every balance the person has, in one statement. */
function personStatementPdf(id, from, to, currency, opt) {
  const s = settings_();
  const all = currency ? null : personStatementAll(id, from, to);
  const secs = all ? all.sections : [personStatement(id, from, to, currency)];
  const st0 = all || secs[0], p = st0.person, one = secs.length === 1, C1 = secs[0].currency;
  const no = 'KS-' + p.id.slice(-4) + '-' + st0.to.replace(/-/g, '') + (one && C1 !== 'PKR' ? '-' + C1 : '');
  if (opt && opt.mode === 'one' && secs.length > 1) {
    // one table in rupees: RMB cash and Alipay entries converted at the rate chosen for this statement.
    // Entries already taken off the rupee balance at their own rate keep that rate (they are rupee rows).
    const rate = Math.round(num_(opt.rate) * 10000) / 10000;
    if (!(rate > 0)) throw new Error('Enter the RMB rate for this statement.');
    const one = combine_(secs, rate);
    const note = 'One table in rupees. RMB cash and Alipay amounts are converted at Rs ' + rate + ' for 1 RMB; payments already converted at their own rate keep it.';
    return pdf_(stDoc_(s, p, [one], st0.from, st0.to, no + '-RS', { overview: secs, rate: rate, note: note }), 'Statement (in Rs) - ' + p.name + ' - ' + date_(st0.from) + ' to ' + date_(st0.to), 'Ledger khata statements');
  }
  return pdf_(stDoc_(s, p, secs, st0.from, st0.to, no), 'Statement - ' + p.name + ' - ' + date_(st0.from) + ' to ' + date_(st0.to), 'Ledger khata statements');
}

/** The cash book for any dates as a PDF. */
/** Cash statement of every wallet (PKR, RMB cash, Alipay) for one period: one section each. */
function cashStatementAll(from, to) {
  const d = period_(from, to), k = khataData_(), book = cashBook_(k.khata, k.people);
  const curs = CURS.filter(function (C) { return C === 'PKR' || book.some(function (c) { return c.currency === C; }); });
  return { from: d.from, to: d.to, month: d.month, sections: curs.map(function (C) { return cashStatement(from, to, C); }) };
}
/** One wallet: opening line, entries, spending by category and totals. */
function cashSection_(st, title) {
  const C = st.currency, U = unit_(C), M = C === 'ALIPAY' ? 'RMB' : C;
  let html = '<div' + (st.rows.length < 16 ? ' class="keep"' : '') + '>' + (title ? '<div class="lbl sect" style="margin-top:22px;font-size:11px">' + title + '</div>' : '') +
    '<table class="items"' + (title ? ' style="margin-top:6px"' : '') + '><thead><tr><th style="width:80px">DATE</th><th>DETAILS</th><th style="width:118px">CATEGORY</th><th class="r" style="width:86px">RECEIVED (' + U + ')</th><th class="r" style="width:76px">SPENT (' + U + ')</th><th class="r" style="width:86px">BALANCE (' + U + ')</th></tr></thead>' +
    '<tr><td class="nw">' + date_(st.from) + '</td><td class="m">Opening balance</td><td></td><td></td><td></td><td class="r"><b>' + (st.opening < 0 ? '−' : '') + n_(st.opening) + '</b></td></tr>';
  st.rows.forEach(function (c) {
    const det = [c.type === 'in' ? 'From ' + c.party : c.party, c.note, c.method && c.method !== 'Cash' ? c.method : '', c.ref ? 'Ref ' + c.ref : ''].filter(Boolean).join(' · ');
    html += '<tr><td class="nw">' + date_(c.date) + '</td><td>' + e_(det || '—') + (c.receiptUrl ? ' <span class="m">(' + (c.method && c.method !== 'Cash' ? 'screenshot' : 'receipt') + ')</span>' : '') + '</td><td>' + (c.type === 'in' ? 'Received' : e_(c.category)) + '</td>' +
      '<td class="r" style="color:' + GREEN + '">' + (c.type === 'in' ? n_(c.amount) : '') + '</td><td class="r" style="color:' + RED + '">' + (c.type === 'out' ? n_(c.amount) : '') + '</td>' +
      '<td class="r"' + (c.balance < 0 ? ' style="color:' + RED + '"' : '') + '>' + (c.balance < 0 ? '−' : '') + n_(c.balance) + '</td></tr>';
  });
  if (!st.rows.length) html += '<tr><td colspan="6" class="m c">No money received or spent in this period.</td></tr>';
  return html + '</table><table style="margin-top:12px"><tr><td style="vertical-align:top;padding:0 18px 0 0">' +
    (st.byCategory.length ? '<div class="lbl">SPENT BY CATEGORY</div><table class="sum">' + st.byCategory.map(function (x) { return '<tr><td>' + e_(x.category) + '</td><td class="r">' + rs2_(x.amount, M) + '</td></tr>'; }).join('') + '</table>' : '') +
    '</td><td style="width:300px;vertical-align:top;padding:0"><table class="sum"><tr><td>Opening balance</td><td class="r">' + rs2_(st.opening, M) + '</td></tr>' +
    '<tr><td>Received</td><td class="r" style="color:' + GREEN + '">+ ' + rs2_(st.received, M) + '</td></tr><tr><td>Spent</td><td class="r" style="color:' + RED + '">− ' + rs2_(st.spent, M) + '</td></tr>' +
    '<tr class="g"><td>' + (st.closing < 0 ? 'Spent more than received' : 'Closing balance') + '</td><td class="r">' + rs2_(Math.abs(st.closing), M) + '</td></tr></table></td></tr></table></div>';
}
/** PDF cash statement. With a currency: that wallet only. Without: every wallet in use, in one statement. */
function cashStatementPdf(from, to, currency) {
  const s = settings_();
  const all = currency ? null : cashStatementAll(from, to);
  const secs = all ? all.sections : [cashStatement(from, to, currency)];
  const st0 = all || secs[0], one = secs.length === 1, C1 = secs[0].currency;
  const NAMES = { PKR: 'RUPEES (Rs)', RMB: 'RMB CASH', ALIPAY: 'ALIPAY (RMB)' };
  const mn = st0.month ? monthName_(st0.month) : '';
  const no = (st0.month ? 'CS-' + st0.month : 'CS-' + st0.from.replace(/-/g, '') + '-' + st0.to.replace(/-/g, '')) + (one && C1 !== 'PKR' ? '-' + C1 : '');
  let html = '<!DOCTYPE html><html><head><meta charset="utf-8">' + docCss_() + '</head><body>' +
    docHead_(s, 'CASH STATEMENT', no, (one ? '<tr><td class="k">Currency</td><td class="r">' + CUR_NAME[C1] + '</td></tr>' : '') + (mn ? '<tr><td class="k">Month</td><td class="r">' + e_(mn) + '</td></tr>' : '') + '<tr><td class="k">Period</td><td class="r nw">' + date_(st0.from) + ' – ' + date_(st0.to) + '</td></tr>');
  if (one) html += '<table class="info"><tr><td><div class="lbl">OPENING BALANCE</div><b style="font-size:15px">' + rs2_(secs[0].opening, C1) + '</b></td>' +
    '<td><div class="lbl">RECEIVED</div><b style="font-size:15px;color:' + GREEN + '">' + rs2_(secs[0].received, C1) + '</b></td>' +
    '<td><div class="lbl">SPENT</div><b style="font-size:15px;color:' + RED + '">' + rs2_(secs[0].spent, C1) + '</b></td></tr></table>' + cashSection_(secs[0], '');
  else {
    // every wallet side by side: opening, received, spent, closing
    html += '<table class="items" style="margin-top:18px"><tr><th>WALLET</th><th class="r">OPENING</th><th class="r">RECEIVED</th><th class="r">SPENT</th><th class="r">CLOSING</th></tr>' +
      secs.map(function (x) { const C = x.currency; return '<tr><td><b>' + NAMES[C] + '</b></td><td class="r">' + rs2_(x.opening, C) + '</td><td class="r" style="color:' + GREEN + '">' + rs2_(x.received, C) + '</td><td class="r" style="color:' + RED + '">' + rs2_(x.spent, C) + '</td><td class="r"><b>' + rs2_(x.closing, C) + '</b></td></tr>'; }).join('') + '</table>';
    secs.forEach(function (x) { html += cashSection_(x, NAMES[x.currency]); });
  }
  html += signs_(s, 'CHECKED BY') + '</body></html>';
  return pdf_(html, 'Cash statement' + (one ? ' ' + C1 : '') + ' - ' + (mn || date_(st0.from) + ' to ' + date_(st0.to)), 'Ledger cash statements');
}

/** Everyone who still owes you, biggest first, as one PDF. */
function duesPdf() {
  const s = settings_(), k = khataData_();
  const all = k.people.filter(function (p) { return CURS.some(function (C) { return p.bal[C] > 0; }); });
  const groups = CURS.map(function (C) { return { C: C, list: all.filter(function (p) { return p.bal[C] > 0; }).sort(function (a, b) { return b.bal[C] - a.bal[C]; }) }; }).filter(function (g, i) { return i === 0 || g.list.length; });
  let html = '<!DOCTYPE html><html><head><meta charset="utf-8">' + docCss_() + '</head><body>' +
    docHead_(s, 'DUES LIST', 'DL-' + today_().replace(/-/g, ''), '<tr><td class="k">People</td><td class="r">' + all.length + '</td></tr>');
  groups.forEach(function (g) {
    const C = g.C, U = unit_(C), list = g.list;
    const total = r2_(list.reduce(function (a, p) { return a + p.bal[C]; }, 0));
    if (groups.length > 1) html += '<div class="lbl" style="margin-top:20px;font-size:11px">' + 'ACCOUNTS IN ' + CUR_NAME[C].toUpperCase() + '</div>';
    html += '<table class="items"' + (groups.length > 1 ? ' style="margin-top:6px"' : '') + '><tr><th style="width:34px">#</th><th>NAME</th><th>PHONE</th><th class="r">GIVEN (' + U + ')</th><th class="r">PAID BACK (' + U + ')</th><th class="r">LEFT TO PAY (' + U + ')</th><th>LAST ENTRY</th></tr>' +
      list.map(function (p, i) {
        return '<tr><td class="m">' + (i + 1) + '</td><td><b>' + e_(p.name) + '</b></td><td class="nw">' + e_(p.phone) + '</td><td class="r" style="color:' + RED + '">' + n_(p.gaveBy[C]) + '</td>' +
          '<td class="r" style="color:' + GREEN + '">' + n_(p.gotBy[C]) + '</td><td class="r"><b>' + n_(p.bal[C]) + '</b></td><td class="nw">' + (p.last ? date_(p.last) : '') + '</td></tr>';
      }).join('') + (list.length ? '' : '<tr><td colspan="7" class="m c">Nobody owes you anything.</td></tr>') + '</table>' +
      '<table style="margin-top:12px"><tr><td></td><td style="width:300px;padding:0"><table class="sum"><tr class="g"><td>Total left to collect</td><td class="r">' + rs2_(total, C) + '</td></tr></table></td></tr></table>';
  });
  html += signs_(s, 'CHECKED BY') + '</body></html>';
  return pdf_(html, 'Dues list - ' + date_(today_()), 'Ledger khata statements');
}

/* ---------------- Phone app (offline) API ----------------
 * The phone app keeps a copy of all the sheets, runs this same file on it (so it works with no internet), and
 * records each change as { opId, fn, args, ids, at, device }. When online it POSTs the changes here: each one is run
 * again with the same arguments, the same new ids and the same date, so the sheet ends up exactly as on the phone.
 * Changes already received are skipped (Sync sheet), so sending twice never doubles anything. Then the phone gets a
 * fresh copy of every sheet, which also brings in what other phones added.
 * Deploy as a web app (Execute as: Me, Who has access: Anyone) and give the phone the link and the key from Settings. */
const API_WRITES = ['savePerson', 'deletePerson', 'saveKhata', 'deleteKhata', 'saveKhataSplit', 'saveCash', 'deleteCash', 'saveSettings', 'saveSignature', 'saveCategories',
  'saveWorker', 'deleteWorker', 'saveRates', 'saveWork', 'saveLabourPay', 'deleteLabour', 'saveJali', 'restoreDeleted', 'saveAccount', 'deleteAccount', 'saveMove', 'deleteMove'];
const API_ONLINE = ['personStatementPdf', 'cashStatementPdf', 'duesPdf', 'labourStatementPdf'];

function apiKey_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('apiKey');
  if (!k) { k = ''; for (let i = 0; i < 32; i++) k += 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789'.charAt(Math.floor(Math.random() * 56)); p.setProperty('apiKey', k); }
  return k;
}
function viewKey_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('apiViewKey');
  if (!k) { k = 'V'; for (let i = 0; i < 31; i++) k += 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789'.charAt(Math.floor(Math.random() * 56)); p.setProperty('apiViewKey', k); }
  return k;
}
/** For the Settings screen: the key for a phone that may only look (no adding, changing, deleting or PDFs). */
function phoneViewKey() { return viewKey_(); }
/** A new view-only key: phones using the old one stop working. */
function newPhoneViewKey() { PropertiesService.getScriptProperties().deleteProperty('apiViewKey'); return viewKey_(); }
/** For the Settings screen: the key the phone app needs. */
function phoneAppKey() { return apiKey_(); }

function doPost(e) {
  let q;
  try { q = JSON.parse(e && e.postData ? e.postData.contents : '{}'); } catch (err) { return apiOut_({ ok: false, error: 'Bad request.' }); }
  return apiOut_(api_(q));
}
function apiOut_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** The API itself (kept apart from doPost so it can be tested). */
function api_(q) {
  try {
    const role = q && q.key === apiKey_() ? 'full' : q && q.key && q.key === viewKey_() ? 'view' : '';
    if (!role) return { ok: false, error: 'The phone app key is wrong. Copy it again from Settings.' };
    ensureSetup_();
    if (q.action === 'dump') return { ok: true, dump: dump_(), role: role };
    if (role === 'view') return { ok: false, error: 'This phone is view-only: it can not add, change or delete anything.' };
    if (q.action === 'ops') { const results = applyOps_(q.ops || [], String(q.device || '')); return { ok: true, results: results, dump: dump_(), role: role }; }
    if (q.action === 'call') {
      if (API_ONLINE.indexOf(q.fn) < 0) throw new Error('Not allowed.');
      // the PDF is still saved in Drive, and its bytes go back to the phone: opening a Drive link on the phone would
      // ask for a Google sign-in every time (the home-screen app has no Google login of its own)
      PDF_WANT_ = true; PDF_LAST_ = null;
      try { const url = GLOBAL_[q.fn].apply(null, q.args || []); return { ok: true, result: url, pdf: PDF_LAST_ }; }
      finally { PDF_WANT_ = false; PDF_LAST_ = null; }
    }
    return { ok: false, error: 'Unknown request.' };
  } catch (err) { return { ok: false, error: String(err && err.message || err) }; }
}
const GLOBAL_ = this;

/** Every sheet as it is, header row included. Dates go as text so the phone reads the same values. */
function dump_() {
  const out = {};
  Object.keys(SHEETS).forEach(function (n) {
    if (n === 'Sync') return;   // the phone does not need the log
    const sh = rawSheet_(n);
    out[n] = sh.getDataRange().getValues().map(function (r) { return r.map(function (v) { return v instanceof Date ? v.toISOString() : v; }); });
  });
  return out;
}

/** Runs the phone's changes in order. Each gets { opId, ok, error }. */
function applyOps_(ops, device) {
  const done = {};
  read_('Sync').forEach(function (r) { done[String(r.opId)] = r.result; });
  const log = [], results = [];
  ops.forEach(function (op) {
    const id = String(op.opId || '');
    if (!id) { results.push({ opId: id, ok: false, error: 'Missing id.' }); return; }
    if (id in done) { results.push({ opId: id, ok: true, duplicate: true }); return; }
    if (API_WRITES.indexOf(op.fn) < 0) { results.push({ opId: id, ok: false, error: 'Not allowed.' }); return; }
    let res;
    ID_Q_ = (op.ids || []).slice(); NOW_ = op.at || null; USER_ = String(op.device || device || '');
    try { GLOBAL_[op.fn].apply(null, op.args || []); res = { opId: id, ok: true }; }
    catch (err) { res = { opId: id, ok: false, error: String(err && err.message || err) }; }
    finally { ID_Q_ = null; NOW_ = null; USER_ = ''; }
    results.push(res); done[id] = res.ok ? 'ok' : 'error';
    log.push([id, new Date(), op.fn, String(op.device || device || ''), res.ok ? 'ok' : 'error: ' + res.error]);
  });
  if (log.length) appendRows_('Sync', log);
  return results;
}

/* ---------------- Labour (karigar): families paid per piece ----------------
 * "work" rows: pieces received (product, qty, rate, amount = qty x rate) = what we owe them.
 * "pay" rows: what we paid them (also spending in the cash book when inCash). Balance = work - paid:
 * more than 0 = we still owe them; less than 0 = advance (paid before the work). One delivery can have several
 * products: each product is its own row, sharing a group id. */
function workers_() {
  return read_('Workers').map(function (w) {
    return { _row: w._row, id: String(w.id), name: String(w.name), phone: String(w.phone || ''), note: String(w.note || ''), active: String(w.active) !== 'no', createdAt: at_(w.createdAt) };
  });
}
function worker_(id) {
  const w = workers_().find(function (x) { return x.id === String(id); });
  if (!w) throw new Error('Family not found. Please reload.');
  return w;
}
function rates_() {
  return read_('Rates').filter(function (r) { return String(r.active) !== 'no' && str_(r.product); })
    .map(function (r) { return { product: str_(r.product), rate: num_(r.rate) }; });
}
function labourRows_() {
  return read_('Labour').map(function (e) {
    return { _row: e._row, id: String(e.id), date: String(e.date), workerId: String(e.workerId), type: JALI_T_[String(e.type)] || (String(e.type) === 'pay' ? 'pay' : 'work'),
      product: String(e.product || ''), qty: num_(e.qty), rate: num_(e.rate), amount: num_(e.amount), method: String(e.method || ''), note: String(e.note || ''),
      inCash: String(e.inCash) === 'yes', user: String(e.user || ''), at: at_(e.createdAt), ref: String(e.ref || ''), grp: String(e.grp || ''), account: String(e.account || '') };
  });
}
/* Jali (raw material) given to a family, in kg: 'jali' = given, 'jback' = brought back, 'jused' = the rest cleared as used, to start the next making. */
const JALI_T_ = { jali: 'jali', jback: 'jback', jused: 'jused' };
function isJali_(e) { return !!JALI_T_[e.type]; }
function kg_(n) { return n_(n).replace(/(\.\d)0$/, '$1'); }   // 25.5, not 25.50
function jaliKg_(e) { return e.type === 'jali' ? e.qty : -e.qty; }
function labourData_() {
  const workers = workers_(), rows = labourRows_(), by = {};
  workers.forEach(function (w) { w.earned = 0; w.paid = 0; w.pieces = 0; w.count = 0; w.last = ''; w.jali = 0; w.jaliGiven = 0; by[w.id] = w; delete w._row; });
  rows.forEach(function (e) {
    const w = by[e.workerId];
    delete e._row;
    if (!w) return;
    if (isJali_(e)) { w.jali += jaliKg_(e); if (e.type === 'jali') w.jaliGiven += e.qty; }
    else if (e.type === 'work') { w.earned += e.amount; w.pieces += e.qty; } else w.paid += e.amount;
    w.count++; if (e.date > w.last) w.last = e.date;
  });
  workers.forEach(function (w) { w.earned = r2_(w.earned); w.paid = r2_(w.paid); w.balance = r2_(w.earned - w.paid); w.jali = r2_(w.jali); w.jaliGiven = r2_(w.jaliGiven); });
  rows.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.at - a.at; });
  return { workers: workers, labour: rows, rates: rates_() };
}
function labourPart_(extra) {
  const l = labourData_(), k = khataData_();
  const all = moneyLines_(k.khata, k.people), ac = accountsData_(all);
  return part_(Object.assign({ workers: l.workers, labour: l.labour, rates: l.rates, cash: all.filter(function (c) { return !c.account; }), accounts: ac.accounts, money: ac.money }, extra || {}));
}

function saveWorker(w) {
  return withLock_(function () {
    const name = str_(w.name);
    if (!name) throw new Error('Enter the name.');
    const all = workers_();
    if (all.some(function (x) { return x.active && x.id !== String(w.id || '') && x.name.toLowerCase() === name.toLowerCase(); }))
      throw new Error('There is already a family called ' + name + '.');
    let id;
    if (w.id) { const x = worker_(w.id); setRow_('Workers', x._row, [x.id, name, txt_(str_(w.phone)), str_(w.note), 'yes']); id = x.id; }
    else { id = 'W' + nid_().toUpperCase(); appendRows_('Workers', [[id, name, txt_(str_(w.phone)), str_(w.note), 'yes', new Date()]]); }
    return labourPart_({ savedWorker: id });
  });
}
/** A family with entries is archived (history kept); one with none is removed. restore = bring back. */
function deleteWorker(id, restore) {
  return withLock_(function () {
    const w = worker_(id);
    if (restore) { setCell_('Workers', w._row, 'active', 'yes'); return labourPart_(); }
    const has = labourRows_().some(function (e) { return e.workerId === w.id; });
    if (has) setCell_('Workers', w._row, 'active', 'no'); else sheet_('Workers').deleteRow(w._row);
    return labourPart_({ archived: has });
  });
}
/** The rate list: [{ product, rate }]. Products taken off the list stay on old entries with their old rate. */
function saveRates(list) {
  return withLock_(function () {
    const seen = {}, rows = [];
    (list || []).forEach(function (r) {
      const n = str_(r.product), rate = r2_(r.rate);
      if (!n) return;
      if (seen[n.toLowerCase()]) throw new Error(n + ' is in the list twice.');
      if (!(rate > 0)) throw new Error('Enter the pay per piece for ' + n + '.');
      seen[n.toLowerCase()] = 1; rows.push([n, rate, 'yes']);
    });
    const sh = sheet_('Rates'), last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 3).setValues(Array.from({ length: last - 1 }, function () { return ['', '', '']; }));
    if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
    return labourPart_();
  });
}
/** Pieces received: { grp (when editing), workerId, date, note, lines: [{ product, qty, rate }] }. */
function saveWork(e) {
  return withLock_(function () {
    const w = worker_(e.workerId), date = ymd_(e.date) || today_();
    const rates = {}; rates_().forEach(function (r) { rates[r.product.toLowerCase()] = r.rate; });
    const lines = (e.lines || []).map(function (l) {
      const product = str_(l.product), qty = r2_(l.qty), rate = r2_(l.rate !== undefined && l.rate !== '' ? l.rate : rates[product.toLowerCase()]);
      return { product: product, qty: qty, rate: rate };
    }).filter(function (l) { return l.product || l.qty; });
    if (!lines.length) throw new Error('Add the pieces received.');
    lines.forEach(function (l) {
      if (!l.product) throw new Error('Choose the product.');
      if (!(l.qty > 0)) throw new Error('Enter how many pieces of ' + l.product + '.');
      if (!(l.rate > 0)) throw new Error('Enter the pay per piece for ' + l.product + '.');
    });
    const all = labourRows_(), old = e.grp ? all.filter(function (x) { return x.grp === String(e.grp) && x.type === 'work'; }) : [];
    if (e.grp && !old.length) throw new Error('Entry not found. Please reload.');
    const grp = old.length ? old[0].grp : 'G' + nid_().toUpperCase();
    const user = old.length ? old[0].user : user_(), at = old.length && old[0].at ? new Date(old[0].at) : new Date();
    const rows = lines.map(function (l, i) {
      return ['L' + nid_().toUpperCase() + i, txt_(date), w.id, 'work', l.product, l.qty, l.rate, r2_(l.qty * l.rate), '', str_(e.note), '', user, at, old.length ? new Date() : '', '', grp];
    });
    old.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Labour').deleteRow(r); });
    appendRows_('Labour', rows);
    return labourPart_({ savedGroup: grp });
  });
}
/** A payment: { id (when editing), workerId, date, amount, method, note, inCash, ref }. */
function saveLabourPay(e) {
  return withLock_(function () {
    const w = worker_(e.workerId), amount = r2_(e.amount);
    if (!(amount > 0)) throw new Error('Enter the amount.');
    const date = ymd_(e.date) || today_();
    const old = e.id ? labourRows_().find(function (x) { return x.id === String(e.id) && x.type === 'pay'; }) : null;
    if (e.id && !old) throw new Error('Entry not found. Please reload.');
    const row = [old ? old.id : 'L' + nid_().toUpperCase(), txt_(date), w.id, 'pay', '', '', '', amount, str_(e.method) || 'Cash', str_(e.note), e.inCash ? 'yes' : '',
      old ? old.user : user_(), old && old.at ? new Date(old.at) : new Date(), old ? new Date() : '', txt_(str_(e.ref)), '', e.inCash ? acct_(e.account) : ''];
    if (old) setRow_('Labour', old._row, row); else appendRows_('Labour', [row]);
    return labourPart_();
  });
}
/** Jali given or brought back, in kg: { grp (when editing), workerId, date, type: 'jali' | 'jback', kg, note, clearRest }.
 *  clearRest (with 'jback'): whatever is still with them after this is written off as used, so their jali starts again from 0. */
function saveJali(e) {
  return withLock_(function () {
    const w = worker_(e.workerId), date = ymd_(e.date) || today_(), type = e.type === 'jback' ? 'jback' : 'jali', kg = r2_(e.kg);
    const all = labourRows_(), old = e.grp ? all.filter(function (x) { return x.grp === String(e.grp) && isJali_(x); }) : [];
    if (e.grp && !old.length) throw new Error('Entry not found. Please reload.');
    if (!(kg > 0) && !(type === 'jback' && e.clearRest)) throw new Error('Enter the kg.');
    const left = r2_(all.filter(function (x) { return x.workerId === w.id && isJali_(x) && old.indexOf(x) < 0; }).reduce(function (a, x) { return a + jaliKg_(x); }, 0));
    if (type === 'jback' && kg > left + 0.001) throw new Error('They only have ' + kg_(left) + ' kg of jali. Check the kg.');
    const grp = old.length ? old[0].grp : 'J' + nid_().toUpperCase();
    const user = old.length ? old[0].user : user_(), at = old.length && old[0].at ? new Date(old[0].at) : new Date();
    const row = function (t, q, i) { return ['L' + nid_().toUpperCase() + i, txt_(date), w.id, t, 'Jali', q, '', 0, '', str_(e.note), '', user, at, old.length ? new Date() : '', '', grp]; };
    const rows = [];
    if (kg > 0) rows.push(row(type, kg, 0));
    const rest = r2_(left - (type === 'jback' ? kg : -kg));
    if (type === 'jback' && e.clearRest && rest > 0) rows.push(row('jused', rest, 1));
    if (!rows.length) throw new Error('Nothing to save: they have no jali left.');
    old.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Labour').deleteRow(r); });
    appendRows_('Labour', rows);
    return labourPart_({ savedGroup: grp });
  });
}
/** Deletes a payment, or a whole delivery (all its products). */
function deleteLabour(id) {
  return withLock_(function () {
    const all = labourRows_(), x = all.find(function (r) { return r.id === String(id); });
    if (!x) throw new Error('Entry not found. Please reload.');
    const rows = x.grp ? all.filter(function (r) { return r.grp === x.grp; }) : [x];
    const w = workers_().find(function (q) { return q.id === x.workerId; }), sum = function (f) { return r2_(rows.reduce(function (a, r) { return a + f(r); }, 0)); };
    const what = isJali_(x) ? rows.map(function (r) { return (r.type === 'jali' ? 'Jali given ' : r.type === 'jback' ? 'Jali back ' : 'Jali used ') + kg_(r.qty) + ' kg'; }).join(', ')
      : x.type === 'pay' ? 'Paid ' + rs2_(x.amount, 'PKR') : 'Pieces received ' + n_(sum(function (r) { return r.qty; })) + ' pcs · ' + rs2_(sum(function (r) { return r.amount; }), 'PKR');
    binPut_('Labour', 'Labour', rows, [w ? w.name : 'Labour', what, date_(x.date)].join(' · '));
    rows.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet_('Labour').deleteRow(r); });
    return labourPart_({ deleted: deletedList_() });
  });
}
/** A family's statement for a period: oldest first with the running balance (what we owe them). */
function labourStatement(id, from, to) {
  const w = worker_(id), d = period_(from, to, true);
  const mine = labourRows_().filter(function (e) { return e.workerId === w.id; }).sort(byDate_);
  const rows = mine.filter(function (e) { return !isJali_(e); });
  if (!ymd_(from)) d.from = mine.length ? mine[0].date : d.to;
  const jali = { before: 0, given: 0, back: 0, used: 0 };
  mine.forEach(function (e) { if (!isJali_(e) || e.date > d.to) return; if (e.date < d.from) jali.before += jaliKg_(e); else jali[e.type === 'jali' ? 'given' : e.type === 'jback' ? 'back' : 'used'] += e.qty; });
  Object.keys(jali).forEach(function (k) { jali[k] = r2_(jali[k]); }); jali.now = r2_(jali.before + jali.given - jali.back - jali.used);
  jali.rows = mine.filter(function (e) { return isJali_(e) && e.date >= d.from && e.date <= d.to; }).map(function (e) { delete e._row; return e; });
  let opening = 0, bal = 0, earned = 0, paid = 0, pieces = 0;
  const inRange = [];
  rows.forEach(function (e) {
    const v = e.type === 'work' ? e.amount : -e.amount;
    if (e.date < d.from) { opening += v; return; }
    if (e.date > d.to) return;
    if (!inRange.length) bal = opening;
    bal += v; if (e.type === 'work') { earned += e.amount; pieces += e.qty; } else paid += e.amount;
    delete e._row; e.balance = r2_(bal); inRange.push(e);
  });
  delete w._row;
  return { worker: w, from: d.from, to: d.to, opening: r2_(opening), rows: inRange, earned: r2_(earned), paid: r2_(paid), pieces: r2_(pieces), closing: r2_(opening + earned - paid), jali: jali };
}
/** PDF of a family's statement, in the same ledger style as the khata statement. */
function labourStatementPdf(id, from, to) {
  const st = labourStatement(id, from, to), s = settings_(), w = st.worker;
  const sec = { currency: 'PKR', from: st.from, to: st.to, opening: st.opening, gave: st.earned, got: st.paid, closing: st.closing,
    rows: st.rows.map(function (e) {
      return { date: e.date, type: e.type === 'work' ? 'gave' : 'got', amount: e.amount, balance: e.balance, proofUrl: '',
        lab: e.type === 'work' ? e.product + ' · ' + n_(e.qty) + ' pcs × ' + n_(e.rate) + (e.note ? ' · ' + e.note : '') : ['Paid', e.method && e.method !== 'Cash' ? e.method : '', e.note, e.ref ? 'Ref ' + e.ref : ''].filter(Boolean).join(' · ') };
    }) };
  const no = 'LS-' + w.id.slice(-4) + '-' + st.to.replace(/-/g, '');
  const html = stDoc_(s, { name: w.name, phone: w.phone }, [sec], st.from, st.to, no, { labour: true, note: 'Pieces received in this period: ' + n_(st.pieces) + (st.jali.before || st.jali.given || st.jali.back || st.jali.used ? '   |   Jali: ' + [st.jali.before ? 'before ' + kg_(st.jali.before) + ' kg' : '', 'given ' + kg_(st.jali.given) + ' kg', 'back ' + kg_(st.jali.back) + ' kg', st.jali.used ? 'used ' + kg_(st.jali.used) + ' kg' : '', 'with them now ' + kg_(st.jali.now) + ' kg'].filter(Boolean).join(', ') : '') });
  return pdf_(html, 'Labour statement - ' + w.name + ' - ' + date_(st.from) + ' to ' + date_(st.to), 'Ledger labour statements');
}

