// Minimal mock of the Apps Script services used by Code.gs (works in node and browser)
(function (G) {
  function Sheet(name) { this.name = name; this.d = []; }
  Sheet.prototype.getLastRow = function () { for (let i = this.d.length; i > 0; i--) if ((this.d[i - 1] || []).some(c => c !== '' && c != null)) return i; return 0; };
  Sheet.prototype.getLastColumn = function () { return Math.max(0, ...this.d.map(r => r.length)); };
  Sheet.prototype.getRange = function (r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); };
  Sheet.prototype.getDataRange = function () { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); };
  Sheet.prototype.deleteRow = function (r) { this.d.splice(r - 1, 1); };
  Sheet.prototype.setFrozenRows = function () {};
  Sheet.prototype.getName = function () { return this.name; };
  function Range(s, r, c, nr, nc) { this.s = s; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  const norm = v => (typeof v === 'string' && v[0] === "'") ? v.slice(1) : v;
  Range.prototype.setValues = function (v) { v.forEach((row, i) => row.forEach((x, j) => { const R = this.r + i - 1; this.s.d[R] = this.s.d[R] || []; this.s.d[R][this.c + j - 1] = norm(x); })); return this; };
  Range.prototype.setValue = function (x) { return this.setValues([[x]]); };
  Range.prototype.getValues = function () { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const v = (this.s.d[this.r + i - 1] || [])[this.c + j - 1]; row.push(v == null ? '' : v); } o.push(row); } return o; };
  Range.prototype.setFontWeight = function () { return this; };
  const SS = { sheets: [new Sheet('Sheet1')],
    getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; },
    insertSheet(n) { const s = new Sheet(n); this.sheets.push(s); return s; },
    getSheets() { return this.sheets; }, deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); },
    getSpreadsheetTimeZone() { return 'Asia/Karachi'; }, getId() { return 'SSID'; }, getName() { return 'Tissue Stock'; } };
  G.SpreadsheetApp = { getActiveSpreadsheet: () => SS };
  G.__SS = SS;
  G.Utilities = {
    formatDate(d, tz, f) { const p = n => String(n).padStart(2, '0'); if (f === 'MMMM yyyy') return ['January','February','March','April','May','June','July','August','September','October','November','December'][d.getMonth()] + ' ' + d.getFullYear(); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); },
    newBlob(html, mime, name) { if (typeof html === 'string') G.__lastPdfHtml = html; const b = { name: name, bytes: html, getAs() { return b; }, setName(n) { b.name = n; return b; }, getName() { return b.name; }, getBytes() { return Array.from(Buffer.from(String(html))); } }; return b; },
    base64Encode(bytes) { return Buffer.from(bytes).toString('base64'); },
    base64Decode(s) { return typeof Buffer !== 'undefined' ? Buffer.from(s, 'base64') : Uint8Array.from(atob(s), c => c.charCodeAt(0)); }
  };
  G.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  G.Session = { getActiveUser: () => ({ getEmail: () => 'owner@example.com' }) };
  const folders = {};
  function Folder(n) { this.n = n; this.files = []; }
  Folder.prototype.getUrl = function () { return 'https://drive.google.com/drive/folders/F' + this.n.replace(/\W/g, ''); };
  Folder.prototype.createFile = function (b) { const id = '1' + Array.from({ length: 32 }, () => 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJ0123456789_-'[Math.floor(Math.random() * 48)]).join(''); return { getUrl: () => 'https://drive.google.com/file/d/' + id + '/view?usp=drivesdk&name=' + encodeURIComponent(b.name) }; };
  Folder.prototype.getFiles = function () { const a = this.files.filter(f => !f.trashed); let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; };
  G.__folders = folders;
  let t0 = Date.now();
  G.DriveApp = {
    getFoldersByName: n => ({ hasNext: () => !!folders[n], next: () => folders[n] }),
    createFolder: n => (folders[n] = new Folder(n)),
    getFileById: (id) => ({ setTrashed(v) { (G.__trashed = G.__trashed || []).push(id); }, makeCopy(name, f) { const d = new Date(t0 += 1000); f.files.push({ name, trashed: false, getName() { return this.name; }, isTrashed() { return this.trashed; }, getDateCreated: () => d, setTrashed(v) { this.trashed = v; } }); } })
  };
  G.__triggers = [];
  G.ScriptApp = {
    getProjectTriggers: () => G.__triggers.slice(),
    deleteTrigger: t => { G.__triggers = G.__triggers.filter(x => x !== t); },
    newTrigger: fn => ({ timeBased: () => ({ everyDays: () => ({ atHour: () => ({ create: () => { const t = { getHandlerFunction: () => fn }; G.__triggers.push(t); return t; } }) }) }) })
  };
  G.__props = {};
  G.__user = 'owner@example.com';
  const bag = () => (G.__props[G.__user] = G.__props[G.__user] || {});
  G.__sp = {};
  G.PropertiesService = { getScriptProperties: () => ({ getProperty: k => (k in G.__sp ? G.__sp[k] : null), setProperty: (k, v) => { G.__sp[k] = String(v); }, deleteProperty: k => { delete G.__sp[k]; } }), getUserProperties: () => ({
    getProperties: () => Object.assign({}, bag()), getProperty: k => (k in bag() ? bag()[k] : null),
    setProperty: (k, v) => { if (String(v).length > 9216) throw new Error('Argument too large'); bag()[k] = String(v); }, deleteProperty: k => { delete bag()[k]; } }) };
  G.HtmlService = {};
})(typeof window !== 'undefined' ? window : globalThis);
