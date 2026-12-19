// ═══ Fake Google runtime: just enough of Apps Script to run the real TTW scripts in a browser ═══
const DEMO_NS = 'ttwdemo.';
const WB_KEY = DEMO_NS + 'workbook';
const REAL_LS = window.localStorage;
const TZ = (Intl.DateTimeFormat().resolvedOptions().timeZone) || 'UTC';

// ---- page-local storage, separated per "box" so two tabs can act as two devices ----
const qs = new URLSearchParams(location.search);
let BOX = 'main';
try { if (qs.get('box')) sessionStorage.setItem(DEMO_NS + 'box', qs.get('box')); BOX = sessionStorage.getItem(DEMO_NS + 'box') || 'main'; } catch (e) {}
const PFX = DEMO_NS + BOX + ':';
const storageApi = {
  getItem: k => REAL_LS.getItem(PFX + k), setItem: (k, v) => REAL_LS.setItem(PFX + k, String(v)), removeItem: k => REAL_LS.removeItem(PFX + k),
  clear: () => { Object.keys(REAL_LS).filter(k => k.indexOf(PFX) === 0).forEach(k => REAL_LS.removeItem(k)); },
  key: i => { const ks = Object.keys(REAL_LS).filter(k => k.indexOf(PFX) === 0); return ks[i] == null ? null : ks[i].slice(PFX.length); },
  get length() { return Object.keys(REAL_LS).filter(k => k.indexOf(PFX) === 0).length; }
};
const storageProxy = new Proxy(storageApi, {
  get: (t, p) => (p in t ? (typeof t[p] === 'function' ? t[p].bind(t) : t[p]) : (typeof p === 'string' ? t.getItem(p) : undefined)),
  set: (t, p, v) => { t.setItem(p, v); return true; },
  deleteProperty: (t, p) => { t.removeItem(p); return true; },
  ownKeys: () => Object.keys(REAL_LS).filter(k => k.indexOf(PFX) === 0).map(k => k.slice(PFX.length)),
  getOwnPropertyDescriptor: (t, p) => (typeof p === 'string' && t.getItem(p) != null ? { enumerable: true, configurable: true, value: t.getItem(p) } : undefined)
});
Object.defineProperty(window, 'localStorage', { configurable: true, get: () => storageProxy });

// ---- dates ----
function fmtDate(d, tz, f) {
  tz = tz || TZ;
  const parts = {};
  new Intl.DateTimeFormat('en-GB', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', weekday: 'long', }).formatToParts(d).forEach(p => { parts[p.type] = p.value; });
  const mon = new Intl.DateTimeFormat('en-GB', { timeZone: tz, month: 'long' }).format(d);
  const map = { yyyy: parts.year, MMMM: mon, MMM: mon.slice(0, 3), MM: parts.month, dd: parts.day, HH: parts.hour, mm: parts.minute, ss: parts.second, EEEE: parts.weekday, EEE: parts.weekday.slice(0, 3), d: String(+parts.day), M: String(+parts.month), H: String(+parts.hour) };
  return f.replace(/yyyy|MMMM|MMM|MM|dd|HH|mm|ss|EEEE|EEE|d|M|H/g, m => map[m]);
}

// ---- hashing (SHA-256 / HMAC), synchronous, for the offline sign-off check ----
const K256 = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
function sha256Bytes(bytes) {
  const l = bytes.length, bitLen = l * 8;
  const padded = new Uint8Array(((l + 9 + 63) >> 6) << 6); padded.set(bytes); padded[l] = 0x80;
  const dv = new DataView(padded.buffer); dv.setUint32(padded.length - 8, Math.floor(bitLen / 0x100000000)); dv.setUint32(padded.length - 4, bitLen >>> 0);
  let h0=0x6a09e667,h1=0xbb67ae85,h2=0x3c6ef372,h3=0xa54ff53a,h4=0x510e527f,h5=0x9b05688c,h6=0x1f83d9ab,h7=0x5be0cd19;
  const w = new Uint32Array(64);
  for (let o = 0; o < padded.length; o += 64) {
    for (let i = 0; i < 16; i++) w[i] = dv.getUint32(o + i * 4);
    for (let i = 16; i < 64; i++) { const a = w[i-15], b = w[i-2]; const s0 = ((a>>>7)|(a<<25)) ^ ((a>>>18)|(a<<14)) ^ (a>>>3); const s1 = ((b>>>17)|(b<<15)) ^ ((b>>>19)|(b<<13)) ^ (b>>>10); w[i] = (w[i-16] + s0 + w[i-7] + s1) >>> 0; }
    let a=h0,b=h1,c=h2,d=h3,e=h4,f=h5,g=h6,h=h7;
    for (let i = 0; i < 64; i++) {
      const S1 = ((e>>>6)|(e<<26)) ^ ((e>>>11)|(e<<21)) ^ ((e>>>25)|(e<<7)); const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + K256[i] + w[i]) >>> 0;
      const S0 = ((a>>>2)|(a<<30)) ^ ((a>>>13)|(a<<19)) ^ ((a>>>22)|(a<<10)); const mj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + mj) >>> 0;
      h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = b; b = a; a = (t1 + t2) >>> 0;
    }
    h0=(h0+a)>>>0;h1=(h1+b)>>>0;h2=(h2+c)>>>0;h3=(h3+d)>>>0;h4=(h4+e)>>>0;h5=(h5+f)>>>0;h6=(h6+g)>>>0;h7=(h7+h)>>>0;
  }
  const out = new Uint8Array(32), ov = new DataView(out.buffer);
  [h0,h1,h2,h3,h4,h5,h6,h7].forEach((x, i) => ov.setUint32(i * 4, x));
  return out;
}
const utf8 = s => new TextEncoder().encode(s);
const toSigned = u8 => Array.from(u8, b => (b > 127 ? b - 256 : b));
function hmacBytes(key, msg) {
  if (key.length > 64) key = sha256Bytes(key);
  const k = new Uint8Array(64); k.set(key);
  const ipad = k.map(b => b ^ 0x36), opad = k.map(b => b ^ 0x5c);
  const inner = new Uint8Array(64 + msg.length); inner.set(ipad); inner.set(msg, 64);
  const ih = sha256Bytes(inner); const outer = new Uint8Array(96); outer.set(opad); outer.set(ih, 64);
  return sha256Bytes(outer);
}

// ---- the practice workbook ----
class Range {
  constructor(ws, r, c, nr, nc) { this.ws = ws; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  getValues() { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; const src = this.ws.g[this.r - 1 + i] || []; for (let j = 0; j < this.nc; j++) { const v = src[this.c - 1 + j]; row.push(v === undefined ? '' : v); } o.push(row); } return o; }
  getValue() { const v = (this.ws.g[this.r - 1] || [])[this.c - 1]; return v === undefined ? '' : v; }
  setValues(vs) { this.ws.wb.dirty = true; vs.forEach((row, i) => { const R = this.r - 1 + i; while (this.ws.g.length <= R) this.ws.g.push([]); row.forEach((x, j) => { this.ws.g[R][this.c - 1 + j] = norm(x); }); }); return this; }
  setValue(x) { return this.setValues([[x]]); }
}
function norm(x) { if (x === null || x === undefined) return ''; if (x instanceof Date) return fmtDate(x, TZ, 'yyyy-MM-dd HH:mm'); return x; }
['setBackground','setFontWeight','setFontColor','setFontStyle','setFontSize','setFontFamily','setNumberFormat','setWrap','setVerticalAlignment','setHorizontalAlignment','setBorder','merge','setNote'].forEach(m => { Range.prototype[m] = function () { return this; }; });
class Sheet {
  constructor(wb, name, g) { this.wb = wb; this.name = name; this.g = g || []; this.maxR = 1000; this.maxC = 26; }
  getName() { return this.name; }
  getLastRow() { for (let i = this.g.length - 1; i >= 0; i--) { const r = this.g[i]; if (r && r.some(x => x !== '' && x !== undefined && x !== null)) return i + 1; } return 0; }
  getLastColumn() { let m = 0; this.g.forEach(r => { if (!r) return; for (let j = r.length - 1; j >= m; j--) if (r[j] !== '' && r[j] !== undefined && r[j] !== null) { m = j + 1; break; } }); return Math.max(1, m); }
  getMaxRows() { return Math.max(this.maxR, this.g.length); } getMaxColumns() { return Math.max(this.maxC, this.getLastColumn()); }
  getRange(r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); }
  getDataRange() { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), this.getLastColumn()); }
  appendRow(row) { this.wb.dirty = true; const at = this.getLastRow(); while (this.g.length <= at) this.g.push([]); this.g[at] = row.map(norm); return this; }
  insertRowsAfter(a, n) { this.maxR += n; this.wb.dirty = true; } insertRowAfter(a) { this.g.splice(a, 0, []); this.wb.dirty = true; }
  insertColumnsAfter(a, n) { this.maxC += n; }
  deleteRow(n) { this.g.splice(n - 1, 1); this.wb.dirty = true; } deleteRows(n, c) { this.g.splice(n - 1, c); this.wb.dirty = true; }
  setFrozenRows() {} setColumnWidth() {} setColumnWidths() {} autoResizeColumns() {} hideSheet() {} setTabColor() {}
}
class Workbook {
  constructor() { this.sheets = []; this.dirty = false; this.props = {}; }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  getSheets() { return this.sheets.slice(); }
  insertSheet(n) { const s = new Sheet(this, n); this.sheets.push(s); this.dirty = true; return s; }
  getSpreadsheetTimeZone() { return TZ; }
  toJSON() { return { sheets: this.sheets.map(s => ({ name: s.name, g: s.g })), props: this.props }; }
  load(j) { this.sheets = j.sheets.map(s => new Sheet(this, s.name, s.g)); this.props = j.props || {}; this.dirty = false; }
  save() { REAL_LS.setItem(WB_KEY, JSON.stringify(this.toJSON())); this.dirty = false; }
  reloadFromStorage() { const raw = REAL_LS.getItem(WB_KEY); if (raw) this.load(JSON.parse(raw)); return !!raw; }
}
const WB = new Workbook();

function chain() { const p = new Proxy(function () {}, { get: (t, k) => (k === 'then' ? undefined : p), apply: () => p }); return p; }
const cacheStore = {};
function makeRuntime(DateImpl) {
  return {
    SpreadsheetApp: { openById: () => WB, getActiveSpreadsheet: () => WB, flush() {} },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: k => (k === 'SHEET_ID' ? 'demo' : (WB.props[k] === undefined ? null : WB.props[k])),
      setProperty: (k, v) => { WB.props[k] = String(v); WB.dirty = true; },
      deleteProperty: k => { delete WB.props[k]; WB.dirty = true; },
      getProperties: () => Object.assign({}, WB.props) }) },
    CacheService: { getScriptCache: () => ({ get: k => (k in cacheStore ? cacheStore[k] : null), put: (k, v) => { cacheStore[k] = v; }, remove: k => { delete cacheStore[k]; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {}, hasLock: () => true }) },
    Utilities: {
      formatDate: (d, tz, f) => fmtDate(d, tz, f),
      computeDigest: (algo, v) => toSigned(sha256Bytes(typeof v === 'string' ? utf8(v) : Uint8Array.from(v, b => b & 255))),
      computeHmacSha256Signature: (v, k) => toSigned(hmacBytes(typeof k === 'string' ? utf8(k) : Uint8Array.from(k, b => b & 255), typeof v === 'string' ? utf8(v) : Uint8Array.from(v, b => b & 255))),
      DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' }, getUuid: () => crypto.randomUUID(), sleep() {}
    },
    ContentService: { MimeType: { JSON: 'JSON', TEXT: 'TEXT' }, createTextOutput: s => ({ content: String(s), setMimeType() { return this; }, getContent() { return this.content; } }) },
    Session: { getScriptTimeZone: () => TZ, getActiveUser: () => ({ getEmail: () => 'demo@example.com' }) },
    MailApp: { sendEmail: (...a) => { (window.__demoMail = window.__demoMail || []).push(a); }, getRemainingDailyQuota: () => 100 },
    ScriptApp: { newTrigger: () => chain(), getProjectTriggers: () => [], deleteTrigger() {} },
    Logger: { log: (...a) => console.debug('[demo]', ...a) },
    Date: DateImpl
  };
}
// A Date whose "now" can be pinned, so sample data can be stamped on past days
let PINNED_NOW = null;
class DemoDate extends Date { constructor(...a) { if (!a.length && PINNED_NOW) super(PINNED_NOW); else super(...a); } static now() { return PINNED_NOW || Date.now(); } }
function compileBackend(src) {
  const rt = makeRuntime(DemoDate);
  const names = Object.keys(rt);
  const body = src + '\n;return { doGet: typeof doGet === "function" ? doGet : null, doPost: typeof doPost === "function" ? doPost : null, getGarageConfig_: typeof getGarageConfig_ === "function" ? getGarageConfig_ : null };';
  return new Function(...names, body)(...names.map(n => rt[n]));
}
