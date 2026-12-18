'use strict';
/* يحاكي خدمات Google Apps Script (SpreadsheetApp / CacheService ...) على الجهاز نفسه،
   عشان Code.gs يشتغل زي ما هو من غير تعديل. البيانات بتتخزن في ملف JSON واحد. */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

function replacer(k, v) {
  const raw = this[k];
  if (raw instanceof Date) return isNaN(raw) ? null : { $d: raw.toISOString() };
  return v;
}
function reviver(k, v) {
  return v && typeof v === 'object' && typeof v.$d === 'string' ? new Date(v.$d) : v;
}
const empty = v => v === '' || v === null || v === undefined;
const clone = v => (v instanceof Date ? new Date(v) : v);
const norm = v => (v === undefined || v === null ? '' : (typeof v === 'object' && !(v instanceof Date) ? String(v) : clone(v)));

/* ---------------- التخزين ---------------- */
function createStore(file) {
  const store = { file, dirty: false, data: { meta: { id: '' }, sheets: {}, props: {} } };
  if (fs.existsSync(file)) {
    try {
      store.data = JSON.parse(fs.readFileSync(file, 'utf8'), reviver);
    } catch (e) {
      throw new Error('ملف البيانات تالف أو غير مقروء: ' + file + '\n(' + e.message + ')');
    }
    store.data.meta = store.data.meta || {};
    store.data.sheets = store.data.sheets || {};
    store.data.props = store.data.props || {};
  }
  if (!store.data.meta.id) { store.data.meta.id = 'local-' + crypto.randomUUID(); store.dirty = true; }
  store.save = function () {
    if (!store.dirty) return;
    const tmp = file + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(store.data, replacer));
    fs.renameSync(tmp, file);
    store.dirty = false;
  };
  store.replaceAll = function (sheets, licenseId) {
    store.data.sheets = sheets;
    if (licenseId) store.data.meta.id = String(licenseId);
    store.dirty = true; store.save();
  };
  return store;
}

/* ---------------- Sheets ---------------- */
class Range {
  constructor(sh, r, c, nr, nc) {
    if (!(r >= 1) || !(c >= 1) || !(nr >= 1) || !(nc >= 1)) throw new Error('Range invalid: ' + [r, c, nr, nc]);
    this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; this.text = false;
  }
  getValues() {
    const rows = this.sh.rows, out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = rows[this.r - 1 + i] || [], o = [];
      for (let j = 0; j < this.nc; j++) { const v = row[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : clone(v)); }
      out.push(o);
    }
    return out;
  }
  getDisplayValues() { return this.getValues().map(r => r.map(v => (v instanceof Date ? v.toISOString() : String(v)))); }
  getValue() { return this.getValues()[0][0]; }
  _put(i, j, v) {
    const rows = this.sh.rows, ri = this.r - 1 + i, ci = this.c - 1 + j;
    while (rows.length <= ri) rows.push([]);
    const row = rows[ri];
    while (row.length < ci) row.push('');
    row[ci] = this.text ? (empty(v) ? '' : String(v)) : norm(v);
    this.sh.store.dirty = true;
  }
  setValues(vals) {
    if (!Array.isArray(vals) || vals.length !== this.nr || !Array.isArray(vals[0]) || vals[0].length !== this.nc)
      throw new Error('The number of rows/columns in the data does not match the range.');
    for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this._put(i, j, vals[i][j]);
    return this;
  }
  setValue(v) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this._put(i, j, v); return this; }
  setNumberFormat(f) { if (f === '@') this.text = true; return this; }
  clearContents() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this._put(i, j, ''); return this; }
  getRow() { return this.r; } getColumn() { return this.c; }
  getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
}

class Sheet {
  constructor(store, name) { this.store = store; this.name = name; }
  get rows() { return this.store.data.sheets[this.name]; }
  getName() { return this.name; }
  getLastRow() { const r = this.rows; for (let i = r.length - 1; i >= 0; i--) if (r[i].some(v => !empty(v))) return i + 1; return 0; }
  getLastColumn() {
    let m = 0;
    for (const row of this.rows) for (let j = row.length - 1; j >= m; j--) if (!empty(row[j])) { m = j + 1; break; }
    return m;
  }
  getRange(r, c, nr, nc) {
    if (typeof r !== 'number') throw new Error('A1 notation not supported');
    return new Range(this, r, c || 1, nr || 1, nc || 1);
  }
  getDataRange() { return new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  appendRow(arr) {
    const at = this.getLastRow();
    const rows = this.rows;
    while (rows.length < at) rows.push([]);
    rows[at] = arr.map(norm);
    this.store.dirty = true;
    return this;
  }
  deleteRow(n) {
    if (!(n >= 1)) throw new Error('deleteRow: invalid row');
    if (n <= this.rows.length) this.rows.splice(n - 1, 1);
    this.store.dirty = true; return this;
  }
  clearContents() { this.rows.length = 0; this.store.dirty = true; return this; }
  setFrozenRows() { return this; }
}

function createSpreadsheet(store) {
  const sheetObj = n => new Sheet(store, n);
  return {
    getId: () => store.data.meta.id,
    getName: () => 'RJ SOFT',
    getUrl: () => '',
    getSheetByName: n => (Object.prototype.hasOwnProperty.call(store.data.sheets, n) ? sheetObj(n) : null),
    insertSheet(n) {
      if (store.data.sheets[n]) throw new Error('A sheet with the name "' + n + '" already exists.');
      store.data.sheets[n] = []; store.dirty = true; return sheetObj(n);
    },
    getSheets: () => Object.keys(store.data.sheets).map(sheetObj)
  };
}

/* ---------------- باقي الخدمات ---------------- */
function formatDate(d, tz, fmt) {
  d = new Date(d);
  const parts = new Intl.DateTimeFormat('en-GB', {
    timeZone: tz || 'Africa/Cairo', hourCycle: 'h23',
    year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit'
  }).formatToParts(d);
  const m = {}; parts.forEach(p => { m[p.type] = p.value; });
  const map = { yyyy: m.year, MM: m.month, dd: m.day, HH: m.hour, mm: m.minute, ss: m.second };
  return String(fmt).replace(/yyyy|MM|dd|HH|mm|ss/g, t => map[t]);
}
const toSigned = buf => Array.from(buf, b => (b > 127 ? b - 256 : b));
const toBuf = bytes => Buffer.from(Array.from(bytes, b => b & 255));

function buildEnv(store, imgDir) {
  const ss = createSpreadsheet(store);
  const cacheMap = new Map();
  const folder = {
    getId: () => 'local-images', getName: () => 'RJ Store Images',
    createFile(blob) {
      fs.mkdirSync(imgDir, { recursive: true });
      const name = path.basename(String(blob.name));
      fs.writeFileSync(path.join(imgDir, name), toBuf(blob.bytes));
      return { getId: () => name, setSharing() {} };
    }
  };
  const chain = new Proxy(function () {}, { get: () => chain, apply: () => chain });
  return {
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush: () => store.save() },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {}, tryLock: () => true, hasLock: () => true }) },
    CacheService: {
      getScriptCache: () => ({
        get(k) { const e = cacheMap.get(k); if (!e) return null; if (e.exp < Date.now()) { cacheMap.delete(k); return null; } return e.v; },
        put(k, v, sec) { cacheMap.set(k, { v: String(v), exp: Date.now() + (sec || 600) * 1000 }); },
        remove(k) { cacheMap.delete(k); }
      })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in store.data.props ? store.data.props[k] : null),
        setProperty(k, v) { store.data.props[k] = String(v); store.dirty = true; },
        deleteProperty(k) { delete store.data.props[k]; store.dirty = true; }
      })
    },
    DriveApp: {
      Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' }, Permission: { VIEW: 'VIEW' },
      getFolderById: () => folder,
      getFoldersByName: () => ({ hasNext: () => true, next: () => folder }),
      createFolder: () => folder
    },
    HtmlService: chain,
    Utilities: {
      formatDate,
      DigestAlgorithm: { SHA_256: 'sha256', MD5: 'md5', SHA_1: 'sha1' },
      Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, v) => toSigned(crypto.createHash(alg).update(typeof v === 'string' ? Buffer.from(v, 'utf8') : toBuf(v)).digest()),
      getUuid: () => crypto.randomUUID(),
      base64Decode: s => toSigned(Buffer.from(String(s), 'base64')),
      newBlob: (bytes, mime, name) => ({ bytes, mime, name, getBytes: () => bytes })
    },
    Session: { getScriptTimeZone: () => 'Africa/Cairo', getActiveUser: () => ({ getEmail: () => '' }) },
    ScriptApp: { getService: () => ({ getUrl: () => '' }) },
    Logger: { log() {} }
  };
}

/* ---------------- تحميل Code.gs ---------------- */
function loadGas(codePath, { store, imgDir }) {
  let src = fs.readFileSync(codePath, 'utf8').replace(/^\uFEFF/, '');
  // الصور بتتحفظ على الجهاز بدل Google Drive
  src = src.replace("'https://drive.google.com/thumbnail?id='+id+'&sz=w900'", () => "'rjimg://img/'+id");
  const names = [...new Set([...src.matchAll(/^function\s+(\w+)/gm)].map(m => m[1]))];
  const env = buildEnv(store, imgDir);
  const keys = Object.keys(env);
  const factory = new Function(...keys, src + '\n;return {' + names.map(n => n + ':' + n).join(',') + ',__HEADERS:HEADERS};');
  const api = factory(...keys.map(k => env[k]));
  const callable = new Set(names.filter(n => !n.endsWith('_') && n !== 'doGet'));
  return {
    headers: api.__HEADERS,
    call(fn, args) {
      if (!callable.has(fn)) throw new Error('الدالة غير موجودة: ' + fn);
      try {
        const out = api[fn](...(args || []));
        return out === undefined ? null : JSON.parse(JSON.stringify(out));
      } finally { store.save(); }
    },
    importSheets(aoaBySheet) {
      const known = Object.keys(api.__HEADERS), sheets = {}, done = [];
      for (const n of known) {
        if (!aoaBySheet[n]) continue;
        sheets[n] = aoaBySheet[n].map(r => r.map(v => (v === undefined || v === null ? '' : v)));
        done.push(n);
      }
      if (!done.length) throw new Error('الملف مش فيه شيتات النظام (Products / Sales / Users ...). تأكد إنه نسخة من الشيت بتاع النظام.');
      let licId = '';
      (sheets.Settings || []).forEach(r => { if (String(r[0]) === 'LICENSE_SPREADSHEET_ID' && r[1]) licId = r[1]; });
      store.replaceAll(sheets, licId);
      return done;
    }
  };
}

module.exports = { createStore, loadGas };
