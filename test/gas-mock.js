// จำลอง Google Apps Script services สำหรับรัน Code.gs ใน Node
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

function createEnv(opts = {}) {
  const clock = { t: Date.parse(opts.start || '2026-12-05T03:00:00Z') }; // 10:00 เวลาไทย
  const RealDate = Date;
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length === 0) super(clock.t); else super(...a); }
    static now() { return clock.t; }
  }
  const stats = { lockReleasesWithoutHold: 0, lockHeld: false };

  /* ---------- Sheets ---------- */
  const files = {};
  class Range {
    constructor(sh, r, c, nr, nc) {
      if (r < 1 || c < 1 || nr < 1 || nc < 1 || r + nr - 1 > sh._maxRows || c + nc - 1 > sh._maxCols)
        throw new Error(`Range out of bounds ${sh._name} r${r} c${c} nr${nr} nc${nc} max ${sh._maxRows}x${sh._maxCols}`);
      Object.assign(this, { sh, r, c, nr, nc });
    }
    getValues() {
      this.sh.calls = (this.sh.calls || 0) + 1;
      const out = [];
      for (let i = 0; i < this.nr; i++) {
        const row = [];
        for (let j = 0; j < this.nc; j++) { const v = this.sh._get(this.r + i, this.c + j); row.push(v === undefined ? '' : v); }
        out.push(row);
      }
      return out;
    }
    getValue() { return this.getValues()[0][0]; }
    setValues(vals) {
      if (vals.length !== this.nr || vals.some(r => r.length !== this.nc)) throw new Error('setValues size mismatch');
      for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh._set(this.r + i, this.c + j, vals[i][j]);
      return this;
    }
    setValue(v) { return this.setValues([[v]]); }
    setNumberFormat(f) {
      for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh._fmt.set((this.r + i) + ':' + (this.c + j), f);
      return this;
    }
    clearContent() {
      for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh._data.delete((this.r + i) + ':' + (this.c + j));
      return this;
    }
  }
  class Sheet {
    constructor(name) { this._name = name; this._data = new Map(); this._fmt = new Map(); this._maxRows = 1000; this._maxCols = 26; this.frozen = 0; this.reads = 0; }
    getName() { return this._name; }
    _get(r, c) { this.reads++; return this._data.get(r + ':' + c); }
    _set(r, c, v) {
      if (v === null || v === undefined) v = '';
      if (v instanceof RealDate || typeof v === 'number') { /* ค่าที่แปลงแล้ว */ }
      else if (typeof v === 'string' && v.startsWith("'")) v = v.slice(1); // Sheets ตัด ' นำหน้า
      else if (typeof v === 'string' && v.startsWith('=')) throw new Error('formula written: ' + v);
      else if (typeof v === 'string' && this._fmt.get(r + ':' + c) !== '@') {
        // ไม่ได้ตั้งเป็นข้อความ → Sheets แปลงตัวเลข/วันที่
        if (/^-?\d+(\.\d+)?$/.test(v)) v = Number(v);
        else if (/^\d{4}-\d{2}-\d{2}$/.test(v)) v = new RealDate(v + 'T00:00:00Z');
      }
      if (v === '') this._data.delete(r + ':' + c); else this._data.set(r + ':' + c, v);
    }
    getLastRow() { this.calls = (this.calls || 0) + 1; let m = 0; for (const k of this._data.keys()) { const r = +k.split(':')[0]; if (r > m) m = r; } return m; }
    getLastColumn() { let m = 0; for (const k of this._data.keys()) { const c = +k.split(':')[1]; if (c > m) m = c; } return m; }
    getMaxRows() { return this._maxRows; }
    getMaxColumns() { return this._maxCols; }
    getRange(r, c, nr = 1, nc = 1) { return new Range(this, r, c, nr, nc); }
    insertRowsAfter(after, n) {
      this._shift(after, n, true); this._maxRows += n;
    }
    insertColumnsAfter(after, n) { this._maxCols += n; }
    deleteRows(start, n) { this._shift(start - 1, -n, true, start); this._maxRows -= n; }
    _shift(after, n, rows, delStart) {
      const nd = new Map(), nf = new Map();
      const move = (map, out) => {
        for (const [k, v] of map) {
          let [r, c] = k.split(':').map(Number);
          if (n < 0) { if (r >= delStart && r < delStart - n) continue; if (r >= delStart - n) r += n; }
          else if (r > after) r += n;
          out.set(r + ':' + c, v);
        }
      };
      move(this._data, nd); move(this._fmt, nf); this._data = nd; this._fmt = nf;
      if (n > 0) { for (let i = 1; i <= n; i++) for (let c = 1; c <= this._maxCols; c++) { const f = this._fmt.get(after + ':' + c); if (f) this._fmt.set((after + i) + ':' + c, f); } }
    }
    appendRow(arr) {
      const r = this.getLastRow() + 1;
      if (r > this._maxRows) { this._maxRows = r; this.appendedBeyond = (this.appendedBeyond || 0) + 1; }
      arr.forEach((v, j) => {
        // appendRow แปลงค่าเหมือนพิมพ์เอง: "06" → 6, "2026-12-06" → วันที่ (เว้นแต่มี ' นำหน้า)
        if (typeof v === 'string' && !v.startsWith("'")) {
          if (/^-?\d+(\.\d+)?$/.test(v)) v = Number(v);
          else if (/^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$/.test(v)) v = new RealDate((v.length === 10 ? v + 'T00:00:00' : v.replace(' ', 'T')) + '+07:00');
        }
        this._set(r, j + 1, v);
      });
      this.appends = (this.appends || 0) + 1;
    }
    setFrozenRows(n) { this.frozen = n; }
    // ตัวช่วยทดสอบ
    rows() { const last = this.getLastRow(), lc = this.getLastColumn(); if (last < 1) return []; return this.getRange(1, 1, last, Math.max(lc, 1)).getValues(); }
  }
  class Spreadsheet {
    constructor(id, name) { this._id = id; this._name = name; this._sheets = [new Sheet('ชีต1')]; files[id] = this; }
    getId() { return this._id; }
    getName() { return this._name; }
    getSheetByName(n) { return this._sheets.find(s => s._name === n) || null; }
    insertSheet(n) { if (this.getSheetByName(n)) throw new Error('exists ' + n); const s = new Sheet(n); this._sheets.push(s); return s; }
    getSheets() { return this._sheets.slice(); }
  }
  const SSID = '1GDGH09TLaeiMGbo5GJq5rYaokP2R0-BupPWUBycBpwA';
  const main = new Spreadsheet(SSID, 'ฐานเก็บข้อมูล Reel Dec');
  let created = 0;
  const SpreadsheetApp = {
    openById(id) { if (!files[id]) throw new Error('not found ' + id); return files[id]; },
    getActiveSpreadsheet() { return main; },
    create(name) { created++; return new Spreadsheet('ARCH' + created, name); },
  };

  /* ---------- Utilities ---------- */
  const toSigned = buf => Array.from(buf, b => (b > 127 ? b - 256 : b));
  const fmtDate = (d, tz, fmt) => {
    if (tz !== 'Asia/Bangkok') throw new Error('tz ' + tz);
    const x = new RealDate(d.getTime() + 7 * 3600000);
    const p = n => String(n).padStart(2, '0');
    return fmt.replace('yyyy', x.getUTCFullYear()).replace('MM', p(x.getUTCMonth() + 1)).replace('dd', p(x.getUTCDate()))
      .replace('HH', p(x.getUTCHours())).replace('mm', p(x.getUTCMinutes())).replace('ss', p(x.getUTCSeconds()));
  };
  const Utilities = {
    DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
    computeDigest(alg, value) {
      const buf = typeof value === 'string' ? Buffer.from(value, 'utf8') : Buffer.from(value.map(b => (b + 256) % 256));
      return toSigned(crypto.createHash(alg).update(buf).digest());
    },
    formatDate: fmtDate,
    getUuid: () => crypto.randomUUID(),
    newBlob: s => ({ getBytes: () => toSigned(Buffer.from(String(s), 'utf8')) }),
  };

  /* ---------- Cache / Lock ---------- */
  const store = new Map();
  const cache = {
    get(k) { const e = store.get(k); if (!e) return null; if (e.exp < clock.t) { store.delete(k); return null; } return e.v; },
    put(k, v, ttl = 600) {
      if (k.length > 250) throw new Error('cache key too long');
      if (String(v).length > 100000) throw new Error('cache value too large');
      if (ttl > 21600) throw new Error('ttl too long');
      store.set(k, { v: String(v), exp: clock.t + ttl * 1000 });
    },
    putAll(m, ttl) { Object.keys(m).forEach(k => cache.put(k, m[k], ttl)); },
    getAll(keys) { const o = {}; keys.forEach(k => { const v = cache.get(k); if (v != null) o[k] = v; }); return o; },
    remove(k) { store.delete(k); },
  };
  const lock = {
    tryLock() { stats.lockHeld = true; return true; },
    waitLock() { stats.lockHeld = true; },
    releaseLock() { if (!stats.lockHeld) stats.lockReleasesWithoutHold++; stats.lockHeld = false; },
    hasLock() { return stats.lockHeld; },
  };

  /* ---------- อื่นๆ ---------- */
  const triggers = [];
  const ScriptApp = {
    getProjectTriggers: () => triggers.slice(),
    deleteTrigger: t => { const i = triggers.indexOf(t); if (i >= 0) triggers.splice(i, 1); },
    newTrigger(fn) {
      const t = { fn, getHandlerFunction: () => fn };
      const chain = { timeBased: () => chain, everyDays: () => chain, atHour: () => chain, nearMinute: () => chain, inTimezone: () => chain, create: () => { triggers.push(t); return t; } };
      return chain;
    },
  };
  const ContentService = {
    MimeType: { JSON: 'json' },
    createTextOutput(s) { return { _s: s, setMimeType() { return this; }, getContent() { return this._s; } }; },
  };
  const DriveApp = {
    getFileById: () => ({ getParents: () => ({ hasNext: () => false }), moveTo() {} }),
  };
  const lineCalls = [];
  const UrlFetchApp = {
    fetch(url, o) {
      lineCalls.push(url);
      if (url !== 'https://api.line.me/oauth2/v2.1/verify') throw new Error('unexpected fetch ' + url);
      const tok = String(o.payload.id_token); const p = tok.split(':');
      const resp = (code, obj) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify(obj) });
      if (tok === 'expired') return resp(400, { error: 'invalid_request', error_description: 'IdToken expired.' });
      if (p[0] !== 'tok') return resp(400, { error: 'invalid_request', error_description: 'Invalid IdToken.' });
      return resp(200, { iss: 'https://access.line.me', sub: p[1], aud: p[3] || o.payload.client_id, name: p[2] || 'LINE User' });
    },
  };
  const logs = [];
  const sandbox = {
    Date: FakeDate, Math, JSON, String, Number, Object, Array, Error, RegExp, Boolean, Buffer,
    SpreadsheetApp, Utilities, CacheService: { getScriptCache: () => cache }, LockService: { getScriptLock: () => lock },
    ScriptApp, ContentService, DriveApp, UrlFetchApp,
    console: { log: (...a) => logs.push(a.join(' ')), error: (...a) => logs.push('ERR ' + a.join(' ')) },
  };
  vm.createContext(sandbox);
  const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');
  vm.runInContext(code, sandbox, { filename: 'Code.gs' });

  const run = expr => vm.runInContext(expr, sandbox);
  function call(action, data = {}, token) {
    const body = JSON.stringify(Object.assign({ action, token }, data));
    sandbox.__e = { postData: { contents: body } };
    const out = run('doPost(__e)');
    return JSON.parse(out.getContent());
  }
  function setTime(iso) { clock.t = typeof iso === 'number' ? iso : Date.parse(iso); }
  function bkk(ymd, hm) { return setTime(ymd + 'T' + hm + ':00+07:00'); }
  return { call, run, setTime, bkk, clock, main, files, cache: store, stats, logs, triggers, sandbox, Sheet, lineCalls };
}

module.exports = { createEnv };
