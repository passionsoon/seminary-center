// Apps Script 기능을 Cloudflare Durable Object(SQLite) 위에서 흉내 냄
import { createHash, randomUUID } from 'node:crypto';

const CH = 1500;                       // 시트를 행 1500개씩 묶어 저장
const enc = v => JSON.stringify(v, function (k, x) { const o = this[k]; return o instanceof Date ? { $d: o.getTime() } : x; });
const dec = s => JSON.parse(s, (k, x) => (x && typeof x === 'object' && '$d' in x && Object.keys(x).length === 1 ? new Date(x.$d) : x));
const pad2 = n => String(n).padStart(2, '0');
const KST = 9 * 3600e3;

// Sheets가 setValues 때 하는 자동 변환(날짜·숫자·' 접두)
export function parseInput(v) {
  if (typeof v !== 'string') return v;
  if (v.startsWith("'")) return v.slice(1);
  let m = v.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)) - KST);
  if (/^-?\d+(\.\d+)?$/.test(v) && !/^0\d/.test(v) && v.length < 16) return Number(v);
  return v;
}
const cp = v => (v instanceof Date ? new Date(v.getTime()) : v);

class Sheet {
  constructor(store, name, meta, data) { this.store = store; this.name = name; this.ncols = meta.ncols; this.nrows = meta.nrows; this.data = data; this.dirty = new Set(); this.all = false; }
  _row(i) { let r = this.data[i]; if (!r) { r = this.data[i] = Array(this.ncols).fill(''); } else if (r.length < this.ncols) { while (r.length < this.ncols) r.push(''); } return r; }
  _touch(r0, n) { for (let c = Math.floor(r0 / CH); c <= Math.floor((r0 + n - 1) / CH); c++) this.dirty.add(c); this.store.dirty.add(this); }
  _struct() { this.all = true; this.store.dirty.add(this); }
  getName() { return this.name; }
  getSheetName() { return this.name; }
  getMaxRows() { return this.nrows; }
  getMaxColumns() { return this.ncols; }
  getLastRow() { for (let i = this.data.length - 1; i >= 0; i--) { const r = this.data[i]; if (r && r.some(v => v !== '' && v !== null && v !== undefined)) return i + 1; } return 0; }
  getLastColumn() { let m = 0; for (const r of this.data) if (r) for (let j = r.length - 1; j >= m; j--) if (r[j] !== '' && r[j] !== null && r[j] !== undefined) { m = j + 1; break; } return m; }
  insertRowsAfter(after, n) { this.data.splice(after, 0, ...Array.from({ length: n }, () => Array(this.ncols).fill(''))); this.nrows += n; this._struct(); return this; }
  insertRowsBefore(before, n) { return this.insertRowsAfter(before - 1, n); }
  insertColumnsAfter(c, n) { this.data.forEach(r => r && r.splice(c, 0, ...Array(n).fill(''))); this.ncols += n; this._struct(); return this; }
  insertColumnsBefore(c, n) { return this.insertColumnsAfter(c - 1, n); }
  deleteRows(r, k) { this.data.splice(r - 1, k); this.nrows = Math.max(1, this.nrows - k); this._struct(); }
  deleteRow(r) { this.deleteRows(r, 1); }
  appendRow(vals) { const n = this.getLastRow(); if (n >= this.nrows) this.nrows = n + 1; if (vals.length > this.ncols) this.ncols = vals.length; const row = this._row(n); vals.forEach((v, j) => { row[j] = parseInput(v); }); this._touch(n, 1); return this; }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  setFrozenRows() { return this; } setFrozenColumns() { return this; } setColumnWidth() { return this; } autoResizeColumns() { return this; } hideSheet() { return this; } setTabColor() { return this; }
  getRange(r, c, nr = 1, nc = 1) {
    const sh = this;
    if (typeof r === 'string') {
      const a1 = r.match(/^([A-Z]+)(\d+)?(?::([A-Z]+)(\d+)?)?$/); if (!a1) throw new Error('A1 표기 미지원: ' + r);
      const col = s => s.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
      c = col(a1[1]); const r1 = a1[2] ? +a1[2] : 1, c2 = a1[3] ? col(a1[3]) : c, r2 = a1[4] ? +a1[4] : (a1[3] ? sh.nrows : r1);
      r = r1; nr = r2 - r1 + 1; nc = c2 - c + 1;
    }
    if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error(`범위 오류 ${sh.name} ${r},${c},${nr},${nc}`);
    if (r + nr - 1 > sh.nrows) throw new Error(`범위가 시트 밖 ${sh.name} 행 ${r + nr - 1} > ${sh.nrows}`);
    if (c + nc - 1 > sh.ncols) throw new Error(`범위가 시트 밖 ${sh.name} 열 ${c + nc - 1} > ${sh.ncols}`);
    const get = f => { const out = []; for (let i = 0; i < nr; i++) { const row = sh.data[r - 1 + i], o = []; for (let j = 0; j < nc; j++) { const v = row ? row[c - 1 + j] : ''; o.push(f(v === undefined || v === null ? '' : v)); } out.push(o); } return out; };
    const rg = {
      getValues: () => get(cp), getDisplayValues: () => get(v => String(v)), getValue: () => get(cp)[0][0],
      setValue(v) { sh._row(r - 1)[c - 1] = parseInput(v); sh._touch(r - 1, 1); return rg; },
      setValues(vals) {
        if (vals.length !== nr || vals.some(x => x.length !== nc)) throw new Error('setValues 크기가 맞지 않아요');
        vals.forEach((row, i) => { const t = sh._row(r - 1 + i); row.forEach((v, j) => { t[c - 1 + j] = parseInput(v); }); }); sh._touch(r - 1, nr); return rg;
      },
      clearContent() { for (let i = 0; i < nr; i++) { const t = sh._row(r - 1 + i); for (let j = 0; j < nc; j++) t[c - 1 + j] = ''; } sh._touch(r - 1, nr); return rg; },
      getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc,
      setFontWeight() { return rg; }, setFontWeights() { return rg; }, setNumberFormat() { return rg; }, setBackground() { return rg; }, setDataValidation() { return rg; }, setHorizontalAlignment() { return rg; }, setWrap() { return rg; }
    };
    rg.clear = rg.clearContent;
    return rg;
  }
}

export class Store {
  constructor(sql) {
    this.sql = sql; this.sheets = new Map(); this.dirty = new Set(); this.props = null;
    sql.exec(`CREATE TABLE IF NOT EXISTS sheet_meta (name TEXT PRIMARY KEY, nrows INTEGER, ncols INTEGER, ord INTEGER)`);
    sql.exec(`CREATE TABLE IF NOT EXISTS sheet_chunk (name TEXT, idx INTEGER, data TEXT, PRIMARY KEY(name, idx))`);
    sql.exec(`CREATE TABLE IF NOT EXISTS props (k TEXT PRIMARY KEY, v TEXT)`);
    sql.exec(`CREATE TABLE IF NOT EXISTS files (id TEXT PRIMARY KEY, name TEXT, type TEXT, folder TEXT, created INTEGER, data BLOB)`);
  }
  sheetNames() { return [...this.sql.exec('SELECT name FROM sheet_meta ORDER BY ord, name')].map(r => r.name); }
  sheet(name) {
    if (this.sheets.has(name)) return this.sheets.get(name);
    const m = [...this.sql.exec('SELECT nrows, ncols FROM sheet_meta WHERE name = ?', name)][0];
    if (!m) return null;
    const data = [];
    for (const ch of this.sql.exec('SELECT idx, data FROM sheet_chunk WHERE name = ? ORDER BY idx', name)) { const rows = dec(ch.data); rows.forEach((row, i) => { if (row && row.length) data[ch.idx * CH + i] = row; }); }
    const sh = new Sheet(this, name, m, data); this.sheets.set(name, sh); return sh;
  }
  insertSheet(name, nrows = 1000, ncols = 26) {
    const ord = ([...this.sql.exec('SELECT MAX(ord) AS o FROM sheet_meta')][0] || {}).o || 0;
    this.sql.exec('INSERT OR REPLACE INTO sheet_meta (name, nrows, ncols, ord) VALUES (?, ?, ?, ?)', name, nrows, ncols, ord + 1);
    this.sheets.delete(name); return this.sheet(name);
  }
  /** 바뀐 시트의 바뀐 묶음만 저장 */
  flush() {
    for (const sh of this.dirty) {
      this.sql.exec('UPDATE sheet_meta SET nrows = ?, ncols = ? WHERE name = ?', sh.nrows, sh.ncols, sh.name);
      const last = sh.getLastRow(), nch = Math.ceil(last / CH);
      const chunks = sh.all ? [...Array(nch).keys()] : [...sh.dirty].filter(c => c < nch);
      if (sh.all) this.sql.exec('DELETE FROM sheet_chunk WHERE name = ?', sh.name); else this.sql.exec('DELETE FROM sheet_chunk WHERE name = ? AND idx >= ?', sh.name, nch);
      for (const c of chunks) {
        const rows = []; for (let i = c * CH; i < Math.min(last, (c + 1) * CH); i++) { const r = sh.data[i]; if (!r) { rows.push([]); continue; } let e = r.length; while (e > 0 && (r[e - 1] === '' || r[e - 1] === null || r[e - 1] === undefined)) e--; rows.push(r.slice(0, e)); }
        this.sql.exec('INSERT OR REPLACE INTO sheet_chunk (name, idx, data) VALUES (?, ?, ?)', sh.name, c, enc(rows));
      }
      sh.dirty.clear(); sh.all = false;
    }
    this.dirty.clear();
  }
  loadProps() { if (!this.props) { this.props = new Map(); for (const r of this.sql.exec('SELECT k, v FROM props')) this.props.set(r.k, r.v); } return this.props; }
  /** 처음 한 번: 구글 시트에서 보낸 전체 데이터 넣기 */
  importAll(dump) {
    this.sql.exec('DELETE FROM sheet_meta'); this.sql.exec('DELETE FROM sheet_chunk'); this.sql.exec('DELETE FROM props'); this.sql.exec('DELETE FROM files');
    this.sheets.clear(); this.dirty.clear(); this.props = null;
    dump.sheets.forEach((s, i) => {
      const vals = s.values.map(r => r.map(v => (v && typeof v === 'object' && '$d' in v ? new Date(v.$d) : v)));
      this.sql.exec('INSERT INTO sheet_meta (name, nrows, ncols, ord) VALUES (?, ?, ?, ?)', s.name, Math.max(s.nrows || 0, vals.length, 1), Math.max(s.ncols || 0, vals.reduce((m, r) => Math.max(m, r.length), 0), 1), i);
      const sh = this.sheet(s.name); vals.forEach((r, k) => { sh.data[k] = r.slice(); }); sh._struct();
    });
    Object.keys(dump.props || {}).forEach(k => this.sql.exec('INSERT OR REPLACE INTO props (k, v) VALUES (?, ?)', k, String(dump.props[k])));
    (dump.files || []).forEach(f => this.sql.exec('INSERT OR REPLACE INTO files (id, name, type, folder, created, data) VALUES (?, ?, ?, ?, ?, ?)', f.id, f.name || '', f.type || 'image/jpeg', f.folder || '', f.created || Date.now(), Uint8Array.from(atob(f.data), ch => ch.charCodeAt(0))));
    this.flush();
  }
  exportAll() {
    const sheets = this.sheetNames().map(n => { const sh = this.sheet(n), last = sh.getLastRow(); const values = []; for (let i = 0; i < last; i++) { const r = sh.data[i] || []; values.push(r.map(v => (v instanceof Date ? { $d: v.getTime() } : v))); } return { name: n, nrows: sh.nrows, ncols: sh.ncols, values }; });
    return { at: Date.now(), sheets };
  }
}

export function makeGas(store, ctx) {
  const props = store.loadProps();
  const P = {
    getProperty: k => (props.has(k) ? props.get(k) : null),
    setProperty: (k, v) => { props.set(k, String(v)); store.sql.exec('INSERT OR REPLACE INTO props (k, v) VALUES (?, ?)', k, String(v)); return P; },
    setProperties: o => { Object.keys(o).forEach(k => P.setProperty(k, o[k])); return P; },
    deleteProperty: k => { props.delete(k); store.sql.exec('DELETE FROM props WHERE k = ?', k); return P; },
    getProperties: () => Object.fromEntries(props), getKeys: () => [...props.keys()]
  };
  const cache = ctx.cache;   // DO 메모리 (잠들면 비워짐 — 캐시라 괜찮음)
  const now = () => Date.now();
  const C = {
    get: k => { const e = cache.get(k); if (!e) return null; if (e.x < now()) { cache.delete(k); return null; } return e.v; },
    put: (k, v, ttl) => { cache.set(k, { v: String(v), x: now() + (ttl || 600) * 1000 }); },
    getAll: ks => { const o = {}; ks.forEach(k => { const v = C.get(k); if (v !== null) o[k] = v; }); return o; },
    putAll: (m, ttl) => Object.keys(m).forEach(k => C.put(k, m[k], ttl)),
    remove: k => { cache.delete(k); }, removeAll: ks => ks.forEach(k => cache.delete(k))
  };
  const lock = { waitLock() { }, tryLock() { return true; }, releaseLock() { }, hasLock() { return true; } };
  const ss = {
    getId: () => 'cloudflare', getName: () => '신학부 데이터센터', getUrl: () => '', getSpreadsheetTimeZone: () => 'Asia/Seoul',
    getSheetByName: n => store.sheet(n), insertSheet: n => store.insertSheet(n), getSheets: () => store.sheetNames().map(n => store.sheet(n))
  };
  const fmtDate = (d, tz, p) => {
    const k = new Date(new Date(d).getTime() + (tz === 'UTC' || tz === 'GMT' ? 0 : KST)), W = ['일', '월', '화', '수', '목', '금', '토'];
    return p.replace(/yyyy|yy|MM|M|dd|d|HH|H|mm|ss|E/g, t => ({ yyyy: k.getUTCFullYear(), yy: String(k.getUTCFullYear()).slice(2), MM: pad2(k.getUTCMonth() + 1), M: k.getUTCMonth() + 1, dd: pad2(k.getUTCDate()), d: k.getUTCDate(), HH: pad2(k.getUTCHours()), H: k.getUTCHours(), mm: pad2(k.getUTCMinutes()), ss: pad2(k.getUTCSeconds()), E: W[k.getUTCDay()] }[t]));
  };
  const toBytes = s => (s instanceof Uint8Array ? s : new TextEncoder().encode(String(s)));
  const b64 = bytes => { let s = ''; const b = toBytes(bytes); for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); };
  const blob = (bytes, type, name) => { const o = { bytes, type, name, getBytes: () => o.bytes, getContentType: () => o.type, getName: () => o.name, setName: n => { o.name = n; return o; }, getDataAsString: () => new TextDecoder().decode(o.bytes) }; return o; };
  const Utilities = {
    DigestAlgorithm: { SHA_256: 'sha256', MD5: 'md5' }, Charset: { UTF_8: 'utf8' },
    computeDigest: (alg, str) => Array.from(createHash(alg === 'md5' ? 'md5' : 'sha256').update(String(str), 'utf8').digest()).map(b => (b > 127 ? b - 256 : b)),
    getUuid: () => randomUUID(),
    formatDate: fmtDate,
    parseDate: (str, tz, p) => { const m = String(str).match(/(\d+)-(\d+)-(\d+)(?:[ T](\d+):(\d+)(?::(\d+))?)?/); if (!m) return null; const off = tz === 'UTC' ? 0 : KST; return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)) - off); },
    base64Encode: b64, base64EncodeWebSafe: b => b64(b).replace(/\+/g, '-').replace(/\//g, '_'),
    base64Decode: s => Array.from(Uint8Array.from(atob(String(s)), ch => ch.charCodeAt(0))),
    newBlob: (data, type, name) => blob(toBytes(data), type || 'application/octet-stream', name || ''),
    sleep: () => { }
  };
  const UrlFetchApp = {
    async fetch(url, o) {
      o = o || {}; const init = { method: (o.method || 'get').toUpperCase(), headers: Object.assign({}, o.headers || {}) };
      if (o.payload !== undefined && init.method !== 'GET') {
        if (typeof o.payload === 'string') { init.body = o.payload; if (o.contentType) init.headers['Content-Type'] = o.contentType; }
        else { init.body = new URLSearchParams(Object.entries(o.payload).map(([k, v]) => [k, String(v)])).toString(); init.headers['Content-Type'] = 'application/x-www-form-urlencoded'; }
      }
      ctx.sub = (ctx.sub || 0) + 1; if (ctx.sub > 45) throw new Error('한 번에 너무 많은 외부 요청');
      const r = await fetch(url, init), buf = new Uint8Array(await r.arrayBuffer()), type = r.headers.get('content-type') || '';
      if (!o.muteHttpExceptions && r.status >= 400) throw new Error('요청 실패 ' + r.status);
      return { getResponseCode: () => r.status, getContentText: () => new TextDecoder().decode(buf), getBlob: () => blob(buf, type, ''), getAllHeaders: () => Object.fromEntries(r.headers) };
    }
  };
  const fileObj = row => ({
    getId: () => row.id, getName: () => row.name, getDateCreated: () => new Date(row.created),
    getBlob: () => { const d = [...store.sql.exec('SELECT data, type, name FROM files WHERE id = ?', row.id)][0]; if (!d) throw new Error('파일이 없어요'); return blob(new Uint8Array(d.data), d.type, d.name); },
    setTrashed: t => { if (t) store.sql.exec('DELETE FROM files WHERE id = ?', row.id); }, makeCopy: n => fileObj({ id: row.id, name: n, created: Date.now() })
  });
  const folder = name => ({
    getName: () => name, getId: () => 'folder:' + name,
    createFile: b => { const id = 'cf_' + randomUUID().replace(/-/g, ''); store.sql.exec('INSERT INTO files (id, name, type, folder, created, data) VALUES (?, ?, ?, ?, ?, ?)', id, b.name || '', b.type || 'application/octet-stream', name, Date.now(), b.bytes); return fileObj({ id, name: b.name, created: Date.now() }); },
    getFiles: () => { const rows = [...store.sql.exec('SELECT id, name, created FROM files WHERE folder = ?', name)]; let i = 0; return { hasNext: () => i < rows.length, next: () => fileObj(rows[i++]) }; }
  });
  const DriveApp = {
    getFoldersByName: n => { let used = false; return { hasNext: () => !used, next: () => { used = true; return folder(n); } }; },
    createFolder: n => folder(n),
    getFileById: id => { const r = [...store.sql.exec('SELECT id, name, created FROM files WHERE id = ?', String(id))][0]; if (!r) throw new Error('파일을 찾지 못했어요: ' + id); return fileObj(r); }
  };
  const TRIG = ['dailyJob', 'tgPoll'].map(h => ({ getHandlerFunction: () => h, getUniqueId: () => h }));
  const builder = () => { const b = { timeBased: () => b, everyDays: () => b, everyHours: () => b, everyMinutes: () => b, atHour: () => b, nearMinute: () => b, inTimezone: () => b, onWeekDay: () => b, create: () => b }; return b; };
  const ScriptApp = { getProjectTriggers: () => TRIG.slice(), deleteTrigger: () => { }, newTrigger: () => builder(), getOAuthToken: () => '', getService: () => ({ getUrl: () => ctx.url || '' }) };
  const out = (text, html) => { const o = { text: String(text), html: !!html, mime: 'text/plain', setMimeType(m) { o.mime = m; return o; }, setXFrameOptionsMode() { return o; }, setTitle() { return o; }, addMetaTag() { return o; }, getContent: () => o.text }; return o; };
  return {
    SpreadsheetApp: { getActive: () => ss, getActiveSpreadsheet: () => ss, flush() { }, getUi: () => { throw new Error('시트 메뉴는 Cloudflare에서 쓰지 않아요'); } },
    PropertiesService: { getScriptProperties: () => P, getUserProperties: () => P, getDocumentProperties: () => P },
    CacheService: { getScriptCache: () => C, getUserCache: () => C, getDocumentCache: () => C },
    LockService: { getScriptLock: () => lock, getUserLock: () => lock, getDocumentLock: () => lock },
    ContentService: { MimeType: { JSON: 'application/json', TEXT: 'text/plain' }, createTextOutput: t => out(t) },
    HtmlService: { createHtmlOutput: h => out(h, true), XFrameOptionsMode: { ALLOWALL: 1 } },
    Utilities, UrlFetchApp, ScriptApp, DriveApp, Logger: { log: (...a) => console.log(...a) }
  };
}
