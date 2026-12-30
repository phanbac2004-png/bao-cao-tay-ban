'use strict';
/**
 * Chạy NGUYÊN BẢN các file .gs của bản Google Apps Script trên Node (Vercel), thay các dịch vụ
 * Google bằng bản tương đương:
 *   SpreadsheetApp  -> MemBook (dữ liệu giữ trong bộ nhớ, lưu về Supabase sau mỗi lệnh)
 *   PropertiesService -> bảng app_props
 *   CacheService    -> không dùng (luôn trống: nhiều máy chủ chạy song song, cache riêng sẽ sai)
 *   LockService     -> khoá cả lệnh ghi bằng pg_advisory_xact_lock (xem call())
 *   Drive (đồng bộ Plan), UrlFetchApp (xuất Excel/PDF) -> xử lý trực tiếp trên Node
 * Nhờ vậy mọi logic (Tồn/WIP, nhận hàng, đơn khẩn, phân quyền…) giữ đúng như bản Google.
 */
process.env.TZ = 'Asia/Ho_Chi_Minh';

const vm = require('vm');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { PK, MemBook, MemSheet } = require('./sheets');
const { encodeRow, makeDecoder, decodeDeep } = require('./codec');
const exporters = require('./exporters');

const MAIN_ID = 'main';
const APPEND_ONLY = ['AuditLog'];
const DB_EPOCH_KEY = '__db_epoch';   // scripts/import.js đổi giá trị mỗi lần nạp lại toàn bộ database

function loadGasSource(gasDir) {
  return fs.readdirSync(gasDir).filter(f => f.endsWith('.gs')).sort()
    .map(f => '// ---- ' + f + ' ----\n' + fs.readFileSync(path.join(gasDir, f), 'utf8')).join('\n\n');
}

/** Utilities.formatDate theo mẫu Java SimpleDateFormat (các mẫu code đang dùng). */
// Múi giờ cố định (không đổi giờ mùa hè) -> tính thẳng bằng độ lệch, nhanh gấp hàng trăm lần Intl.
const FIXED_TZ = { 'Asia/Ho_Chi_Minh': 7, 'Asia/Saigon': 7, 'Asia/Bangkok': 7, 'GMT+7': 7, 'GMT+07:00': 7, 'Etc/GMT-7': 7, 'UTC': 0, 'GMT': 0, 'Etc/UTC': 0 };
const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const _fmtCache = new Map();
const pad2 = (n) => (n < 10 ? '0' : '') + n;
function dateParts(d, tz) {
  const zone = tz || 'Asia/Ho_Chi_Minh';
  const off = FIXED_TZ[zone];
  const ms = d.getTime();
  if (off !== undefined && !isNaN(ms)) {
    const s = new Date(ms + off * 3600000);
    return {
      year: String(s.getUTCFullYear()).padStart(4, '0'), month: pad2(s.getUTCMonth() + 1), day: pad2(s.getUTCDate()),
      hour: pad2(s.getUTCHours()), minute: pad2(s.getUTCMinutes()), second: pad2(s.getUTCSeconds()), weekday: WEEKDAYS[s.getUTCDay()]
    };
  }
  let f = _fmtCache.get(zone);
  if (!f) {
    f = new Intl.DateTimeFormat('en-GB', {
      timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23', weekday: 'short'
    });
    _fmtCache.set(zone, f);
  }
  const parts = {};
  f.formatToParts(d).forEach(p => { parts[p.type] = p.value; });
  return parts;
}
function formatDate(date, tz, pattern) {
  const d = new Date(date);
  const parts = dateParts(d, tz);
  return String(pattern).replace(/yyyy|yy|MM|dd|HH|mm|ss|EEE|'[^']*'/g, t => {
    switch (t) {
      case 'yyyy': return parts.year;
      case 'yy': return parts.year.slice(2);
      case 'MM': return parts.month;
      case 'dd': return parts.day;
      case 'HH': return parts.hour;
      case 'mm': return parts.minute;
      case 'ss': return parts.second;
      case 'EEE': return parts.weekday;
      default: return t.slice(1, -1);
    }
  });
}

class GasInstance {
  constructor(store, opts) {
    this.store = store;
    this.gasDir = opts.gasDir;
    this.log = opts.log || (() => {});
    this.contextExtras = opts.contextExtras;
    this.ready = null;
    this.maxRev = 0;
    this.book = new MemBook(MAIN_ID, 'Database');
    this.props = new Map();
    this.propsDirty = {};
    this.temp = new Map(); // id -> MemBook tạm (xuất file, file Plan upload)
    this.pendingPdf = new Map(); // base64 mã giữ chỗ -> bảng tạm cần đổi thành PDF
    this._queue = Promise.resolve();
    this._buildContext();
  }

  _buildContext() {
    const self = this;
    const temp = this.temp;
    const Utilities = {
      getUuid: () => crypto.randomUUID(),
      formatDate,
      base64Encode: (bytes) => Buffer.from(typeof bytes === 'string' ? Buffer.from(bytes, 'utf8') : bytes).toString('base64'),
      base64Decode: (s) => Array.from(Buffer.from(s, 'base64')),
      computeDigest: (algo, input) => Array.from(crypto.createHash('sha256').update(String(input), 'utf8').digest()).map(b => (b > 127 ? b - 256 : b)),
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      sleep: () => {}
    };
    const SpreadsheetApp = {
      create: (name) => {
        if (/ - Database$/.test(String(name))) return self.book;
        const id = 'tmp_' + crypto.randomUUID();
        const b = new MemBook(id, name, { temp: true });
        b.insertSheet('Sheet1');
        temp.set(id, b);
        return b;
      },
      openById: (id) => {
        if (temp.has(id)) return temp.get(id);
        if (id === MAIN_ID) return self.book;
        throw new Error('Không mở được file ' + id + ' (bản Vercel chỉ có database chính).');
      },
      flush: () => {}
    };
    const PropertiesService = {
      getScriptProperties: () => ({
        getProperty: (k) => (self.props.has(k) && self.props.get(k) !== null ? self.props.get(k) : null),
        getProperties: () => { const o = {}; self.props.forEach((v, k) => { if (v !== null) o[k] = v; }); return o; },
        setProperty: (k, v) => { self.props.set(k, String(v)); self.propsDirty[k] = String(v); },
        deleteProperty: (k) => { self.props.set(k, null); self.propsDirty[k] = null; }
      })
    };
    const nullCache = {
      get: () => null, getAll: () => ({}), put: () => {}, putAll: () => {}, remove: () => {}, removeAll: () => {}
    };
    const ctx = {
      console,
      Utilities, SpreadsheetApp, PropertiesService,
      CacheService: { getScriptCache: () => nullCache },
      LockService: { getScriptLock: () => ({ waitLock: () => {}, tryLock: () => true, releaseLock: () => {}, hasLock: () => true }) },
      Logger: { log: (...a) => self.log(a.map(String).join(' ')) },
      Session: { getScriptTimeZone: () => 'Asia/Ho_Chi_Minh' },
      // Đồng bộ Plan: trình duyệt đã đọc sẵn sheet "Plan" trong file Excel (xem shim), máy chủ chỉ
      // dựng lại thành 1 bảng tính tạm để code PlanSync.gs đọc như bản Google.
      Drive: {
        Files: {
          insert: (resource, blob) => {
            const id = 'tmp_' + crypto.randomUUID();
            const b = new MemBook(id, resource && resource.title, { temp: true });
            const plan = blob && blob.__plan;
            if (Array.isArray(plan) && plan.length) {
              const s = b.insertSheet('Plan');
              s.rows = [plan[0].slice()].concat(plan.slice(1).map(r => r.slice()));
            }
            temp.set(id, b);
            return { id };
          },
          remove: (id) => { temp.delete(id); },
          list: () => ({ files: [] })
        }
      },
      DriveApp: {
        getFileById: (id) => ({
          setTrashed: () => { temp.delete(id); },
          makeCopy: (name) => ({ getUrl: () => '(bản sao lưu: xem bảng app_rows trên Supabase)', getName: () => name })
        })
      },
      UrlFetchApp: { fetch: () => { throw new Error('UrlFetchApp không dùng trên bản Vercel.'); } },
      ScriptApp: { getOAuthToken: () => '' },
      HtmlService: {}
    };
    Object.assign(ctx, this.contextExtras || {});
    this.ctx = vm.createContext(ctx);
    vm.runInContext(loadGasSource(this.gasDir), this.ctx, { filename: 'gas-bundle.js' });
    this.CtxDate = vm.runInContext('Date', this.ctx);
    this.decode = makeDecoder(this.CtxDate);

    // Xuất Excel/PDF: code .gs tạo 1 bảng tính tạm rồi tải về dạng file — làm trực tiếp từ bảng tạm.
    // PDF tạo bất đồng bộ: trả tạm 1 mã giữ chỗ, call() thay bằng file thật sau khi hàm .gs chạy xong.
    this.ctx.fetchExportBytes_ = function (fileId, format) {
      const b = temp.get(fileId);
      if (!b) throw new Error('Không tìm thấy dữ liệu để xuất file.');
      if (format === 'pdf') {
        const marker = '__PDF_EXPORT__' + fileId;
        self.pendingPdf.set(Buffer.from(marker).toString('base64'), b);
        return { getBytes: () => Buffer.from(marker) };
      }
      const bytes = exporters.toXlsx(b);
      return { getBytes: () => bytes };
    };
    this.ctx.deleteTempFile_ = function (fileId) { temp.delete(fileId); };
    // Phiên bản dữ liệu cho "tự làm mới": dùng rev của cơ sở dữ liệu (đổi mỗi khi có ai ghi).
    this.ctx.getDataVersion_ = function () { return String(self.maxRev); };
  }

  // ---------------- Tải / đồng bộ dữ liệu ----------------
  _applyLoad(res, full) {
    const book = this.book;
    const dec = (row) => row.map(this.decode);
    res.sheets.sort((a, b) => a.ord - b.ord).forEach(s => {
      let sh = book.sheets.get(s.name);
      if (!sh) {
        sh = new MemSheet(book, s.name, [], []);
        book.sheets.set(s.name, sh);
        book.order.push(s.name);
      }
      sh.rows[0] = dec(s.headers || []);
    });
    res.rows.forEach(r => {
      const existing = book.pkIndex.get(r.pk);
      if (r.deleted) {
        if (existing) {
          const sh = book.sheets.get(r.sheet);
          const idx = sh ? sh.rows.indexOf(existing) : -1;
          if (idx > 0) sh.rows.splice(idx, 1);
          book.pkIndex.delete(r.pk);
        }
        return;
      }
      const values = dec(r.data);
      if (existing) {
        existing.length = 0;
        values.forEach(v => existing.push(v));
        return;
      }
      let sh = book.sheets.get(r.sheet);
      if (!sh) {
        sh = new MemSheet(book, r.sheet, [], []);
        book.sheets.set(r.sheet, sh);
        book.order.push(r.sheet);
      }
      values[PK] = r.pk;
      // Dòng mới hầu như luôn có pk lớn nhất -> thêm cuối; nếu không thì chèn đúng thứ tự pk.
      const rows = sh.rows;
      let at = rows.length;
      while (at > 1 && rows[at - 1][PK] && rows[at - 1][PK] > r.pk) at--;
      rows.splice(at, 0, values);
      book.pkIndex.set(r.pk, values);
    });
    res.props.forEach(p => this.props.set(p.key, p.value));
    this.maxRev = full ? res.maxRev : Math.max(this.maxRev, res.maxRev);
    if (full) {
      const ordOf = {};
      res.sheets.forEach(s => { ordOf[s.name] = s.ord; });
      book.order.sort((a, b) => (ordOf[a] || 0) - (ordOf[b] || 0));
    }
    book.sheets.forEach(s => s._reset());
  }

  async _ensureLoaded() {
    if (!this.ready) {
      this.ready = this.store.withLock(async tx => this._applyLoad(await tx.loadAll(), true))
        .catch(e => { this.ready = null; throw e; });
    }
    return this.ready;
  }

  /** Lệnh ghi tuần tự trong 1 máy chủ (code .gs đồng bộ; tránh 2 lệnh xen kẽ dữ liệu bộ nhớ). */
  _serial(task) {
    const run = this._queue.then(task, task);
    this._queue = run.then(() => {}, () => {});
    return run;
  }

  _resetGlobals() {
    const c = this.ctx;
    c._readMemo_ = null; c._dbCache_ = null; c._sheetObjs_ = {}; c._reportHeaderMemo_ = null;
    this.temp.clear();
    this.pendingPdf.clear();
  }

  _collect() {
    const changes = this.book.collectChanges(encodeRow);
    const props = this.propsDirty;
    const has = changes.sheets.length || changes.inserts.length || changes.updates.length || changes.deletes.length || Object.keys(props).length;
    return has ? { changes, props } : null;
  }

  _afterSaved(pending, pks) {
    this.book.markSaved(pending.changes.inserts, pks);
    this.propsDirty = {};
    // Sheet chỉ-ghi (Nhật ký): không giữ trong bộ nhớ, chỉ giữ dòng tiêu đề.
    APPEND_ONLY.forEach(n => {
      const sh = this.book.sheets.get(n);
      if (sh && sh.rows.length > 1) { sh.rows.slice(1).forEach(r => this.book.pkIndex.delete(r[PK])); sh.rows.length = 1; }
    });
  }

  _invoke(fn, args) {
    const f = this.ctx[fn];
    if (typeof f !== 'function') throw new Error('Không có lệnh ' + fn);
    this._resetGlobals();
    return f.apply(null, decodeDeep(args || [], this.CtxDate));
  }

  /**
   * Gọi 1 hàm .gs. lock=true (lệnh ghi): giữ khoá ghi toàn hệ thống trong cả lệnh — tương đương
   * LockService của bản Google — nên dữ liệu đọc ra luôn mới nhất và không ghi chồng nhau.
   */
  call(fn, args, opts) {
    const lock = !!(opts && opts.lock);
    return this._serial(async () => {
      await this._ensureLoaded();
      if (opts && opts.preload) await opts.preload(this);
      if (lock) {
        return this.store.withLock(async tx => {
          await this._sync(tx);
          let result, error;
          try { result = this._invoke(fn, args); } catch (e) { error = e; }
          await this._save(tx);
          if (error) throw error;
          return result;
        }).catch(e => { this._poisonIfNeeded(e); throw e; });
      }
      await this._sync(null);
      let result, error;
      try { result = this._invoke(fn, args); } catch (e) { error = e; }
      if (this._collect()) {
        // Lệnh đọc mà vẫn ghi (vd tự vá cấu trúc lần đầu): lưu trong khoá ghi.
        await this.store.withLock(tx => this._save(tx)).catch(e => { this._poisonIfNeeded(e); throw e; });
      }
      if (error) throw error;
      if (result && typeof result.base64 === 'string' && this.pendingPdf.has(result.base64)) {
        const buf = await exporters.toPdfAsync(this.pendingPdf.get(result.base64));
        result = Object.assign({}, result, { base64: buf.toString('base64') });
      }
      return result;
    });
  }

  async _save(tx) {
    const pending = this._collect();
    if (!pending) return;
    try {
      const pks = await tx.flush(pending.changes, pending.props);
      this._afterSaved(pending, pks);
    } catch (e) {
      e.__saveFailed = true;
      throw e;
    }
  }

  /**
   * Tải phần thay đổi. Nếu database vừa bị NẠP LẠI TOÀN BỘ (scripts/import.js đổi DB_EPOCH_KEY —
   * các dòng cũ bị xoá hẳn nên phần thay đổi không thấy) thì bỏ bộ nhớ, tải lại từ đầu.
   */
  async _sync(tx) {
    const d = tx ? await tx.delta(this.maxRev) : await this.store.delta(this.maxRev);
    const ep = d.props.find(p => p.key === DB_EPOCH_KEY);
    const cur = this.props.has(DB_EPOCH_KEY) ? this.props.get(DB_EPOCH_KEY) : null;
    if (ep && ep.value !== cur) {
      this._reloadAll();
      const full = tx ? await tx.loadAll() : await this.store.withLock(t => t.loadAll());
      this._applyLoad(full, true);
      this.ready = Promise.resolve();
      return;
    }
    this._applyLoad(d, false);
  }

  _poisonIfNeeded(e) {
    // Lưu thất bại: dữ liệu bộ nhớ có thể khác cơ sở dữ liệu -> lần sau tải lại từ đầu.
    if (e && e.__saveFailed) this._reloadAll();
  }
  _reloadAll() {
    this.book = new MemBook(MAIN_ID, 'Database');
    this.props = new Map();
    this.propsDirty = {};
    this.maxRev = 0;
    this.ready = null;
  }

  /** Nạp các dòng Nhật ký gần nhất (sheet chỉ-ghi) trước khi chạy listAuditLog. */
  async preloadAppendOnly(name, filter) {
    const sh = this.book.sheets.get(name);
    if (!sh) return;
    const header = sh.rows[0] || [];
    const colIdx = filter && filter.column ? header.indexOf(filter.column) : -1;
    const rows = await this.store.auditRows(name, { limit: 3000, colIdx, value: filter && filter.value });
    sh.rows.length = 1;
    rows.forEach(r => { const v = r.data.map(this.decode); v[PK] = r.pk; sh.rows.push(v); });
  }
}

module.exports = { GasInstance, formatDate, loadGasSource, APPEND_ONLY, MAIN_ID, DB_EPOCH_KEY };
