'use strict';
/**
 * Lưu trữ dữ liệu: PgStore (Supabase/Postgres, chạy thật) và MemStore (trong bộ nhớ, cho test).
 * Cùng giao diện:
 *   loadAll()                -> { sheets, rows, props, maxRev }   (bỏ qua dòng của sheet chỉ-ghi như AuditLog)
 *   delta(sinceRev)          -> { sheets, rows (kèm deleted), props, maxRev }
 *   withLock(fn)             -> chạy fn(tx) trong 1 giao dịch giữ khoá ghi toàn hệ thống
 *   tx.delta / tx.flush(changes, propsChanges) -> pks của các dòng mới (đúng thứ tự)
 *   auditRows(sheet, opts)   -> dòng mới nhất của sheet chỉ-ghi (xem Nhật ký)
 */
const LOCK_KEY = 7331001;

class PgStore {
  constructor(url, opts) {
    const postgres = require('postgres');
    this.appendOnly = (opts && opts.appendOnly) || [];
    // prepare:false — bắt buộc khi đi qua Supabase pooler chế độ transaction (cổng 6543).
    this.sql = postgres(url, { prepare: false, max: 3, idle_timeout: 20, connect_timeout: 15, ssl: 'require' });
  }
  async delta(sinceRev) { return this._read(this.sql, sinceRev, false); }
  async _read(sql, sinceRev, full) {
    const ao = this.appendOnly;
    const [sheets, rows, props, rev] = await Promise.all([
      sql`select name, ord, headers, rev from app_sheets where rev > ${sinceRev}`,
      full
        ? sql`select pk, sheet, data, rev from app_rows where not deleted and not (sheet = any(${ao})) order by pk`
        : sql`select pk, sheet, data, deleted, rev from app_rows where rev > ${sinceRev} and not (sheet = any(${ao})) order by pk`,
      sql`select key, value, rev from app_props where rev > ${sinceRev}`,
      sql`select coalesce((select last_value from app_rev), 0)::bigint as v`
    ]);
    let maxRev = Number(sinceRev);
    [sheets, rows, props].forEach(list => list.forEach(r => { if (Number(r.rev) > maxRev) maxRev = Number(r.rev); }));
    // Lần tải đầy đủ: lấy luôn rev hiện tại của chuỗi số (dòng đã xoá / sheet chỉ-ghi cũng đã tiêu rev).
    if (full) maxRev = Math.max(maxRev, Number(rev[0].v));
    return {
      sheets: sheets.map(s => ({ name: s.name, ord: s.ord, headers: s.headers })),
      rows: rows.map(r => ({ pk: Number(r.pk), sheet: r.sheet, data: r.data, deleted: !!r.deleted })),
      props: props.map(p => ({ key: p.key, value: p.value })),
      maxRev
    };
  }
  async withLock(fn) {
    return this.sql.begin(async tx => {
      await tx`select pg_advisory_xact_lock(${LOCK_KEY})`;
      return fn({
        // Tải đầy đủ phải nằm trong khoá: last_value của chuỗi rev chỉ an toàn khi không có lệnh ghi dở dang.
        loadAll: () => this._read(tx, 0, true),
        delta: (since) => this._read(tx, since, false),
        flush: (changes, props) => this._flush(tx, changes, props)
      });
    });
  }
  async _flush(tx, ch, props) {
    for (const s of ch.sheets) {
      await tx`insert into app_sheets (name, ord, headers) values (${s.name}, ${s.ord}, ${tx.json(s.headers)})
               on conflict (name) do update set headers = excluded.headers, ord = excluded.ord`;
    }
    if (ch.deletes.length) {
      await tx`update app_rows set deleted = true, data = '[]'::jsonb where pk = any(${ch.deletes})`;
    }
    for (const u of ch.updates) {
      await tx`update app_rows set data = ${tx.json(u.data)} where pk = ${u.pk}`;
    }
    let pks = [];
    if (ch.inserts.length) {
      const ids = await tx`select nextval('app_rows_pk_seq')::bigint as pk from generate_series(1, ${ch.inserts.length})`;
      pks = ids.map(r => Number(r.pk));
      const CHUNK = 500;
      for (let i = 0; i < ch.inserts.length; i += CHUNK) {
        const part = ch.inserts.slice(i, i + CHUNK).map((ins, k) => ({ pk: pks[i + k], sheet: ins.sheet, data: ins.data }));
        await tx`insert into app_rows ${tx(part.map(p => ({ pk: p.pk, sheet: p.sheet, data: tx.json(p.data) })), 'pk', 'sheet', 'data')}`;
      }
    }
    for (const k of Object.keys(props || {})) {
      const v = props[k];
      await tx`insert into app_props (key, value) values (${k}, ${v}) on conflict (key) do update set value = excluded.value`;
    }
    return pks;
  }
  /** Dòng mới nhất của 1 sheet chỉ-ghi (AuditLog), lọc theo cột (vị trí colIdx) nếu cần. */
  async auditRows(sheet, opts) {
    const limit = (opts && opts.limit) || 3000;
    if (opts && opts.colIdx >= 0 && opts.value) {
      return (await this.sql`select pk, data from app_rows where sheet = ${sheet} and not deleted and data->>${opts.colIdx} = ${String(opts.value)} order by pk desc limit ${limit}`)
        .reverse().map(r => ({ pk: Number(r.pk), data: r.data }));
    }
    return (await this.sql`select pk, data from app_rows where sheet = ${sheet} and not deleted order by pk desc limit ${limit}`)
      .reverse().map(r => ({ pk: Number(r.pk), data: r.data }));
  }
  async end() { await this.sql.end({ timeout: 5 }); }
}

/** Kho trong bộ nhớ — cùng ngữ nghĩa rev/khoá với PgStore, dùng để test. */
class MemStore {
  constructor(opts) {
    this.appendOnly = (opts && opts.appendOnly) || [];
    this.rev = 0; this.pk = 0;
    this.sheets = new Map(); this.rows = new Map(); this.props = new Map();
    this._lock = Promise.resolve();
  }
  _clone(v) { return JSON.parse(JSON.stringify(v)); }
  async delta(since) { return this._read(since, false); }
  _read(since, full) {
    const sheets = [...this.sheets.values()].filter(s => s.rev > since).map(s => ({ name: s.name, ord: s.ord, headers: this._clone(s.headers) }));
    const rows = [...this.rows.values()]
      .filter(r => !this.appendOnly.includes(r.sheet) && (full ? !r.deleted : r.rev > since))
      .sort((a, b) => a.pk - b.pk)
      .map(r => ({ pk: r.pk, sheet: r.sheet, data: this._clone(r.data), deleted: r.deleted }));
    const props = [...this.props.entries()].filter(([, p]) => p.rev > since).map(([key, p]) => ({ key, value: p.value }));
    return { sheets, rows, props, maxRev: full ? this.rev : Math.max(since, ...[...this.sheets.values(), ...this.rows.values(), ...this.props.values()].filter(x => x.rev > since).map(x => x.rev), since) };
  }
  async withLock(fn) {
    const prev = this._lock;
    let release;
    this._lock = new Promise(r => { release = r; });
    await prev;
    try {
      return await fn({ loadAll: () => this._read(0, true), delta: (s) => this._read(s, false), flush: (ch, props) => this._flush(ch, props) });
    } finally { release(); }
  }
  _flush(ch, props) {
    ch.sheets.forEach(s => this.sheets.set(s.name, { name: s.name, ord: s.ord, headers: this._clone(s.headers), rev: ++this.rev }));
    ch.deletes.forEach(pk => { const r = this.rows.get(pk); if (r) { r.deleted = true; r.data = []; r.rev = ++this.rev; } });
    ch.updates.forEach(u => { const r = this.rows.get(u.pk); if (r) { r.data = this._clone(u.data); r.rev = ++this.rev; } });
    const pks = ch.inserts.map(ins => {
      const pk = ++this.pk;
      this.rows.set(pk, { pk, sheet: ins.sheet, data: this._clone(ins.data), deleted: false, rev: ++this.rev });
      return pk;
    });
    Object.keys(props || {}).forEach(k => this.props.set(k, { value: props[k], rev: ++this.rev }));
    return pks;
  }
  async auditRows(sheet, opts) {
    let list = [...this.rows.values()].filter(r => r.sheet === sheet && !r.deleted).sort((a, b) => a.pk - b.pk);
    if (opts && opts.colIdx >= 0 && opts.value) list = list.filter(r => String(r.data[opts.colIdx]) === String(opts.value));
    return list.slice(-((opts && opts.limit) || 3000)).map(r => ({ pk: r.pk, data: this._clone(r.data) }));
  }
  async end() {}
}

module.exports = { PgStore, MemStore };
