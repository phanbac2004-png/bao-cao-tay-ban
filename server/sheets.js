'use strict';
/**
 * Bảng tính trong bộ nhớ giả lập SpreadsheetApp (đúng các hàm code .gs đang dùng), có ghi
 * nhận dòng nào được thêm / sửa / xoá để lưu về Supabase sau mỗi lệnh.
 *
 * Quy ước giống Google Sheets: sheet.rows[0] là dòng tiêu đề, rows[1..] là dữ liệu; số dòng
 * / cột tính từ 1. Mỗi dòng dữ liệu đã lưu có khoá pk (bigserial trong bảng app_rows).
 */
const PK = Symbol('pk');

class MemRange {
  constructor(sheet, r, c, nr, nc) { this.sheet = sheet; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sheet.rows[this.r - 1 + i] || [];
      const slice = [];
      for (let j = 0; j < this.nc; j++) {
        const v = row[this.c - 1 + j];
        slice.push(v !== undefined && v !== null ? v : '');
      }
      out.push(slice);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) {
    const sheet = this.sheet;
    for (let i = 0; i < vals.length; i++) {
      const rowIdx = this.r - 1 + i;
      while (sheet.rows.length <= rowIdx) sheet._pushRow([]);
      const row = sheet.rows[rowIdx];
      for (let j = 0; j < vals[i].length; j++) row[this.c - 1 + j] = vals[i][j];
      sheet._touch(rowIdx);
    }
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  /** Xoá nội dung ô; dòng trống ở cuối sheet bị bỏ (getLastRow chỉ tính tới dòng còn dữ liệu). */
  clearContent() {
    const sheet = this.sheet;
    for (let i = 0; i < this.nr; i++) {
      const rowIdx = this.r - 1 + i;
      const row = sheet.rows[rowIdx];
      if (!row) continue;
      for (let j = 0; j < this.nc; j++) row[this.c - 1 + j] = '';
      sheet._touch(rowIdx);
    }
    while (sheet.rows.length > 1 && sheet.rows[sheet.rows.length - 1].every(v => v === '' || v === undefined || v === null)) {
      sheet._dropRow(sheet.rows.length - 1);
    }
    return this;
  }
}
// Các hàm định dạng (đậm, cỡ chữ, định dạng số…) không có ý nghĩa với cơ sở dữ liệu: bỏ qua.
['setFontWeight', 'setFontSize', 'setNumberFormat', 'setBackground', 'setFontColor', 'setHorizontalAlignment',
  'setWrap', 'setBorder', 'setFontFamily', 'setVerticalAlignment'].forEach(m => {
  MemRange.prototype[m] = function () { return this; };
});

class MemSheet {
  constructor(book, name, headers, dataRows) {
    this.book = book;
    this.name = name;
    this.rows = [headers ? headers.slice() : []];
    (dataRows || []).forEach(r => this.rows.push(r));
    this._reset();
  }
  _reset() { this.dirty = new Set(); this.deleted = new Set(); this.headerDirty = false; }
  _pushRow(arr) { this.rows.push(arr); this.dirty.add(arr); }
  _touch(rowIdx) {
    if (rowIdx === 0) this.headerDirty = true;
    else this.dirty.add(this.rows[rowIdx]);
  }
  _dropRow(idx) {
    if (idx === 0) { this.rows[0] = []; this.headerDirty = true; return; }
    const removed = this.rows.splice(idx, 1)[0];
    if (!removed) return;
    this.dirty.delete(removed);
    if (removed[PK]) { this.deleted.add(removed[PK]); this.book._forgetPk(removed[PK]); }
  }
  getName() { return this.name; }
  getRange(r, c, nr, nc) { return new MemRange(this, r, c, nr || 1, nc || 1); }
  getDataRange() {
    const nc = this.rows.reduce((m, r) => Math.max(m, r.length), 0);
    return new MemRange(this, 1, 1, this.rows.length, nc);
  }
  getLastRow() { return this.rows.length === 1 && !this.rows[0].length ? 0 : this.rows.length; }
  getLastColumn() { return this.rows[0] ? this.rows[0].length : 0; }
  getMaxRows() { return Math.max(this.rows.length, 1000); }
  appendRow(arr) {
    if (this.rows.length === 1 && !this.rows[0].length) { this.rows[0] = arr.slice(); this.headerDirty = true; return this; }
    this._pushRow(arr.slice());
    return this;
  }
  deleteRow(r) { this._dropRow(r - 1); return this; }
  deleteRows(r, n) { for (let i = 0; i < n; i++) this._dropRow(r - 1); return this; }
  clearContents() {
    for (let i = this.rows.length - 1; i >= 1; i--) this._dropRow(i);
    this.rows[0] = [];
    this.headerDirty = true;
    return this;
  }
  clear() { return this.clearContents(); }
  setFrozenRows() { return this; }
  autoResizeColumns() { return this; }
  setColumnWidth() { return this; }
  getSheetId() { return this.name; }
}

class MemBook {
  constructor(id, name, opts) {
    this.id = id;
    this.name = name;
    this.temp = !!(opts && opts.temp);
    this.sheets = new Map();
    this.order = [];
    this.pkIndex = new Map(); // pk -> row array
    this.newSheets = new Set();
  }
  _forgetPk(pk) { this.pkIndex.delete(pk); }
  getId() { return this.id; }
  getUrl() { return ''; }
  getName() { return this.name; }
  getSheetByName(n) { return this.sheets.get(n) || null; }
  getSheets() { return this.order.map(n => this.sheets.get(n)); }
  insertSheet(n) {
    if (this.sheets.has(n)) return this.sheets.get(n);
    const s = new MemSheet(this, n, [], []);
    this.sheets.set(n, s);
    this.order.push(n);
    this.newSheets.add(n);
    s.headerDirty = true;
    return s;
  }
  deleteSheet(s) {
    // Database chính không xoá sheet (chỉ có lệnh xoá "Sheet1" mặc định lúc tạo file mới).
    if (!this.temp && this.sheets.get(s.name) && this.sheets.get(s.name).rows.length > 1) return;
    this.sheets.delete(s.name);
    this.order = this.order.filter(x => x !== s.name);
    this.newSheets.delete(s.name);
  }
  /** Gom thay đổi kể từ lần lưu trước: { sheets, inserts, updates, deletes }. */
  collectChanges(encode) {
    const out = { sheets: [], inserts: [], updates: [], deletes: [] };
    this.order.forEach((name, ord) => {
      const s = this.sheets.get(name);
      if (s.headerDirty || this.newSheets.has(name)) out.sheets.push({ name, ord, headers: encode(s.rows[0] || []) });
      if (!s.dirty.size && !s.deleted.size) return;
      for (let i = 1; i < s.rows.length; i++) {
        const row = s.rows[i];
        if (!s.dirty.has(row)) continue;
        if (row[PK]) out.updates.push({ pk: row[PK], data: encode(row) });
        else out.inserts.push({ sheet: name, row, data: encode(row) });
      }
      s.deleted.forEach(pk => out.deletes.push(pk));
    });
    return out;
  }
  /** Sau khi lưu xong: gắn pk cho dòng mới, xoá dấu thay đổi. */
  markSaved(inserts, pks) {
    inserts.forEach((ins, i) => { ins.row[PK] = pks[i]; this.pkIndex.set(pks[i], ins.row); });
    this.sheets.forEach(s => s._reset());
    this.newSheets.clear();
  }
  hasChanges() {
    if (this.newSheets.size) return true;
    for (const s of this.sheets.values()) if (s.headerDirty || s.dirty.size || s.deleted.size) return true;
    return false;
  }
}

module.exports = { PK, MemRange, MemSheet, MemBook };
