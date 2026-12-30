'use strict';
/** Mã hoá giá trị ô để lưu JSON: Date -> {"$d": ISO} (Date có thể đến từ vm khác realm). */
function isDate(v) { return Object.prototype.toString.call(v) === '[object Date]'; }

function encodeCell(v) {
  if (v === undefined || v === null) return '';
  if (isDate(v)) return isNaN(v.getTime()) ? '' : { $d: v.toISOString() };
  if (typeof v === 'number' && !isFinite(v)) return '';
  return v;
}

function encodeRow(row) {
  const out = new Array(row.length);
  for (let i = 0; i < row.length; i++) out[i] = encodeCell(row[i]);
  return out;
}

function makeDecoder(DateCtor) {
  return function decodeCell(v) {
    if (v && typeof v === 'object' && typeof v.$d === 'string') return new DateCtor(v.$d);
    return v;
  };
}

/** Giải mã sâu (dùng cho tham số gửi từ trình duyệt: file Plan có ô ngày). */
function decodeDeep(v, DateCtor) {
  if (Array.isArray(v)) return v.map(x => decodeDeep(x, DateCtor));
  if (v && typeof v === 'object') {
    if (typeof v.$d === 'string' && Object.keys(v).length === 1) return new DateCtor(v.$d);
    const o = {};
    Object.keys(v).forEach(k => { o[k] = decodeDeep(v[k], DateCtor); });
    return o;
  }
  return v;
}

module.exports = { isDate, encodeCell, encodeRow, makeDecoder, decodeDeep };
