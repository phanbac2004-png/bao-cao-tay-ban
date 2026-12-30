'use strict';
/** Xử lý 1 lệnh từ trình duyệt: { fn, args } -> { r } hoặc { error }. Dùng chung cho Vercel và chạy thử trên máy. */
const path = require('path');
const { GasInstance, APPEND_ONLY } = require('./runtime');

const ALLOW = new Set(require('./rpc-allow.json'));
// Lệnh chỉ đọc chạy không cần khoá ghi (nhanh, nhiều máy cùng lúc); còn lại giữ khoá cả lệnh.
const READ_ONLY = /^(list|get|compute|export)[A-Z]/;

function createHandler(store, opts) {
  const inst = new GasInstance(store, { gasDir: (opts && opts.gasDir) || path.join(__dirname, 'gas'), log: (opts && opts.log) || console.log });
  async function handle(body) {
    const fn = body && body.fn;
    const args = Array.isArray(body && body.args) ? body.args : [];
    if (typeof fn !== 'string' || !ALLOW.has(fn)) return { status: 404, json: { error: 'Lệnh không hợp lệ.' } };
    const opts2 = { lock: !READ_ONLY.test(fn) };
    if (fn === 'listAuditLog') {
      const f = args[1] || {};
      opts2.preload = (i) => i.preloadAppendOnly(APPEND_ONLY[0], f.recordId ? { column: 'record_id', value: f.recordId } : null);
    }
    try {
      const r = await inst.call(fn, args, opts2);
      return { status: 200, json: { r: r === undefined ? null : r } };
    } catch (e) {
      const msg = (e && e.message) || String(e);
      if (!/^AUTH:/.test(msg)) console.error('[rpc]', fn, e && e.stack || e);
      return { status: 200, json: { error: msg } };
    }
  }
  handle.instance = inst;
  return handle;
}

module.exports = { createHandler };
