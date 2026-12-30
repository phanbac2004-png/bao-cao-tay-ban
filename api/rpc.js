'use strict';
// Vercel Function: POST /api/rpc  { fn, args }  — thay cho google.script.run.
const { createHandler } = require('../server/handler');
const { PgStore } = require('../server/store');
const { APPEND_ONLY } = require('../server/runtime');

let handle = null;
function getHandle() {
  if (!handle) {
    if (!process.env.DATABASE_URL) throw new Error('Thiếu biến môi trường DATABASE_URL (chuỗi kết nối Supabase).');
    handle = createHandler(new PgStore(process.env.DATABASE_URL, { appendOnly: APPEND_ONLY }));
  }
  return handle;
}

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') { res.status(405).json({ error: 'Chỉ nhận POST.' }); return; }
  let body = req.body;
  if (typeof body === 'string') { try { body = JSON.parse(body); } catch (e) { body = null; } }
  try {
    const out = await getHandle()(body);
    res.status(out.status).json(out.json);
  } catch (e) {
    console.error('[rpc] fatal', e);
    res.status(500).json({ error: 'Máy chủ lỗi: ' + ((e && e.message) || e) });
  }
};
