'use strict';
/**
 * Chạy Báo Cáo Tẩy Bẩn trên máy (thay cho Vercel).
 *   npm run dev            -> http://localhost:3000  (và http://<IP máy>:3000 cho máy khác cùng mạng)
 * Có DATABASE_URL trong .env.local (hoặc .env) thì dùng Supabase thật (chung dữ liệu với bản Vercel),
 * không có thì dùng kho tạm trong bộ nhớ (TẮT LÀ MẤT DỮ LIỆU, chỉ để thử).
 */
const fs = require('fs');
const http = require('http');
const os = require('os');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const PUBLIC = path.join(ROOT, 'public');

// Đọc .env.local / .env (không ghi đè biến đã có sẵn trong môi trường).
for (const name of ['.env.local', '.env']) {
  const file = path.join(ROOT, name);
  if (!fs.existsSync(file)) continue;
  for (const line of fs.readFileSync(file, 'utf8').split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$/);
    if (!m) continue;
    let v = m[2];
    if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) v = v.slice(1, -1);
    if (!v || v === '[SENSITIVE]') continue;
    if (/\[YOUR-[A-Z-]*PASSWORD\]/.test(v)) {
      console.error('\n  CHUA DIEN MAT KHAU: mo file ' + name + ', thay [YOUR-DATABASE-PASSWORD] bang mat khau database Supabase.\n');
      process.exit(1);
    }
    if (process.env[m[1]] === undefined) process.env[m[1]] = v;
  }
}

const { createHandler } = require('../server/handler');
const { PgStore, MemStore } = require('../server/store');
const { APPEND_ONLY } = require('../server/runtime');

const PORT = Number(process.env.PORT) || 3000;
const useDb = !!process.env.DATABASE_URL;
const store = useDb
  ? new PgStore(process.env.DATABASE_URL, { appendOnly: APPEND_ONLY })
  : new MemStore({ appendOnly: APPEND_ONLY });
const handle = createHandler(store);

const TYPES = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8', '.png': 'image/png', '.jpg': 'image/jpeg', '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon', '.webp': 'image/webp', '.woff2': 'font/woff2'
};

function sendJson(res, status, obj) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify(obj));
}

function serveStatic(req, res) {
  let urlPath = decodeURIComponent(new URL(req.url, 'http://x').pathname);
  if (urlPath === '/') urlPath = '/index.html';
  if (urlPath === '/realtime') urlPath = '/realtime.html';
  const file = path.normalize(path.join(PUBLIC, urlPath));
  if (!file.startsWith(PUBLIC)) { res.writeHead(403); res.end(); return; }
  fs.readFile(file, (err, buf) => {
    if (err) { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); res.end('Không tìm thấy'); return; }
    const type = TYPES[path.extname(file).toLowerCase()] || 'application/octet-stream';
    const headers = { 'Content-Type': type };
    if (file.endsWith('.html')) headers['Cache-Control'] = 'no-cache';
    res.writeHead(200, headers);
    res.end(buf);
  });
}

const server = http.createServer((req, res) => {
  const pathname = new URL(req.url, 'http://x').pathname;
  if (pathname === '/api/rpc') {
    if (req.method !== 'POST') { sendJson(res, 405, { error: 'Chỉ nhận POST.' }); return; }
    const chunks = [];
    req.on('data', c => chunks.push(c));
    req.on('end', async () => {
      let body = null;
      try { body = JSON.parse(Buffer.concat(chunks).toString('utf8')); } catch (e) { body = null; }
      try {
        const out = await handle(body);
        sendJson(res, out.status, out.json);
      } catch (e) {
        console.error('[rpc] fatal', e);
        sendJson(res, 500, { error: 'Máy chủ lỗi: ' + ((e && e.message) || e) });
      }
    });
    return;
  }
  if (req.method !== 'GET' && req.method !== 'HEAD') { res.writeHead(405); res.end(); return; }
  serveStatic(req, res);
});

server.listen(PORT, '0.0.0.0', () => {
  console.log('');
  console.log('  Bao Cao Tay Ban dang chay');
  console.log('  Du lieu: ' + (useDb ? 'Supabase (DATABASE_URL)' : 'KHO TAM trong bo nho - tat la mat du lieu!'));
  console.log('  May nay:   http://localhost:' + PORT);
  for (const list of Object.values(os.networkInterfaces())) {
    for (const a of list || []) {
      if (a.family === 'IPv4' && !a.internal) console.log('  May khac:  http://' + a.address + ':' + PORT);
    }
  }
  console.log('  Tat web: dong cua so nay (hoac Ctrl+C).');
  console.log('');
});

async function shutdown() { server.close(); try { await store.end(); } catch (e) {} process.exit(0); }
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
