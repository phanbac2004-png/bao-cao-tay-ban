'use strict';
/**
 * Xuất file thay cho "tải Google Sheet tạm về dạng xlsx/pdf" của bản Google:
 * code .gs vẫn ghi dữ liệu vào 1 bảng tính tạm như cũ, ở đây đổi bảng tạm đó thành file.
 */
const { isDate } = require('./codec');

function sheetValues(book) {
  const sheet = book.getSheets()[0];
  return sheet ? sheet.rows.map(r => r.map(v => (v === undefined || v === null ? '' : v))) : [];
}

/** Excel (.xlsx) — đồng bộ, trả Buffer. */
function toXlsx(book) {
  const XLSX = require('xlsx');
  const rows = sheetValues(book).map(r => r.map(v => (isDate(v) ? new Date(v.getTime()) : v)));
  const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true });
  const widths = [];
  rows.forEach(r => r.forEach((v, i) => { widths[i] = Math.max(widths[i] || 6, Math.min(40, String(v).length + 2)); }));
  ws['!cols'] = widths.map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Bao cao');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

/** PDF (A4 dọc) — bất đồng bộ (thư viện PDF chạy dạng luồng), trả Promise<Buffer>. */
function toPdfAsync(book) {
  const PdfPrinter = require('pdfmake');
  const vfs = require('pdfmake/build/vfs_fonts.js');
  const font = (f) => Buffer.from(vfs[f], 'base64');
  const printer = new PdfPrinter({
    Roboto: { normal: font('Roboto-Regular.ttf'), bold: font('Roboto-Medium.ttf'), italics: font('Roboto-Italic.ttf'), bolditalics: font('Roboto-MediumItalic.ttf') }
  });
  const rows = sheetValues(book).map(r => r.map(v => (isDate(v) ? v.toISOString().slice(0, 10) : String(v))));
  while (rows.length && rows[rows.length - 1].every(v => v === '')) rows.pop();
  const content = [];
  let table = null;
  const flush = () => { if (table) { content.push({ table: { body: table }, layout: 'lightHorizontalLines', margin: [0, 2, 0, 8], fontSize: 8 }); table = null; } };
  rows.forEach((r, idx) => {
    const cells = r.slice(0, r.reduce((m, v, i) => (v !== '' ? i + 1 : m), 0));
    if (cells.length <= 1) {
      flush();
      if (cells.length === 1) content.push({ text: cells[0], bold: idx === 0, fontSize: idx === 0 ? 14 : 9, margin: [0, 2, 0, 2] });
      return;
    }
    if (!table) table = [];
    table.push(cells);
  });
  flush();
  // Bảng cần mọi dòng cùng số cột.
  content.forEach(c => {
    if (!c.table) return;
    const n = c.table.body.reduce((m, r) => Math.max(m, r.length), 0);
    c.table.body = c.table.body.map((r, i) => { const x = r.slice(); while (x.length < n) x.push(''); return i === 0 ? x.map(t => ({ text: t, bold: true })) : x; });
  });
  const doc = printer.createPdfKitDocument({ pageSize: 'A4', pageMargins: [28, 28, 28, 28], content, defaultStyle: { font: 'Roboto', fontSize: 9 } });
  return new Promise((resolve, reject) => {
    const chunks = [];
    doc.on('data', c => chunks.push(c));
    doc.on('end', () => resolve(Buffer.concat(chunks)));
    doc.on('error', reject);
    doc.end();
  });
}

module.exports = { toXlsx, toPdfAsync };
