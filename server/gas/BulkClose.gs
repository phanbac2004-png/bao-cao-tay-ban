/**
 * Manager "Đóng đơn cũ" hàng loạt: các yêu cầu "Đã nhận" tạo TRƯỚC 1 ngày do Manager chọn
 * (hàng đã nhận nhưng không ai bấm Bắt đầu/Hoàn tất — tồn từ lúc chạy thử) chuyển sang
 * "Đã đóng" (REQUEST_STATUS.CLOSED). Đã đóng = kết thúc nhưng KHÔNG phải Hoàn tất: không tính
 * năng suất, leadtime, "Hoàn thành hôm nay"; rời hàng đợi, TV, KPI Trễ. Không đụng đơn Chờ
 * xác nhận / Đang tẩy-sửa / Trả về, không đổi Tồn/WIP của báo cáo.
 */
var BULK_CLOSE_DEPTS_ = { '': true, tay_ban: true, mending: true };

function bulkCloseCandidates_(values, opts) {
  var before = String(opts.before || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(before)) throw new Error('Chọn ngày: đóng các đơn tạo TRƯỚC ngày này.');
  if (before > todayKey_()) throw new Error('Ngày không được sau hôm nay.');
  var dept = String(opts.dept || '');
  if (!BULK_CLOSE_DEPTS_[dept]) throw new Error('Bộ phận không hợp lệ.');
  var h = values[0];
  var iStatus = h.indexOf('status'), iCreated = h.indexOf('created_at'), iQty = h.indexOf('qty');
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (row[iStatus] !== REQUEST_STATUS.RECEIVED || !row[iCreated]) continue;
    var obj = {};
    h.forEach(function (k, c) { obj[k] = row[c]; });
    if (formatDateKey_(row[iCreated]) >= before) continue;
    if (dept && deptOf_(obj) !== dept) continue;
    obj._idx = r;
    obj._qty = toNumber_(row[iQty]);
    out.push(obj);
  }
  return out;
}

function bulkCloseSummary_(list) {
  var s = { count: list.length, qty: 0, byDept: { tay_ban: { count: 0, qty: 0 }, mending: { count: 0, qty: 0 } }, oldest: '' };
  list.forEach(function (r) {
    var d = s.byDept[deptOf_(r)];
    d.count++; d.qty += r._qty; s.qty += r._qty;
    var k = formatDateKey_(r.created_at);
    if (!s.oldest || k < s.oldest) s.oldest = k;
  });
  return s;
}

/** Xem trước: bao nhiêu đơn / số lượng sẽ bị đóng (không ghi gì). */
function previewBulkClose(token, opts) {
  requireManager_(token);
  try {
    var values = getTreatmentSheet_().getDataRange().getValues();
    return { ok: true, summary: bulkCloseSummary_(bulkCloseCandidates_(values, opts || {})) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function bulkCloseRequests(token, opts) {
  var user = requireManager_(token);
  opts = opts || {};
  var reason = String(opts.reason || '').trim().slice(0, 200);
  if (!reason) return { ok: false, error: 'Nhập lý do đóng đơn.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getTreatmentSheet_();
    var values = sheet.getDataRange().getValues();
    var list = bulkCloseCandidates_(values, opts);
    if (!list.length) return { ok: false, error: 'Không có đơn "Đã nhận" nào tạo trước ngày đã chọn.' };
    if (opts.expectCount !== undefined && Number(opts.expectCount) !== list.length) {
      return { ok: false, error: 'Số đơn vừa thay đổi (' + list.length + ' thay vì ' + opts.expectCount + ') — bấm Xem trước lại.' };
    }
    var h = values[0];
    var iStatus = h.indexOf('status'), iUpdAt = h.indexOf('status_updated_at'), iUpdBy = h.indexOf('status_updated_by');
    var iDone = h.indexOf('completed_at'), iNote = h.indexOf('close_note');
    if ([iStatus, iUpdAt, iUpdBy, iDone, iNote].some(function (i) { return i < 0; })) throw new Error('Sheet TreatmentRequests thiếu cột.');
    var now = new Date();
    var note = reason + ' — ' + user.full_name + ' ' + Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
    list.forEach(function (r) {
      var row = values[r._idx];
      row[iStatus] = REQUEST_STATUS.CLOSED; row[iUpdAt] = now; row[iUpdBy] = user.id; row[iDone] = now; row[iNote] = note;
    });
    // Ghi theo KHỐI liên tục (dòng đầu..dòng cuối bị đổi) từng cột — vài lần ghi thay vì hàng
    // nghìn lần; các dòng không đổi được ghi lại đúng giá trị cũ (đang giữ khoá script).
    var first = list[0]._idx, last = list[list.length - 1]._idx;
    [iStatus, iUpdAt, iUpdBy, iDone, iNote].forEach(function (c) {
      var col = [];
      for (var r = first; r <= last; r++) col.push([values[r][c]]);
      sheet.getRange(first + 1, c + 1, col.length, 1).setValues(col);
    });

    // Bỏ khẩn các mã hàng (Line|JO|Màu) không còn yêu cầu nào đang mở.
    var openKeys = {}, closedKeys = {};
    var objs = values.slice(1).map(function (row) { var o = {}; h.forEach(function (k, c) { o[k] = row[c]; }); return o; });
    objs.forEach(function (o) { if (!isClosedStatus_(o.status)) openKeys[requestUrgentKey_(o)] = true; });
    list.forEach(function (r) { closedKeys[requestUrgentKey_(r)] = true; });
    var flagSheet = getUrgentFlagsSheet_();
    var flags = sheetToObjects_(flagSheet).filter(function (f) {
      var k = String(f.line) + '|' + String(f.jo_number) + '|' + String(f.color);
      return closedKeys[k] && !openKeys[k];
    });
    flags.sort(function (a, b) { return b._row - a._row; }).forEach(function (f) {
      flagSheet.deleteRow(f._row);
      recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, f.id, 'auto_delete', f, { reason: 'Đóng đơn cũ hàng loạt' });
    });

    var summary = bulkCloseSummary_(list);
    recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, 'BULK_CLOSE', 'bulk_close', null, {
      before: opts.before, dept: opts.dept || '', reason: reason, count: summary.count, qty: summary.qty, urgentCleared: flags.length
    });
    bumpDataVersion_();
    return { ok: true, closed: summary.count, qty: summary.qty, byDept: summary.byDept, urgentCleared: flags.length };
  } catch (e) {
    return { ok: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}
