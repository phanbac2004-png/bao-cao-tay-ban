/**
 * Returns.gs — trả về phần không xử lý được + EX duyệt (Tẩy bẩn và Mending dùng chung).
 *
 * Luồng: Đang tẩy/sửa --(Trả về, kèm lý do + SL trả về của từng người làm)--> Chờ EX duyệt
 *   - EX Duyệt  -> Đã trả về (kết thúc, KHÔNG tính vào năng suất người làm)
 *   - EX Từ chối -> Đang tẩy/sửa lại cho đúng những người đã làm, kèm lý do của EX
 * Trả 1 phần: yêu cầu gốc Hoàn tất với phần làm được (năng suất tính đúng phần đó), phần
 * trả về tách thành 1 yêu cầu con (parent_id) giữ nguyên created_at để vẫn chung mã
 * PRO/MEN và trạng thái tổng hợp với báo cáo gốc.
 */

function readRequestRow_(id) {
  var sheet = getTreatmentSheet_();
  var row = findRowById_(sheet, id);
  if (row === -1) return null;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var values = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  var request = {};
  headers.forEach(function (h, i) { request[h] = values[i]; });
  return { sheet: sheet, row: row, headers: headers, values: values, request: request };
}

function setRequestFields_(rr, fields) {
  Object.keys(fields).forEach(function (k) {
    var col = rr.headers.indexOf(k);
    if (col > -1) rr.sheet.getRange(rr.row, col + 1).setValue(fields[k]);
  });
}

function returnTreatmentRequest(token, id, input) {
  var user = requireAuth_(token);
  input = input || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var rr = readRequestRow_(id);
    if (!rr) return { ok: false, error: 'Không tìm thấy yêu cầu.' };
    var request = rr.request;
    var dept = deptOf_(request);
    if (user.role !== ROLES.MANAGER && user.role !== DEPT_HANDLER_ROLE[dept]) {
      throw new Error('AUTH: Chỉ ' + ROLE_LABELS[DEPT_HANDLER_ROLE[dept]] + '/Manager mới được trả về đơn ' + DEPT_LABELS[dept] + '.');
    }
    if (request.status !== REQUEST_STATUS.PROCESSING) {
      return { ok: false, error: 'Chỉ trả về được đơn đang ' + (dept === DEPTS.MENDING ? 'sửa' : 'tẩy') + ' (tải lại trang).' };
    }
    var reason = String(input.reason || '').trim().slice(0, 300);
    if (!reason) return { ok: false, error: 'Nhập lý do trả về.' };

    var requestQty = toNumber_(request.qty);
    var assignSheet = getAssignmentsSheet_();
    var assigned = sheetToObjects_(assignSheet).filter(function (a) { return String(a.request_id) === String(request.id); });
    var perWorker = {};
    var total = 0;
    if (assigned.length) {
      (input.returns || []).forEach(function (x) {
        var q = toNumber_(x.qty);
        if (q) perWorker[x.worker_id] = (perWorker[x.worker_id] || 0) + q;
      });
      var keys = Object.keys(perWorker);
      for (var i = 0; i < keys.length; i++) {
        var a = assigned.filter(function (x) { return String(x.worker_id) === String(keys[i]); })[0];
        if (!a) return { ok: false, error: 'Người làm không thuộc đơn này.' };
        if (perWorker[keys[i]] < 0 || perWorker[keys[i]] > toNumber_(a.qty)) {
          return { ok: false, error: '"' + a.worker_name + '" chỉ được trả tối đa ' + toNumber_(a.qty) + ' SP (phần đã nhận).' };
        }
        total += perWorker[keys[i]];
      }
    } else {
      // Đơn bắt đầu từ trước khi có chọn người làm — trả theo tổng số lượng.
      total = toNumber_(input.qty);
    }
    if (!(total > 0)) return { ok: false, error: 'Nhập số lượng trả về.' };
    if (total > requestQty) return { ok: false, error: 'Số lượng trả về (' + total + ') vượt số lượng của đơn (' + requestQty + ').' };

    var now = new Date();
    var returnFields = { return_reason: reason, returned_by: user.id, returned_at: now, ex_note: '', ex_by: '', ex_at: '' };

    if (total === requestQty) {
      setRequestFields_(rr, Object.assign({ status: REQUEST_STATUS.PENDING_EX, status_updated_at: now, status_updated_by: user.id }, returnFields));
      recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, request.id, 'return', rr.values, { qty: total, reason: reason });
      return { ok: true, returnedQty: total, keptQty: 0 };
    }

    var childId = Utilities.getUuid();
    var child = Object.assign({}, request, {
      id: childId, qty: total, status: REQUEST_STATUS.PENDING_EX, status_updated_at: now, status_updated_by: user.id,
      completed_at: '', parent_id: request.id
    }, returnFields);
    rr.sheet.appendRow(rr.headers.map(function (h) { return child[h] !== undefined ? child[h] : ''; }));
    setRequestFields_(rr, {
      qty: requestQty - total, status: REQUEST_STATUS.DONE, status_updated_at: now, status_updated_by: user.id, completed_at: now
    });

    // Chia lại người làm: phần trả về của mỗi người chuyển sang yêu cầu con (EX từ chối thì
    // chính họ làm tiếp), yêu cầu gốc chỉ còn phần họ đã làm xong.
    var headersA = assignSheet.getRange(1, 1, 1, assignSheet.getLastColumn()).getValues()[0];
    var toDelete = [];
    var childRows = [];
    assigned.forEach(function (a) {
      var q = perWorker[a.worker_id] || 0;
      if (!q) return;
      var kept = toNumber_(a.qty) - q;
      if (kept > 0) assignSheet.getRange(a._row, headersA.indexOf('qty') + 1).setValue(kept);
      else toDelete.push(a._row);
      var rec = {
        id: Utilities.getUuid(), request_id: childId, dept: dept, worker_id: a.worker_id, worker_name: a.worker_name,
        qty: q, assigned_at: now, assigned_by: user.id
      };
      childRows.push(WORK_ASSIGNMENT_COLUMNS.map(function (c) { return rec[c]; }));
    });
    toDelete.sort(function (x, y) { return y - x; }).forEach(function (r) { assignSheet.deleteRow(r); });
    if (childRows.length) {
      assignSheet.getRange(assignSheet.getLastRow() + 1, 1, childRows.length, WORK_ASSIGNMENT_COLUMNS.length).setValues(childRows);
    }

    recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, request.id, 'return_partial', rr.values,
      { keptQty: requestQty - total, returnedQty: total, childId: childId, reason: reason, perWorker: perWorker });
    return { ok: true, returnedQty: total, keptQty: requestQty - total };
  } finally {
    lock.releaseLock();
  }
}

/** decision = 'approve' | 'reject'. Từ chối bắt buộc ghi lý do để người làm biết xử lý tiếp thế nào. */
function reviewReturnedRequest(token, id, decision, note) {
  var user = requireRole_(token, [ROLES.EX, ROLES.MANAGER], 'Chỉ EX/Manager mới được duyệt đơn trả về.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var rr = readRequestRow_(id);
    if (!rr) return { ok: false, error: 'Không tìm thấy yêu cầu.' };
    var request = rr.request;
    if (request.status !== REQUEST_STATUS.PENDING_EX) return { ok: false, error: 'Đơn này không còn chờ EX duyệt (tải lại trang).' };
    note = String(note || '').trim().slice(0, 300);
    var now = new Date();
    if (decision === 'approve') {
      setRequestFields_(rr, {
        status: REQUEST_STATUS.RETURNED, status_updated_at: now, status_updated_by: user.id, completed_at: now,
        ex_note: note, ex_by: user.id, ex_at: now
      });
      recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, request.id, 'ex_approve', rr.values, { note: note });
      var urgentCleared = clearUrgentFlagIfPoFinished_(user, requestUrgentKey_(request));
      return { ok: true, urgentCleared: urgentCleared };
    }
    if (decision === 'reject') {
      if (!note) return { ok: false, error: 'Nhập lý do từ chối để người làm biết cần xử lý gì thêm.' };
      setRequestFields_(rr, {
        status: REQUEST_STATUS.PROCESSING, status_updated_at: now, status_updated_by: user.id,
        ex_note: note, ex_by: user.id, ex_at: now
      });
      recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, request.id, 'ex_reject', rr.values, { note: note });
      return { ok: true };
    }
    return { ok: false, error: 'Quyết định không hợp lệ.' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Thống kê trả về cho Dashboard: SL đã xử lý xong vs SL trả về (đã EX duyệt) theo loại
 * lỗi và theo Line, lọc theo ngày kết thúc + bộ phận; kèm số đơn đang chờ EX duyệt.
 */
function getReturnSummary(token, filters) {
  requireRole_(token, [ROLES.MANAGER, ROLES.EX], 'Chỉ Manager/EX mới xem được thống kê trả về.');
  enableReadMemo_();
  filters = filters || {};
  var byDefect = {}, byLine = {};
  var totals = { processed: 0, returned: 0 };
  var pending = { count: 0, qty: 0 };
  function bump(map, key, field, qty) {
    var o = map[key] || (map[key] = { key: key, processed: 0, returned: 0 });
    o[field] += qty;
  }
  sheetToObjects_(getTreatmentSheet_()).forEach(function (r) {
    if (filters.dept && deptOf_(r) !== filters.dept) return;
    var qty = toNumber_(r.qty);
    if (r.status === REQUEST_STATUS.PENDING_EX) { pending.count++; pending.qty += qty; return; }
    // Không nhận = hàng chưa từng sang xử lý -> không tính vào đã xử lý/trả về.
    if (!isClosedStatus_(r.status) || r.status === REQUEST_STATUS.REJECTED || r.status === REQUEST_STATUS.CLOSED || !r.completed_at) return;
    var key = formatDateKey_(r.completed_at);
    if (filters.dateFrom && key < filters.dateFrom) return;
    if (filters.dateTo && key > filters.dateTo) return;
    var field = r.status === REQUEST_STATUS.RETURNED ? 'returned' : 'processed';
    totals[field] += qty;
    bump(byDefect, DEFECT_TYPE_LABELS[r.defect_type] || r.defect_type, field, qty);
    bump(byLine, 'Line ' + r.line, field, qty);
  });
  function rate(o) { var all = o.processed + o.returned; return all ? Math.round(o.returned / all * 1000) / 10 : 0; }
  function rows(map) {
    return Object.keys(map).map(function (k) { var o = map[k]; o.rate = rate(o); return o; })
      .filter(function (o) { return o.returned > 0; })
      .sort(function (a, b) { return b.returned - a.returned; });
  }
  totals.rate = rate(totals);
  return { ok: true, totals: totals, pending: pending, byDefect: rows(byDefect), byLine: rows(byLine) };
}
