/**
 * Receiving.gs — "Nhân viên xác nhận" nhận hàng lỗi từ chuyền.
 *
 * Tổ trưởng nhập báo cáo -> các yêu cầu xử lý ở trạng thái "Chờ xác nhận". Nhân viên xác
 * nhận kiểm hàng thật chuyền gửi sang, đối chiếu với báo cáo trên hệ thống rồi bấm (theo
 * nguyên MÃ BÁO CÁO PRO/MEN — 1 JO/Màu, mọi loại lỗi trong đó):
 *   - "Đã nhận": chỉ đơn Đã nhận mới bấm "Bắt đầu" được (updateTreatmentRequestStatus).
 *   - "Không nhận" (+ lý do bắt buộc): trả lại chuyền đã tạo. Đơn kết thúc ở trạng thái
 *     "Không nhận" (tổ trưởng chỉ xem lý do ở menu Không nhận — muốn gửi lại thì nhập báo
 *     cáo mới). Hàng chưa sang tẩy bẩn/mending nên báo cáo KHÔNG được tính: Input + các ô
 *     lỗi bị trả về 0 (Output/Tồn tính lại, lan truyền Tồn cho báo cáo sau), số cũ + lý do
 *     lưu ở receive_note và Audit Log.
 *   - "Bỏ nhận": bấm nhầm Đã nhận thì đưa về Chờ xác nhận — chỉ khi chưa ai bắt đầu làm.
 * Yêu cầu con của phần Trả về (parent_id) sinh SAU khi đã làm nên không thuộc bước nhận.
 * Ai nhận/trả và lúc nào: received_at/received_by/received_by_name; lý do không nhận: receive_note.
 */

function requireReceiver_(token) {
  return requireRole_(token, [ROLES.RECEIVER, ROLES.MANAGER], 'Chỉ Nhân viên xác nhận/Manager mới được nhận hàng.');
}

// Tính lúc cần (không tính sẵn ở đầu file): DEFECT_QTY_FIELD_MAP_ nằm ở TreatmentRequests.gs,
// thứ tự nạp file của Apps Script không đảm bảo file đó đã chạy trước file này.
function defectFieldByType_(type) {
  var fields = Object.keys(DEFECT_QTY_FIELD_MAP_);
  for (var i = 0; i < fields.length; i++) if (DEFECT_QTY_FIELD_MAP_[fields[i]] === type) return fields[i];
  return '';
}

/** Thứ tự hiển thị các loại lỗi trong 1 thẻ — theo đúng thứ tự ô nhập liệu. */
function defectTypeOrder_(type) {
  var types = Object.keys(DEFECT_QTY_FIELD_MAP_).map(function (f) { return DEFECT_QTY_FIELD_MAP_[f]; });
  var i = types.indexOf(type);
  return i === -1 ? 99 : i;
}

function fmtTime_(d) {
  return d ? Utilities.formatDate(new Date(d), 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM') : '';
}

/**
 * Gom báo cáo + các yêu cầu xử lý gốc của nó thành "thẻ" (dùng chung cho trang Nhận hàng
 * và menu Không nhận của tổ trưởng). Trạng thái thẻ: 'pending' (còn phần chờ nhận),
 * 'rejected' (cả mã bị Không nhận), 'received' (còn lại).
 */
function buildReceivingCards_(reports, opts) {
  var reqByKey = {};
  sheetToObjects_(getTreatmentSheet_()).forEach(function (r) {
    if (r.parent_id) return;
    var key = treatmentReportKey_(r);
    (reqByKey[key] = reqByKey[key] || []).push(r);
  });
  var jo = String(opts.jo || '').trim().toLowerCase();
  // Đơn khẩn dùng chung cờ "Đơn khẩn" (Line+JO+Màu) với hàng đợi xử lý/Real-time/Điều độ.
  var urgentMap = getUrgentFlagKeyMap_();
  var shipIndex = getPlanShipDateIndex_();
  var cards = [];
  reports.forEach(function (rep) {
    if (!rep.created_at) return;
    var reqs = reqByKey[treatmentReportKey_(rep)];
    if (!reqs || !reqs.length) return;
    var dept = deptOf_(rep);
    if (opts.dept && dept !== opts.dept) return;
    if (opts.line && String(rep.line) !== String(opts.line)) return;
    var createdKey = formatDateKey_(rep.created_at);
    if (opts.dateFrom && createdKey < opts.dateFrom) return;
    if (opts.dateTo && createdKey > opts.dateTo) return;
    if (jo && String(rep.jo_number).toLowerCase().indexOf(jo) === -1) return;

    var pending = reqs.some(function (r) { return r.status === REQUEST_STATUS.WAITING; });
    var rejected = !pending && reqs.every(function (r) { return r.status === REQUEST_STATUS.REJECTED; });
    var handled = reqs.filter(function (r) { return r.received_at; })
      .sort(function (a, b) { return new Date(b.received_at) - new Date(a.received_at); })[0];
    var rejectedReq = reqs.filter(function (r) { return r.status === REQUEST_STATUS.REJECTED; })[0];
    reqs.sort(function (a, b) { return defectTypeOrder_(a.defect_type) - defectTypeOrder_(b.defect_type); });
    cards.push({
      report_id: rep.id,
      code: rep.display_code || '',
      dept: dept,
      dept_label: DEPT_LABELS[dept],
      line: String(rep.line),
      jo_number: cellText_(rep.jo_number),
      color: cellText_(rep.color),
      created_ms: new Date(rep.created_at).getTime(),
      created_label: fmtTime_(rep.created_at),
      created_by_name: rep.created_by_name || '',
      status: pending ? 'pending' : (rejected ? 'rejected' : 'received'),
      handled_ms: handled ? new Date(handled.received_at).getTime() : 0,
      handled_label: handled ? fmtTime_(handled.received_at) + (handled.received_by_name ? ' · ' + handled.received_by_name : '') : '',
      reject_reason: rejectedReq ? (rejectedReq.receive_note || '') : '',
      can_unreceive: !pending && reqs.every(function (r) { return r.status === REQUEST_STATUS.RECEIVED; }),
      urgent: !!urgentMap[requestUrgentKey_(rep)],
      urgent_note: urgentMap[requestUrgentKey_(rep)] ? (urgentMap[requestUrgentKey_(rep)].note || '') : '',
      urgent_info: urgentInfoText_(urgentMap[requestUrgentKey_(rep)]),
      urgent_ship_date: urgentMap[requestUrgentKey_(rep)] ? urgentMap[requestUrgentKey_(rep)].ship_date : '',
      plan_ship_date: shipIndex[requestUrgentKey_(rep)] || '',
      items: reqs.map(function (r) {
        return {
          request_id: r.id,
          defect_label: defectLabelOf_(r),
          qty: toNumber_(r.qty),
          status: r.status,
          status_label: statusLabelOf_(r),
          waiting: r.status === REQUEST_STATUS.WAITING
        };
      })
    });
  });
  return cards;
}

/**
 * Thẻ chờ nhận: cũ nhất lên trước (nhận theo thứ tự chuyền gửi); đã xử lý: vừa xử lý lên trước.
 * Đơn khẩn luôn lên đầu trong nhóm của nó (Chờ nhận / Đã nhận).
 */
function sortReceivingCards_(cards) {
  cards.sort(function (a, b) {
    if ((a.status === 'pending') !== (b.status === 'pending')) return a.status === 'pending' ? -1 : 1;
    if (a.status !== 'rejected' && !!a.urgent !== !!b.urgent) return a.urgent ? -1 : 1;
    return a.status === 'pending' ? a.created_ms - b.created_ms : b.handled_ms - a.handled_ms;
  });
  return cards;
}

/**
 * Trang Nhận hàng: lọc theo ngày tổ trưởng nhập (created_at), bộ phận, Line, JO#, và
 * view: 'pending' | 'received' | 'rejected' | 'all'.
 */
function listReceivingReports(token, opts) {
  requireReceiver_(token);
  opts = opts || {};
  var version = getDataVersion_();
  if (opts.sinceVersion && opts.sinceVersion === version) return { ok: true, unchanged: true, version: version };
  enableReadMemo_();
  var cards = buildReceivingCards_(sheetToObjects_(getReportsSheet_()), opts);
  var counts = { pending: 0, received: 0, rejected: 0, all: cards.length };
  cards.forEach(function (c) { counts[c.status]++; });
  var view = opts.view || 'pending';
  if (view !== 'all') cards = cards.filter(function (c) { return c.status === view; });
  return { ok: true, version: version, counts: counts, items: sortReceivingCards_(cards) };
}

/**
 * Menu "Không nhận" của tổ trưởng: các đơn chuyền mình bị trả lại kèm lý do (chỉ xem).
 * Tổ trưởng chỉ thấy Line mình phụ trách (userScopeFilter_); Manager thấy tất cả.
 */
function listRejectedReports(token, opts) {
  var user = requireRole_(token, [ROLES.EMPLOYEE, ROLES.MANAGER], 'Chỉ Tổ trưởng/Manager mới xem được đơn Không nhận.');
  opts = opts || {};
  var version = getDataVersion_();
  if (opts.sinceVersion && opts.sinceVersion === version) return { ok: true, unchanged: true, version: version };
  enableReadMemo_();
  var reports = userScopeFilter_(user, sheetToObjects_(getReportsSheet_()));
  var cards = buildReceivingCards_(reports, opts).filter(function (c) { return c.status === 'rejected'; });
  return { ok: true, version: version, total: cards.length, items: sortReceivingCards_(cards) };
}

/** Đọc báo cáo + các yêu cầu xử lý gốc (không gồm phần trả về) của nó, kèm số dòng để ghi. */
function loadReportWithRequests_(reportId) {
  var repSheet = getReportsSheet_();
  var repRow = findRowById_(repSheet, reportId);
  if (repRow === -1) return null;
  var repHeaders = repSheet.getRange(1, 1, 1, repSheet.getLastColumn()).getValues()[0];
  var repValues = repSheet.getRange(repRow, 1, 1, repHeaders.length).getValues()[0];
  var report = {};
  repHeaders.forEach(function (h, i) { report[h] = repValues[i]; });

  var tSheet = getTreatmentSheet_();
  var tValues = tSheet.getDataRange().getValues();
  var tHeaders = tValues[0];
  var key = treatmentReportKey_(report);
  var requests = [];
  for (var i = 1; i < tValues.length; i++) {
    var r = {};
    tHeaders.forEach(function (h, j) { r[h] = tValues[i][j]; });
    if (!r.id || r.parent_id || treatmentReportKey_(r) !== key) continue;
    r._row = i + 1;
    r._values = tValues[i];
    requests.push(r);
  }
  return { repSheet: repSheet, repRow: repRow, repHeaders: repHeaders, report: report, tSheet: tSheet, tHeaders: tHeaders, requests: requests };
}

function writeRequestFields_(ctx, req, fields) {
  var row = req._values.slice();
  Object.keys(fields).forEach(function (k) {
    var col = ctx.tHeaders.indexOf(k);
    if (col > -1) row[col] = fields[k];
  });
  ctx.tSheet.getRange(req._row, 1, 1, row.length).setValues([row]);
}

/** Chạy fn trong khoá chung (1 đơn / 1 lần khoá — đơn hàng loạt không chặn người khác lâu). */
function withReceiveLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chạy fn(reportId) cho nhiều đơn (chọn nhiều ở màn Nhận hàng). Khoá riêng từng đơn để tổ
 * trưởng lưu báo cáo xen giữa được; gần hết giới hạn thời gian của Google thì dừng, báo số
 * đơn chưa làm để bấm lại. Đơn lỗi (vd người khác vừa xử lý) bỏ qua, không làm hỏng cả lượt.
 */
var RECEIVE_BATCH_MAX_ = 200;
var RECEIVE_BATCH_TIME_MS_ = 240000;

function runReceiveBatch_(reportIds, fn) {
  var seen = {};
  var ids = (reportIds || []).map(String).filter(function (id) {
    if (!id || seen[id]) return false;
    seen[id] = true;
    return true;
  });
  if (!ids.length) return { ok: false, error: 'Chưa chọn đơn nào.' };
  if (ids.length > RECEIVE_BATCH_MAX_) return { ok: false, error: 'Mỗi lần chọn tối đa ' + RECEIVE_BATCH_MAX_ + ' đơn.' };
  var start = Date.now();
  var done = [], failed = [], remaining = 0;
  ids.forEach(function (id) {
    if (Date.now() - start > RECEIVE_BATCH_TIME_MS_) { remaining++; return; }
    var res;
    try {
      res = withReceiveLock_(function () { return fn(id); });
    } catch (e) {
      res = { ok: false, error: e && e.message ? e.message : String(e) };
    }
    if (res.ok) done.push({ id: id, code: res.code || '' });
    else failed.push({ id: id, code: res.code || '', error: res.error });
  });
  return { ok: true, done: done, failed: failed, remaining: remaining };
}

/** "Đã nhận": nhận nguyên mã báo cáo (mọi loại lỗi đang chờ nhận). */
function receiveReport(token, reportId) {
  var user = requireReceiver_(token);
  return withReceiveLock_(function () { return receiveOne_(user, reportId); });
}

/** "Đã nhận" nhiều đơn một lúc. */
function receiveReports(token, reportIds) {
  var user = requireReceiver_(token);
  return runReceiveBatch_(reportIds, function (id) { return receiveOne_(user, id); });
}

function receiveOne_(user, reportId) {
  var ctx = loadReportWithRequests_(reportId);
  if (!ctx) return { ok: false, error: 'Không tìm thấy báo cáo.' };
  var waiting = ctx.requests.filter(function (r) { return r.status === REQUEST_STATUS.WAITING; });
  if (!waiting.length) return { ok: false, code: ctx.report.display_code || '', error: 'Đơn này đã được xử lý (có thể người khác vừa bấm) — tải lại danh sách.' };
  var now = new Date();
  waiting.forEach(function (w) {
    writeRequestFields_(ctx, w, {
      status: REQUEST_STATUS.RECEIVED, status_updated_at: now, status_updated_by: user.id,
      received_at: now, received_by: user.id, received_by_name: user.full_name
    });
  });
  recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, reportId, 'receive', null, {
    code: ctx.report.display_code, requests: waiting.map(function (w) { return w.id; })
  });
  return { ok: true, code: ctx.report.display_code || '' };
}

/** "Không nhận": trả lại chuyền cả mã báo cáo, kèm lý do (bắt buộc). Báo cáo không được tính. */
function rejectReport(token, reportId, reason) {
  var user = requireReceiver_(token);
  reason = String(reason || '').trim().slice(0, 300);
  if (!reason) return { ok: false, error: 'Nhập lý do không nhận.' };
  return withReceiveLock_(function () { return rejectOne_(user, reportId, reason); });
}

/** "Không nhận" nhiều đơn một lúc, chung 1 lý do. */
function rejectReports(token, reportIds, reason) {
  var user = requireReceiver_(token);
  reason = String(reason || '').trim().slice(0, 300);
  if (!reason) return { ok: false, error: 'Nhập lý do không nhận.' };
  return runReceiveBatch_(reportIds, function (id) { return rejectOne_(user, id, reason); });
}

function rejectOne_(user, reportId, reason) {
  var ctx = loadReportWithRequests_(reportId);
  if (!ctx) return { ok: false, error: 'Không tìm thấy báo cáo.' };
  var waiting = ctx.requests.filter(function (r) { return r.status === REQUEST_STATUS.WAITING; });
  if (!waiting.length) return { ok: false, code: ctx.report.display_code || '', error: 'Đơn này đã được xử lý (có thể người khác vừa bấm) — tải lại danh sách.' };
  var now = new Date();
  waiting.forEach(function (w) {
    writeRequestFields_(ctx, w, {
      status: REQUEST_STATUS.REJECTED, status_updated_at: now, status_updated_by: user.id, completed_at: now,
      received_at: now, received_by: user.id, received_by_name: user.full_name, receive_note: reason
    });
  });
  var stillCounted = ctx.requests.some(function (r) {
    return r.status !== REQUEST_STATUS.WAITING && r.status !== REQUEST_STATUS.REJECTED;
  });
  var cascaded = excludeRejectedFromReport_(user, ctx, waiting, !stillCounted, reason, now);
  recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, reportId, 'reject', null, {
    code: ctx.report.display_code, requests: waiting.map(function (w) { return w.id; }), reason: reason
  });
  clearUrgentFlagIfPoFinished_(user, requestUrgentKey_(ctx.report));
  return { ok: true, code: ctx.report.display_code || '', cascaded: cascaded };
}

/**
 * Bỏ phần bị Không nhận ra khỏi báo cáo: trừ đúng số lượng các loại lỗi bị trả; nếu cả mã
 * bị trả (không còn phần nào được nhận) thì Input cũng về 0 — báo cáo coi như không tính.
 * Tính lại Output/Tồn và lan truyền Tồn cũ cho các báo cáo sau cùng đơn (applyCascade_).
 */
function excludeRejectedFromReport_(user, ctx, rejected, wholeReport, reason, now) {
  var report = ctx.report;
  var before = {};
  Object.keys(report).forEach(function (k) { before[k] = report[k]; });
  var parts = [];
  rejected.forEach(function (r) {
    var field = defectFieldByType_(r.defect_type);
    if (field) report[field] = Math.max(0, toNumber_(report[field]) - toNumber_(r.qty));
    parts.push(defectLabelOf_(r) + ' ' + toNumber_(r.qty));
  });
  if (wholeReport) {
    if (report.input_qty !== '' && toNumber_(report.input_qty) !== 0) parts.push('Input ' + toNumber_(report.input_qty));
    report.input_qty = 0;
  }
  report.report_date = report.report_date ? formatDateKey_(report.report_date) : report.report_date;
  report.output_qty = sumQty_(report);
  report.remaining_qty = toNumber_(report.carry_over_qty) + toNumber_(report.input_qty) - report.output_qty;
  var note = 'Không nhận lúc ' + fmtTime_(now) + ' (' + user.full_name + '), không tính: ' + parts.join(', ') + '. Lý do: ' + reason;
  report.receive_note = report.receive_note ? report.receive_note + ' | ' + note : note;
  report.updated_by = user.id;
  report.updated_at = now;
  ctx.repSheet.getRange(ctx.repRow, 1, 1, ctx.repHeaders.length).setValues([ctx.repHeaders.map(function (h) {
    return report[h] !== undefined ? report[h] : '';
  })]);
  recordAudit_(user, SHEET_NAMES.DEFECT_REPORTS, report.id, 'reject_exclude', before, report);
  var chain = getForwardChain_(report.line, report.jo_number, report.color, report.report_date, report.id, deptOf_(report));
  return chain.length ? applyCascade_(ctx.repSheet, ctx.repHeaders, chain, report, user) : 0;
}

/**
 * Manager đánh dấu / bỏ "Đơn khẩn" ngay trên trang Nhận hàng. Khẩn theo đơn (Line+JO+Màu)
 * như menu Điều độ: mọi báo cáo cùng đơn đều lên đầu, hàng đợi xử lý cũng thấy khẩn; xử lý
 * xong hết đơn thì cờ tự gỡ (clearUrgentFlagIfPoFinished_).
 */
function setReceivingUrgent(token, reportId, on, opts) {
  var user = requireManager_(token);
  opts = opts || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var report = sheetToObjects_(getReportsSheet_()).filter(function (r) { return String(r.id) === String(reportId); })[0];
    if (!report) return { ok: false, error: 'Không tìm thấy báo cáo.' };
    var key = requestUrgentKey_(report);
    var sheet = getUrgentFlagsSheet_();
    var flags = sheetToObjects_(sheet).filter(function (f) { return requestUrgentKey_(f) === key; });
    if (on) {
      var res = upsertUrgentFlag_(user, report.line, report.jo_number, report.color, opts.ship_date,
        opts.note || ('Đánh dấu ở Nhận hàng (' + (report.display_code || '') + ')'));
      if (!res.ok) return res;
    } else {
      flags.sort(function (a, b) { return b._row - a._row; }).forEach(function (f) {
        sheet.deleteRow(f._row);
        recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, f.id, 'delete', f, null);
      });
    }
    return { ok: true, code: report.display_code || '' };
  } finally {
    lock.releaseLock();
  }
}

/** Bấm nhầm "Đã nhận": đưa về Chờ xác nhận — chỉ khi chưa yêu cầu nào bắt đầu làm. */
function unreceiveReport(token, reportId) {
  var user = requireReceiver_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ctx = loadReportWithRequests_(reportId);
    if (!ctx) return { ok: false, error: 'Không tìm thấy báo cáo.' };
    var received = ctx.requests.filter(function (r) { return r.status === REQUEST_STATUS.RECEIVED; });
    if (!received.length) return { ok: false, error: 'Đơn này chưa được nhận.' };
    var started = ctx.requests.some(function (r) {
      return r.status !== REQUEST_STATUS.RECEIVED && r.status !== REQUEST_STATUS.WAITING;
    });
    if (started) return { ok: false, error: 'Đơn đã bắt đầu làm — không bỏ nhận được nữa.' };
    var now = new Date();
    received.forEach(function (r) {
      writeRequestFields_(ctx, r, {
        status: REQUEST_STATUS.WAITING, status_updated_at: now, status_updated_by: user.id,
        received_at: '', received_by: '', received_by_name: ''
      });
    });
    recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, reportId, 'unreceive', null, {
      code: ctx.report.display_code, requests: received.map(function (r) { return r.id; })
    });
    return { ok: true, code: ctx.report.display_code || '' };
  } finally {
    lock.releaseLock();
  }
}
