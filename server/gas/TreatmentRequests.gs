/**
 * TreatmentRequests.gs — theo dõi từng yêu cầu tẩy bẩn theo thời gian thực
 * (dùng cho dashboard tablet/TV). Sheet dữ liệu tách riêng khỏi DefectReports
 * (báo cáo tổng hợp cuối ngày theo Line), nhưng KHÔNG có form nhập liệu riêng —
 * yêu cầu được tự động sinh ra từ đúng form "Nhập liệu" hiện có (xem
 * createTreatmentRequestsFromReport_, gọi từ DefectReports.gs/createReport).
 *
 * Quy tắc đã chốt với người dùng:
 * - 3 trạng thái: Chờ xác nhận -> Đang tẩy -> Hoàn tất.
 * - "Trễ" tự động: yêu cầu tạo ngày hôm trước trở về trước mà CHƯA Hoàn tất.
 * - "Khẩn": Manager gắn tay ở "Điều độ năng lực" (bảng UrgentFlags, theo Line+JO#+Màu) —
 *   độc lập với "Trễ", nhưng cũng được đẩy lên đầu hàng đợi (sau các đơn Trễ).
 * - Bất kỳ ai đăng nhập (Employee/Manager) đều bấm chuyển trạng thái được, vì đây
 *   là hàng đợi chung của cả tổ, không phải dữ liệu riêng của từng người.
 */

function getTreatmentSheet_() {
  return getSheet_(SHEET_NAMES.TREATMENT_REQUESTS);
}

/** Đã kết thúc: Hoàn tất, phần trả về đã được EX duyệt, hoặc Không nhận (trả lại chuyền).
 * "Chờ EX duyệt" vẫn là đang mở. */
function isClosedStatus_(status) {
  return status === REQUEST_STATUS.DONE || status === REQUEST_STATUS.RETURNED || status === REQUEST_STATUS.REJECTED ||
    status === REQUEST_STATUS.CLOSED;
}

function isRequestOverdue_(request) {
  if (isClosedStatus_(request.status)) return false;
  return formatDateKey_(request.created_at) < todayKey_();
}

function formatDurationLabel_(ms) {
  if (ms < 0) ms = 0;
  var totalMinutes = Math.floor(ms / 60000);
  var h = Math.floor(totalMinutes / 60);
  var m = totalMinutes % 60;
  return h + 'h ' + m + 'p';
}

function requestUrgentKey_(r) {
  return String(r.line) + '|' + String(r.jo_number) + '|' + String(r.color);
}

/**
 * Khoá đối chiếu 1 TreatmentRequest với ĐÚNG báo cáo (DefectReports) đã sinh ra nó —
 * dựa vào Line+JO#+Màu+created_at (createTreatmentRequestsFromReport_ luôn copy y hệt
 * report.created_at khi tạo request con), không cần thêm cột report_id riêng.
 */
function treatmentReportKey_(r) {
  return deptOf_(r) + '|' + String(r.line) + '|' + String(r.jo_number) + '|' + String(r.color) + '|' + new Date(r.created_at).getTime();
}

/** "Đang tẩy" (Tẩy bẩn) / "Đang sửa" (Mending) — cùng 1 trạng thái dang_tay. */
function processingLabelOf_(dept) {
  return deptOf_({ dept: dept }) === DEPTS.MENDING ? 'Đang sửa' : 'Đang tẩy';
}

function statusLabelOf_(r) {
  if (r.status === REQUEST_STATUS.PROCESSING) return processingLabelOf_(r.dept);
  return REQUEST_STATUS_LABELS[r.status] || r.status;
}

/** Map key(treatmentReportKey_) -> display_code của đúng báo cáo gốc — dùng để Real-time
 * hiển thị ĐÚNG 1 mã PRO đã lưu ở DefectReports, không tự tính lại mã riêng nữa. */
function getReportDisplayCodeMap_() {
  var map = {};
  sheetToObjects_(getReportsSheet_()).forEach(function (r) {
    if (!r.created_at) return;
    map[treatmentReportKey_(r)] = r.display_code || '';
  });
  return map;
}

/**
 * Map key(treatmentReportKey_) -> {total, done, processing, waiting} — gom các
 * TreatmentRequests con theo đúng báo cáo gốc, để tính trạng thái xử lý tổng hợp hiển
 * thị ở Danh sách/Điều độ năng lực (dùng chung 1 nguồn với Real-time, không tính riêng).
 */
function getReportTreatmentSummaryMap_() {
  var map = {};
  sheetToObjects_(getTreatmentSheet_()).forEach(function (r) {
    var key = treatmentReportKey_(r);
    var s = map[key] || (map[key] = { total: 0, done: 0, returned: 0, rejected: 0, closed: 0, pendingEx: 0, processing: 0, received: 0, waiting: 0 });
    s.total++;
    if (r.status === REQUEST_STATUS.DONE) s.done++;
    else if (r.status === REQUEST_STATUS.CLOSED) s.closed++;
    else if (r.status === REQUEST_STATUS.RETURNED) s.returned++;
    else if (r.status === REQUEST_STATUS.REJECTED) s.rejected++;
    else if (r.status === REQUEST_STATUS.PENDING_EX) s.pendingEx++;
    else if (r.status === REQUEST_STATUS.PROCESSING) s.processing++;
    else if (r.status === REQUEST_STATUS.RECEIVED) s.received++;
    else s.waiting++;
  });
  return map;
}

/** Chuyển {total,done,processing,waiting} thành 1 nhãn dễ hiểu + tier để tô màu badge. */
function summarizeTreatmentStatus_(s, dept) {
  if (!s || s.total === 0) return { label: '—', tier: 'none' };
  var closed = s.done + (s.returned || 0) + (s.rejected || 0) + (s.closed || 0);
  if (s.rejected && s.rejected === s.total) return { label: 'Không nhận', tier: 'rejected' };
  if (closed === s.total && s.closed && !s.done && !s.returned) return { label: 'Đã đóng', tier: 'closed' };
  if (closed === s.total) return { label: s.returned ? 'Hoàn tất (có trả về)' : (s.closed ? 'Hoàn tất (có đóng)' : 'Hoàn tất'), tier: 'done' };
  if (s.pendingEx) return { label: 'Trả về', tier: 'ex' };
  if (closed > 0 || s.processing > 0) return { label: processingLabelOf_(dept) + ' (' + closed + '/' + s.total + ')', tier: 'processing' };
  if (s.received) return { label: s.waiting ? 'Đã nhận (' + s.received + '/' + s.total + ')' : 'Đã nhận', tier: 'received' };
  return { label: 'Chờ xác nhận', tier: 'waiting' };
}

/**
 * "Trễ" hợp nhất: yêu cầu tạo từ hôm trước chưa xong, HOẶC đơn hàng (Line+JO+Màu) của nó
 * đã quá hạn chốt giao hàng (ship_date PLAN - buffer_days) — 1 khái niệm "Trễ" duy nhất
 * dùng chung với Điều độ năng lực, thay vì tách rời như trước (đơn quá hạn xuất PLAN
 * trước đây không hiện Trễ ở Danh sách/Real-time cho tới khi CHÍNH yêu cầu đó cũng đã
 * tồn từ hôm trước).
 */
function isDeadlinePassed_(request, deadlineIndex) {
  if (isClosedStatus_(request.status)) return false;
  var deadline = deadlineIndex && deadlineIndex[requestUrgentKey_(request)];
  return !!deadline && deadline < todayKey_();
}

function requestToClientObject_(r, urgentMap, codeMap, deadlineIndex, assignmentMap) {
  var createdAt = new Date(r.created_at);
  var dept = deptOf_(r);
  var workers = (assignmentMap && assignmentMap[r.id]) || [];
  var taskOverdue = isRequestOverdue_(r);
  var deadline = (deadlineIndex && deadlineIndex[requestUrgentKey_(r)]) || '';
  var deadlinePassed = isDeadlinePassed_(r, deadlineIndex);
  var isOverdue = taskOverdue || deadlinePassed;
  var isManualUrgent = !!(urgentMap && urgentMap[requestUrgentKey_(r)]);
  var leadtimeLabel;
  if (isClosedStatus_(r.status)) {
    leadtimeLabel = formatDurationLabel_(new Date(r.completed_at) - createdAt);
  } else if (taskOverdue) {
    var days = Math.floor((new Date() - createdAt) / 86400000);
    leadtimeLabel = 'Trễ ' + Math.max(days, 1) + ' ngày';
  } else if (deadlinePassed) {
    var lateDays = Math.floor((new Date() - parseDateKeyLocal_(deadline)) / 86400000);
    leadtimeLabel = 'Quá hạn xuất ' + Math.max(lateDays, 1) + ' ngày';
  } else {
    leadtimeLabel = formatDurationLabel_(new Date() - createdAt);
  }
  return {
    id: r.id,
    dept: dept,
    dept_label: DEPT_LABELS[dept],
    workers_label: workersLabelOf_(workers),
    workers: workers.map(function (w) { return { worker_id: w.worker_id, worker_name: w.worker_name, qty: w.qty }; }),
    display_code: (codeMap && codeMap[treatmentReportKey_(r)]) || '',
    created_label: Utilities.formatDate(createdAt, 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm'),
    created_by_name: r.created_by_name,
    line: r.line, pu: r.pu, jo_number: cellText_(r.jo_number), color: cellText_(r.color),
    defect_type: r.defect_type,
    defect_label: defectLabelOf_(r),
    qty: r.qty,
    status: r.status,
    status_label: statusLabelOf_(r),
    is_overdue: isOverdue,
    is_deadline_overdue: deadlinePassed,
    deadline: deadline,
    is_manual_urgent: isManualUrgent,
    urgent_flag_id: (urgentMap && urgentMap[requestUrgentKey_(r)] && urgentMap[requestUrgentKey_(r)].id) || '',
    urgent_info: isManualUrgent ? urgentInfoText_(urgentMap[requestUrgentKey_(r)]) : '',
    urgent_ship_date: isManualUrgent ? urgentMap[requestUrgentKey_(r)].ship_date : '',
    urgent_note: isManualUrgent ? urgentMap[requestUrgentKey_(r)].note : '',
    leadtime_label: leadtimeLabel,
    // Trả về / EX duyệt — ex_note có cả khi EX từ chối (đơn quay lại Đang tẩy/sửa) để
    // người làm thấy lý do.
    return_reason: r.return_reason || '',
    returned_label: r.returned_at ? Utilities.formatDate(new Date(r.returned_at), 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm') : '',
    pending_ex_label: (r.status === REQUEST_STATUS.PENDING_EX && r.returned_at) ? formatDurationLabel_(new Date() - new Date(r.returned_at)) : '',
    ex_note: r.ex_note || '',
    // Nhận hàng: ai nhận/lúc nào; nhận lệch số thì kèm số tổ trưởng nhập ban đầu + lý do.
    received_label: r.received_at
      ? Utilities.formatDate(new Date(r.received_at), 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm') + (r.received_by_name ? ' · ' + r.received_by_name : '')
      : '',
    original_qty: r.original_qty === '' || r.original_qty === undefined || r.original_qty === null ? '' : toNumber_(r.original_qty),
    receive_note: r.receive_note || ''
  };
}

/** Nhãn loại lỗi hiển thị — "Bẩn khác"/"Lỗi khác" kèm tên lỗi tổ trưởng tự gõ (vd "Bẩn khác: bụi phấn"). */
function defectLabelOf_(r) {
  var label = DEFECT_TYPE_LABELS[r.defect_type] || r.defect_type;
  var isOther = r.defect_type === 'stain_other' || r.defect_type === 'mending_other';
  return (isOther && r.defect_note) ? label + ': ' + r.defect_note : label;
}

// Map field số lượng trong DefectReports -> loại lỗi tương ứng bên TreatmentRequests
// (gồm cả 2 bộ phận — báo cáo chỉ có giá trị ở các ô của đúng bộ phận của nó).
var DEFECT_QTY_FIELD_MAP_ = {
  oil_machine_qty: 'oil_machine',
  oil_black_qty: 'oil_black',
  stain_normal_qty: 'stain_normal',
  stain_pen_qty: 'stain_pen',
  stain_chemical_qty: 'stain_chemical',
  other_stain_qty: 'stain_other',
  torn_qty: 'torn',
  fabric_cutting_qty: 'fabric_cutting',
  fabric_sewing_qty: 'fabric_sewing',
  mending_other_qty: 'mending_other'
};
var DEFECT_NOTE_FIELD_ = { other_stain_qty: 'other_stain_name', mending_other_qty: 'mending_other_name' };

/**
 * Tự tạo yêu cầu theo dõi (TreatmentRequests) ngay khi nộp form Nhập liệu —
 * mỗi loại lỗi có số lượng > 0 trong bản ghi vừa tạo sẽ thành 1 yêu cầu riêng,
 * vào thẳng hàng đợi "Chờ xác nhận" trên màn Theo dõi Real-time. Không có form
 * tạo yêu cầu riêng nữa — Nhập liệu là nơi duy nhất tạo yêu cầu.
 */
function createTreatmentRequestsFromReport_(user, report) {
  var rows = [];
  Object.keys(DEFECT_QTY_FIELD_MAP_).forEach(function (field) {
    var qty = toNumber_(report[field]);
    if (qty <= 0) return;
    var now = report.created_at;
    var record = {
      id: Utilities.getUuid(),
      created_at: now,
      created_by: user.id,
      created_by_name: user.full_name,
      line: report.line,
      pu: report.pu,
      pic: '',
      jo_number: report.jo_number,
      color: report.color,
      defect_type: DEFECT_QTY_FIELD_MAP_[field],
      qty: qty,
      status: REQUEST_STATUS.WAITING,
      status_updated_at: now,
      status_updated_by: user.id,
      completed_at: '',
      defect_note: DEFECT_NOTE_FIELD_[field] ? (report[DEFECT_NOTE_FIELD_[field]] || '') : '',
      dept: deptOf_(report)
    };
    rows.push(TREATMENT_REQUEST_COLUMNS.map(function (c) { return record[c] !== undefined ? record[c] : ''; }));
  });
  if (rows.length === 0) return;
  var sheet = getTreatmentSheet_();
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, TREATMENT_REQUEST_COLUMNS.length).setValues(rows);
  // recordAudit_ của báo cáo chạy TRƯỚC bước này -> đổi phiên bản lần nữa để màn tự làm
  // mới chắc chắn thấy các yêu cầu vừa sinh.
  bumpDataVersion_();
}

// Báo cáo mang 1 trong 2 nhãn này là dữ liệu LỊCH SỬ/TEST, không phải việc đang chờ xử
// lý thật — không bao giờ được sinh "yêu cầu xử lý" (Real-time) cho các báo cáo này.
function isHistoricalOrTestReport_(r) {
  var name = String(r.created_by_name || '');
  return name.indexOf('(import dữ liệu cũ)') > -1 || name.indexOf('(dữ liệu test)') > -1;
}

/**
 * Chạy TAY 1 LẦN (từ trình soạn thảo Apps Script) để vá các báo cáo CŨ đã bị "mồ côi"
 * từ trước khi có createTreatmentRequestsForDeltas_ — tức báo cáo có số lượng lỗi > 0
 * nhưng chưa từng có "yêu cầu xử lý" nào (vì lúc tạo report ban đầu để 0, sau đó sửa
 * thêm số liệu trước khi có bản vá này). Chỉ tạo cho báo cáo CHƯA CÓ yêu cầu nào —
 * không đụng tới báo cáo đã có ít nhất 1 yêu cầu (tránh tạo trùng), và BỎ QUA báo cáo
 * import dữ liệu cũ/dữ liệu test (không phải việc đang chờ xử lý thật).
 */
function backfillMissingTreatmentRequests() {
  var manager = sheetToObjects_(getSheet_(SHEET_NAMES.USERS))
    .filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (!manager) { Logger.log('Không tìm thấy tài khoản Manager.'); return; }

  var summaryMap = getReportTreatmentSummaryMap_();
  var reports = sheetToObjects_(getReportsSheet_())
    .filter(function (r) { return r.jo_number && r.color && !isHistoricalOrTestReport_(r); });
  var fixed = 0;
  reports.forEach(function (r) {
    var hasAnyRequest = !!summaryMap[treatmentReportKey_(r)];
    if (hasAnyRequest) return;
    var hasDefectQty = Object.keys(DEFECT_QTY_FIELD_MAP_).some(function (field) { return toNumber_(r[field]) > 0; });
    if (!hasDefectQty) return;
    createTreatmentRequestsFromReport_(manager, r);
    fixed++;
  });
  Logger.log('Đã vá ' + fixed + ' báo cáo bị "mồ côi" (có số lượng lỗi nhưng chưa có yêu cầu xử lý).');
  return { fixed: fixed };
}

/**
 * DỌN LẠI hậu quả của lần chạy backfillMissingTreatmentRequests TRƯỚC KHI có bản vá
 * loại trừ dữ liệu cũ/test ở trên — lần chạy đó đã lỡ tạo hàng loạt "yêu cầu xử lý" giả
 * cho dữ liệu import lịch sử/test, làm hàng đợi Real-time bị ngập rác. Chạy TAY 1 LẦN
 * để xoá đúng các yêu cầu đó (không đụng tới yêu cầu của báo cáo thật).
 */
function cleanupBackfilledLegacyTreatmentRequests() {
  var legacyKeys = {};
  sheetToObjects_(getReportsSheet_()).forEach(function (r) {
    if (isHistoricalOrTestReport_(r)) legacyKeys[treatmentReportKey_(r)] = true;
  });

  var sheet = getTreatmentSheet_();
  var toDelete = sheetToObjects_(sheet).filter(function (r) { return legacyKeys[treatmentReportKey_(r)]; });
  toDelete.sort(function (a, b) { return b._row - a._row; }).forEach(function (r) { sheet.deleteRow(r._row); });

  Logger.log('Đã xoá ' + toDelete.length + ' yêu cầu xử lý giả tạo ra nhầm từ dữ liệu import/test.');
  return { deleted: toDelete.length };
}

/**
 * Khi SỬA 1 báo cáo mà 1 hay nhiều ô loại lỗi được TĂNG số lượng so với trước khi sửa
 * (vd lúc tạo chỉ nhập Input, sau đó mới bổ sung số lượng lỗi cụ thể), tự tạo thêm yêu
 * cầu xử lý cho đúng phần TĂNG THÊM đó — y hệt lúc tạo báo cáo mới (tái dùng
 * createTreatmentRequestsFromReport_ với 1 báo cáo "ảo" chỉ chứa phần chênh lệch).
 * Dùng created_at của báo cáo GỐC (không đổi khi sửa) để yêu cầu mới vẫn tra đúng được
 * mã PRO/trạng thái tổng hợp về đúng báo cáo đó (xem treatmentReportKey_). Không xử lý
 * trường hợp giảm số lượng — hiếm gặp, ngoài phạm vi vấn đề đang gặp.
 */
function createTreatmentRequestsForDeltas_(user, merged, existing) {
  if (isHistoricalOrTestReport_(merged)) return; // dữ liệu import cũ/test — không tạo việc "thật" trên Real-time
  var deltaReport = {
    created_at: merged.created_at, line: merged.line, pu: merged.pu, jo_number: merged.jo_number, color: merged.color,
    dept: deptOf_(merged), other_stain_name: merged.other_stain_name, mending_other_name: merged.mending_other_name
  };
  var hasDelta = false;
  Object.keys(DEFECT_QTY_FIELD_MAP_).forEach(function (field) {
    var delta = toNumber_(merged[field]) - toNumber_(existing[field]);
    deltaReport[field] = delta > 0 ? delta : 0;
    if (delta > 0) hasDelta = true;
  });
  if (!hasDelta) return;
  createTreatmentRequestsFromReport_(user, deltaReport);
}

/**
 * Chỉ đi tới: Đã nhận (Nhân viên xác nhận bấm ở trang Nhận hàng — Receiving.gs) ->
 * Đang tẩy/sửa (BẮT BUỘC kèm người làm + số lượng mỗi người, tổng = SL của yêu cầu)
 * -> Hoàn tất. Đơn "Chờ xác nhận" (hàng chưa được nhận) KHÔNG bắt đầu được. Nhân viên tẩy bẩn chỉ chuyển đơn Tẩy bẩn,
 * nhân viên mending chỉ chuyển đơn Mending; Manager chuyển được cả hai.
 */
function updateTreatmentRequestStatus(token, id, newStatus, workers) {
  var user = requireAuth_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getTreatmentSheet_();
    var row = findRowById_(sheet, id);
    if (row === -1) return { ok: false, error: 'Không tìm thấy yêu cầu.' };

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var oldValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
    var request = {};
    headers.forEach(function (h, i) { request[h] = oldValues[i]; });
    var dept = deptOf_(request);

    if (user.role !== ROLES.MANAGER && user.role !== DEPT_HANDLER_ROLE[dept]) {
      throw new Error('AUTH: Chỉ ' + ROLE_LABELS[DEPT_HANDLER_ROLE[dept]] + '/Manager mới được chuyển trạng thái đơn ' + DEPT_LABELS[dept] + '.');
    }
    if (request.status === REQUEST_STATUS.WAITING && newStatus === REQUEST_STATUS.PROCESSING) {
      return { ok: false, error: 'Đơn chưa được nhận hàng — chờ Nhân viên xác nhận bấm "Đã nhận" rồi mới bắt đầu được.' };
    }
    var allowedNext = {};
    allowedNext[REQUEST_STATUS.RECEIVED] = REQUEST_STATUS.PROCESSING;
    allowedNext[REQUEST_STATUS.PROCESSING] = REQUEST_STATUS.DONE;
    if (allowedNext[request.status] !== newStatus) {
      return { ok: false, error: 'Trạng thái không hợp lệ (có thể đơn vừa được người khác cập nhật — tải lại trang).' };
    }
    if (newStatus === REQUEST_STATUS.PROCESSING) {
      var assignErr = saveWorkAssignments_(user, request, workers);
      if (assignErr) return { ok: false, error: assignErr };
    }
    return applyStatusChange_(user, sheet, row, headers, oldValues, request, newStatus);
  } finally {
    lock.releaseLock();
  }
}

function applyStatusChange_(user, sheet, row, headers, oldValues, request, newStatus) {
  var id = request.id;
  var now = new Date();

  sheet.getRange(row, headers.indexOf('status') + 1).setValue(newStatus);
  sheet.getRange(row, headers.indexOf('status_updated_at') + 1).setValue(now);
  sheet.getRange(row, headers.indexOf('status_updated_by') + 1).setValue(user.id);
  if (newStatus === REQUEST_STATUS.DONE) {
    sheet.getRange(row, headers.indexOf('completed_at') + 1).setValue(now);
  }

  recordAudit_(user, SHEET_NAMES.TREATMENT_REQUESTS, id, 'status_update', oldValues, { status: newStatus });

  var urgentCleared = false;
  if (newStatus === REQUEST_STATUS.DONE) {
    urgentCleared = clearUrgentFlagIfPoFinished_(user, requestUrgentKey_(request));
  }
  return { ok: true, urgentCleared: urgentCleared };
}

/**
 * Đơn khẩn chỉ có ý nghĩa khi đơn còn việc đang chờ — khi yêu cầu CUỐI CÙNG của đơn
 * (Line + JO# + Màu) được Hoàn tất thì tự gỡ cờ khẩn, để báo cáo lỗi mới sau này của
 * đơn đó bắt đầu lại theo trạng thái bình thường (không bị khẩn "sót lại" từ lần trước).
 */
function clearUrgentFlagIfPoFinished_(user, key) {
  var stillActive = sheetToObjects_(getTreatmentSheet_()).some(function (r) {
    return requestUrgentKey_(r) === key && !isClosedStatus_(r.status);
  });
  if (stillActive) return false;

  var flagSheet = getUrgentFlagsSheet_();
  var flags = sheetToObjects_(flagSheet).filter(function (f) {
    return (String(f.line) + '|' + String(f.jo_number) + '|' + String(f.color)) === key;
  });
  flags.sort(function (a, b) { return b._row - a._row; }).forEach(function (f) {
    flagSheet.deleteRow(f._row);
    recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, f.id, 'auto_delete', f, { reason: 'Đơn đã Hoàn tất xử lý' });
  });
  return flags.length > 0;
}

var LEADER_DONE_LOOKBACK_DAYS_ = 7;

/**
 * Hàng đợi yêu cầu xử lý: Khẩn trước, rồi Trễ, rồi FIFO. Tổ trưởng chỉ thấy đơn của
 * chuyền mình (cùng phạm vi PU/Line như Danh sách báo cáo) và thấy cả đơn đã Hoàn tất
 * trong 7 ngày gần nhất (xếp cuối) để biết đơn mình nhập đã tẩy xong chưa.
 */
function listTreatmentRequests(token, opts) {
  var user = requireAuth_(token);
  opts = opts || {};
  // Đọc phiên bản TRƯỚC khi đọc dữ liệu: nếu có ghi xen giữa thì máy khách giữ phiên bản
  // cũ hơn -> lần tự làm mới sau vẫn tải lại, không bỏ sót.
  var version = getDataVersion_();
  if (opts.sinceVersion && opts.sinceVersion === version) return { ok: true, unchanged: true, version: version };
  enableReadMemo_();
  var urgentMap = getUrgentFlagKeyMap_();
  var codeMap = getReportDisplayCodeMap_();
  var deadlineIndex = getDeadlineIndex_();
  var assignmentMap = getAssignmentMap_();
  var requests = sheetToObjects_(getTreatmentSheet_());
  var isLeader = isLineScopedRole_(user);
  var hasDateRange = !!(opts.dateFrom || opts.dateTo);
  if (isLeader) requests = userScopeFilter_(user, requests);
  if (opts.dept) requests = requests.filter(function (r) { return deptOf_(r) === opts.dept; });
  if (opts.status) {
    // Lọc đúng 1 trạng thái (vd trang Duyệt trả về chỉ lấy "Chờ EX duyệt").
    requests = requests.filter(function (r) { return r.status === opts.status; });
  } else if (hasDateRange) {
    // Xem lịch sử: mọi trạng thái, lọc theo ngày tạo yêu cầu.
    requests = requests.filter(function (r) {
      var key = formatDateKey_(r.created_at);
      return (!opts.dateFrom || key >= opts.dateFrom) && (!opts.dateTo || key <= opts.dateTo);
    });
  } else if (isLeader) {
    var doneCutoff = Date.now() - LEADER_DONE_LOOKBACK_DAYS_ * 86400000;
    requests = requests.filter(function (r) {
      return !isClosedStatus_(r.status) || new Date(r.completed_at).getTime() >= doneCutoff;
    });
  } else if (!opts.includeDone) {
    requests = requests.filter(function (r) { return !isClosedStatus_(r.status); });
  }
  var joQuery = String(opts.jo || '').trim().toLowerCase();
  if (joQuery) {
    requests = requests.filter(function (r) { return String(r.jo_number).toLowerCase().indexOf(joQuery) > -1; });
  }
  // Đơn được Manager gắn tay "Đơn khẩn" luôn lên ĐẦU danh sách (kể cả trên đơn Trễ tự
  // động) — vì đây là quyết định con người can thiệp trực tiếp, cần xử lý ngay lập tức.
  function tierOf(r) {
    if (isClosedStatus_(r.status)) return 3;
    if (urgentMap[requestUrgentKey_(r)]) return 0;
    if (isRequestOverdue_(r) || isDeadlinePassed_(r, deadlineIndex)) return 1;
    return 2;
  }
  requests.sort(function (a, b) {
    var tierA = tierOf(a), tierB = tierOf(b);
    if (tierA !== tierB) return tierA - tierB;
    if (tierA === 3) return new Date(b.completed_at) - new Date(a.completed_at);
    return new Date(a.created_at) - new Date(b.created_at);
  });
  var total = requests.length;
  var items = opts.limit ? requests.slice(0, opts.limit) : requests;
  var shipIndex = getPlanShipDateIndex_();
  return {
    ok: true, version: version, total: total, items: items.map(function (r) {
      var o = requestToClientObject_(r, urgentMap, codeMap, deadlineIndex, assignmentMap);
      o.plan_ship_date = shipIndex[requestUrgentKey_(r)] || '';
      return o;
    })
  };
}

function getTreatmentDashboard(token) {
  requireAuth_(token);
  enableReadMemo_();
  var deadlineIndex = getDeadlineIndex_();
  var requests = sheetToObjects_(getTreatmentSheet_());
  var active = requests.filter(function (r) { return !isClosedStatus_(r.status); });

  var waitingCount = active.filter(function (r) { return r.status === REQUEST_STATUS.WAITING; }).length;
  var processingCount = active.filter(function (r) { return r.status === REQUEST_STATUS.PROCESSING; }).length;
  var overdueCount = active.filter(function (r) { return isRequestOverdue_(r) || isDeadlinePassed_(r, deadlineIndex); }).length;

  var trendMap = {};
  var todayD = new Date();
  for (var i = 6; i >= 0; i--) {
    var d = new Date(todayD.getFullYear(), todayD.getMonth(), todayD.getDate() - i);
    trendMap[formatDateKey_(d)] = 0;
  }
  requests.forEach(function (r) {
    var key = formatDateKey_(r.created_at);
    if (trendMap[key] !== undefined) trendMap[key]++;
  });
  var trend = Object.keys(trendMap).sort().map(function (k) { return { date: k, count: trendMap[k] }; });

  var doneRecent = requests.filter(function (r) {
    return r.status === REQUEST_STATUS.DONE && r.completed_at &&
      (todayD - new Date(r.created_at)) <= 7 * 86400000;
  });
  var avgMs = 0;
  if (doneRecent.length > 0) {
    var totalMs = doneRecent.reduce(function (sum, r) { return sum + (new Date(r.completed_at) - new Date(r.created_at)); }, 0);
    avgMs = totalMs / doneRecent.length;
  }

  return {
    ok: true,
    waitingCount: waitingCount,
    processingCount: processingCount,
    overdueCount: overdueCount,
    totalActive: active.length,
    trend: trend,
    avgLeadtimeLabel: doneRecent.length > 0 ? formatDurationLabel_(avgMs) : '—'
  };
}
