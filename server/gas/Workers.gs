/**
 * Workers.gs — danh mục người làm (Tẩy bẩn/Mending, không cần tài khoản web) và phân
 * công người làm cho từng yêu cầu xử lý. Người làm được chọn lúc bấm "Bắt đầu tẩy/sửa"
 * (xem updateTreatmentRequestStatus), có thể nhiều người chia số lượng của 1 yêu cầu —
 * từ đó tính năng suất từng người (chỉ tính phần của các yêu cầu đã Hoàn tất).
 */

function getWorkersSheet_() {
  return getSheet_(SHEET_NAMES.WORKERS);
}

function getAssignmentsSheet_() {
  return getSheet_(SHEET_NAMES.WORK_ASSIGNMENTS);
}

function workerToClient_(w) {
  return { id: w.id, name: String(w.name), dept: deptOf_(w), dept_label: DEPT_LABELS[deptOf_(w)], active: w.active !== false };
}

/** Ai đăng nhập cũng lấy được (nhân viên tẩy bẩn/mending cần để chọn người làm). */
function listWorkers(token, opts) {
  requireAuth_(token);
  opts = opts || {};
  var rows = cachedSheetObjects_(SHEET_NAMES.WORKERS).map(workerToClient_);
  if (opts.dept) rows = rows.filter(function (w) { return w.dept === opts.dept; });
  if (!opts.includeInactive) rows = rows.filter(function (w) { return w.active; });
  rows.sort(function (a, b) { return a.dept === b.dept ? a.name.localeCompare(b.name, 'vi') : (a.dept < b.dept ? 1 : -1); });
  return { ok: true, workers: rows };
}

function findWorkerByName_(name, dept, excludeId) {
  var key = String(name).trim().toLowerCase();
  return sheetToObjects_(getWorkersSheet_()).filter(function (w) {
    return String(w.name).trim().toLowerCase() === key && deptOf_(w) === dept && String(w.id) !== String(excludeId || '');
  })[0];
}

function addWorker(token, input) {
  var manager = requireManager_(token);
  input = input || {};
  var name = String(input.name || '').trim().slice(0, 60);
  if (!name) return { ok: false, error: 'Nhập tên người làm.' };
  if (!DEPT_LABELS[input.dept]) return { ok: false, error: 'Chọn bộ phận.' };
  if (findWorkerByName_(name, input.dept)) return { ok: false, error: '"' + name + '" đã có trong danh mục ' + DEPT_LABELS[input.dept] + '.' };
  var record = { id: Utilities.getUuid(), name: name, dept: input.dept, active: true, created_at: new Date() };
  getWorkersSheet_().appendRow(WORKER_COLUMNS.map(function (c) { return record[c]; }));
  recordAudit_(manager, SHEET_NAMES.WORKERS, record.id, 'create', null, record);
  return { ok: true };
}

/** Sửa tên / ngưng-mở lại người làm. Không xoá hẳn để giữ đúng lịch sử năng suất cũ. */
function updateWorker(token, id, input) {
  var manager = requireManager_(token);
  input = input || {};
  var sheet = getWorkersSheet_();
  var row = findRowById_(sheet, id);
  if (row === -1) return { ok: false, error: 'Không tìm thấy người làm.' };
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var existing = sheetToObjects_(sheet).filter(function (w) { return String(w.id) === String(id); })[0];
  if (input.name !== undefined) {
    var name = String(input.name).trim().slice(0, 60);
    if (!name) return { ok: false, error: 'Tên không được để trống.' };
    if (findWorkerByName_(name, deptOf_(existing), id)) return { ok: false, error: '"' + name + '" đã có trong danh mục.' };
    sheet.getRange(row, headers.indexOf('name') + 1).setValue(name);
  }
  if (input.active !== undefined) sheet.getRange(row, headers.indexOf('active') + 1).setValue(!!input.active);
  recordAudit_(manager, SHEET_NAMES.WORKERS, id, 'update', existing, input);
  return { ok: true };
}

/** Map request_id -> [{worker_id, worker_name, qty}]. */
function getAssignmentMap_() {
  var map = {};
  sheetToObjects_(getAssignmentsSheet_()).forEach(function (a) {
    (map[a.request_id] = map[a.request_id] || []).push({ worker_id: a.worker_id, worker_name: a.worker_name, qty: toNumber_(a.qty) });
  });
  return map;
}

/** "kanh 16, hợi 10" — cùng cách ghi với cột "Người sửa hàng" trong file Excel cũ. */
function workersLabelOf_(workers) {
  return (workers || []).map(function (w) { return w.worker_name + ' ' + w.qty; }).join(', ');
}

/**
 * Kiểm tra + ghi phân công người làm cho 1 yêu cầu. Trả về chuỗi lỗi nếu không hợp lệ
 * (không ghi gì), hoặc '' nếu đã ghi. Tổng số lượng phải đúng bằng SL của yêu cầu.
 */
function saveWorkAssignments_(user, request, workers) {
  var dept = deptOf_(request);
  if (!workers || !workers.length) return 'Chọn người làm trước khi bắt đầu.';
  var directory = {};
  sheetToObjects_(getWorkersSheet_()).forEach(function (w) { directory[w.id] = w; });

  var seen = {};
  var total = 0;
  for (var i = 0; i < workers.length; i++) {
    var w = directory[workers[i].worker_id];
    var qty = toNumber_(workers[i].qty);
    if (!w || w.active === false) return 'Người làm không có trong danh mục (hoặc đã ngưng).';
    if (deptOf_(w) !== dept) return '"' + w.name + '" không thuộc bộ phận ' + DEPT_LABELS[dept] + '.';
    if (seen[w.id]) return '"' + w.name + '" bị chọn trùng.';
    if (!(qty > 0)) return 'Số lượng của "' + w.name + '" phải lớn hơn 0.';
    seen[w.id] = true;
    total += qty;
  }
  if (total !== toNumber_(request.qty)) {
    return 'Tổng số lượng chia cho người làm (' + total + ') phải bằng số lượng của đơn (' + toNumber_(request.qty) + ').';
  }

  var sheet = getAssignmentsSheet_();
  sheetToObjects_(sheet).filter(function (a) { return String(a.request_id) === String(request.id); })
    .sort(function (a, b) { return b._row - a._row; })
    .forEach(function (a) { sheet.deleteRow(a._row); });
  var now = new Date();
  var rows = workers.map(function (x) {
    var rec = {
      id: Utilities.getUuid(), request_id: request.id, dept: dept, worker_id: x.worker_id,
      worker_name: directory[x.worker_id].name, qty: toNumber_(x.qty), assigned_at: now, assigned_by: user.id
    };
    return WORK_ASSIGNMENT_COLUMNS.map(function (c) { return rec[c]; });
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, WORK_ASSIGNMENT_COLUMNS.length).setValues(rows);
  return '';
}

/**
 * Năng suất từng người: tổng SL đã xử lý XONG (yêu cầu Hoàn tất, lọc theo ngày hoàn tất)
 * + số yêu cầu tham gia. Tên lấy theo tên đã ghi lúc phân công, nên đổi tên người làm
 * sau này không làm mất số liệu cũ.
 */
function getWorkerProductivity(token, filters) {
  requireRole_(token, [ROLES.MANAGER, ROLES.EX], 'Chỉ Manager/EX mới xem được năng suất.');
  enableReadMemo_();
  filters = filters || {};
  // closedById: id -> 'done' | 'returned'. Phần trả về đã EX duyệt KHÔNG tính vào năng
  // suất (qty), chỉ hiện riêng ở cột trả về để thấy tỷ lệ không xử lý được của từng người.
  var closedById = {};
  sheetToObjects_(getTreatmentSheet_()).forEach(function (r) {
    if (!isClosedStatus_(r.status) || r.status === REQUEST_STATUS.REJECTED || r.status === REQUEST_STATUS.CLOSED || !r.completed_at) return;
    var key = formatDateKey_(r.completed_at);
    if (filters.dateFrom && key < filters.dateFrom) return;
    if (filters.dateTo && key > filters.dateTo) return;
    if (filters.dept && deptOf_(r) !== filters.dept) return;
    closedById[r.id] = r.status === REQUEST_STATUS.RETURNED ? 'returned' : 'done';
  });
  var byWorker = {};
  sheetToObjects_(getAssignmentsSheet_()).forEach(function (a) {
    var kind = closedById[a.request_id];
    if (!kind) return;
    var w = byWorker[a.worker_id] || (byWorker[a.worker_id] = {
      worker_name: a.worker_name, dept: deptOf_(a), dept_label: DEPT_LABELS[deptOf_(a)], qty: 0, returned: 0, requests: 0
    });
    if (kind === 'returned') { w.returned += toNumber_(a.qty); return; }
    w.qty += toNumber_(a.qty);
    w.requests++;
  });
  var rows = Object.keys(byWorker).map(function (k) {
    var w = byWorker[k];
    w.return_rate = (w.qty + w.returned) ? Math.round(w.returned / (w.qty + w.returned) * 1000) / 10 : 0;
    return w;
  });
  rows.sort(function (a, b) { return b.qty - a.qty; });
  return { ok: true, rows: rows };
}
