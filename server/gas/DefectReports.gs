/**
 * DefectReports.gs — CRUD cho bảng ghi lỗi tẩy bẩn (thay sheet BÁO CÁO LỖI).
 *
 * Quy tắc phân quyền (đã chốt với người dùng):
 * - PU không nhập tay, luôn suy ra từ LINE qua LineMapping. PIC không còn theo dõi
 *   trên báo cáo lỗi nữa (đã bỏ khỏi nhập liệu/hiển thị — cột 'pic' trong sheet vẫn
 *   còn nhưng luôn để trống, giữ lại chỉ để không phải dịch chuyển các cột dữ liệu
 *   cũ đã có sẵn).
 * - OUTPUT = tổng 5 loại số lượng lỗi. TỒN = TỒN CŨ + INPUT - OUTPUT.
 * - JO#/Màu BẮT BUỘC nhập (không còn là free text tuỳ chọn) — vì bộ "Điều độ năng
 *   lực" (Scheduling.gs) cần theo dõi tồn lỗi theo từng ĐƠN (PO = Line+JO#+Màu), suy
 *   ra trực tiếp từ chính các báo cáo này thay vì có màn nhập tồn riêng.
 * - TỒN CŨ không nhập tay — tự lấy đúng bằng TỒN của lần báo cáo GẦN NHẤT trước đó
 *   của CÙNG Line + JO# + Màu (không nhất thiết phải là hôm qua, nếu có ngày bị bỏ
 *   trống thì lấy số dư gần nhất). Không có báo cáo trước đó thì TỒN CŨ = 0.
 * - Employee: tạo được mọi lúc; CHỈ sửa được bản ghi do chính mình tạo VÀ report_date = hôm nay.
 *   Không được xoá bản ghi.
 * - Manager: toàn quyền tạo/sửa/xoá.
 */

function getReportsSheet_() {
  return getSheet_(SHEET_NAMES.DEFECT_REPORTS);
}

/**
 * 1 dòng để ghi vào sheet báo cáo, xếp theo ĐÚNG dòng tiêu đề đang có trong sheet (ai đó chèn
 * thêm/đổi chỗ cột trong file database thì vẫn ghi đúng tên cột). Tiêu đề hỏng (trùng tên,
 * thiếu cột) thì ghi theo DEFECT_REPORT_COLUMNS như trước — sửa bằng repairReportColumnsCheck.
 */
function objectToReportRow_(obj) {
  return reportWriteColumns_().map(function (col) { return obj[col] !== undefined ? obj[col] : ''; });
}

var _reportHeaderMemo_ = null;

function reportWriteColumns_() {
  if (_reportHeaderMemo_) return _reportHeaderMemo_;
  var sheet = getReportsSheet_();
  var lastCol = sheet.getLastColumn();
  var header = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  while (header.length && header[header.length - 1] === '') header.pop();
  _reportHeaderMemo_ = isSaneReportHeader_(header) ? header : DEFECT_REPORT_COLUMNS;
  if (_reportHeaderMemo_ !== header) console.error('DefectReports: dòng tiêu đề không hợp lệ, ghi theo thứ tự mặc định: ' + JSON.stringify(header));
  return _reportHeaderMemo_;
}

/** Đủ mọi cột của DEFECT_REPORT_COLUMNS, không tên cột nào bị trùng. */
function isSaneReportHeader_(header) {
  var counts = {};
  header.forEach(function (h) { if (h !== '') counts[h] = (counts[h] || 0) + 1; });
  return DEFECT_REPORT_COLUMNS.every(function (c) { return counts[c] === 1; }) &&
    Object.keys(counts).every(function (h) { return counts[h] === 1; });
}

/**
 * google.script.run đôi khi trả về null cho toàn bộ response nếu object lồng
 * bên trong có giá trị kiểu Date (created_at/updated_at) — bỏ các trường Date
 * và trường nội bộ (_row) trước khi trả cho client, vì UI không dùng tới chúng.
 */
function sanitizeReportForClient_(r) {
  var clean = {};
  DEFECT_REPORT_COLUMNS.forEach(function (col) {
    if (col === 'created_at' || col === 'updated_at') return;
    clean[col] = r[col] !== undefined ? r[col] : '';
    if (col === 'jo_number' || col === 'color') clean[col] = cellText_(clean[col]);
  });
  return clean;
}

/**
 * TỒN CŨ tự động = TỒN của báo cáo GẦN NHẤT trước đó (report_date nhỏ hơn) của
 * CÙNG Line + JO# + Màu (1 đơn/PO cụ thể) — không còn gộp theo Line chung chung nữa,
 * để mỗi đơn theo dõi tồn riêng cho bộ Điều độ năng lực. excludeId để loại bản ghi
 * đang sửa ra khỏi tìm kiếm (phòng khi có nhiều bản ghi trùng ngày — dù hệ thống
 * không chặn việc này).
 */
function computeCarryOver_(line, jo, color, reportDateKey, excludeId, dept) {
  // Tẩy bẩn và Mending tính Tồn/WIP RIÊNG cho cùng 1 đơn — không cộng lẫn vào nhau.
  var reports = sheetToObjects_(getReportsSheet_())
    .filter(function (r) {
      return String(r.line) === String(line) && String(r.jo_number) === String(jo) && String(r.color) === String(color) &&
        deptOf_(r) === deptOf_({ dept: dept }) &&
        (!excludeId || String(r.id) !== String(excludeId));
    })
    .map(function (r) { r.report_date = r.report_date ? formatDateKey_(r.report_date) : r.report_date; return r; })
    .filter(function (r) { return r.report_date < reportDateKey; });

  if (reports.length === 0) return 0;
  reports.sort(function (a, b) { return a.report_date < b.report_date ? 1 : -1; });
  return toNumber_(reports[0].remaining_qty);
}

function isBlankInput_(v) {
  return v === '' || v === undefined || v === null || String(v).trim() === '';
}

function buildReportRecord_(input, user) {
  if (!input.report_date) throw new Error('Ngày báo cáo không được để trống.');
  if (!input.line) throw new Error('LINE không được để trống.');
  if (!input.jo_number) throw new Error('JO# không được để trống.');
  if (!input.color) throw new Error('Màu không được để trống.');
  if (isLineScopedRole_(user)) {
    var allowedLines = assignedLines_(user);
    if (allowedLines.length === 0) {
      throw new Error('Tài khoản chưa được Manager gán Line phụ trách — liên hệ Manager trước khi nhập liệu.');
    }
    if (allowedLines.indexOf(String(input.line)) === -1) {
      throw new Error('Bạn chỉ được nhập báo cáo cho Line ' + allowedLines.join(', ') + '.');
    }
  }
  var dept = deptOf_(input);
  var other = DEPT_OTHER_FIELD[dept];

  var puPic = resolvePuPic_(input.line);
  var dateKey = formatDateKey_(input.report_date);
  var joNumber = String(input.jo_number).trim();
  var color = String(input.color).trim();

  var record = {
    dept: dept,
    report_date: dateKey,
    week_no: weekLabel_(dateKey),
    line: String(input.line),
    pu: puPic.pu,
    jo_number: joNumber,
    color: color,
    carry_over_qty: computeCarryOver_(input.line, joNumber, color, dateKey, input.id, dept),
    input_qty: isBlankInput_(input.input_qty) ? '' : toNumber_(input.input_qty)
  };
  // Chỉ giữ các ô lỗi của ĐÚNG bộ phận; ô của bộ phận kia luôn để trống.
  Object.keys(DEPT_QTY_FIELDS).forEach(function (d) {
    DEPT_QTY_FIELDS[d].forEach(function (f) {
      record[f] = (d !== dept || input[f] === '' || input[f] === undefined || input[f] === null) ? '' : toNumber_(input[f]);
    });
    record[DEPT_OTHER_FIELD[d].name] = '';
  });
  var otherName = String(input[other.name] || '').trim().slice(0, 100);
  if (toNumber_(record[other.qty]) > 0) {
    if (!otherName) throw new Error('Nhập tên lỗi cho "' + other.label + '".');
    record[other.name] = otherName;
  }
  // Số lượng âm (gõ nhầm dấu trừ trên điện thoại) làm sai Output/Tồn -> chặn ở máy chủ.
  var negative = ['input_qty'].concat(DEPT_QTY_FIELDS[dept]).filter(function (f) {
    return record[f] !== '' && toNumber_(record[f]) < 0;
  });
  if (negative.length) throw new Error('Số lượng không được âm.');
  record.output_qty = sumQty_(record);
  // Bỏ trống Input mà có nhập lỗi -> Output vượt Input, Tồn âm (đã gặp khi chạy thử). Không
  // có hàng mới vẫn cho nhập 0 (lỗi lấy từ Tồn cũ), chỉ chặn để TRỐNG.
  if (record.input_qty === '' && record.output_qty > 0) {
    throw new Error('Chưa nhập Input. Đã nhập số lỗi thì phải nhập Input (không có hàng mới thì nhập 0).');
  }
  record.remaining_qty = toNumber_(record.carry_over_qty) + toNumber_(record.input_qty) - record.output_qty;
  return record;
}

/**
 * Mã hiển thị "PRO-ddMM-STT", tính theo NGÀY TẠO THẬT (created_at, không phải report_date
 * — vì report_date có thể bị sửa lại sau này, còn mã này phải đứng yên mãi mãi). STT =
 * thứ tự trong ngày, tính bằng cách đếm số báo cáo ĐÃ CÓ cùng ngày tạo — do luôn nằm
 * trong LockService nên không có 2 báo cáo cùng lúc giành cùng 1 STT.
 * Đây là mã DUY NHẤT cho 1 báo cáo, dùng thống nhất ở Danh sách, Điều độ năng lực và
 * Theo dõi Real-time (Real-time tra ngược lại đúng mã này qua getReportDisplayCodeMap_
 * trong TreatmentRequests.gs, không tự tính riêng nữa).
 */
function computeDisplayCode_(createdAt, dept) {
  // Tẩy bẩn "PRO-", Mending "MEN-" — mỗi bộ phận đánh số thứ tự riêng trong ngày.
  dept = deptOf_({ dept: dept });
  var createdDateKey = formatDateKey_(createdAt);
  var count = sheetToObjects_(getReportsSheet_()).filter(function (r) {
    return r.created_at && formatDateKey_(r.created_at) === createdDateKey && deptOf_(r) === dept;
  }).length;
  var seq = count + 1;
  var ddmm = Utilities.formatDate(createdAt, 'Asia/Ho_Chi_Minh', 'ddMM');
  return DEPT_CODE_PREFIX[dept] + '-' + ddmm + '-' + (seq < 10 ? '0' + seq : String(seq));
}

function createReport(token, input) {
  var user = requireRole_(token, [ROLES.EMPLOYEE, ROLES.CUT, ROLES.MANAGER], 'Chỉ Tổ trưởng/Nhân viên CUT/Manager mới được nhập báo cáo.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var record = buildReportRecord_(input, user);
    record.id = Utilities.getUuid();
    record.created_by = user.id;
    record.created_by_name = user.full_name;
    record.created_at = new Date();
    record.updated_by = '';
    record.updated_at = '';
    record.display_code = computeDisplayCode_(record.created_at, record.dept);

    var sheet = getReportsSheet_();
    sheet.appendRow(objectToReportRow_(record));
    recordAudit_(user, SHEET_NAMES.DEFECT_REPORTS, record.id, 'create', null, record);
    createTreatmentRequestsFromReport_(user, record);
    return { ok: true, record: sanitizeReportForClient_(record) };
  } catch (e) {
    return { ok: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

function canEmployeeEdit_(user, existing) {
  if (user.role === ROLES.MANAGER) return true;
  if (String(existing.created_by) !== String(user.id)) return false;
  return existing.report_date === todayKey_();
}

/**
 * Các báo cáo CÙNG Line+JO#+Màu, có report_date SAU afterDateKey — theo đúng thứ tự
 * ngày tăng dần (dùng để lan truyền lại Tồn cũ/Tồn khi sửa 1 báo cáo cũ hơn ở giữa
 * chuỗi). Giữ lại _row (do sheetToObjects_ gắn sẵn) để ghi thẳng không cần tìm lại.
 */
function getForwardChain_(line, jo, color, afterDateKey, excludeId, dept) {
  var rows = sheetToObjects_(getReportsSheet_())
    .filter(function (r) {
      return String(r.line) === String(line) && String(r.jo_number) === String(jo) && String(r.color) === String(color) &&
        deptOf_(r) === deptOf_({ dept: dept }) && String(r.id) !== String(excludeId);
    })
    .map(function (r) { r.report_date = r.report_date ? formatDateKey_(r.report_date) : r.report_date; return r; })
    .filter(function (r) { return r.report_date > afterDateKey; });
  rows.sort(function (a, b) {
    if (a.report_date !== b.report_date) return a.report_date < b.report_date ? -1 : 1;
    return new Date(a.created_at) - new Date(b.created_at);
  });
  return rows;
}

/**
 * Lan truyền lại carry_over_qty/remaining_qty cho từng báo cáo trong chain, theo
 * đúng thứ tự ngày, bắt đầu từ Tồn của bản ghi VỪA SỬA. Luôn đi hết toàn bộ chain để
 * đảm bảo đúng dây chuyền (không dừng sớm dù có 1 dòng giữa chừng tình cờ không đổi
 * số) — chỉ ghi/đếm những dòng THẬT SỰ có giá trị khác trước.
 */
function applyCascade_(sheet, headers, chain, editedRecord, user) {
  var idxCarry = headers.indexOf('carry_over_qty');
  var idxRemaining = headers.indexOf('remaining_qty');
  var carryPrev = toNumber_(editedRecord.remaining_qty);
  var changedIds = [];
  chain.forEach(function (r) {
    var newCarry = carryPrev;
    var newRemaining = newCarry + toNumber_(r.input_qty) - toNumber_(r.output_qty);
    if (toNumber_(r.carry_over_qty) !== newCarry || toNumber_(r.remaining_qty) !== newRemaining) {
      sheet.getRange(r._row, idxCarry + 1).setValue(newCarry);
      sheet.getRange(r._row, idxRemaining + 1).setValue(newRemaining);
      changedIds.push(r.id);
    }
    carryPrev = newRemaining;
  });
  if (changedIds.length > 0) {
    recordAudit_(user, SHEET_NAMES.DEFECT_REPORTS, editedRecord.id, 'cascade_update', null, { cascadedIds: changedIds });
  }
  return changedIds.length;
}

function updateReport(token, id, input) {
  var user = requireAuth_(token);
  var sheet = getReportsSheet_();
  var row = findRowById_(sheet, id);
  if (row === -1) return { ok: false, error: 'Không tìm thấy bản ghi.' };

  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var existingValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  var existing = {};
  headers.forEach(function (h, i) { existing[h] = existingValues[i]; });
  existing.report_date = existing.report_date ? formatDateKey_(existing.report_date) : existing.report_date;

  if (!canEmployeeEdit_(user, existing)) {
    return { ok: false, error: 'Bạn không có quyền sửa bản ghi này (chỉ sửa được bản ghi của mình tạo trong ngày hôm nay).' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // Bộ phận của báo cáo không đổi được khi sửa (Tồn/WIP và mã PRO/MEN gắn theo bộ phận).
    var editInput = Object.assign({}, existing, input, { dept: deptOf_(existing) });
    var merged = Object.assign({}, existing, buildReportRecord_(editInput, user));
    merged.id = existing.id;
    merged.created_by = existing.created_by;
    merged.created_by_name = existing.created_by_name;
    merged.created_at = existing.created_at;
    merged.updated_by = user.id;
    merged.updated_at = new Date();

    // Nếu còn báo cáo nào phía sau CÙNG đơn (Line+JO#+Màu), sửa dòng này sẽ làm lệch
    // Tồn cũ của chúng — cần Manager xác nhận trước khi thực sự lan truyền lại, tránh
    // âm thầm đổi số liệu hàng loạt dòng khác mà không ai biết.
    var chain = getForwardChain_(merged.line, merged.jo_number, merged.color, merged.report_date, merged.id, merged.dept);
    if (chain.length > 0 && !input.confirmCascade) {
      return {
        ok: false, needsConfirm: true, affectedCount: chain.length,
        error: 'Sửa báo cáo này sẽ tính lại Tồn cũ/Tồn của ' + chain.length + ' báo cáo phía sau (cùng Line/JO#/Màu). Xác nhận để tiếp tục?'
      };
    }

    var mergedRow = objectToReportRow_(merged);
    sheet.getRange(row, 1, 1, mergedRow.length).setValues([mergedRow]);
    recordAudit_(user, SHEET_NAMES.DEFECT_REPORTS, id, 'update', existing, merged);

    // Nếu sửa mà TĂNG số lượng ở 1 hay nhiều ô loại lỗi so với trước (vd báo cáo lúc đầu
    // chỉ nhập Input, sau đó mới bổ sung số lượng lỗi), tự sinh thêm "yêu cầu xử lý" cho
    // đúng phần vừa tăng — nếu không, Tồn vẫn đúng nhưng Danh sách/Real-time sẽ không
    // bao giờ biết để hiện ra cho tổ trưởng xử lý (yêu cầu chỉ tự sinh lúc TẠO MỚI trước đây).
    createTreatmentRequestsForDeltas_(user, merged, existing);

    var cascadedCount = chain.length > 0 ? applyCascade_(sheet, headers, chain, merged, user) : 0;

    return { ok: true, record: sanitizeReportForClient_(merged), cascadedCount: cascadedCount };
  } catch (e) {
    return { ok: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xoá báo cáo (Manager). Xoá luôn các "yêu cầu xử lý" của báo cáo đó (trước đây bị bỏ lại,
 * vẫn nằm trong hàng đợi Tẩy bẩn/Mending và TV mà không có mã). Đơn đã được nhận / đang
 * xử lý thì KHÔNG cho xoá (mất lịch sử + năng suất) — phải Bỏ nhận hoặc Không nhận trước.
 * Các báo cáo phía sau cùng Line/JO/Màu được tính lại Tồn cũ/Tồn như khi sửa.
 */
function deleteReport(token, id) {
  var user = requireManager_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getReportsSheet_();
    var row = findRowById_(sheet, id);
    if (row === -1) return { ok: false, error: 'Không tìm thấy bản ghi.' };
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var existingValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
    var existing = {};
    headers.forEach(function (h, i) { existing[h] = existingValues[i]; });
    existing.report_date = existing.report_date ? formatDateKey_(existing.report_date) : existing.report_date;

    var reqSheet = getTreatmentSheet_();
    var key = treatmentReportKey_(existing);
    var linked = sheetToObjects_(reqSheet).filter(function (r) { return treatmentReportKey_(r) === key; });
    var busy = linked.filter(function (r) {
      return r.status !== REQUEST_STATUS.WAITING && r.status !== REQUEST_STATUS.REJECTED;
    });
    if (busy.length) {
      return { ok: false, error: 'Báo cáo đã được nhận hàng / đang xử lý (' + busy.length + ' yêu cầu) — Bỏ nhận hoặc Không nhận trước khi xoá.' };
    }

    sheet.deleteRow(row);
    linked.sort(function (a, b) { return b._row - a._row; }).forEach(function (r) { reqSheet.deleteRow(r._row); });
    recordAudit_(user, SHEET_NAMES.DEFECT_REPORTS, id, 'delete', existingValues, { deletedRequests: linked.length });

    // Báo cáo phía sau lấy Tồn cũ = Tồn cũ của báo cáo vừa xoá (coi như báo cáo này chưa từng có).
    var chain = getForwardChain_(existing.line, existing.jo_number, existing.color, existing.report_date, existing.id, existing.dept);
    var cascadedCount = 0;
    if (chain.length > 0) {
      sheet = getReportsSheet_();
      headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      cascadedCount = applyCascade_(sheet, headers, chain, { id: existing.id, remaining_qty: toNumber_(existing.carry_over_qty) }, user);
    }
    if (linked.length) bumpDataVersion_();
    return { ok: true, deletedRequests: linked.length, cascadedCount: cascadedCount };
  } catch (e) {
    return { ok: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

function assignedLines_(user) {
  if (user.role === ROLES.CUT) return [CUT_LINE];
  return String(user.assigned_line || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
}

/** Vai trò chỉ làm việc trên Line được gán: Tổ trưởng, Nhân viên CUT (Line CUT). */
function isLineScopedRole_(user) {
  return user.role === ROLES.EMPLOYEE || user.role === ROLES.CUT;
}

function userScopeFilter_(user, reports) {
  // Nhân viên tẩy bẩn/mending, EX và Nhân viên xác nhận làm việc cho mọi chuyền nên xem được toàn bộ, như Manager.
  if ([ROLES.MANAGER, ROLES.WASHER, ROLES.MENDER, ROLES.EX, ROLES.RECEIVER].indexOf(user.role) > -1) return reports;
  // Tổ trưởng được chỉ định theo Line: chỉ thấy đúng Line mình (không theo PU, vì cùng
  // PU còn nhiều Line khác). Chưa được gán Line thì chỉ thấy đơn chính mình nhập.
  var lines = assignedLines_(user);
  if (lines.length === 0) {
    return reports.filter(function (r) { return String(r.created_by) === String(user.id); });
  }
  return reports.filter(function (r) { return lines.indexOf(String(r.line)) > -1; });
}

function listReports(token, filters) {
  var user = requireAuth_(token);
  enableReadMemo_();
  filters = filters || {};
  var sheet = getReportsSheet_();
  var reports = sheetToObjects_(sheet).map(function (r) {
    r.report_date = r.report_date ? formatDateKey_(r.report_date) : r.report_date;
    return r;
  });

  reports = userScopeFilter_(user, reports);

  if (filters.dept) reports = reports.filter(function (r) { return deptOf_(r) === filters.dept; });
  if (filters.dateFrom) reports = reports.filter(function (r) { return r.report_date >= filters.dateFrom; });
  if (filters.dateTo) reports = reports.filter(function (r) { return r.report_date <= filters.dateTo; });
  if (filters.week) reports = reports.filter(function (r) { return r.week_no === filters.week; });
  if (filters.pu) reports = reports.filter(function (r) { return r.pu === filters.pu; });
  if (filters.line) reports = reports.filter(function (r) { return String(r.line) === String(filters.line); });
  if (filters.search) {
    var q = filters.search.toLowerCase();
    reports = reports.filter(function (r) {
      return String(r.jo_number).toLowerCase().indexOf(q) > -1 || String(r.color).toLowerCase().indexOf(q) > -1;
    });
  }

  var sortBy = filters.sortBy || 'report_date';
  var sortDir = filters.sortDir === 'asc' ? 1 : -1;
  reports.sort(function (a, b) {
    if (a[sortBy] < b[sortBy]) return -1 * sortDir;
    if (a[sortBy] > b[sortBy]) return 1 * sortDir;
    return 0;
  });

  var total = reports.length;
  var page = filters.page || 1;
  var pageSize = filters.pageSize || 50;
  var start = (page - 1) * pageSize;
  var pageItems = reports.slice(start, start + pageSize);

  var canEditMap = pageItems.reduce(function (map, r) {
    map[r.id] = canEmployeeEdit_(user, r);
    return map;
  }, {});

  // Trạng thái xử lý (Chờ/Đang tẩy/Hoàn tất) tra từ ĐÚNG cùng nguồn TreatmentRequests
  // dùng cho Theo dõi Real-time — 1 báo cáo hiện ra CÙNG 1 trạng thái ở mọi nơi.
  var treatmentSummaryMap = getReportTreatmentSummaryMap_();
  var items = pageItems.map(function (r) {
    var clean = sanitizeReportForClient_(r);
    var status = summarizeTreatmentStatus_(treatmentSummaryMap[treatmentReportKey_(r)], deptOf_(r));
    clean.dept = deptOf_(r);
    clean.treatment_status = status.label;
    clean.treatment_status_tier = status.tier;
    return clean;
  });

  return {
    ok: true,
    total: total,
    page: page,
    pageSize: pageSize,
    items: items,
    canEditMap: canEditMap
  };
}

function getReport(token, id) {
  requireAuth_(token);
  var sheet = getReportsSheet_();
  var reports = sheetToObjects_(sheet);
  var report = reports.filter(function (r) { return String(r.id) === String(id); })[0];
  if (!report) return { ok: false, error: 'Không tìm thấy bản ghi.' };
  report.report_date = formatDateKey_(report.report_date);
  var clean = sanitizeReportForClient_(report);
  clean.dept = deptOf_(report);
  return { ok: true, record: clean };
}

/**
 * Xem trước cho form Nhập liệu khi đã chọn Line + JO# + Màu (theo bộ phận, ngày báo cáo):
 * - carry: Tồn/WIP cũ — điện thoại hiện "Tồn sau khi lưu" theo ĐÚNG công thức lúc lưu
 *   (computeCarryOver_).
 * - sameDay: các báo cáo CÙNG ngày của đúng đơn đó — form cảnh báo "hôm nay đã nhập …,
 *   chỉ nhập phần lỗi MỚI" để tránh nhập cộng dồn (cộng trùng Output + sinh yêu cầu xử lý
 *   trùng). Chỉ đọc; tổ trưởng chỉ hỏi được Line mình phụ trách.
 */
function getCarryOverPreview(token, q) {
  var user = requireAuth_(token);
  q = q || {};
  var jo = String(q.jo_number || '').trim();
  var color = String(q.color || '').trim();
  if (!q.line || !jo || !color || !q.report_date) return { ok: true, carry: null, sameDay: [] };
  if (isLineScopedRole_(user) && assignedLines_(user).indexOf(String(q.line)) === -1) {
    return { ok: false, error: 'Bạn chỉ xem được Line mình phụ trách.' };
  }
  enableReadMemo_();
  var dept = deptOf_({ dept: q.dept });
  var dateKey = formatDateKey_(q.report_date);
  var sameDay = sheetToObjects_(getReportsSheet_())
    .filter(function (r) {
      return String(r.line) === String(q.line) && String(r.jo_number) === jo && String(r.color) === color &&
        deptOf_(r) === dept && r.report_date && formatDateKey_(r.report_date) === dateKey;
    })
    .sort(function (a, b) { return new Date(a.created_at) - new Date(b.created_at); })
    .map(function (r) {
      return {
        code: r.display_code || '',
        time: r.created_at ? Utilities.formatDate(new Date(r.created_at), 'Asia/Ho_Chi_Minh', 'HH:mm') : '',
        output: toNumber_(r.output_qty)
      };
    });
  return { ok: true, carry: computeCarryOver_(q.line, jo, color, dateKey, null, dept), sameDay: sameDay };
}
