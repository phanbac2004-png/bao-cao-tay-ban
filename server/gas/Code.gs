/**
 * Code.gs — điểm vào của Web App.
 */

function doGet(e) {
  if (MOVED_TO_URL) return movedPage_(e);
  ensureDbReady_();

  // URL riêng cho màn hình TV/tablet theo dõi real-time, không cần đăng nhập
  // (chỉ xem số liệu tổng hợp, không thao tác dữ liệu): .../exec?page=realtime
  if (e && e.parameter && e.parameter.page === 'realtime') {
    return HtmlService.createHtmlOutputFromFile('Realtime')
      .setTitle(APP_NAME + ' — Real-time')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Link cũ -> trang chuyển hướng sang bản Vercel (giữ đúng màn TV ?page=realtime&dept=...). */
function movedPage_(e) {
  var p = (e && e.parameter) || {};
  var url = MOVED_TO_URL + (p.page === 'realtime' ? '/realtime' + (p.dept ? '?dept=' + encodeURIComponent(p.dept) : '') : '/');
  var safe = url.replace(/[<>"']/g, '');
  var html = '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>body{font-family:system-ui,Segoe UI,Arial,sans-serif;background:#0f2a5c;color:#fff;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;text-align:center;padding:16px}' +
    'a.b{display:inline-block;margin-top:18px;background:#22c3a6;color:#062b25;font-weight:800;font-size:20px;padding:16px 28px;border-radius:14px;text-decoration:none}' +
    'p{opacity:.85;font-size:16px;line-height:1.5}code{background:rgba(255,255,255,.12);padding:2px 6px;border-radius:6px}</style></head><body><div>' +
    '<h1 style="margin:0 0 8px">' + APP_NAME + ' đã chuyển sang link mới</h1>' +
    '<p>Bấm nút bên dưới để mở web mới.<br>Lưu lại / ghim link mới: <code>' + safe + '</code></p>' +
    '<a class="b" href="' + safe + '" target="_top">Mở web mới</a></div>' +
    '<script>try{window.top.location.replace(' + JSON.stringify(safe) + ');}catch(e){}</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(APP_NAME + ' — đã chuyển link')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function ensureDbReady_() {
  getDb_();
}

/**
 * Chạy tay 1 lần từ Apps Script Editor (chọn hàm này ở dropdown rồi bấm Chạy)
 * để cấp quyền Sheets/Drive lần đầu và tạo sẵn database. Không dùng underscore
 * ở cuối tên để dropdown "Chạy" của Apps Script hiển thị được hàm này.
 */
function initialSetup() {
  var ss = getDb_();
  Logger.log('Database sẵn sàng: ' + ss.getUrl());
}

/**
 * Chạy tay 1 lần từ Apps Script Editor — xoá khỏi DefectReports mọi dòng có
 * report_date NGOÀI khoảng [2026-08-01, hôm nay]. Chỉ xoá trong sheet database
 * của web app — không đụng tới file Excel gốc hay bản Google Sheet đã convert
 * để import, nên vẫn import lại được các dòng đã xoá nếu cần.
 */
function cleanupKeepAugSepOnly() {
  var sheet = getReportsSheet_();
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) { Logger.log('Không có dữ liệu.'); return; }

  var headers = data[0];
  var dateCol = headers.indexOf('report_date');
  var from = '2026-08-01';
  var to = todayKey_();

  var kept = [headers];
  var deletedCount = 0;
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    if (row.join('') === '') continue;
    var dateKey = formatDateKey_(row[dateCol]);
    if (dateKey >= from && dateKey <= to) {
      kept.push(row);
    } else {
      deletedCount++;
    }
  }

  sheet.clearContents();
  sheet.getRange(1, 1, kept.length, headers.length).setValues(kept);

  Logger.log('Đã xoá ' + deletedCount + ' dòng ngoài khoảng ' + from + ' -> ' + to + '. Còn lại ' + (kept.length - 1) + ' dòng.');
}

/**
 * Chạy tay 1 lần từ Apps Script Editor sau khi thêm tính năng "Đồng bộ kế hoạch
 * sản xuất" — tính năng này dùng thêm Advanced Drive Service (để tự convert file
 * Excel upload lên thành Google Sheet), cần xin thêm quyền Drive mà lần cấp quyền
 * trước đó chưa có. Chạy hàm này 1 lần để hiện popup xin quyền Drive mới.
 */
function authorizeDriveAccess() {
  var result = Drive.Files.list({ pageSize: 1 });
  Logger.log('Đã cấp quyền Drive thành công. Số file thử đọc được: ' + (result.files ? result.files.length : 0));
}

/**
 * Chạy tay 1 lần từ Apps Script Editor: xoá sạch dữ liệu cột 'pic' trong DefectReports
 * và TreatmentRequests — PIC không còn theo dõi trên báo cáo lỗi/yêu cầu tẩy bẩn nữa
 * (chỉ còn dùng ở bảng Danh mục Line để tự suy ra PU, cột đó KHÔNG bị đụng tới).
 * Cột 'pic' vẫn giữ nguyên trong 2 sheet trên (không xoá cột) để không bị lệch cột
 * dữ liệu khác — chỉ xoá rỗng giá trị bên trong.
 */
function clearPicColumnData() {
  var cleared = 0;
  [SHEET_NAMES.DEFECT_REPORTS, SHEET_NAMES.TREATMENT_REQUESTS].forEach(function (name) {
    var sheet = getSheet_(name);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var picCol = headers.indexOf('pic');
    if (picCol === -1) return;
    var blanks = [];
    for (var i = 2; i <= lastRow; i++) blanks.push(['']);
    sheet.getRange(2, picCol + 1, blanks.length, 1).setValues(blanks);
    cleared += blanks.length;
  });
  Logger.log('Đã xoá dữ liệu cột PIC ở ' + cleared + ' dòng (DefectReports + TreatmentRequests).');
}

/**
 * Chạy tay 1 lần từ Apps Script Editor để tạo 20 dòng dữ liệu mẫu (test) vào
 * DefectReports — mỗi dòng cũng tự sinh yêu cầu theo dõi (TreatmentRequests)
 * giống hệt như khi nộp form Nhập liệu thật, để test cả 2 tab Danh sách/Dashboard
 * và Theo dõi Real-time. Dùng tài khoản Manager đầu tiên tìm thấy làm người tạo.
 * Chạy nhiều lần sẽ CỘNG THÊM dữ liệu mới, không xoá dữ liệu cũ.
 */
function seedSampleReports() {
  var manager = sheetToObjects_(getSheet_(SHEET_NAMES.USERS))
    .filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (!manager) { Logger.log('Không tìm thấy tài khoản Manager.'); return; }

  var today = todayKey_();
  var samples = [
    { line: '3', jo_number: '7918', color: '1', input_qty: 50, oil_machine_qty: 12 },
    { line: '5', jo_number: '9602', color: '01+15', input_qty: 40, carry_over_qty: 2, oil_black_qty: 8 },
    { line: '8', jo_number: '7686', color: '9', input_qty: 60, stain_normal_qty: 15 },
    { line: '12', jo_number: '8341', color: '27', input_qty: 30, stain_pen_qty: 5 },
    { line: '15', jo_number: '8890', color: '12', input_qty: 25, stain_chemical_qty: 3 },
    { line: '18', jo_number: '9111', color: '17', input_qty: 70, oil_machine_qty: 20, oil_black_qty: 4 },
    { line: '22', jo_number: '9450', color: '64', input_qty: 45, stain_normal_qty: 10, stain_pen_qty: 2 },
    { line: '25', jo_number: '9678', color: '75', input_qty: 35, carry_over_qty: 1, oil_black_qty: 6 },
    { line: '30', jo_number: '9820', color: '1', input_qty: 55, stain_chemical_qty: 7 },
    { line: '35', jo_number: '9999', color: '9', input_qty: 40, oil_machine_qty: 9, stain_normal_qty: 6 },
    { line: '1', jo_number: '7455', color: '3', input_qty: 48, oil_machine_qty: 6, stain_pen_qty: 4 },
    { line: '4', jo_number: '8020', color: '15', input_qty: 52, oil_black_qty: 11 },
    { line: '7', jo_number: '8199', color: '22', input_qty: 38, stain_normal_qty: 9, stain_chemical_qty: 2 },
    { line: '10', jo_number: '8567', color: '7', input_qty: 60, oil_machine_qty: 14 },
    { line: '14', jo_number: '8890', color: '12', input_qty: 33, stain_pen_qty: 6, oil_black_qty: 3 },
    { line: '19', jo_number: '9234', color: '31', input_qty: 44, stain_normal_qty: 8 },
    { line: '24', jo_number: '9511', color: '9', input_qty: 57, oil_machine_qty: 10, stain_chemical_qty: 5 },
    { line: '28', jo_number: '9702', color: '64', input_qty: 29, oil_black_qty: 7 },
    { line: '33', jo_number: '9888', color: '1', input_qty: 41, stain_normal_qty: 12, stain_pen_qty: 3 },
    { line: '38', jo_number: '9950', color: '27', input_qty: 36, oil_machine_qty: 8, oil_black_qty: 5 }
  ];

  var sheet = getReportsSheet_();
  var count = 0;
  samples.forEach(function (s) {
    s.report_date = today;
    var record = buildReportRecord_(s, manager);
    record.id = Utilities.getUuid();
    record.created_by = manager.id;
    record.created_by_name = manager.full_name + ' (dữ liệu test)';
    record.created_at = new Date();
    record.updated_by = '';
    record.updated_at = '';
    sheet.appendRow(objectToReportRow_(record));
    recordAudit_(manager, SHEET_NAMES.DEFECT_REPORTS, record.id, 'create', null, record);
    createTreatmentRequestsFromReport_(manager, record);
    count++;
  });

  Logger.log('Đã tạo ' + count + ' dòng dữ liệu test (kèm yêu cầu theo dõi tương ứng).');
}

/**
 * Chạy TAY 1 LẦN từ Apps Script Editor — seed dữ liệu phủ đủ MỌI trường hợp ưu tiên của
 * "Điều độ năng lực" + "Theo dõi Real-time", để xem trực tiếp trên web thật thay vì chỉ
 * mô phỏng. Dùng Line thật (1-5, đã có sẵn trong LineMapping) nhưng JO mã "DEMO-..." để
 * dễ nhận ra và dọn sạch sau bằng clearTestSeedData() (đã tag "(dữ liệu test)").
 * Các dòng thêm vào ProductionPlan sẽ TỰ mất ở lần đồng bộ PLAN thật kế tiếp (sync luôn
 * xoá sạch sheet rồi ghi lại từ đầu) — không cần dọn tay riêng phần đó.
 *
 * Phủ đủ:
 * - Line 1 / DEMO-MANDATORY: hạn chốt đã quá  -> tier "Bắt buộc hôm nay".
 * - Line 2 / DEMO-RISK: hạn chốt còn ~2 ngày làm việc -> tier "Nguy cơ trễ"; yêu cầu xử
 *   lý được chuyển "Đang tẩy" để phủ luôn ô Trạng thái xử lý đó.
 * - Line 3 / DEMO-SURPLUS-KNOWN: hạn chốt còn rất xa -> tier "Còn dư năng lực" (có ngày
 *   xuất); yêu cầu xử lý được đánh "Hoàn tất" dù Tồn > 0 — đúng tình huống Line 25/35
 *   từng gây nhầm lẫn trước đây, giờ chủ động seed lại để bạn thấy rõ nó là bình thường.
 * - Line 4 / DEMO-URGENT: KHÔNG có ngày xuất trong PLAN, được gắn cờ khẩn tay -> tier
 *   "Đơn khẩn".
 * - Line 5 / DEMO-OLDTASK: báo cáo cố tình lùi ngày tạo về 2 hôm trước, chưa xử lý gì ->
 *   phủ nhãn "Trễ" kiểu tuổi yêu cầu (khác với "Trễ" do quá hạn xuất) ở Danh sách/Real-time.
 */
function seedComprehensiveScenarioData() {
  var manager = sheetToObjects_(getSheet_(SHEET_NAMES.USERS))
    .filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (!manager) { Logger.log('Không tìm thấy tài khoản Manager.'); return; }

  var today = todayKey_();
  var params = getCapacityParams_();
  var buffer = params.buffer_days;

  // 1) Thêm các dòng PLAN demo (KHÔNG đụng tới các dòng PLAN thật đã đồng bộ có sẵn).
  var planSheet = getSheet_(SHEET_NAMES.PRODUCTION_PLAN);
  var planRows = [
    ['1', 'DEMOA', 'DEMO-MANDATORY', 'D01', 'Demo bắt buộc', new Date(addDaysToKey_(today, buffer - 5))],
    ['2', 'DEMOB', 'DEMO-RISK', 'D02', 'Demo nguy cơ trễ', new Date(addDaysToKey_(today, buffer + 2))],
    ['3', 'DEMOC', 'DEMO-SURPLUS-KNOWN', 'D03', 'Demo còn dư (có hạn)', new Date(addDaysToKey_(today, buffer + 30))]
  ];
  planSheet.getRange(planSheet.getLastRow() + 1, 1, planRows.length, PRODUCTION_PLAN_COLUMNS.length).setValues(planRows);
  invalidateCache_(SHEET_NAMES.PRODUCTION_PLAN);

  function seedReport(input, createdAtOverride) {
    var record = buildReportRecord_(input, manager);
    record.id = Utilities.getUuid();
    record.created_by = manager.id;
    record.created_by_name = manager.full_name + ' (dữ liệu test)';
    record.created_at = createdAtOverride || new Date();
    record.updated_by = '';
    record.updated_at = '';
    record.display_code = computeDisplayCode_(record.created_at);
    getReportsSheet_().appendRow(objectToReportRow_(record));
    recordAudit_(manager, SHEET_NAMES.DEFECT_REPORTS, record.id, 'create', null, record);
    createTreatmentRequestsFromReport_(manager, record);
    return record;
  }

  function setRequestStatus_(record, newStatus) {
    var sheet = getTreatmentSheet_();
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    sheetToObjects_(sheet).forEach(function (r) {
      var sameReport = String(r.line) === String(record.line) && String(r.jo_number) === String(record.jo_number) &&
        String(r.color) === String(record.color) && new Date(r.created_at).getTime() === new Date(record.created_at).getTime();
      if (!sameReport) return;
      sheet.getRange(r._row, headers.indexOf('status') + 1).setValue(newStatus);
      sheet.getRange(r._row, headers.indexOf('status_updated_at') + 1).setValue(new Date());
      if (newStatus === REQUEST_STATUS.DONE) sheet.getRange(r._row, headers.indexOf('completed_at') + 1).setValue(new Date());
    });
  }

  // 2) Bắt buộc hôm nay (Line 1) — để nguyên "Chờ xác nhận".
  seedReport({ report_date: today, line: '1', jo_number: 'DEMO-MANDATORY', color: 'D01', input_qty: 400, stain_normal_qty: 35 });

  // 3) Nguy cơ trễ (Line 2) — chuyển yêu cầu xử lý sang "Đang tẩy".
  var risk = seedReport({ report_date: today, line: '2', jo_number: 'DEMO-RISK', color: 'D02', input_qty: 250, oil_machine_qty: 20 });
  setRequestStatus_(risk, REQUEST_STATUS.PROCESSING);

  // 4) Còn dư năng lực, có hạn xa (Line 3) — đánh "Hoàn tất" dù Tồn vẫn > 0 (đúng tình
  // huống từng gây nhầm lẫn: xử lý xong phần đã báo cáo, backlog cũ vẫn còn tồn đọng).
  var surplus = seedReport({ report_date: today, line: '3', jo_number: 'DEMO-SURPLUS-KNOWN', color: 'D03', input_qty: 200, stain_pen_qty: 10 });
  setRequestStatus_(surplus, REQUEST_STATUS.DONE);

  // 5) Đơn khẩn (Line 4) — không có ngày xuất trong PLAN, gắn cờ khẩn tay.
  seedReport({ report_date: today, line: '4', jo_number: 'DEMO-URGENT', color: 'D04', input_qty: 80, oil_black_qty: 15 });
  var flagId = Utilities.getUuid();
  getUrgentFlagsSheet_().appendRow(URGENT_FLAG_COLUMNS.map(function (c) {
    var v = { id: flagId, line: '4', jo_number: 'DEMO-URGENT', color: 'D04', note: 'Demo đơn khẩn', created_by: manager.id, created_by_name: manager.full_name, created_at: new Date() };
    return v[c];
  }));

  // 6) "Trễ" kiểu tuổi yêu cầu (Line 5) — báo cáo lùi ngày tạo về 2 hôm trước, chưa xử lý.
  var twoDaysAgo = new Date(); twoDaysAgo.setDate(twoDaysAgo.getDate() - 2);
  seedReport({ report_date: formatDateKey_(twoDaysAgo), line: '5', jo_number: 'DEMO-OLDTASK', color: 'D05', input_qty: 60, stain_chemical_qty: 12 }, twoDaysAgo);

  Logger.log('Đã seed đủ 5 kịch bản demo (Line 1-5, JO DEMO-...). Dọn lại bằng clearTestSeedData() khi xong.');
}

/**
 * Chạy TAY 1 LẦN để test banner "thiếu năng lực/cần tăng ca" ở Điều độ năng lực —
 * tự đọc cấu hình năng lực THẬT đang áp dụng, rồi seed 1 đơn demo (Line 1,
 * JO DEMO-OVERTIME) đã quá hạn chốt (Bắt buộc hôm nay) với Tồn cố tình nhiều hơn
 * năng lực hôm nay, đảm bảo banner cảnh báo chắc chắn hiện ra bất kể cấu hình hiện
 * tại là bao nhiêu — không cần sửa cấu hình năng lực thật (sửa cấu hình là thay đổi
 * chung, ảnh hưởng tới mọi người đang xem Điều độ năng lực real, không an toàn để
 * test). Dọn lại bằng clearTestSeedData() khi xem xong.
 */
function seedOvertimeWarningDemo() {
  var manager = sheetToObjects_(getSheet_(SHEET_NAMES.USERS))
    .filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (!manager) { Logger.log('Không tìm thấy tài khoản Manager.'); return; }

  var today = todayKey_();
  var params = getCapacityParams_();
  var secValues = [params.sec_oil_machine, params.sec_oil_black, params.sec_stain_normal, params.sec_stain_pen, params.sec_stain_chemical];
  var avgSec = secValues.reduce(function (s, v) { return s + v; }, 0) / secValues.length;
  var hoursAvailable = params.staff_count * params.hours_per_day * params.efficiency;
  var dailyCapacityUnits = avgSec > 0 ? Math.floor(hoursAvailable * 3600 / avgSec) : 0;
  var backlogQty = dailyCapacityUnits + 200; // chac chan vuot nang luc hom nay du cau hinh that la bao nhieu

  var planSheet = getSheet_(SHEET_NAMES.PRODUCTION_PLAN);
  planSheet.getRange(planSheet.getLastRow() + 1, 1, 1, PRODUCTION_PLAN_COLUMNS.length).setValues([
    ['1', 'DEMOOT', 'DEMO-OVERTIME', 'D99', 'Demo thiếu năng lực', new Date(addDaysToKey_(today, -5))]
  ]);
  invalidateCache_(SHEET_NAMES.PRODUCTION_PLAN);

  var record = buildReportRecord_({ report_date: today, line: '1', jo_number: 'DEMO-OVERTIME', color: 'D99', input_qty: backlogQty, stain_normal_qty: 1 }, manager);
  record.id = Utilities.getUuid();
  record.created_by = manager.id;
  record.created_by_name = manager.full_name + ' (dữ liệu test)';
  record.created_at = new Date();
  record.updated_by = '';
  record.updated_at = '';
  record.display_code = computeDisplayCode_(record.created_at);
  getReportsSheet_().appendRow(objectToReportRow_(record));
  recordAudit_(manager, SHEET_NAMES.DEFECT_REPORTS, record.id, 'create', null, record);
  createTreatmentRequestsFromReport_(manager, record);

  Logger.log('Đã seed đơn DEMO-OVERTIME (Line 1), tồn ' + backlogQty + ' SP — vượt năng lực hôm nay (' + dailyCapacityUnits + ' SP, theo đúng cấu hình đang áp dụng) để test banner cảnh báo. Mở "Điều độ năng lực" để xem. Dọn lại bằng clearTestSeedData() khi xong.');
}

/**
 * Chạy tay 1 lần từ Apps Script Editor: XOÁ toàn bộ dữ liệu test cũ (mọi dòng
 * DefectReports có created_by_name chứa "(dữ liệu test)", kể cả TreatmentRequests
 * tương ứng — khớp qua đúng mốc thời gian created_at, vì hệ thống không lưu id báo
 * cáo gốc trên TreatmentRequests) rồi TẠO LẠI 20 dòng test mới, dùng đúng JO/Màu thật
 * lấy từ ProductionPlan (mỗi Line 1 tổ hợp JO/Màu, rải ra tối đa 20 Line) thay vì số
 * tự bịa như hàm seedSampleReports() cũ. KHÔNG đụng tới báo cáo người dùng tự nhập tay.
 */
/**
 * Xoá mọi DefectReports được đánh dấu "(dữ liệu test)" trong created_by_name, cùng các
 * TreatmentRequests tương ứng (đối chiếu theo đúng created_at). Không đụng tới bất kỳ
 * dữ liệu nào khác (báo cáo thật do người dùng tự nhập vẫn giữ nguyên).
 */
function deleteTestSeedData_() {
  var reportSheet = getReportsSheet_();
  var testTimestamps = {};
  var toDeleteReports = sheetToObjects_(reportSheet).filter(function (r) {
    return String(r.created_by_name || '').indexOf('(dữ liệu test)') > -1;
  });
  toDeleteReports.forEach(function (r) { testTimestamps[new Date(r.created_at).getTime()] = true; });
  toDeleteReports.sort(function (a, b) { return b._row - a._row; }).forEach(function (r) {
    reportSheet.deleteRow(r._row);
  });

  var treatSheet = getTreatmentSheet_();
  var toDeleteRequests = sheetToObjects_(treatSheet).filter(function (r) {
    return testTimestamps[new Date(r.created_at).getTime()];
  });
  toDeleteRequests.sort(function (a, b) { return b._row - a._row; }).forEach(function (r) {
    treatSheet.deleteRow(r._row);
  });

  Logger.log('Đã xoá ' + toDeleteReports.length + ' báo cáo test cũ và ' + toDeleteRequests.length + ' yêu cầu theo dõi liên quan.');
  return { deletedReports: toDeleteReports.length, deletedRequests: toDeleteRequests.length };
}

/** Chạy tay từ trình soạn thảo Apps Script khi chỉ cần dọn dữ liệu test, không tạo lại. */
/**
 * Chạy TAY 1 LẦN từ Apps Script Editor (mở Code.gs) trước khi chạy thử với dữ liệu thật
 * của nhà máy: SAO LƯU toàn bộ file cơ sở dữ liệu thành 1 bản copy trên Google Drive, rồi
 * XOÁ HẾT dữ liệu vận hành — báo cáo Nhập liệu (Tẩy bẩn + Mending, kể cả lịch sử import
 * từ Excel và dữ liệu test), yêu cầu xử lý, đơn khẩn, phân công người làm, log import,
 * Danh mục nhân viên làm (tên test — Manager nhập lại tên thật trước khi bắt đầu).
 * GIỮ NGUYÊN: tài khoản, Danh mục Line, PLAN, cấu hình năng lực, Audit Log. Xoá nội dung từ dòng 2 trở đi (giữ dòng tiêu đề) — không dùng deleteRows vì
 * Sheets không cho xoá hết toàn bộ các dòng không cố định.
 */
function resetDataForTrialRun() {
  var ss = getDb_();
  var stamp = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
  var backup = DriveApp.getFileById(ss.getId()).makeCopy(APP_NAME + ' - Database (sao lưu trước chạy thử ' + stamp + ')');

  var sheetNames = [SHEET_NAMES.DEFECT_REPORTS, SHEET_NAMES.TREATMENT_REQUESTS, SHEET_NAMES.URGENT_FLAGS,
    SHEET_NAMES.WORK_ASSIGNMENTS, SHEET_NAMES.LEGACY_IMPORT_LOG, SHEET_NAMES.WORKERS];
  var cleared = {};
  sheetNames.forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    var count = sheetToObjects_(sheet).length;
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 1)).clearContent();
    cleared[name] = count;
  });

  var manager = sheetToObjects_(ss.getSheetByName(SHEET_NAMES.USERS)).filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (manager) recordAudit_(manager, 'ALL', 'RESET', 'reset_trial_run', null, { cleared: cleared, backupUrl: backup.getUrl() });

  Logger.log('Đã sao lưu: ' + backup.getUrl());
  Object.keys(cleared).forEach(function (name) { Logger.log('Đã xoá ' + cleared[name] + ' dòng ở ' + name); });
  return { backupUrl: backup.getUrl(), cleared: cleared };
}

/**
 * Chạy TAY từ Apps Script Editor (mở Code.gs) khi có ai sửa/xoá TRỰC TIẾP trong file
 * database (xoá nhầm 1 sheet/cột, sửa tay Line/tài khoản/Plan…): kiểm tra + vá lại cấu
 * trúc database và xoá bộ nhớ đệm để web thấy ngay số liệu mới. Bình thường không cần chạy.
 */
function resetCacheAndCheckDb() {
  PropertiesService.getScriptProperties().deleteProperty(DB_SCHEMA_SIG_PROP);
  _dbCache_ = null;
  _sheetObjs_ = {};
  getDb_();
  invalidateAllCaches_();
  Logger.log('Đã kiểm tra cấu trúc database và xoá bộ nhớ đệm.');
}

/**
 * Chạy TAY từ Apps Script Editor khi chuyển sang bản Vercel + Supabase: xuất TOÀN BỘ dữ liệu
 * (mọi sheet trừ Sessions) ra 1 file JSON trong Google Drive của bạn — ngày giờ giữ đúng kiểu.
 * Chỉ đọc, không thay đổi gì trên web đang chạy. Nhật ký thực thi in ra link file để tải về.
 */
function exportDbForMigration() {
  var ss = getDb_();
  var out = { exported_at: new Date().toISOString(), app: APP_NAME, sheets: [] };
  var enc = function (v) {
    if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? '' : { $d: v.toISOString() };
    return v;
  };
  ss.getSheets().forEach(function (sheet, ord) {
    var name = sheet.getName();
    if (name === SHEET_NAMES.SESSIONS) return;
    var values = sheet.getLastRow() > 0 ? sheet.getDataRange().getValues() : [[]];
    var headers = (values[0] || []).map(enc);
    var rows = [];
    for (var r = 1; r < values.length; r++) {
      if (values[r].join('') === '') continue;
      rows.push(values[r].map(enc));
    }
    out.sheets.push({ name: name, ord: ord, headers: headers, rows: rows });
    Logger.log(name + ': ' + rows.length + ' dòng');
  });
  var stamp = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd-HHmm');
  var file = DriveApp.createFile('BaoCaoTayBan_chuyen_du_lieu_' + stamp + '.json', JSON.stringify(out), 'application/json');
  Logger.log('ĐÃ XUẤT: ' + file.getName() + ' — tải về tại: ' + file.getUrl());
  return file.getUrl();
}

/**
 * Sửa dòng tiêu đề sheet DefectReports bị hỏng (gặp 11/10/2026): cột AC mang trùng tên
 * 'fabric_cutting_qty' (đúng ra là 'fabric_sewing_qty'), các tên cột sau lệch 1 cột và
 * 'receive_note' bị đẩy sang AG. Dữ liệu web ghi luôn đúng thứ tự DEFECT_REPORT_COLUMNS nên
 * chỉ cần đặt lại tiêu đề; riêng các dòng "Không nhận" (ghi theo tiêu đề hỏng) thì chuyển ghi
 * chú từ AG về đúng cột, tính lại số lỗi Mending từ các yêu cầu xử lý còn được tính (bị trả cả
 * mã -> 0) rồi tính lại Output/WIP và WIP cũ của các báo cáo sau cùng đơn.
 * Chạy TAY từ Apps Script Editor: repairReportColumnsCheck (chỉ xem, không ghi) trước, đúng
 * thì chạy repairReportColumnsApply.
 */
function repairReportColumnsCheck() {
  return repairReportColumns_(false);
}

function repairReportColumnsApply() {
  return repairReportColumns_(true);
}

function repairReportColumns_(apply) {
  var C = DEFECT_REPORT_COLUMNS;
  var iSew = C.indexOf('fabric_sewing_qty');
  var BROKEN = C.slice(0, iSew).concat(['fabric_cutting_qty']).concat(C.slice(iSew));
  var sheet = getReportsSheet_();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var values = sheet.getDataRange().getValues();
    var header = values[0].map(function (h) { return String(h).trim(); });
    while (header.length && header[header.length - 1] === '') header.pop();
    Logger.log('Tiêu đề hiện tại: ' + JSON.stringify(header));
    if (header.join('|') === C.join('|')) {
      Logger.log('Tiêu đề đã đúng — không cần sửa.');
      return { ok: true, alreadyOk: true };
    }
    if (header.join('|') !== BROKEN.join('|')) {
      Logger.log('Tiêu đề KHÔNG giống lỗi đã biết — dừng, không sửa gì. Gửi dòng log này cho người phát triển.');
      return { ok: false, header: header };
    }
    var width = BROKEN.length;
    var iFirst = C.indexOf('torn_qty');
    var iNote = C.indexOf('receive_note');
    var qtyCols = DEPT_QTY_FIELDS.mending.map(function (f) { return C.indexOf(f); });
    var iName = C.indexOf('mending_other_name');
    var col = function (name) { return C.indexOf(name); };
    var iOut = C.indexOf('carry_over_qty');
    var block = [], blockMid = [];
    var stats = { rows: 0, notesMoved: 0, rejectedMendingCleared: 0, mending: 0, recomputed: 0, cascaded: 0 };
    // Yêu cầu xử lý gốc của từng báo cáo — để biết phần nào của báo cáo Không nhận còn được tính.
    var reqByReport = {};
    sheetToObjects_(getTreatmentSheet_()).forEach(function (q) {
      if (!q.id || q.parent_id) return;
      (reqByReport[treatmentReportKey_(q)] = reqByReport[treatmentReportKey_(q)] || []).push(q);
    });
    var affected = [];
    var totals = {};
    DEPT_QTY_FIELDS.mending.forEach(function (f) { totals[f] = 0; });
    var check = [];
    for (var r = 1; r < values.length; r++) {
      var row = values[r].slice(0, width);
      while (row.length < width) row.push('');
      var out = row.slice(0, C.length);
      var noteAg = String(row[width - 1] || '').trim();
      if (noteAg) { out[iNote] = row[width - 1]; stats.notesMoved++; }
      var isMending = String(out[col('dept')]) === DEPTS.MENDING;
      var rejected = String(out[iNote] || '').indexOf('Không nhận') > -1;
      if (isMending && rejected) {
        var rep = {};
        C.forEach(function (c, k) { rep[c] = out[k]; });
        var reqs = reqByReport[treatmentReportKey_(rep)];
        if (!reqs) {
          check.push(out[col('display_code')] + ' (không tìm thấy yêu cầu xử lý — giữ nguyên)');
        } else {
          var kept = {};
          reqs.forEach(function (q) {
            if (q.status === REQUEST_STATUS.REJECTED) return;
            var f = defectFieldByType_(q.defect_type);
            if (f) kept[f] = (kept[f] || 0) + toNumber_(q.qty);
          });
          DEPT_QTY_FIELDS.mending.forEach(function (f) { out[col(f)] = kept[f] ? kept[f] : ''; });
          if (!kept.mending_other_qty) out[iName] = '';
          var newOut = DEPT_QTY_FIELDS.mending.reduce(function (sm, f) { return sm + (kept[f] || 0); }, 0);
          var newRemain = toNumber_(out[col('carry_over_qty')]) + toNumber_(out[col('input_qty')]) - newOut;
          if (newOut !== toNumber_(out[col('output_qty')]) || newRemain !== toNumber_(out[col('remaining_qty')])) {
            check.push(out[col('display_code')] + ' (Không nhận: Output ' + out[col('output_qty')] + '→' + newOut + ', WIP ' + out[col('remaining_qty')] + '→' + newRemain + ')');
            out[col('output_qty')] = newOut;
            out[col('remaining_qty')] = newRemain;
            affected.push({ row: r + 1, rec: rep, remaining: newRemain });
            stats.recomputed++;
          }
          stats.rejectedMendingCleared++;
        }
      } else if (isMending) {
        stats.mending++;
        var sum = 0;
        qtyCols.forEach(function (c, k) { totals[DEPT_QTY_FIELDS.mending[k]] += toNumber_(out[c]); sum += toNumber_(out[c]); });
        if (sum !== toNumber_(out[col('output_qty')])) check.push(out[col('display_code')] + ' (tổng lỗi ' + sum + ' ≠ Output ' + out[col('output_qty')] + ')');
        else if (out[col('updated_at')]) check.push(out[col('display_code')] + ' (đã từng Sửa — nên xem lại số loại lỗi)');
      }
      stats.rows++;
      block.push(out.slice(iFirst).concat(['']));
      blockMid.push(out.slice(iOut, iOut + 4));
    }
    Logger.log('Số dòng: ' + stats.rows + ' · Mending đang tính: ' + stats.mending + ' · ghi chú Không nhận chuyển về đúng cột: ' + stats.notesMoved +
      ' · Mending Không nhận tính lại số lỗi: ' + stats.rejectedMendingCleared + ' (đổi Output/WIP: ' + stats.recomputed + ')');
    Logger.log('Mending sau khi sửa — Bục rách ' + totals.torn_qty + ', Lỗi vải cutting ' + totals.fabric_cutting_qty +
      ', Lỗi vải sewing ' + totals.fabric_sewing_qty + ', Lỗi khác ' + totals.mending_other_qty);
    Logger.log(check.length ? 'Cần xem lại (' + check.length + '): ' + check.join(', ') : 'Không có dòng nào cần xem lại.');
    if (!apply) {
      Logger.log('CHỈ KIỂM TRA — chưa ghi gì. Đúng thì chạy repairReportColumnsApply.');
      return { ok: true, applied: false, stats: stats, totals: totals, check: check };
    }
    sheet.getRange(1, 1, 1, width).setValues([C.concat([''])]);
    if (block.length) {
      sheet.getRange(2, iFirst + 1, block.length, width - iFirst).setValues(block);
      sheet.getRange(2, iOut + 1, blockMid.length, 4).setValues(blockMid);
    }
    _reportHeaderMemo_ = null;
    // WIP cũ của các báo cáo sau cùng đơn (Line+JO+Màu, Mending) tính lại từ WIP mới.
    var sysUser = { id: 'system', username: 'repairReportColumns' };
    affected.sort(function (a, b) {
      var da = formatDateKey_(a.rec.report_date), db = formatDateKey_(b.rec.report_date);
      return da === db ? new Date(a.rec.created_at) - new Date(b.rec.created_at) : (da < db ? -1 : 1);
    }).forEach(function (a) {
      var fresh = sheetToObjects_(sheet).filter(function (x) { return String(x.id) === String(a.rec.id); })[0];
      var dateKey = formatDateKey_(a.rec.report_date);
      var chain = getForwardChain_(a.rec.line, a.rec.jo_number, a.rec.color, dateKey, a.rec.id, DEPTS.MENDING);
      if (chain.length) stats.cascaded += applyCascade_(sheet, C, chain, { id: a.rec.id, remaining_qty: fresh ? fresh.remaining_qty : a.remaining }, sysUser);
    });
    recordAudit_({ id: 'system', username: 'repairReportColumns' }, SHEET_NAMES.DEFECT_REPORTS, 'HEADER', 'repair_columns', { header: header }, { stats: stats, totals: totals });
    Logger.log('Đã tính lại WIP cũ cho ' + stats.cascaded + ' báo cáo phía sau.');
    Logger.log('ĐÃ SỬA XONG. Tải lại trang web để thấy số đúng.');
    return { ok: true, applied: true, stats: stats, totals: totals, check: check };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chạy TAY 1 LẦN từ Apps Script Editor (mở Code.gs): tạo 50 tài khoản Tổ trưởng
 * hfin01…hfin50, mật khẩu ban đầu = đúng tên đăng nhập. Gán Line theo số (hfin05 →
 * Line 5) nếu Line đó đang hoạt động trong Danh mục Line; không có thì để trống Line để
 * Manager gán sau bằng nút "Sửa". Bỏ qua tài khoản đã tồn tại — chạy lại không tạo trùng.
 */
function createLeaderAccounts() {
  var ss = getDb_();
  var userSheet = ss.getSheetByName(SHEET_NAMES.USERS);
  var existing = {};
  sheetToObjects_(userSheet).forEach(function (u) { existing[String(u.username).toLowerCase()] = true; });
  var activeLines = {};
  sheetToObjects_(ss.getSheetByName(SHEET_NAMES.LINE_MAPPING)).forEach(function (m) {
    if (m.active === true) activeLines[String(m.line)] = true;
  });

  var rows = [], created = [], skipped = [], noLine = [];
  for (var i = 1; i <= 50; i++) {
    var username = 'hfin' + (i < 10 ? '0' + i : String(i));
    if (existing[username]) { skipped.push(username); continue; }
    var line = activeLines[String(i)] ? String(i) : '';
    if (!line) noLine.push(username);
    var salt = generateSalt_();
    var record = {
      id: Utilities.getUuid(), username: username, password_hash: hashPassword_(username, salt), salt: salt,
      full_name: line ? 'Tổ trưởng Line ' + line : 'Tổ trưởng ' + username, role: ROLES.EMPLOYEE,
      assigned_pu: '', assigned_line: line, is_active: true, created_at: new Date()
    };
    rows.push(USER_COLUMNS.map(function (c) { return record[c]; }));
    created.push(username);
  }
  if (rows.length) userSheet.getRange(userSheet.getLastRow() + 1, 1, rows.length, USER_COLUMNS.length).setValues(rows);

  var manager = sheetToObjects_(userSheet).filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (manager && created.length) {
    recordAudit_(manager, SHEET_NAMES.USERS, 'BULK', 'bulk_create_leaders', null, { created: created, noLine: noLine });
  }
  Logger.log('Đã tạo ' + created.length + ' tài khoản Tổ trưởng' + (created.length ? ' (' + created[0] + ' … ' + created[created.length - 1] + ')' : '') + '.');
  if (skipped.length) Logger.log('Bỏ qua ' + skipped.length + ' tài khoản đã có: ' + skipped.join(', '));
  if (noLine.length) Logger.log('Chưa gán Line (Line chưa có/đã ngưng — gán sau bằng nút Sửa): ' + noLine.join(', '));
  return { created: created.length, skipped: skipped.length, noLine: noLine };
}

function clearTestSeedData() {
  var result = deleteTestSeedData_();
  Logger.log('Hoàn tất: đã xoá ' + result.deletedReports + ' báo cáo test và ' + result.deletedRequests + ' yêu cầu theo dõi liên quan.');
  return result;
}

function reseedSampleReportsFromPlan() {
  var manager = sheetToObjects_(getSheet_(SHEET_NAMES.USERS))
    .filter(function (u) { return u.role === ROLES.MANAGER; })[0];
  if (!manager) { Logger.log('Không tìm thấy tài khoản Manager.'); return; }

  // 1) Xoá dữ liệu test cũ.
  deleteTestSeedData_();

  // 2) Lấy JO/Màu thật từ ProductionPlan, mỗi Line 1 tổ hợp, tối đa 20 Line.
  var planRows = sheetToObjects_(getSheet_(SHEET_NAMES.PRODUCTION_PLAN));
  if (planRows.length === 0) {
    Logger.log('ProductionPlan đang trống — vào "Đồng bộ kế hoạch sản xuất" upload file PLAN trước đã.');
    return;
  }
  var byLine = {};
  planRows.forEach(function (r) { if (!byLine[r.line]) byLine[r.line] = r; });
  var lines = Object.keys(byLine).sort(function (a, b) {
    var an = Number(a), bn = Number(b);
    if (!isNaN(an) && !isNaN(bn)) return an - bn;
    return String(a).localeCompare(String(b));
  }).slice(0, 20);
  if (lines.length === 0) { Logger.log('Không tìm thấy Line nào trong ProductionPlan.'); return; }

  var defectVariants = [
    { oil_machine_qty: 12 }, { oil_black_qty: 8 }, { stain_normal_qty: 15 },
    { stain_pen_qty: 5 }, { stain_chemical_qty: 3 }, { oil_machine_qty: 20, oil_black_qty: 4 },
    { stain_normal_qty: 10, stain_pen_qty: 2 }, { carry_over_qty: 1, oil_black_qty: 6 },
    { stain_chemical_qty: 7 }, { oil_machine_qty: 9, stain_normal_qty: 6 }
  ];

  var today = todayKey_();
  var count = 0;
  lines.forEach(function (line, i) {
    var plan = byLine[line];
    var s = Object.assign({
      line: line,
      jo_number: plan.jo_full || plan.jo_short,
      color: plan.color_code,
      input_qty: 30 + (i % 6) * 8,
      report_date: today
    }, defectVariants[i % defectVariants.length]);

    var record = buildReportRecord_(s, manager);
    record.id = Utilities.getUuid();
    record.created_by = manager.id;
    record.created_by_name = manager.full_name + ' (dữ liệu test)';
    record.created_at = new Date();
    record.updated_by = '';
    record.updated_at = '';
    reportSheet.appendRow(objectToReportRow_(record));
    recordAudit_(manager, SHEET_NAMES.DEFECT_REPORTS, record.id, 'create', null, record);
    createTreatmentRequestsFromReport_(manager, record);
    count++;
  });

  Logger.log('Đã tạo ' + count + ' dòng dữ liệu test mới theo JO/Màu thật từ ProductionPlan.');
}

/**
 * getRealtimeData() — nguồn dữ liệu duy nhất cho dashboard "Theo dõi Real-time"
 * (cả tab trong web app lẫn trang Realtime.html độc lập dùng chiếu TV/tablet).
 * KHÔNG yêu cầu đăng nhập — chỉ trả số liệu tổng hợp read-only để hiển thị.
 *
 * Cấu trúc JSON trả về (khớp đúng những gì Realtime.html cần):
 * {
 *   ok: true,
 *   kpi:       { pending, washing, done, late },       // số hiện tại (done/late tính riêng cho hôm nay)
 *   yesterday: { pending, washing, done, late },       // ước lượng để tính mũi tên tăng/giảm
 *   queue: [ {                                          // TOÀN BỘ yêu cầu CHƯA hoàn tất
 *     id,            // mã rút gọn dạng "YC-XXXXXX"
 *     created,       // ISO string
 *     line,          // "Line 12"
 *     jo, color, qty,
 *     defect,        // nhãn tiếng Việt
 *     urgent,        // true nếu đang TRỄ (tạo trước hôm nay mà chưa xong) — tự động
 *     manualUrgent,  // true nếu được Manager gắn tay là ĐƠN KHẨN (bảng UrgentFlags)
 *     status         // 'pending' | 'washing'
 *   } ],
 *   trend: [ { d: 'dd/MM', u, n, done } ]  // 7 ngày gần nhất: u=đơn gấp/trễ tạo trong ngày, n=đơn thường, done=số hoàn tất trong ngày
 *   leadtime: { avgMin, targetMin },       // leadtime trung bình các đơn hoàn tất HÔM NAY, so với mục tiêu
 *   events: [ { t: epochMillis, text, type: 'new'|'urgent'|'wash'|'done' } ]  // tối đa 12, mới nhất trước, trong 6 giờ gần nhất
 * }
 *
 * Ghi chú:
 * - targetMin mặc định 120 phút (2 giờ) — chưa có mục tiêu chính thức từ nghiệp vụ,
 *   sửa lại con số này nếu quản lý chốt mục tiêu khác.
 * - "urgent/late" = đang trễ, nghĩa là tạo trước hôm nay mà vẫn chưa Hoàn tất.
 * - events chỉ lấy được sự kiện GẦN NHẤT của mỗi yêu cầu (tạo mới, hoặc lần đổi trạng
 *   thái gần nhất) vì hệ thống không lưu lịch sử đầy đủ từng bước chuyển trạng thái.
 */
function getRealtimeData(dept, sinceVersion) {
  try {
    if (MOVED_TO_URL) return { ok: false, error: movedError_().message };
    // dept = 'tay_ban' | 'mending' để xem riêng 1 bộ phận (TV đặt ở từng phòng), trống = cả hai.
    dept = DEPT_LABELS[dept] ? dept : '';
    // Tự làm mới: dữ liệu chưa đổi kể từ lần trước -> trả ngay, khỏi đọc sheet.
    var version = getDataVersion_();
    if (sinceVersion && sinceVersion === version) return { ok: true, unchanged: true, version: version };
    enableReadMemo_();
    var sheet = getTreatmentSheet_();
    var assignmentMap = getAssignmentMap_();
    var raw = sheetToObjects_(sheet).filter(function (r) {
      return !dept || deptOf_(r) === dept;
    }).map(function (r) {
      return {
        id: r.id,
        dept: deptOf_(r),
        created_at: new Date(r.created_at),
        line: String(r.line),
        jo_number: r.jo_number,
        color: r.color,
        defect_type: r.defect_type,
        defect_note: r.defect_note,
        qty: toNumber_(r.qty),
        status: r.status,
        status_updated_at: r.status_updated_at ? new Date(r.status_updated_at) : null,
        completed_at: r.completed_at ? new Date(r.completed_at) : null,
        parent_id: r.parent_id,
        received_at: r.received_at ? new Date(r.received_at) : null,
        received_by_name: r.received_by_name || '',
        returned_at: r.returned_at ? new Date(r.returned_at) : null,
        ex_at: r.ex_at ? new Date(r.ex_at) : null
      };
    });
    function isClosed(r) { return isClosedStatus_(r.status); }

    var now = new Date();
    var todayKey = todayKey_();
    var yesterdayDate = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
    var yesterdayKey = formatDateKey_(yesterdayDate);
    function dateKeyOf(d) { return formatDateKey_(d); }
    // "Trễ" hợp nhất với Điều độ năng lực: tạo từ hôm trước chưa xong, HOẶC đơn hàng đã
    // quá hạn chốt giao hàng (ship_date PLAN - buffer_days) — xem TreatmentRequests.gs.
    var deadlineIndex = getDeadlineIndex_();
    function isDeadlinePassedNow(r) {
      if (isClosed(r)) return false;
      var deadline = deadlineIndex[requestUrgentKey_(r)];
      return !!deadline && deadline < todayKey;
    }
    function isOverdueNow(r) {
      if (isClosed(r)) return false;
      return dateKeyOf(r.created_at) < todayKey || isDeadlinePassedNow(r);
    }

    var waitingNow = raw.filter(function (r) { return r.status === REQUEST_STATUS.WAITING; });
    var receivedNow = raw.filter(function (r) { return r.status === REQUEST_STATUS.RECEIVED; });
    var processingNow = raw.filter(function (r) { return r.status === REQUEST_STATUS.PROCESSING; });
    var exNow = raw.filter(function (r) { return r.status === REQUEST_STATUS.PENDING_EX; });
    var doneToday = raw.filter(function (r) { return r.status === REQUEST_STATUS.DONE && r.completed_at && dateKeyOf(r.completed_at) === todayKey; });
    var overdueNow = raw.filter(isOverdueNow);

    var yesterdayRequests = raw.filter(function (r) { return dateKeyOf(r.created_at) === yesterdayKey; });
    var doneYesterday = raw.filter(function (r) { return r.status === REQUEST_STATUS.DONE && r.completed_at && dateKeyOf(r.completed_at) === yesterdayKey; });
    var overdueYesterdayApprox = raw.filter(function (r) {
      var wasOpenAtYesterday = !isClosed(r) || (r.completed_at && dateKeyOf(r.completed_at) >= yesterdayKey);
      return wasOpenAtYesterday && dateKeyOf(r.created_at) < yesterdayKey;
    }).length;

    var kpi = {
      pending: waitingNow.length,
      received: receivedNow.length,
      washing: processingNow.length,
      done: doneToday.length,
      late: overdueNow.length,
      ex: exNow.length
    };
    var yesterday = {
      pending: yesterdayRequests.filter(function (r) { return r.status === REQUEST_STATUS.WAITING; }).length,
      received: yesterdayRequests.filter(function (r) { return r.status === REQUEST_STATUS.RECEIVED; }).length,
      washing: yesterdayRequests.filter(function (r) { return r.status === REQUEST_STATUS.PROCESSING; }).length,
      done: doneYesterday.length,
      late: overdueYesterdayApprox
    };

    // Mã hiển thị "PRO-ddMM-STT" — ĐỌC LẠI đúng mã đã lưu sẵn trên báo cáo gốc lúc tạo
    // (DefectReports.gs/computeDisplayCode_), tra qua Line+JO+Màu+created_at, để Danh
    // sách/Điều độ năng lực/Real-time luôn hiển thị CÙNG 1 mã cho cùng 1 báo cáo — không
    // tự tính riêng ở đây nữa như trước (từng gây ra mỗi màn 1 mã khác nhau).
    // Dự phòng: nếu không tra được (báo cáo cũ từ trước khi có cột display_code), tính
    // tạm theo đúng thứ tự tạo trong ngày như cách cũ để không bao giờ hiện trống.
    var codeMap = getReportDisplayCodeMap_();
    var seqByDay = {}, seqMap = {};
    raw.slice().sort(function (a, b) { return a.created_at - b.created_at; }).forEach(function (r) {
      var key = r.dept + dateKeyOf(r.created_at);
      seqByDay[key] = (seqByDay[key] || 0) + 1;
      seqMap[r.id] = seqByDay[key];
    });
    function displayCode_(r) {
      var stored = codeMap[treatmentReportKey_(r)];
      if (stored) return stored;
      var ddmm = Utilities.formatDate(r.created_at, 'Asia/Ho_Chi_Minh', 'ddMM');
      var seq = seqMap[r.id] || 1;
      return DEPT_CODE_PREFIX[r.dept] + '-' + ddmm + '-' + (seq < 10 ? '0' + seq : String(seq));
    }

    var urgentMap = getUrgentFlagKeyMap_();
    var queue = raw.filter(function (r) { return !isClosed(r); }).map(function (r) {
      return {
        id: displayCode_(r),
        created: r.created_at.toISOString(),
        line: 'Line ' + r.line,
        jo: cellText_(r.jo_number),
        color: cellText_(r.color),
        qty: r.qty,
        defect: defectLabelOf_(r),
        urgent: isOverdueNow(r),
        deadlinePassed: isDeadlinePassedNow(r),
        deadline: deadlineIndex[requestUrgentKey_(r)] || '',
        manualUrgent: !!urgentMap[requestUrgentKey_(r)],
        urgentInfo: urgentInfoText_(urgentMap[requestUrgentKey_(r)]),
        urgentShip: urgentMap[requestUrgentKey_(r)] ? urgentMap[requestUrgentKey_(r)].ship_label : '',
        status: r.status === REQUEST_STATUS.PROCESSING ? 'washing'
          : (r.status === REQUEST_STATUS.PENDING_EX ? 'ex' : (r.status === REQUEST_STATUS.RECEIVED ? 'received' : 'pending')),
        statusLabel: statusLabelOf_(r),
        dept: r.dept,
        deptLabel: DEPT_LABELS[r.dept],
        workers: workersLabelOf_(assignmentMap[r.id])
      };
    });

    var trendMap = {}, dayList = [];
    for (var i = 6; i >= 0; i--) {
      var d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - i);
      var key = formatDateKey_(d);
      dayList.push(key);
      trendMap[key] = { d: Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'dd/MM'), u: 0, n: 0, done: 0 };
    }
    raw.forEach(function (r) {
      var createdKey = dateKeyOf(r.created_at);
      if (trendMap[createdKey]) {
        var endedLate = isClosed(r) && r.completed_at && dateKeyOf(r.completed_at) > createdKey;
        var stillOpenLate = !isClosed(r) && createdKey < todayKey;
        if (endedLate || stillOpenLate) trendMap[createdKey].u++; else trendMap[createdKey].n++;
      }
      if (r.status === REQUEST_STATUS.DONE && r.completed_at) {
        var doneKey = dateKeyOf(r.completed_at);
        if (trendMap[doneKey]) trendMap[doneKey].done++;
      }
    });
    var trend = dayList.map(function (k) { return trendMap[k]; });

    var avgMin = 0;
    if (doneToday.length > 0) {
      var totalMs = doneToday.reduce(function (s, r) { return s + (r.completed_at - r.created_at); }, 0);
      avgMin = Math.round((totalMs / doneToday.length) / 60000);
    }
    var leadtime = { avgMin: avgMin, targetMin: 120 };

    var eventCutoff = new Date(now.getTime() - 6 * 3600000);
    var events = [];
    raw.forEach(function (r) {
      // Yêu cầu con (phần trả về) mang created_at của yêu cầu gốc — không báo "tạo mới" lần nữa.
      if (r.created_at >= eventCutoff && !r.parent_id) {
        events.push({
          t: r.created_at.getTime(),
          text: 'Line ' + r.line + ' tạo yêu cầu mới (' + defectLabelOf_(r) + ')',
          type: isOverdueNow(r) ? 'urgent' : 'new'
        });
      }
      if (r.status === REQUEST_STATUS.REJECTED && r.received_at && r.received_at >= eventCutoff) {
        events.push({
          t: r.received_at.getTime(),
          text: 'Không nhận hàng Line ' + r.line + ' (' + defectLabelOf_(r) + ') — trả lại chuyền',
          type: 'rejected'
        });
      }
      if (r.status === REQUEST_STATUS.RECEIVED && r.received_at && r.received_at >= eventCutoff) {
        events.push({
          t: r.received_at.getTime(),
          text: 'Đã nhận hàng Line ' + r.line + ' (' + defectLabelOf_(r) + ')' + (r.received_by_name ? ' — ' + r.received_by_name : ''),
          type: 'received'
        });
      }
      if (r.status === REQUEST_STATUS.PROCESSING && r.status_updated_at && r.status_updated_at >= eventCutoff) {
        var who = workersLabelOf_(assignmentMap[r.id]);
        events.push({
          t: r.status_updated_at.getTime(),
          text: displayCode_(r) + ' (Line ' + r.line + ') bắt đầu ' + (r.dept === DEPTS.MENDING ? 'sửa' : 'tẩy') + (who ? ' — ' + who : ''),
          type: 'wash'
        });
      }
      if (r.status === REQUEST_STATUS.DONE && r.completed_at && r.completed_at >= eventCutoff) {
        events.push({ t: r.completed_at.getTime(), text: displayCode_(r) + ' (Line ' + r.line + ') đã hoàn thành', type: 'done' });
      }
      if (r.status === REQUEST_STATUS.PENDING_EX && r.returned_at && r.returned_at >= eventCutoff) {
        events.push({ t: r.returned_at.getTime(), text: displayCode_(r) + ' (Line ' + r.line + ') trả về ' + r.qty + ' SP — chờ EX duyệt', type: 'ex' });
      }
      if (r.status === REQUEST_STATUS.RETURNED && r.ex_at && r.ex_at >= eventCutoff) {
        events.push({ t: r.ex_at.getTime(), text: 'EX đã duyệt trả về ' + r.qty + ' SP của ' + displayCode_(r) + ' (Line ' + r.line + ')', type: 'done' });
      }
    });
    events.sort(function (a, b) { return b.t - a.t; });
    events = events.slice(0, 12);

    return { ok: true, version: version, dept: dept, kpi: kpi, yesterday: yesterday, queue: queue, trend: trend, leadtime: leadtime, events: events };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}
