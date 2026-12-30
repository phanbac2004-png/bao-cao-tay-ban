/**
 * Config.gs — hằng số dùng chung toàn hệ thống.
 */

var APP_NAME = 'Báo Cáo Tẩy Bẩn';
// Web đã chuyển sang bản Vercel: link Google cũ tự chuyển hướng + KHOÁ mọi thao tác (tab cũ đang
// mở không ghi nhầm vào đây). Bản Vercel dựng từ cùng code nhưng scripts/build.js đặt lại = ''.
// Quay lại dùng bản Google: đặt = '' rồi clasp push + deploy.
var MOVED_TO_URL = '';

function movedError_() {
  return new Error('Web đã chuyển sang link mới: ' + MOVED_TO_URL + ' — mở link mới để tiếp tục (dữ liệu đã chuyển đủ).');
}

var SHEET_NAMES = {
  USERS: 'Users',
  DEFECT_REPORTS: 'DefectReports',
  LINE_MAPPING: 'LineMapping',
  AUDIT_LOG: 'AuditLog',
  SESSIONS: 'Sessions',
  LEGACY_IMPORT_LOG: 'LegacyImportLog',
  PRODUCTION_PLAN: 'ProductionPlan',
  TREATMENT_REQUESTS: 'TreatmentRequests',
  CAPACITY_PARAMS: 'CapacityParams',
  URGENT_FLAGS: 'UrgentFlags',
  WORKERS: 'Workers',
  WORK_ASSIGNMENTS: 'WorkAssignments'
};

// 'employee' giữ nguyên giá trị cũ (tài khoản đang có tự thành Tổ trưởng, không cần
// chuyển dữ liệu) — chỉ đổi tên hiển thị.
var ROLES = {
  MANAGER: 'manager',
  EMPLOYEE: 'employee',
  WASHER: 'washer',
  MENDER: 'mender',
  EX: 'ex',
  RECEIVER: 'receiver',
  CUT: 'cut'
};
var ROLE_LABELS = {
  manager: 'Manager',
  employee: 'Tổ trưởng',
  washer: 'Nhân viên tẩy bẩn',
  mender: 'Nhân viên mending',
  ex: 'EX',
  receiver: 'Nhân viên xác nhận',
  cut: 'Nhân viên CUT'
};

// Nhân viên CUT: nhập liệu như Tổ trưởng nhưng luôn cho Line "CUT" (phải có trong Danh mục
// Line), chọn được mọi JO trong Plan (hàng ở CUT chưa thuộc chuyền nào).
var CUT_LINE = 'CUT';

// ---------- Bộ phận xử lý: Tẩy bẩn và Mending chạy song song trên CÙNG 1 cơ chế ----------
// Cùng bảng DefectReports/TreatmentRequests (cột 'dept'), cùng công thức Tồn (Mending gọi
// là WIP), cùng hàng đợi/Đơn khẩn/hạn xuất — chỉ khác các ô loại lỗi. Dòng cũ không có
// 'dept' là Tẩy bẩn (xem deptOf_ trong Utils.gs).
var DEPTS = { TAY_BAN: 'tay_ban', MENDING: 'mending' };
var DEPT_LABELS = { tay_ban: 'Tẩy bẩn', mending: 'Mending' };
var DEPT_CODE_PREFIX = { tay_ban: 'PRO', mending: 'MEN' };
// OUTPUT = tổng các ô số lượng lỗi của ĐÚNG bộ phận đó.
var DEPT_QTY_FIELDS = {
  tay_ban: ['oil_machine_qty', 'oil_black_qty', 'stain_normal_qty', 'stain_pen_qty', 'stain_chemical_qty', 'other_stain_qty'],
  mending: ['torn_qty', 'fabric_cutting_qty', 'fabric_sewing_qty', 'mending_other_qty']
};
// Ô "lỗi khác" tự gõ tên của từng bộ phận.
var DEPT_OTHER_FIELD = {
  tay_ban: { qty: 'other_stain_qty', name: 'other_stain_name', label: 'Bẩn khác' },
  mending: { qty: 'mending_other_qty', name: 'mending_other_name', label: 'Lỗi khác' }
};
// Vai trò được bấm chuyển trạng thái đơn của từng bộ phận (Manager luôn được).
var DEPT_HANDLER_ROLE = { tay_ban: 'washer', mending: 'mender' };

// Phiên đăng nhập tồn tại 12 giờ — đủ 1 ca làm việc, không dùng CacheService
// vì CacheService của Apps Script chỉ giữ tối đa 6 giờ.
var SESSION_DURATION_MS = 12 * 60 * 60 * 1000;

var DB_SPREADSHEET_ID_PROP = 'DB_SPREADSHEET_ID';

var DEFECT_REPORT_COLUMNS = [
  'id', 'report_date', 'week_no', 'line', 'pu', 'pic', 'jo_number', 'color',
  'oil_machine_qty', 'oil_black_qty', 'stain_normal_qty', 'stain_pen_qty', 'stain_chemical_qty',
  'carry_over_qty', 'input_qty', 'output_qty', 'remaining_qty',
  'created_by', 'created_by_name', 'created_at', 'updated_by', 'updated_at',
  // display_code = mã "PRO-ddMM-STT" — cột thêm SAU vào cuối, sheet đã tồn tại được tự
  // vá thêm header qua ensureColumn_() (xem Db.gs). Các dòng cũ trước khi có cột này sẽ
  // để trống — chỉ áp dụng cho báo cáo tạo mới trở đi.
  'display_code',
  // "Bẩn khác": loại lỗi không nằm trong 5 loại cố định, tổ trưởng tự gõ tên lỗi. Cũng
  // thêm sau vào cuối và tự vá header qua ensureColumn_ — giữ đúng thứ tự trong mảng.
  'other_stain_qty', 'other_stain_name',
  // Bộ phận (tay_ban/mending) + các ô lỗi của Mending — thêm sau, tự vá header.
  'dept', 'torn_qty', 'fabric_cutting_qty', 'fabric_sewing_qty', 'mending_other_qty', 'mending_other_name',
  // Ghi chú khi Nhân viên xác nhận Không nhận (phần không tính + lý do).
  'receive_note'
];

var USER_COLUMNS = [
  'id', 'username', 'password_hash', 'salt', 'full_name', 'role',
  'assigned_pu', 'assigned_line', 'is_active', 'created_at'
];

var LINE_MAPPING_COLUMNS = ['line', 'pu', 'pic', 'active', 'note'];

var AUDIT_LOG_COLUMNS = [
  'id', 'timestamp', 'user_id', 'username', 'table_name', 'record_id', 'action', 'old_value', 'new_value'
];

var SESSION_COLUMNS = ['token', 'user_id', 'created_at', 'expires_at'];

var LEGACY_IMPORT_LOG_COLUMNS = ['timestamp', 'row_ref', 'status', 'message'];

// jo_short = JO No gốc bỏ 4 ký tự cuối (vd 26M02246AE79 -> 26M02246), dùng để gợi ý
// JO#/Màu khi nhập liệu. jo_full giữ nguyên để đối chiếu khi cần.
// ship_date = cột "Act Ex-FTY" trong sheet Plan — ngày xuất hàng dự kiến, dùng làm
// mốc tính hạn chốt cho bộ điều độ năng lực. Cột này được ghi đè toàn bộ mỗi lần
// đồng bộ (syncProductionPlan clearContents() rồi ghi lại từ đầu) nên thêm cột mới
// vào đây AN TOÀN — không giống DEFECT_REPORT_COLUMNS (chỉ append dòng, không bao
// giờ được rewrite toàn bộ) — sheet cũ chỉ có ship_date sau lần đồng bộ PLAN kế tiếp.
var PRODUCTION_PLAN_COLUMNS = ['line', 'jo_short', 'jo_full', 'color_code', 'color_desc', 'ship_date'];

// ---------- Theo dõi yêu cầu tẩy bẩn theo thời gian thực (dashboard tablet/TV) ----------
// Tách riêng hoàn toàn khỏi DEFECT_REPORT_COLUMNS (báo cáo tổng hợp cuối ngày theo Line).
// Mỗi dòng ở đây là 1 yêu cầu xử lý rời rạc, có trạng thái đổi theo thời gian thực.
var TREATMENT_REQUEST_COLUMNS = [
  'id', 'created_at', 'created_by', 'created_by_name',
  'line', 'pu', 'pic', 'jo_number', 'color', 'defect_type', 'qty',
  'status', 'status_updated_at', 'status_updated_by', 'completed_at',
  // Tên lỗi tự nhập của loại "Bẩn khác"/"Lỗi khác" (thêm sau, tự vá header qua ensureColumn_).
  'defect_note',
  'dept',
  // Trả về + EX duyệt: phần không xử lý được tách thành 1 yêu cầu con (parent_id = yêu
  // cầu gốc, cùng created_at để vẫn đúng mã PRO/MEN của báo cáo gốc).
  'parent_id', 'return_reason', 'returned_by', 'returned_at', 'ex_note', 'ex_by', 'ex_at',
  // Nhận hàng (Nhân viên xác nhận): ai nhận/không nhận, lúc nào; receive_note = lý do Không
  // nhận. original_qty: dành cho nhận lệch số (đã thay bằng Không nhận, giữ cột cho dữ liệu cũ).
  'received_at', 'received_by', 'received_by_name', 'original_qty', 'receive_note',
  // Manager "Đóng đơn cũ" hàng loạt (BulkClose.gs): lý do đóng.
  'close_note'
];

var REQUEST_STATUS = {
  WAITING: 'cho_xac_nhan',
  RECEIVED: 'da_nhan',
  PROCESSING: 'dang_tay',
  DONE: 'hoan_tat',
  PENDING_EX: 'cho_ex_duyet',
  RETURNED: 'da_tra_ve',
  // Nhân viên xác nhận không nhận hàng -> trả lại chuyền (kết thúc, xem Receiving.gs).
  REJECTED: 'khong_nhan',
  // Manager đóng hàng loạt đơn tồn cũ (BulkClose.gs) — kết thúc nhưng KHÔNG phải Hoàn tất:
  // không tính năng suất, leadtime, "Hoàn thành".
  CLOSED: 'da_dong'
};

var REQUEST_STATUS_LABELS = {
  cho_xac_nhan: 'Chờ xác nhận',
  da_nhan: 'Đã nhận',
  dang_tay: 'Đang tẩy',
  hoan_tat: 'Hoàn tất',
  cho_ex_duyet: 'Trả về',
  da_tra_ve: 'Đã trả về',
  khong_nhan: 'Không nhận',
  da_dong: 'Đã đóng'
};

var DEFECT_TYPE_LABELS = {
  oil_machine: 'Bẩn dầu máy',
  oil_black: 'Bẩn dầu đen',
  stain_normal: 'Bẩn thường',
  stain_pen: 'Bẩn bút bi',
  stain_chemical: 'Bẩn hóa chất',
  stain_other: 'Bẩn khác',
  torn: 'Bục rách',
  fabric_cutting: 'Lỗi vải cutting',
  fabric_sewing: 'Lỗi vải sewing',
  mending_other: 'Lỗi khác'
};

// ---------- Năng lực xử lý (bấm giờ + số người) — dùng để tính %tải/Quá tải ở Dashboard ----------
// Mô hình + số liệu mặc định lấy đúng theo file Excel "Bao_cao_tay_ban_mending_2026"
// (sheet THAM SỐ). Bẩn bút bi/hóa chất chưa có số bấm giờ thật, đang tạm dùng bằng
// Bẩn thường — Manager có thể sửa lại trong web khi có số đo thực tế.
var CAPACITY_PARAM_COLUMNS = ['key', 'value'];
var CAPACITY_PARAM_DEFAULTS = {
  staff_count: 8,
  hours_per_day: 7.5,
  efficiency: 1,
  sec_oil_machine: 94,
  sec_oil_black: 134,
  sec_stain_normal: 151.333333333333,
  sec_stain_pen: 151.333333333333,
  sec_stain_chemical: 151.333333333333,
  // Bẩn khác chưa có số bấm giờ — tạm bằng Bẩn thường, Manager sửa khi có số đo.
  sec_stain_other: 151.333333333333,
  // Số ngày đệm trước hạn xuất (ship_date) — dùng cho bộ Điều độ năng lực để tính
  // "hạn chốt" = ship_date - buffer_days (đủ thời gian may/đóng gói/vận chuyển sau
  // khi tẩy bẩn xong). Manager chỉnh được ở tab "Dữ liệu đầu vào".
  buffer_days: 2,
  // Trần % năng lực dư mỗi ngày mà 1 màu được chiếm khi chia phần ở tầng "Nguy cơ
  // trễ/Còn dư năng lực" (Scheduling.gs computeDailyAllocation) — tránh 1 màu tồn
  // quá nhiều (vd wht) ăn hết năng lực dư, bỏ đói các màu khác cũng đang cần xử lý.
  // Không áp cho tầng Bắt buộc/Đơn khẩn (cam kết cứng). Tự bỏ qua nếu không còn
  // màu nào khác đang tranh phần trong ngày đó.
  max_color_share_pct: 50,
  // Số giờ tăng ca 1 người làm thêm được trong 1 ngày — dùng để quy đổi phần năng lực
  // thiếu (banner cảnh báo ở Điều độ năng lực) ra "cần bao nhiêu người tăng ca".
  overtime_hours_per_person: 2
};

// ---------- Điều độ Tẩy bẩn (Giai đoạn 1) ----------
// Tồn theo từng đơn (PO = Line + JO# + Màu) KHÔNG có màn nhập riêng — tính lại trực
// tiếp từ DefectReports hiện có (bản ghi mới nhất theo report_date/created_at của
// đúng bộ 3 khoá này). Vì vậy JO#/Màu bắt buộc phải nhập (xem DefectReports.gs).
// ship_date: ngày xuất Manager chọn khi đánh khẩn — thay Hạn xuất của Plan cho đơn đó (thêm sau, tự vá header).
var URGENT_FLAG_COLUMNS = ['id', 'line', 'jo_number', 'color', 'note', 'created_by', 'created_by_name', 'created_at', 'ship_date'];

// Danh mục người làm (không cần tài khoản web) và phân công người làm cho từng yêu cầu
// xử lý — ghi lúc bấm "Bắt đầu tẩy/sửa", dùng để tính năng suất từng người.
var WORKER_COLUMNS = ['id', 'name', 'dept', 'active', 'created_at'];
var WORK_ASSIGNMENT_COLUMNS = ['id', 'request_id', 'dept', 'worker_id', 'worker_name', 'qty', 'assigned_at', 'assigned_by'];
