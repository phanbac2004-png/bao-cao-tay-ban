/**
 * Db.gs — quản lý Google Sheet đóng vai trò database.
 * Tự tạo spreadsheet + các tab cần thiết nếu chưa tồn tại (idempotent).
 */

// Cache trong phạm vi 1 lần thực thi (execution) — tránh mở lại spreadsheet
// và kiểm tra/tạo 6 sheet mỗi lần getDb_() được gọi (rất tốn khi gọi hàng
// nghìn lần trong 1 vòng lặp, ví dụ lúc import dữ liệu cũ).
var _dbCache_ = null;
var _sheetObjs_ = {};

// Kiểm tra/vá cấu trúc (13 sheet + các cột thêm sau) tốn khoảng 60-80 lượt gọi Sheets,
// nên chỉ chạy khi cấu trúc trong code KHÁC lần kiểm tra trước (tức là sau khi cập nhật
// code có thêm sheet/cột). Chữ ký cấu trúc lưu ở Script Properties. Nếu ai đó xoá tay
// 1 sheet/cột trong file database, chạy hàm resetCacheAndCheckDb (Code.gs) để vá lại.
var DB_SCHEMA_SIG_PROP = 'DB_SCHEMA_SIG';

function dbSchemaSignature_() {
  var str = JSON.stringify([SHEET_NAMES, USER_COLUMNS, DEFECT_REPORT_COLUMNS, LINE_MAPPING_COLUMNS,
    AUDIT_LOG_COLUMNS, SESSION_COLUMNS, LEGACY_IMPORT_LOG_COLUMNS, PRODUCTION_PLAN_COLUMNS,
    TREATMENT_REQUEST_COLUMNS, CAPACITY_PARAM_COLUMNS, URGENT_FLAG_COLUMNS, WORKER_COLUMNS,
    WORK_ASSIGNMENT_COLUMNS]);
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str));
}

function getDb_() {
  if (_dbCache_) return _dbCache_;

  var props = PropertiesService.getScriptProperties();
  var allProps = props.getProperties();
  var id = allProps[DB_SPREADSHEET_ID_PROP];
  var ss;
  if (id) {
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      ss = null;
    }
  }
  var sig = dbSchemaSignature_();
  if (ss && allProps[DB_SCHEMA_SIG_PROP] === sig) {
    _dbCache_ = ss;
    return ss;
  }
  if (!ss) {
    ss = SpreadsheetApp.create(APP_NAME + ' - Database');
    props.setProperty(DB_SPREADSHEET_ID_PROP, ss.getId());
  }
  ensureSheet_(ss, SHEET_NAMES.USERS, USER_COLUMNS);
  var reportSheet = ensureSheet_(ss, SHEET_NAMES.DEFECT_REPORTS, DEFECT_REPORT_COLUMNS);
  ensureColumn_(reportSheet, 'display_code');
  ['other_stain_qty', 'other_stain_name', 'dept', 'torn_qty', 'fabric_cutting_qty', 'fabric_sewing_qty',
    'mending_other_qty', 'mending_other_name', 'receive_note'].forEach(function (c) { ensureColumn_(reportSheet, c); });
  ensureSheet_(ss, SHEET_NAMES.LINE_MAPPING, LINE_MAPPING_COLUMNS);
  ensureSheet_(ss, SHEET_NAMES.AUDIT_LOG, AUDIT_LOG_COLUMNS);
  ensureSheet_(ss, SHEET_NAMES.SESSIONS, SESSION_COLUMNS);
  ensureSheet_(ss, SHEET_NAMES.LEGACY_IMPORT_LOG, LEGACY_IMPORT_LOG_COLUMNS);
  ensureSheet_(ss, SHEET_NAMES.PRODUCTION_PLAN, PRODUCTION_PLAN_COLUMNS);
  var treatmentSheet = ensureSheet_(ss, SHEET_NAMES.TREATMENT_REQUESTS, TREATMENT_REQUEST_COLUMNS);
  ['defect_note', 'dept', 'parent_id', 'return_reason', 'returned_by', 'returned_at', 'ex_note', 'ex_by', 'ex_at',
    'received_at', 'received_by', 'received_by_name', 'original_qty', 'receive_note', 'close_note']
    .forEach(function (c) { ensureColumn_(treatmentSheet, c); });
  ensureSheet_(ss, SHEET_NAMES.CAPACITY_PARAMS, CAPACITY_PARAM_COLUMNS);
  ensureColumn_(ensureSheet_(ss, SHEET_NAMES.URGENT_FLAGS, URGENT_FLAG_COLUMNS), 'ship_date');
  ensureSheet_(ss, SHEET_NAMES.WORKERS, WORKER_COLUMNS);
  ensureSheet_(ss, SHEET_NAMES.WORK_ASSIGNMENTS, WORK_ASSIGNMENT_COLUMNS);
  seedIfEmpty_(ss);
  props.setProperty(DB_SCHEMA_SIG_PROP, sig);
  _dbCache_ = ss;
  return ss;
}

/** Lấy 1 sheet theo tên, nhớ lại trong cùng 1 lần thực thi (khỏi gọi getSheetByName lặp lại). */
function getSheet_(name) {
  if (_sheetObjs_[name]) return _sheetObjs_[name];
  var sheet = getDb_().getSheetByName(name);
  if (sheet) _sheetObjs_[name] = sheet;
  return sheet;
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
  return sheet;
}

/**
 * Vá thêm 1 cột mới vào CUỐI header của 1 sheet ĐÃ TỒN TẠI, nếu chưa có — dùng khi
 * thêm 1 tên cột mới vào 1 *_COLUMNS đã có dữ liệu (ensureSheet_ chỉ ghi header lúc
 * tạo sheet MỚI HOÀN TOÀN, không tự vá cột cho sheet cũ). Không đụng tới cột nào khác,
 * an toàn để gọi lặp lại mỗi lần getDb_().
 */
function ensureColumn_(sheet, columnName) {
  var lastCol = sheet.getLastColumn();
  var headers = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  if (headers.indexOf(columnName) > -1) return;
  sheet.getRange(1, lastCol + 1).setValue(columnName);
  if (typeof _reportHeaderMemo_ !== 'undefined') _reportHeaderMemo_ = null;
}

function seedIfEmpty_(ss) {
  var lineSheet = ss.getSheetByName(SHEET_NAMES.LINE_MAPPING);
  if (lineSheet.getLastRow() < 2) {
    seedLineMapping_(lineSheet);
  }
  var userSheet = ss.getSheetByName(SHEET_NAMES.USERS);
  if (userSheet.getLastRow() < 2) {
    seedDefaultManager_(userSheet);
  }
  var capSheet = ss.getSheetByName(SHEET_NAMES.CAPACITY_PARAMS);
  if (capSheet.getLastRow() < 2) {
    seedCapacityParams_(capSheet);
  }
}

function seedCapacityParams_(sheet) {
  var rows = Object.keys(CAPACITY_PARAM_DEFAULTS).map(function (k) { return [k, CAPACITY_PARAM_DEFAULTS[k]]; });
  sheet.getRange(2, 1, rows.length, CAPACITY_PARAM_COLUMNS.length).setValues(rows);
}

// Bảng ánh xạ LINE -> PU/PIC dựng lại từ đúng logic công thức trong file Excel gốc
// (Line 1-21 -> PU1/PIC 1, Line 22-39 -> PU2/PIC 2, CUT, Mẫu). Tên PIC thật sửa trên web, mục Line.
// Line 40-47 được xác nhận không còn hoạt động -> seed active=false để giữ lịch sử
// nhưng không hiện trong dropdown nhập liệu mới.
function seedLineMapping_(sheet) {
  var rows = [];
  for (var i = 1; i <= 21; i++) rows.push([String(i), 'PU1', 'PIC 1', true, '']);
  for (var i = 22; i <= 39; i++) rows.push([String(i), 'PU2', 'PIC 2', true, '']);
  for (var i = 40; i <= 47; i++) rows.push([String(i), 'PU1', 'PIC 2', false, 'Line không còn hoạt động']);
  rows.push(['CUT', 'CUT', 'PIC 3', true, '']);
  rows.push(['Mẫu', 'MẪU', 'MẪU', true, '']);
  sheet.getRange(2, 1, rows.length, LINE_MAPPING_COLUMNS.length).setValues(rows);
}

function seedDefaultManager_(sheet) {
  var salt = generateSalt_();
  // Mật khẩu tạm ngẫu nhiên, chỉ in ra log 1 lần khi tạo database mới. Đăng nhập rồi đổi ngay.
  var tempPassword = Utilities.getUuid();
  Logger.log('Tài khoản "manager" mặc định, mật khẩu tạm: ' + tempPassword);
  var hash = hashPassword_(tempPassword, salt);
  sheet.getRange(2, 1, 1, USER_COLUMNS.length).setValues([[
    Utilities.getUuid(), 'manager', hash, salt, 'Quản lý mặc định', ROLES.MANAGER,
    '', '', true, new Date()
  ]]);
}

function sheetToObjects_(sheet) {
  return valuesToObjects_(readSheetValues_(sheet));
}

function valuesToObjects_(values) {
  if (values.length < 2) return [];
  var headers = values[0];
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (row.join('') === '') continue;
    var obj = {};
    for (var c = 0; c < headers.length; c++) obj[headers[c]] = row[c];
    obj._row = r + 1;
    out.push(obj);
  }
  return out;
}

function findRowById_(sheet, id) {
  var data = sheet.getDataRange().getValues();
  var idCol = data[0].indexOf('id');
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][idCol]) === String(id)) return r + 1;
  }
  return -1;
}

// ---------- Đọc mỗi sheet 1 lần trong 1 lệnh CHỈ ĐỌC ----------
// Các hàm chỉ đọc (Danh sách, Real-time, Dashboard, Điều độ…) gọi enableReadMemo_() ở
// đầu: trong lần thực thi đó, sheet nào đã đọc rồi thì dùng lại, không gọi Sheets lần 2.
// KHÔNG bật ở hàm ghi dữ liệu (sau khi ghi phải đọc lại số mới).
var _readMemo_ = null;

function enableReadMemo_() {
  if (!_readMemo_) _readMemo_ = {};
}

function sheetNameOf_(sheet) {
  for (var name in _sheetObjs_) if (_sheetObjs_[name] === sheet) return name;
  return sheet.getName();
}

function readSheetValues_(sheet) {
  if (!_readMemo_) return sheet.getDataRange().getValues();
  var name = sheetNameOf_(sheet);
  if (!_readMemo_[name]) _readMemo_[name] = sheet.getDataRange().getValues();
  return _readMemo_[name];
}

// ---------- Bộ nhớ đệm dùng chung giữa các lệnh (CacheService) ----------
// Cho các sheet ít thay đổi mà lệnh nào cũng đọc (tài khoản, Line, tham số, người làm,
// Plan). Mỗi sheet có 1 "thế hệ" (gen): ghi dữ liệu -> recordAudit_ đổi gen -> lần đọc
// sau tự lấy số mới từ sheet. Sửa tay trực tiếp trong file database thì tối đa sau
// CACHED_SHEET_TTL_ giây mới thấy (hoặc chạy resetCacheAndCheckDb để thấy ngay).
var CACHED_SHEET_TTL_ = {
  Users: 300,
  LineMapping: 600,
  CapacityParams: 600,
  Workers: 600,
  ProductionPlan: 1800
};
var CACHE_MAX_TTL_ = 21600;
// Mỗi mục CacheService tối đa 100KB; tiếng Việt có thể tới 3 byte/ký tự -> chia mảnh.
var CACHE_CHUNK_CHARS_ = 30000;

function scriptCache_() {
  return CacheService.getScriptCache();
}

// JSON làm mất kiểu Date -> mã hoá riêng để giá trị đọc từ cache giống hệt getValues().
function encodeCacheValue_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return { $d: v.getTime() };
  if (Array.isArray(v)) return v.map(encodeCacheValue_);
  return v;
}

function cacheReviver_(k, v) {
  if (v && typeof v === 'object' && !Array.isArray(v) && typeof v.$d === 'number') return new Date(v.$d);
  return v;
}

function cachePutJson_(key, value, ttl) {
  try {
    var str = JSON.stringify(encodeCacheValue_(value));
    var cache = scriptCache_();
    if (str.length <= CACHE_CHUNK_CHARS_) {
      cache.put(key, 'S' + str, ttl);
      return;
    }
    var parts = {};
    var n = Math.ceil(str.length / CACHE_CHUNK_CHARS_);
    for (var i = 0; i < n; i++) parts[key + '#' + i] = str.slice(i * CACHE_CHUNK_CHARS_, (i + 1) * CACHE_CHUNK_CHARS_);
    cache.putAll(parts, ttl);
    cache.put(key, 'C' + n, ttl);
  } catch (e) {
    // Quá giới hạn cache -> bỏ qua, lần sau đọc thẳng từ sheet (chậm hơn nhưng vẫn đúng).
  }
}

function cacheGetJson_(key) {
  try {
    var cache = scriptCache_();
    var head = cache.get(key);
    if (!head) return null;
    if (head.charAt(0) === 'S') return JSON.parse(head.slice(1), cacheReviver_);
    var n = Number(head.slice(1));
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + '#' + i);
    var got = cache.getAll(keys);
    var str = '';
    for (var j = 0; j < n; j++) {
      if (typeof got[keys[j]] !== 'string') return null;
      str += got[keys[j]];
    }
    return JSON.parse(str, cacheReviver_);
  } catch (e) {
    return null;
  }
}

function cacheGen_(name) {
  var cache = scriptCache_();
  var gen = cache.get('gen:' + name);
  if (!gen) {
    gen = Utilities.getUuid().slice(0, 8);
    cache.put('gen:' + name, gen, CACHE_MAX_TTL_);
  }
  return gen;
}

function invalidateCache_(name) {
  scriptCache_().put('gen:' + name, Utilities.getUuid().slice(0, 8), CACHE_MAX_TTL_);
}

function invalidateAllCaches_() {
  Object.keys(CACHED_SHEET_TTL_).forEach(invalidateCache_);
  bumpDataVersion_();
}

/** Dữ liệu (dạng getValues) của 1 sheet trong CACHED_SHEET_TTL_, ưu tiên lấy từ cache. */
function readCachedSheetValues_(name) {
  if (_readMemo_ && _readMemo_[name]) return _readMemo_[name];
  var key = 'sv:' + name + ':' + cacheGen_(name);
  var values = cacheGetJson_(key);
  if (!values) {
    values = getSheet_(name).getDataRange().getValues();
    cachePutJson_(key, values, CACHED_SHEET_TTL_[name] || 600);
  }
  if (_readMemo_) _readMemo_[name] = values;
  return values;
}

function cachedSheetObjects_(name) {
  return valuesToObjects_(readCachedSheetValues_(name));
}

// ---------- "Phiên bản dữ liệu" cho tự làm mới ----------
// Đổi mỗi khi có thay đổi dữ liệu (recordAudit_ gọi bumpDataVersion_). Màn hình tự làm
// mới gửi kèm phiên bản đang có; nếu chưa đổi thì máy chủ trả "unchanged" ngay, khỏi
// đọc lại cả bảng. Cache bị Google dọn mất -> sinh phiên bản mới -> máy tải lại 1 lần.
function getDataVersion_() {
  return cacheGen_('DATA');
}

function bumpDataVersion_() {
  invalidateCache_('DATA');
}
