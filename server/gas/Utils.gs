/**
 * Utils.gs — hàm dùng chung: ngày tháng, số liệu.
 */

function formatDateKey_(date) {
  return Utilities.formatDate(new Date(date), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
}

function todayKey_() {
  return formatDateKey_(new Date());
}

/** Tương đương WEEKNUM(date) mặc định của Excel (tuần bắt đầu Chủ Nhật). */
function excelWeekNum_(date) {
  var d = new Date(date);
  var jan1 = new Date(d.getFullYear(), 0, 1);
  var dayOfYear = Math.floor((d - jan1) / 86400000) + 1;
  var jan1Dow = jan1.getDay(); // 0 = Sunday
  return Math.ceil((dayOfYear + jan1Dow) / 7);
}

function weekLabel_(date) {
  return 'Week ' + excelWeekNum_(date);
}

function toNumber_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  var n = Number(v);
  return isNaN(n) ? 0 : n;
}

/** Bộ phận của 1 báo cáo/yêu cầu — dòng cũ trước khi có Mending (trống) là Tẩy bẩn. */
function deptOf_(r) {
  return r && r.dept === DEPTS.MENDING ? DEPTS.MENDING : DEPTS.TAY_BAN;
}

/** OUTPUT = tổng các ô số lượng lỗi của đúng bộ phận của báo cáo. */
function sumQty_(report) {
  return DEPT_QTY_FIELDS[deptOf_(report)].reduce(function (s, f) { return s + toNumber_(report[f]); }, 0);
}

/** Parse "yyyy-MM-dd" thành Date theo giờ local (tránh lệch múi giờ so với new Date(string)). */
function parseDateKeyLocal_(key) {
  var p = String(key).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function addDaysToKey_(dateKey, days) {
  var d = parseDateKeyLocal_(dateKey);
  d.setDate(d.getDate() + days);
  return formatDateKey_(d);
}

// Ngày làm việc = Thứ 2 - Thứ 7 (Chủ nhật nghỉ). Chưa tính lịch nghỉ lễ riêng —
// bổ sung sau nếu cần (xem Scheduling.gs).
function isWorkingDay_(d) {
  return d.getDay() !== 0;
}

/**
 * Số ngày làm việc từ fromKey đến toKey (bao gồm cả 2 đầu mút). Nếu toKey đứng
 * TRƯỚC fromKey (đã quá hạn), trả về số ÂM = số ngày làm việc đã trễ.
 */
function workingDaysBetweenKeys_(fromKey, toKey) {
  var from = parseDateKeyLocal_(fromKey);
  var to = parseDateKeyLocal_(toKey);
  var count = 0;
  if (to < from) {
    var d = new Date(to);
    while (d < from) {
      if (isWorkingDay_(d)) count++;
      d.setDate(d.getDate() + 1);
    }
    return -count;
  }
  var d2 = new Date(from);
  while (d2 <= to) {
    if (isWorkingDay_(d2)) count++;
    d2.setDate(d2.getDate() + 1);
  }
  return count;
}

/**
 * Giá trị ô JO#/Màu -> chữ thuần để gửi về máy. Sheets tự đổi 1 số mã màu thành NGÀY (vd
 * "08-15") hoặc số; mà google.script.run trả NULL cho CẢ kết quả nếu bên trong có giá trị
 * Date -> cả danh sách trống không báo lỗi (đã gặp ở gợi ý JO Line 15). Ngày -> "MM-dd".
 */
function cellText_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Ho_Chi_Minh', 'MM-dd');
  return String(v).trim();
}
