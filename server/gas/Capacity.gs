/**
 * Capacity.gs — "Năng lực xử lý" trên Dashboard: so sánh giờ công CẦN (suy ra từ số
 * lượng lỗi mỗi ngày × thời gian chuẩn bấm giờ từng loại) với giờ công KHẢ DỤNG (số
 * người × giờ làm/ngày × hiệu suất) để biết bộ phận có quá tải hay không.
 *
 * Mô hình tính đúng theo file Excel "Bao_cao_tay_ban_mending_2026" (sheet THAM SỐ /
 * THEO NGÀY) mà Manager đang dùng:
 *   Giờ công cần (1 ngày) = Σ(SL từng loại lỗi × TG chuẩn loại đó) / 3600
 *   Giờ công khả dụng     = số người × giờ làm/ngày × hiệu suất
 *   % tải                 = Giờ công cần / Giờ công khả dụng × 100
 *   > 100% => "Quá tải"
 */

function getCapacitySheet_() {
  return getSheet_(SHEET_NAMES.CAPACITY_PARAMS);
}

function getCapacityParams_() {
  var rows = cachedSheetObjects_(SHEET_NAMES.CAPACITY_PARAMS);
  var params = {};
  rows.forEach(function (r) { params[r.key] = toNumber_(r.value); });
  Object.keys(CAPACITY_PARAM_DEFAULTS).forEach(function (k) {
    if (!(params[k] > 0) && CAPACITY_PARAM_DEFAULTS[k] > 0) params[k] = CAPACITY_PARAM_DEFAULTS[k];
    if (params[k] === undefined) params[k] = CAPACITY_PARAM_DEFAULTS[k];
  });
  return params;
}

function getCapacityParamsForClient(token) {
  requireAuth_(token);
  return { ok: true, params: getCapacityParams_() };
}

/** Manager chỉnh tham số (số người/giờ làm/hiệu suất/TG chuẩn từng loại lỗi). */
function updateCapacityParams(token, params) {
  var user = requireManager_(token);
  var sheet = getCapacitySheet_();
  var existing = sheetToObjects_(sheet);
  params = params || {};

  var rows = Object.keys(CAPACITY_PARAM_DEFAULTS).map(function (k) {
    var v = toNumber_(params[k]);
    if (!(v > 0)) v = CAPACITY_PARAM_DEFAULTS[k];
    return [k, v];
  });

  sheet.clearContents();
  sheet.getRange(1, 1, 1, CAPACITY_PARAM_COLUMNS.length).setValues([CAPACITY_PARAM_COLUMNS]);
  sheet.getRange(2, 1, rows.length, CAPACITY_PARAM_COLUMNS.length).setValues(rows);

  recordAudit_(user, SHEET_NAMES.CAPACITY_PARAMS, 'PARAMS', 'update', existing, rows);
  return { ok: true, params: getCapacityParams_() };
}

var CAPACITY_DEFECT_FIELD_MAP_ = {
  oil_machine_qty: 'sec_oil_machine',
  oil_black_qty: 'sec_oil_black',
  stain_normal_qty: 'sec_stain_normal',
  stain_pen_qty: 'sec_stain_pen',
  stain_chemical_qty: 'sec_stain_chemical',
  other_stain_qty: 'sec_stain_other'
};

/**
 * Dùng chung bộ lọc (ngày/PU/Line) với Dashboard hiện có (collectDashFilters phía
 * client) để 2 khối luôn khớp cùng 1 khoảng thời gian đang xem.
 */
function getCapacityDashboard(token, filters) {
  var user = requireAuth_(token);
  enableReadMemo_();
  filters = filters || {};
  var params = getCapacityParams_();
  var hoursAvailable = Math.round(params.staff_count * params.hours_per_day * params.efficiency * 100) / 100;

  // Quy đổi "100% năng lực" ra số PCS/ngày để dễ hình dung — không phải 1 con số cố
  // định vì mỗi loại lỗi có thời gian chuẩn (giây/SP) khác nhau: loại nhanh nhất (giây
  // thấp nhất) cho PCS tối đa, loại chậm nhất cho PCS tối thiểu, thực tế nằm giữa 2 mốc
  // này tuỳ tỉ lệ pha trộn các loại lỗi trong ngày.
  var secValues = [params.sec_oil_machine, params.sec_oil_black, params.sec_stain_normal, params.sec_stain_pen, params.sec_stain_chemical, params.sec_stain_other]
    .filter(function (v) { return v > 0; });
  var capacityPcsRange = { min: 0, max: 0 };
  if (secValues.length > 0 && hoursAvailable > 0) {
    var minSec = Math.min.apply(null, secValues);
    var maxSec = Math.max.apply(null, secValues);
    capacityPcsRange = {
      min: Math.round(hoursAvailable * 3600 / maxSec),
      max: Math.round(hoursAvailable * 3600 / minSec)
    };
  }

  var reports = sheetToObjects_(getReportsSheet_()).map(function (r) {
    r.report_date = r.report_date ? formatDateKey_(r.report_date) : r.report_date;
    return r;
  });
  reports = userScopeFilter_(user, reports);
  // Tham số năng lực hiện là của Tẩy bẩn — Mending chưa có số bấm giờ nên không tính vào.
  reports = reports.filter(function (r) { return deptOf_(r) === DEPTS.TAY_BAN; });
  if (filters.dateFrom) reports = reports.filter(function (r) { return r.report_date >= filters.dateFrom; });
  if (filters.dateTo) reports = reports.filter(function (r) { return r.report_date <= filters.dateTo; });
  if (filters.pu) reports = reports.filter(function (r) { return r.pu === filters.pu; });
  if (filters.line) reports = reports.filter(function (r) { return String(r.line) === String(filters.line); });

  var byDate = {};
  reports.forEach(function (r) {
    var d = byDate[r.report_date] || (byDate[r.report_date] = { date: r.report_date, totalQty: 0, secondsNeeded: 0 });
    Object.keys(CAPACITY_DEFECT_FIELD_MAP_).forEach(function (field) {
      var qty = toNumber_(r[field]);
      d.totalQty += qty;
      d.secondsNeeded += qty * params[CAPACITY_DEFECT_FIELD_MAP_[field]];
    });
  });

  var days = Object.keys(byDate).sort().map(function (key) {
    var d = byDate[key];
    var hoursNeeded = d.secondsNeeded / 3600;
    var loadPct = hoursAvailable > 0 ? (hoursNeeded / hoursAvailable) * 100 : 0;
    return {
      date: d.date,
      totalQty: d.totalQty,
      hoursNeeded: Math.round(hoursNeeded * 10) / 10,
      loadPct: Math.round(loadPct * 10) / 10,
      overloaded: loadPct > 100
    };
  });

  var overloadedDays = days.filter(function (d) { return d.overloaded; }).length;
  var avgLoadPct = days.length > 0
    ? Math.round((days.reduce(function (s, d) { return s + d.loadPct; }, 0) / days.length) * 10) / 10
    : 0;

  return {
    ok: true,
    params: params,
    hoursAvailable: hoursAvailable,
    capacityPcsRange: capacityPcsRange,
    days: days,
    summary: { totalDays: days.length, overloadedDays: overloadedDays, avgLoadPct: avgLoadPct }
  };
}
