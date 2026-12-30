/**
 * Dashboard.gs — tổng hợp số liệu thay cho các PivotTable gốc
 * (Dầu máy . Dầu đen / INPUT / LỖI BẨN KHÁC / BIỂU ĐỒ).
 */

function getDashboardData(token, filters) {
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

  var byLine = {};
  var byDate = {};
  var composition = { oil_machine: 0, oil_black: 0, stain_normal: 0, stain_pen: 0, stain_chemical: 0, stain_other: 0 };
  // Cơ cấu lỗi Mending (cùng key với loại lỗi bên TreatmentRequests).
  var mendingFields = { torn_qty: 'torn', fabric_cutting_qty: 'fabric_cutting', fabric_sewing_qty: 'fabric_sewing', mending_other_qty: 'mending_other' };
  Object.keys(mendingFields).forEach(function (f) { composition[mendingFields[f]] = 0; });
  var totals = { input: 0, output: 0, carry_over: 0, remaining: 0 };

  reports.forEach(function (r) {
    var line = String(r.line);
    if (!byLine[line]) {
      byLine[line] = { line: line, oil_machine: 0, oil_black: 0, stain_normal: 0, stain_pen: 0, stain_chemical: 0, stain_other: 0, input: 0, output: 0 };
    }
    byLine[line].stain_other += toNumber_(r.other_stain_qty);
    composition.stain_other += toNumber_(r.other_stain_qty);
    Object.keys(mendingFields).forEach(function (f) {
      var key = mendingFields[f];
      byLine[line][key] = (byLine[line][key] || 0) + toNumber_(r[f]);
      composition[key] += toNumber_(r[f]);
    });
    byLine[line].oil_machine += toNumber_(r.oil_machine_qty);
    byLine[line].oil_black += toNumber_(r.oil_black_qty);
    byLine[line].stain_normal += toNumber_(r.stain_normal_qty);
    byLine[line].stain_pen += toNumber_(r.stain_pen_qty);
    byLine[line].stain_chemical += toNumber_(r.stain_chemical_qty);
    byLine[line].input += toNumber_(r.input_qty);
    byLine[line].output += toNumber_(r.output_qty);

    if (!byDate[r.report_date]) byDate[r.report_date] = { date: r.report_date, output: 0 };
    byDate[r.report_date].output += toNumber_(r.output_qty);

    composition.oil_machine += toNumber_(r.oil_machine_qty);
    composition.oil_black += toNumber_(r.oil_black_qty);
    composition.stain_normal += toNumber_(r.stain_normal_qty);
    composition.stain_pen += toNumber_(r.stain_pen_qty);
    composition.stain_chemical += toNumber_(r.stain_chemical_qty);

    totals.input += toNumber_(r.input_qty);
    totals.output += toNumber_(r.output_qty);
    totals.carry_over += toNumber_(r.carry_over_qty);
    totals.remaining += toNumber_(r.remaining_qty);
  });

  var lineRows = Object.keys(byLine).map(function (k) { return byLine[k]; }).sort(function (a, b) {
    var an = Number(a.line), bn = Number(b.line);
    if (!isNaN(an) && !isNaN(bn)) return an - bn;
    return String(a.line).localeCompare(String(b.line));
  });
  var trendRows = Object.keys(byDate).map(function (k) { return byDate[k]; }).sort(function (a, b) {
    return a.date < b.date ? -1 : 1;
  });

  return {
    ok: true,
    totals: totals,
    recordCount: reports.length,
    byLine: lineRows,
    trend: trendRows,
    composition: composition
  };
}

/**
 * Gộp 4 khối của trang Dashboard (tổng quan, năng suất, trả về, năng lực Tẩy bẩn) vào 1
 * lệnh: 1 lần đăng nhập/mở database thay vì 4, và mỗi sheet chỉ đọc 1 lần (enableReadMemo_).
 * Khối nào lỗi (vd không đủ quyền) chỉ khối đó báo lỗi, các khối khác vẫn hiện.
 */
function getDashboardBundle(token, filters) {
  requireAuth_(token);
  enableReadMemo_();
  filters = filters || {};
  function part(fn) {
    try { return fn(); } catch (e) { return { ok: false, error: String(e.message || e).replace(/^AUTH: /, '') }; }
  }
  return {
    ok: true,
    dashboard: part(function () { return getDashboardData(token, filters); }),
    productivity: part(function () { return getWorkerProductivity(token, filters); }),
    returns: part(function () { return getReturnSummary(token, filters); }),
    // Khối năng lực luôn là của Tẩy bẩn (tham số năng lực Mending chưa có).
    capacity: part(function () { return getCapacityDashboard(token, Object.assign({}, filters, { dept: DEPTS.TAY_BAN })); })
  };
}
