/**
 * Export.gs — xuất dữ liệu đã lọc ra Excel, xuất dashboard ra PDF.
 * Tạo 1 spreadsheet tạm, tải nội dung nhị phân về qua UrlFetchApp (kèm OAuth token
 * của script) rồi trả base64 cho client tải xuống — không cần bật chia sẻ công khai file tạm.
 */

function fetchExportBytes_(fileId, format, extraParams) {
  var url = 'https://docs.google.com/spreadsheets/d/' + fileId + '/export?format=' + format + (extraParams || '');
  var response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  return response.getBlob();
}

function deleteTempFile_(fileId) {
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { /* bỏ qua */ }
}

function exportReportsToExcel(token, filters) {
  var user = requireAuth_(token);
  var result = listReports(token, Object.assign({}, filters, { page: 1, pageSize: 100000 }));
  if (!result.ok) return result;

  var isMending = filters && filters.dept === DEPTS.MENDING;
  var defectHeaders = isMending
    ? ['Bục rách', 'Lỗi vải cutting', 'Lỗi vải sewing', 'Lỗi khác', 'Tên lỗi khác']
    : ['Bẩn dầu máy', 'Bẩn dầu đen', 'Lỗi bẩn thường', 'Lỗi bẩn bút bi', 'Lỗi bẩn hóa chất', 'Bẩn khác', 'Tên lỗi bẩn khác'];
  var headers = ['Mã', 'Ngày', 'Tuần', 'PU', 'LINE', 'JO#', 'Màu'].concat(defectHeaders)
    .concat([isMending ? 'WIP cũ' : 'Tồn cũ', 'Input', 'Output', isMending ? 'WIP' : 'Tồn', 'Trạng thái xử lý']);
  var rows = result.items.map(function (r) {
    var defects = isMending
      ? [r.torn_qty, r.fabric_cutting_qty, r.fabric_sewing_qty, r.mending_other_qty, r.mending_other_name]
      : [r.oil_machine_qty, r.oil_black_qty, r.stain_normal_qty, r.stain_pen_qty, r.stain_chemical_qty, r.other_stain_qty, r.other_stain_name];
    return [r.display_code, r.report_date, r.week_no, r.pu, r.line, r.jo_number, r.color].concat(defects)
      .concat([r.carry_over_qty, r.input_qty, r.output_qty, r.remaining_qty, r.treatment_status]);
  });

  var temp = SpreadsheetApp.create('export_tmp_' + Utilities.getUuid());
  var sheet = temp.getSheets()[0];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows.length > 0) sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.autoResizeColumns(1, headers.length);
  SpreadsheetApp.flush();

  var blob = fetchExportBytes_(temp.getId(), 'xlsx');
  deleteTempFile_(temp.getId());

  return {
    ok: true,
    filename: (isMending ? 'BaoCaoMending_' : 'BaoCaoTayBan_') + todayKey_() + '.xlsx',
    base64: Utilities.base64Encode(blob.getBytes()),
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  };
}

function exportDashboardToPdf(token, filters) {
  var user = requireAuth_(token);
  var dashboard = getDashboardData(token, filters);
  if (!dashboard.ok) return dashboard;

  var temp = SpreadsheetApp.create('export_tmp_' + Utilities.getUuid());
  var sheet = temp.getSheets()[0];
  var r = 1;
  var deptTitle = filters && DEPT_LABELS[filters.dept] ? ' (' + DEPT_LABELS[filters.dept] + ')' : '';
  sheet.getRange(r, 1).setValue(APP_NAME + ' — Dashboard' + deptTitle).setFontWeight('bold').setFontSize(14);
  r += 2;
  sheet.getRange(r, 1).setValue('Tổng số bản ghi: ' + dashboard.recordCount);
  r++;
  sheet.getRange(r, 1).setValue('Tổng INPUT: ' + dashboard.totals.input + '   Tổng OUTPUT (tổng lỗi): ' + dashboard.totals.output + '   Tồn: ' + dashboard.totals.remaining);
  r += 2;

  var isMending = filters && filters.dept === DEPTS.MENDING;
  var lineHeader = isMending
    ? ['LINE', 'Bục rách', 'Lỗi vải cutting', 'Lỗi vải sewing', 'Lỗi khác', 'Input', 'Output']
    : ['LINE', 'Dầu máy', 'Dầu đen', 'Bẩn thường', 'Bút bi', 'Hóa chất', 'Bẩn khác', 'Input'];
  sheet.getRange(r, 1, 1, lineHeader.length).setValues([lineHeader]).setFontWeight('bold');
  r++;
  dashboard.byLine.forEach(function (row) {
    var values = isMending
      ? [row.line, row.torn || 0, row.fabric_cutting || 0, row.fabric_sewing || 0, row.mending_other || 0, row.input, row.output]
      : [row.line, row.oil_machine, row.oil_black, row.stain_normal, row.stain_pen, row.stain_chemical, row.stain_other, row.input];
    sheet.getRange(r, 1, 1, values.length).setValues([values]);
    r++;
  });
  r++;
  sheet.getRange(r, 1, 1, 2).setValues([['Ngày', 'Tổng lỗi']]).setFontWeight('bold');
  r++;
  dashboard.trend.forEach(function (row) {
    sheet.getRange(r, 1, 1, 2).setValues([[row.date, row.output]]);
    r++;
  });
  sheet.autoResizeColumns(1, lineHeader.length);
  SpreadsheetApp.flush();

  var blob = fetchExportBytes_(temp.getId(), 'pdf', '&size=A4&portrait=true&fitw=true&gridlines=false');
  deleteTempFile_(temp.getId());

  return {
    ok: true,
    filename: 'Dashboard_TayBan_' + todayKey_() + '.pdf',
    base64: Utilities.base64Encode(blob.getBytes()),
    mimeType: 'application/pdf'
  };
}
