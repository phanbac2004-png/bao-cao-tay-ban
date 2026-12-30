/**
 * PlanSync.gs — đồng bộ danh sách JO/Line/Màu từ file kế hoạch sản xuất
 * "THV PRODUCTION PLAN" (cập nhật hàng tuần) để gợi ý khi nhập liệu.
 *
 * Quy tắc đã chốt với người dùng:
 * - LINE = phần số đầu của cột "Resource Name" trong sheet "Plan" (vd "04AB" -> Line 4).
 *   Các mã không có số đầu (BACKUP, ODL, Sample Line, Onhold, NO_SBD...) bị bỏ qua.
 * - JO# gợi ý = cột "JO No" bỏ 4 ký tự cuối (vd "26M02246AE79" -> "26M02246").
 * - Màu = cột "Color Code" (số) + "Cust Color Desc" (tên màu) ứng với từng JO.
 * - Đồng bộ bằng cách Manager upload thẳng file .xlsm/.xlsx lên web, server tự
 *   convert sang Google Sheet rồi đọc — không cần tự tay mở bằng Google Sheets nữa.
 * - Ngày xuất (ship_date) cho bộ Điều độ năng lực lấy từ cột "Act Ex-FTY". Cột này
 *   không bắt buộc phải có trong file — nếu thiếu, ship_date để trống cho toàn bộ
 *   (các đơn liên quan sẽ không tính được hạn chốt, bộ điều độ xếp vào nhóm "chưa rõ
 *   ngày xuất" thay vì báo lỗi).
 */

function deriveLineFromResource_(resourceName) {
  var s = String(resourceName || '').trim();
  var m = s.match(/^(\d+)/);
  if (!m) return null;
  return String(parseInt(m[1], 10));
}

function deriveJoShort_(joFull) {
  var s = String(joFull || '').trim();
  return s.length > 4 ? s.slice(0, -4) : s;
}

function convertUploadToGoogleSheet_(blob) {
  var resource = { title: 'PlanSync_temp_' + Utilities.getUuid() };
  var file = Drive.Files.insert(resource, blob, { convert: true });
  return file.id;
}

/**
 * Nhận trực tiếp <form> chứa input file — cách Apps Script chính thức hỗ trợ để
 * nhận file upload qua google.script.run (truyền thẳng đối tượng File không
 * hoạt động ổn định). form.token = text field, form.plan_file = Blob tự động.
 */
function syncProductionPlanForm(form) {
  if (MOVED_TO_URL) return { ok: false, error: movedError_().message };
  return syncProductionPlan(form.token, form.plan_file);
}

function syncProductionPlan(token, fileBlob) {
  var manager = requireManager_(token);
  var tempFileId = null;
  try {
    tempFileId = convertUploadToGoogleSheet_(fileBlob);
    var ss = SpreadsheetApp.openById(tempFileId);
    var sheet = ss.getSheetByName('Plan');
    if (!sheet) return { ok: false, error: 'Không tìm thấy sheet "Plan" trong file vừa upload.' };

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return { ok: false, error: 'Sheet "Plan" không có dữ liệu.' };

    var headers = data[0].map(function (h) { return String(h).trim(); });
    var col = {};
    headers.forEach(function (h, i) { col[h] = i; });
    var required = ['Resource Name', 'JO No', 'Color Code'];
    var missing = required.filter(function (r) { return col[r] === undefined; });
    if (missing.length) return { ok: false, error: 'Thiếu cột trong sheet "Plan": ' + missing.join(', ') };

    var seen = {}; // key -> vị trí trong rows[], để so sánh khi gặp trùng
    var rows = [];
    var skipped = 0;
    var hasShipDateCol = col['Act Ex-FTY'] !== undefined;

    for (var r = 1; r < data.length; r++) {
      var row = data[r];
      var resourceName = row[col['Resource Name']];
      var joFull = row[col['JO No']];
      if (!resourceName || !joFull) continue;

      var line = deriveLineFromResource_(resourceName);
      if (!line) { skipped++; continue; }

      var colorCode = col['Color Code'] !== undefined ? row[col['Color Code']] : '';
      var colorDesc = col['Cust Color Desc'] !== undefined ? row[col['Cust Color Desc']] : '';
      var joShort = deriveJoShort_(joFull);
      var shipDateVal = hasShipDateCol ? row[col['Act Ex-FTY']] : '';
      var shipDate = shipDateVal ? formatDateKey_(shipDateVal) : '';
      // Khoá theo JO ĐẦY ĐỦ (không phải bản rút gọn) để không gộp mất các đơn khác nhau
      // chỉ vì trùng 8 ký tự đầu + cùng màu — gợi ý nhập liệu cần đủ từng đơn thật.
      var key = line + '|' + String(joFull) + '|' + colorCode;
      if (seen[key] !== undefined) {
        // Cùng 1 đơn có nhiều dòng (nhiều Resource/lô hàng con) trong PLAN — giữ ngày
        // xuất SỚM NHẤT trong số đó (an toàn hơn cho bộ Điều độ năng lực), không được
        // bỏ qua vô điều kiện như trước (sẽ làm mất ngày xuất sớm nếu nó đứng sau).
        var prevRow = rows[seen[key]];
        if (shipDate && (!prevRow[5] || shipDate < prevRow[5])) prevRow[5] = shipDate;
        continue;
      }
      seen[key] = rows.length;
      rows.push([line, joShort, String(joFull), colorCode, colorDesc, shipDate]);
    }

    // File không có dòng nào đọc được Line (chọn nhầm file / sai mẫu) -> KHÔNG xoá Plan đang dùng.
    if (rows.length === 0) {
      return { ok: false, error: 'File không có dòng Plan hợp lệ nào (không đọc được Line từ cột Resource Name' +
        (skipped ? ', bỏ qua ' + skipped + ' dòng' : '') + '). Plan hiện tại được giữ nguyên — kiểm tra lại file.' };
    }
    var planSheet = getSheet_(SHEET_NAMES.PRODUCTION_PLAN);
    planSheet.clearContents();
    planSheet.getRange(1, 1, 1, PRODUCTION_PLAN_COLUMNS.length).setValues([PRODUCTION_PLAN_COLUMNS]);
    if (rows.length > 0) {
      // Định dạng CHỮ cho Line/JO/Màu trước khi ghi: không để Sheets tự đổi mã màu thành
      // ngày (vd "08-15") hay bỏ số 0 đầu (vd "0424" -> 424). Cột ship_date giữ kiểu ngày.
      planSheet.getRange(2, 1, rows.length, 5).setNumberFormat('@');
      planSheet.getRange(2, 1, rows.length, PRODUCTION_PLAN_COLUMNS.length).setValues(rows.map(function (r) {
        return [String(r[0]), cellText_(r[1]), cellText_(r[2]), cellText_(r[3]), cellText_(r[4]), r[5]];
      }));
    }

    recordAudit_(manager, SHEET_NAMES.PRODUCTION_PLAN, 'SYNC', 'sync', null, { count: rows.length, skipped: skipped });
    // Line đang hoạt động mà Plan vừa đồng bộ KHÔNG có JO nào -> báo ngay để Manager kiểm tra
    // file (tổ trưởng các Line này sẽ không có gợi ý JO khi nhập liệu).
    var linesWithJo = {};
    rows.forEach(function (r) { linesWithJo[String(r[0])] = true; });
    var activeWithoutJo = cachedSheetObjects_(SHEET_NAMES.LINE_MAPPING)
      .filter(function (m) { return m.active === true && /^\d+$/.test(String(m.line)) && !linesWithJo[String(m.line)]; })
      .map(function (m) { return String(m.line); })
      .sort(function (a, b) { return Number(a) - Number(b); });
    return { ok: true, count: rows.length, skipped: skipped, hasShipDate: hasShipDateCol, activeLinesWithoutJo: activeWithoutJo };
  } catch (e) {
    return { ok: false, error: e.message };
  } finally {
    if (tempFileId) {
      try { Drive.Files.remove(tempFileId); } catch (e2) { /* bỏ qua */ }
    }
  }
}

/**
 * Trả về danh sách JO ĐẦY ĐỦ (jo_full, không rút gọn) + màu gợi ý cho 1 LINE,
 * dùng để build datalist khi nhập liệu.
 */
/** Số JO (đầy đủ, không trùng) theo từng Line trong Plan đang lưu — hiện ở Danh mục Line. */
function getPlanJoCountByLine_() {
  var jos = {};
  cachedSheetObjects_(SHEET_NAMES.PRODUCTION_PLAN).forEach(function (r) {
    var line = String(r.line);
    (jos[line] = jos[line] || {})[String(r.jo_full || r.jo_short)] = true;
  });
  var counts = {};
  Object.keys(jos).forEach(function (line) { counts[line] = Object.keys(jos[line]).length; });
  return counts;
}

function getJoSuggestionsForLine(token, line) {
  requireAuth_(token);
  // Line CUT: hàng chưa vào chuyền -> gợi ý MỌI JO trong Plan (màu gộp từ mọi Line).
  var allLines = String(line).trim().toUpperCase() === CUT_LINE;
  var rows = cachedSheetObjects_(SHEET_NAMES.PRODUCTION_PLAN).filter(function (r) { return allLines || String(r.line) === String(line); });

  var byJo = {};
  rows.forEach(function (r) {
    var jo = cellText_(r.jo_full || r.jo_short);
    if (!jo) return;
    var code = cellText_(r.color_code);
    if (!byJo[jo]) byJo[jo] = [];
    var exists = byJo[jo].some(function (c) { return c.code === code; });
    if (!exists) byJo[jo].push({ code: code, desc: cellText_(r.color_desc) });
  });

  var jos = Object.keys(byJo).sort().map(function (jo) { return { jo: jo, colors: byJo[jo] }; });
  return { ok: true, jos: jos };
}
