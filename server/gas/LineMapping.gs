/**
 * LineMapping.gs — bảng ánh xạ LINE -> PU/PIC, thay cho công thức IF lồng nhau
 * trong file Excel gốc. PU/PIC không nhập tay, luôn suy ra từ LINE qua bảng này.
 */

function getLineMappingSheet_() {
  return getSheet_(SHEET_NAMES.LINE_MAPPING);
}

function listLineMappings(token) {
  requireAuth_(token);
  var mappings = cachedSheetObjects_(SHEET_NAMES.LINE_MAPPING);
  var planCounts = getPlanJoCountByLine_();
  mappings.forEach(function (m) { m.plan_jo_count = planCounts[String(m.line)] || 0; });
  mappings.sort(function (a, b) {
    var an = Number(a.line), bn = Number(b.line);
    if (!isNaN(an) && !isNaN(bn)) return an - bn;
    if (!isNaN(an)) return -1;
    if (!isNaN(bn)) return 1;
    return String(a.line).localeCompare(String(b.line));
  });
  return { ok: true, mappings: mappings };
}

function listActiveLines(token) {
  var user = requireAuth_(token);
  var all = cachedSheetObjects_(SHEET_NAMES.LINE_MAPPING);
  var active = all.filter(function (m) { return m.active === true; });
  // Tổ trưởng chỉ được chọn Line Manager gán (máy chủ cũng chặn ở buildReportRecord_);
  // chưa được gán Line thì trả về rỗng — không được nhập liệu cho tới khi Manager gán.
  if (isLineScopedRole_(user)) {
    var ownLines = assignedLines_(user);
    active = active.filter(function (m) { return ownLines.indexOf(String(m.line)) > -1; });
  }
  active.sort(function (a, b) {
    var an = Number(a.line), bn = Number(b.line);
    if (!isNaN(an) && !isNaN(bn)) return an - bn;
    if (!isNaN(an)) return -1;
    if (!isNaN(bn)) return 1;
    return String(a.line).localeCompare(String(b.line));
  });
  return { ok: true, lines: active };
}

/** Suy ra PU/PIC từ LINE. Ném lỗi nếu LINE không có trong bảng ánh xạ. */
function resolvePuPic_(line) {
  var mappings = cachedSheetObjects_(SHEET_NAMES.LINE_MAPPING);
  var match = mappings.filter(function (m) { return String(m.line) === String(line); })[0];
  if (!match) throw new Error('LINE "' + line + '" chưa có trong bảng ánh xạ PU/PIC. Nhờ Manager thêm trước.');
  return { pu: match.pu, pic: match.pic, active: match.active };
}

function getLinePuPic(token, line) {
  requireAuth_(token);
  try {
    return { ok: true, data: resolvePuPic_(line) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function upsertLineMapping(token, mapping) {
  var user = requireManager_(token);
  if (!mapping.line) return { ok: false, error: 'LINE không được để trống.' };
  if (!mapping.pu || !mapping.pic) return { ok: false, error: 'PU và PIC không được để trống.' };

  var sheet = getLineMappingSheet_();
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var lineCol = headers.indexOf('line');
  var existingRow = -1;
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][lineCol]) === String(mapping.line)) { existingRow = r + 1; break; }
  }

  var oldValue = existingRow > -1 ? data[existingRow - 1] : null;
  var rowValues = [mapping.line, mapping.pu, mapping.pic, mapping.active !== false, mapping.note || ''];

  if (existingRow > -1) {
    sheet.getRange(existingRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
  recordAudit_(user, SHEET_NAMES.LINE_MAPPING, mapping.line, existingRow > -1 ? 'update' : 'create', oldValue, rowValues);
  return { ok: true };
}

function setLineMappingActive(token, line, active) {
  var user = requireManager_(token);
  var sheet = getLineMappingSheet_();
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var lineCol = headers.indexOf('line');
  var activeCol = headers.indexOf('active');
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][lineCol]) === String(line)) {
      sheet.getRange(r + 1, activeCol + 1).setValue(active);
      recordAudit_(user, SHEET_NAMES.LINE_MAPPING, line, active ? 'activate' : 'deactivate', null, null);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Không tìm thấy LINE.' };
}
