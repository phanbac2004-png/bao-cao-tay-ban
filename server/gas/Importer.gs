/**
 * Importer.gs — nhập dữ liệu cũ từ file Excel gốc (Báo_cáo_tẩy_bẩn_2026_copy.xlsm).
 *
 * Cách dùng: Manager mở file .xlsm bằng Google Sheets (Drive > Mở bằng > Google Trang tính,
 * hoặc File > Import trong 1 Google Sheet có sẵn), lấy ID spreadsheet đó rồi chạy
 * importLegacyData() từ màn "Quản lý danh mục" trên web.
 *
 * Chỉ import các cột thô (Date, LINE, JO#, MÀU, TỒN CŨ, INPUT, 5 cột số lượng lỗi).
 * KHÔNG copy lại PU/OUTPUT/TỒN vì đó là công thức tính lại được — PU sẽ suy ra
 * lại từ LineMapping hiện tại (đã sửa lỗi Line 40-47 PU lệch nhau trong file gốc),
 * OUTPUT/TỒN tính lại theo đúng công thức đã xác nhận. PIC không còn theo dõi nữa.
 * Bỏ qua các dòng hoàn toàn trống (không JO#, không số lượng, không INPUT) vì không mang
 * thông tin báo cáo thực tế.
 */

function normalizeLegacyLine_(raw) {
  var s = String(raw).trim();
  if (s.toLowerCase() === 'cut') return 'CUT';
  if (s.toLowerCase() === 'mẫu') return 'Mẫu';
  var n = Number(s);
  if (!isNaN(n) && s !== '') return String(n);
  return s;
}

function importLegacyData(token, spreadsheetId, sheetName) {
  var manager = requireManager_(token);
  sheetName = sheetName || 'BÁO CÁO LỖI';

  var legacySs;
  try {
    legacySs = SpreadsheetApp.openById(spreadsheetId);
  } catch (e) {
    return { ok: false, error: 'Không mở được spreadsheet. Kiểm tra lại ID/quyền truy cập.' };
  }
  var legacySheet = legacySs.getSheetByName(sheetName);
  if (!legacySheet) return { ok: false, error: 'Không tìm thấy sheet "' + sheetName + '" trong file này.' };

  var data = legacySheet.getDataRange().getValues();
  var headers = data[0].map(function (h) { return String(h).trim(); });
  var col = {};
  headers.forEach(function (h, i) { col[h] = i; });

  var required = ['Date', 'LINE'];
  var missing = required.filter(function (r) { return col[r] === undefined; });
  if (missing.length) return { ok: false, error: 'Thiếu cột bắt buộc trong sheet gốc: ' + missing.join(', ') };

  var logSheet = getSheet_(SHEET_NAMES.LEGACY_IMPORT_LOG);
  var reportsSheet = getReportsSheet_();
  var newRows = [];
  var imported = 0, skippedBlank = 0, skippedError = 0;
  var now = new Date();

  // Tra bảng Line -> PU/PIC 1 lần duy nhất (không gọi resolvePuPic_ trong vòng lặp,
  // vì mỗi lần gọi sẽ đọc lại toàn bộ sheet LineMapping — với 9600 dòng sẽ vượt quá
  // thời gian thực thi tối đa 6 phút của Apps Script).
  var lineMap = {};
  sheetToObjects_(getLineMappingSheet_()).forEach(function (m) {
    lineMap[String(m.line)] = { pu: m.pu };
  });

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var rowRef = 'row ' + (r + 1);
    try {
      var dateVal = row[col['Date']];
      var lineVal = row[col['LINE']];
      if (!dateVal || !lineVal) { skippedBlank++; continue; }

      var jo = col['JO#'] !== undefined ? row[col['JO#']] : '';
      var color = col['MÀU'] !== undefined ? row[col['MÀU']] : '';
      var oilMachine = col['Bẩn dầu máy'] !== undefined ? row[col['Bẩn dầu máy']] : '';
      var oilBlack = col['Bẩn dầu đen'] !== undefined ? row[col['Bẩn dầu đen']] : '';
      var stainNormal = col['LỖI BẨN THƯỜNG'] !== undefined ? row[col['LỖI BẨN THƯỜNG']] : '';
      var stainPen = col['LỖI BẨN BÚT BI'] !== undefined ? row[col['LỖI BẨN BÚT BI']] : '';
      var stainChemical = col['LỖI BẨN HÓA CHẤT'] !== undefined ? row[col['LỖI BẨN HÓA CHẤT']] : '';
      var carryOver = col['TỒN CŨ'] !== undefined ? row[col['TỒN CŨ']] : '';
      var input = col['INPUT'] !== undefined ? row[col['INPUT']] : '';

      var hasData = jo || oilMachine !== '' || oilBlack !== '' || stainNormal !== '' ||
        stainPen !== '' || stainChemical !== '' || input !== '';
      if (!hasData) { skippedBlank++; continue; }

      var line = normalizeLegacyLine_(lineVal);
      var puPic = lineMap[line];
      if (!puPic) throw new Error('LINE "' + line + '" chưa có trong bảng ánh xạ PU.');
      var dateKey = formatDateKey_(dateVal);

      var record = {
        id: Utilities.getUuid(),
        report_date: dateKey,
        week_no: weekLabel_(dateKey),
        line: line,
        pu: puPic.pu,
        jo_number: jo,
        color: color,
        oil_machine_qty: oilMachine === '' ? '' : toNumber_(oilMachine),
        oil_black_qty: oilBlack === '' ? '' : toNumber_(oilBlack),
        stain_normal_qty: stainNormal === '' ? '' : toNumber_(stainNormal),
        stain_pen_qty: stainPen === '' ? '' : toNumber_(stainPen),
        stain_chemical_qty: stainChemical === '' ? '' : toNumber_(stainChemical),
        carry_over_qty: carryOver === '' ? '' : toNumber_(carryOver),
        input_qty: input === '' ? '' : toNumber_(input),
        created_by: manager.id,
        created_by_name: manager.full_name + ' (import dữ liệu cũ)',
        created_at: now,
        updated_by: '',
        updated_at: ''
      };
      record.output_qty = sumQty_(record);
      record.remaining_qty = toNumber_(record.carry_over_qty) + toNumber_(record.input_qty) - record.output_qty;

      newRows.push(objectToReportRow_(record));
      imported++;
    } catch (e) {
      skippedError++;
      logSheet.appendRow([now, rowRef, 'error', e.message]);
    }
  }

  if (newRows.length > 0) {
    reportsSheet.getRange(reportsSheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
  }
  logSheet.appendRow([now, 'SUMMARY', 'done', 'Đã import ' + imported + ', bỏ qua trống ' + skippedBlank + ', lỗi ' + skippedError]);
  recordAudit_(manager, SHEET_NAMES.DEFECT_REPORTS, 'BULK_IMPORT', 'import', null, { imported: imported, skippedBlank: skippedBlank, skippedError: skippedError });

  return { ok: true, imported: imported, skippedBlank: skippedBlank, skippedError: skippedError };
}
