/**
 * Scheduling.gs — "Điều độ năng lực" (Giai đoạn 1: chỉ Tẩy bẩn, chưa gồm Mending).
 *
 * Ý tưởng: mỗi sáng, hệ thống tự xếp thứ tự ưu tiên xử lý cho TỪNG ĐƠN đang mở
 * (PO = Line + JO# + Màu, tồn lấy trực tiếp từ DefectReports — không có màn nhập
 * tồn riêng, xem DefectReports.gs/computeCarryOver_), theo 4 tầng đã thống nhất
 * với người dùng:
 *   1) Bắt buộc hôm nay  — đã tới/quá "hạn chốt" (ship_date trong PLAN - buffer_days).
 *   2..4) Phần năng lực còn lại sau tầng 1 được chia cho các đơn còn lại theo tỉ lệ
 *      "tốc độ cần" (tồn ÷ số ngày làm việc còn lại đến hạn chốt) — đơn nào cần tốc
 *      độ cao hơn (sắp trễ) được chia phần lớn hơn và gắn nhãn "Nguy cơ trễ"; đơn
 *      còn nhiều thời gian/chưa rõ ngày xuất được gắn nhãn "Còn dư năng lực".
 *   3) Đơn khẩn (UrgentFlags, Manager gắn tay) được xử lý ngay sau tầng 1, trước khi
 *      chia phần dư ở trên.
 *
 * Năng lực 1 ngày quy đổi ra "sản phẩm" bằng cách lấy trung bình thời gian chuẩn
 * (giây/SP) của 5 loại lỗi trong CapacityParams — vì tồn luỹ kế theo PO không giữ
 * lại breakdown theo từng loại lỗi (carry-over chỉ là 1 số tổng), nên không thể quy
 * đổi giờ công chính xác theo từng loại như khối "Năng lực xử lý theo ngày" ở
 * Dashboard (khối đó tính theo số liệu NGÀY, có breakdown đầy đủ). Đây là điểm gần
 * đúng đã biết trước, chấp nhận được cho việc xếp ưu tiên.
 */

function getUrgentFlagsSheet_() {
  return getSheet_(SHEET_NAMES.URGENT_FLAGS);
}

function getUrgentFlagKeyMap_() {
  var rows = sheetToObjects_(getUrgentFlagsSheet_());
  var map = {};
  rows.forEach(function (r) {
    var key = String(r.line) + '|' + String(r.jo_number) + '|' + String(r.color);
    map[key] = urgentFlagInfo_(r);
  });
  return map;
}

/** Ngày xuất của cờ khẩn dạng 'yyyy-MM-dd' ('' nếu cờ cũ chưa có ngày). */
function urgentShipKey_(v) {
  if (v === '' || v === null || v === undefined) return '';
  var key = formatDateKey_(v);
  return /^\d{4}-\d{2}-\d{2}$/.test(key) ? key : '';
}

/**
 * Thông tin 1 cờ khẩn để hiện cho công nhân: ngày xuất, lúc đánh dấu, ai đánh dấu. Toàn chuỗi
 * (không có Date) — google.script.run trả null cả kết quả nếu lẫn Date.
 */
function urgentFlagInfo_(r) {
  var ship = urgentShipKey_(r.ship_date);
  var at = r.created_at ? new Date(r.created_at) : null;
  return {
    id: r.id, note: String(r.note || ''), created_at: r.created_at ? formatDateKey_(r.created_at) : '',
    created_ms: at ? at.getTime() : 0,
    ship_date: ship,
    ship_label: ship ? ship.slice(8, 10) + '/' + ship.slice(5, 7) : '',
    at_label: at ? Utilities.formatDate(at, 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM') : '',
    by: String(r.created_by_name || '')
  };
}

/** "Xuất 05/12 · Khẩn lúc 09:30 03/12 · Manager" — dùng chung mọi màn (máy chủ ghép sẵn, máy khách thêm 🔥). */
function urgentInfoText_(info) {
  if (!info) return '';
  return [info.ship_label ? 'Xuất ' + info.ship_label : '', info.at_label ? 'Khẩn lúc ' + info.at_label : 'Khẩn', info.by]
    .filter(Boolean).join(' · ');
}

/**
 * Đánh dấu (hoặc đổi ngày xuất/ghi chú) Đơn khẩn của 1 đơn Line+JO+Màu — không tạo cờ trùng.
 * Bắt buộc ngày xuất 'yyyy-MM-dd'. Dùng chung cho Nhận hàng, hàng đợi xử lý, Điều độ.
 */
function upsertUrgentFlag_(user, line, jo, color, shipDate, note) {
  shipDate = String(shipDate || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(shipDate)) return { ok: false, error: 'Chọn ngày xuất của đơn khẩn.' };
  var key = String(line) + '|' + String(jo) + '|' + String(color);
  var sheet = getUrgentFlagsSheet_();
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var existing = sheetToObjects_(sheet).filter(function (f) { return String(f.line) + '|' + String(f.jo_number) + '|' + String(f.color) === key; })[0];
  note = String(note || '').trim().slice(0, 200);
  if (existing) {
    sheet.getRange(existing._row, headers.indexOf('ship_date') + 1).setValue(shipDate);
    if (note) sheet.getRange(existing._row, headers.indexOf('note') + 1).setValue(note);
    recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, existing.id, 'update', { ship_date: urgentShipKey_(existing.ship_date) }, { ship_date: shipDate, note: note });
    return { ok: true, id: existing.id, updated: true };
  }
  var record = {
    id: Utilities.getUuid(), line: String(line), jo_number: jo, color: color, note: note,
    created_by: user.id, created_by_name: user.full_name, created_at: new Date(), ship_date: shipDate
  };
  sheet.appendRow(headers.map(function (h) { return record[h] !== undefined ? record[h] : ''; }));
  recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, record.id, 'create', null, record);
  return { ok: true, id: record.id, updated: false };
}

/** 1 dòng tồn mở / PO = bản ghi MỚI NHẤT (theo created_at) của mỗi tổ hợp Line+JO+Màu, còn tồn > 0. */
function getOpenBacklogByPo_() {
  // Giai đoạn 1 chỉ điều độ Tẩy bẩn — WIP Mending tính riêng, không được lẫn vào đây.
  var reports = sheetToObjects_(getReportsSheet_())
    .filter(function (r) { return r.jo_number && r.color && deptOf_(r) === DEPTS.TAY_BAN; })
    .map(function (r) { r.report_date = r.report_date ? formatDateKey_(r.report_date) : r.report_date; return r; });

  var latestByKey = {};
  reports.forEach(function (r) {
    var key = String(r.line) + '|' + String(r.jo_number) + '|' + String(r.color);
    var existing = latestByKey[key];
    if (!existing || new Date(r.created_at) > new Date(existing.created_at)) latestByKey[key] = r;
  });

  return Object.keys(latestByKey).map(function (key) {
    var r = latestByKey[key];
    return {
      line: String(r.line), jo: String(r.jo_number), color: String(r.color),
      backlog: toNumber_(r.remaining_qty), lastReportDate: r.report_date,
      // Giữ lại created_at của báo cáo mới nhất để tra đúng mã PRO/trạng thái xử lý
      // (treatmentReportKey_ trong TreatmentRequests.gs) — cùng 1 nguồn với Danh sách.
      lastReportCreatedAt: r.created_at, displayCode: r.display_code || ''
    };
  }).filter(function (it) { return it.backlog > 0; });
}

/** Map "Line|JO đầy đủ|Mã màu" -> ship_date (yyyy-MM-dd) sớm nhất tìm thấy trong PLAN. */
function getPlanShipDateIndex_() {
  var rows = cachedSheetObjects_(SHEET_NAMES.PRODUCTION_PLAN);
  var idx = {};
  rows.forEach(function (r) {
    if (!r.ship_date) return;
    var key = String(r.line) + '|' + String(r.jo_full) + '|' + String(r.color_code);
    var shipKey = formatDateKey_(r.ship_date);
    if (!idx[key] || shipKey < idx[key]) idx[key] = shipKey;
  });
  return idx;
}

/**
 * Map "line|jo|color" -> ngày HẠN CHỐT (ship_date - buffer_days) — dùng CHUNG cho cả
 * Điều độ năng lực lẫn Danh sách/Theo dõi Real-time, để khái niệm "Trễ/hạn chốt" luôn
 * nhất quán ở mọi nơi thay vì mỗi màn tính 1 kiểu riêng (xem TreatmentRequests.gs).
 */
function getDeadlineIndex_() {
  var bufferDays = getCapacityParams_().buffer_days;
  var shipDateIndex = getPlanShipDateIndex_();
  var map = {};
  Object.keys(shipDateIndex).forEach(function (key) {
    map[key] = addDaysToKey_(shipDateIndex[key], -bufferDays);
  });
  // Đơn khẩn có ngày xuất Manager chọn: Hạn xuất = đúng ngày đó (không trừ buffer — Manager
  // đã chọn ngày phải xong), thay cho ngày trong Plan.
  var urgentMap = getUrgentFlagKeyMap_();
  Object.keys(urgentMap).forEach(function (key) {
    if (urgentMap[key].ship_date) map[key] = urgentMap[key].ship_date;
  });
  return map;
}

function listOpenPosForFlagging(token) {
  requireAuth_(token);
  enableReadMemo_();
  var shipIndex = getPlanShipDateIndex_();
  var items = getOpenBacklogByPo_().map(function (it) {
    it.planShipDate = shipIndex[it.line + '|' + it.jo + '|' + it.color] || '';
    return it;
  });
  return { ok: true, items: items };
}

function listUrgentFlags(token) {
  requireAuth_(token);
  var rows = sheetToObjects_(getUrgentFlagsSheet_()).map(function (r) {
    return {
      id: r.id, line: r.line, jo_number: cellText_(r.jo_number), color: cellText_(r.color), note: r.note,
      created_by_name: r.created_by_name, ship_label: urgentFlagInfo_(r).ship_label,
      created_at: r.created_at ? Utilities.formatDate(new Date(r.created_at), 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm') : ''
    };
  });
  rows.sort(function (a, b) { return a.created_at < b.created_at ? 1 : -1; });
  return { ok: true, items: rows };
}

function addUrgentFlag(token, input) {
  var user = requireManager_(token);
  input = input || {};
  if (!input.line || !input.jo_number || !input.color) {
    return { ok: false, error: 'Cần chọn đủ Line, JO# và Màu.' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return upsertUrgentFlag_(user, input.line, input.jo_number, input.color, input.ship_date, input.note);
  } finally {
    lock.releaseLock();
  }
}

function removeUrgentFlag(token, id) {
  var user = requireManager_(token);
  var sheet = getUrgentFlagsSheet_();
  var row = findRowById_(sheet, id);
  if (row === -1) return { ok: false, error: 'Không tìm thấy.' };
  sheet.deleteRow(row);
  recordAudit_(user, SHEET_NAMES.URGENT_FLAGS, id, 'delete', null, null);
  return { ok: true };
}

/**
 * Kết quả chính của bộ Điều độ năng lực — danh sách các đơn đang mở, mỗi đơn kèm
 * số lượng nên xử lý HÔM NAY và lý do, đã xếp theo đúng 4 tầng ưu tiên mô tả ở đầu
 * file. Ai đăng nhập cũng xem được (để tổ trưởng biết hôm nay làm gì); chỉnh cấu
 * hình (buffer_days, đơn khẩn) chỉ Manager.
 */
function computeDailyAllocation(token) {
  requireAuth_(token);
  enableReadMemo_();
  var todayKey = todayKey_();
  var params = getCapacityParams_();
  var secValues = [params.sec_oil_machine, params.sec_oil_black, params.sec_stain_normal, params.sec_stain_pen, params.sec_stain_chemical];
  var avgSecPerUnit = secValues.reduce(function (s, v) { return s + v; }, 0) / secValues.length;
  var hoursAvailable = Math.round(params.staff_count * params.hours_per_day * params.efficiency * 100) / 100;
  var dailyCapacityUnits = avgSecPerUnit > 0 ? Math.floor(hoursAvailable * 3600 / avgSecPerUnit) : 0;

  var backlogList = getOpenBacklogByPo_();
  var urgentMap = getUrgentFlagKeyMap_();
  var shipDateIndex = getPlanShipDateIndex_();
  var deadlineIndex = getDeadlineIndex_();
  var treatmentSummaryMap = getReportTreatmentSummaryMap_();

  var items = backlogList.map(function (b) {
    var key = b.line + '|' + b.jo + '|' + b.color;
    var flag = urgentMap[key];
    var shipDate = (flag && flag.ship_date) || shipDateIndex[key] || '';
    var deadline = deadlineIndex[key] || '';
    var workingDaysRemaining = deadline ? workingDaysBetweenKeys_(todayKey, deadline) : null;
    var requiredSpeed = (workingDaysRemaining !== null && workingDaysRemaining > 0)
      ? b.backlog / workingDaysRemaining
      : b.backlog;
    var treatmentKey = treatmentReportKey_({ dept: DEPTS.TAY_BAN, line: b.line, jo_number: b.jo, color: b.color, created_at: b.lastReportCreatedAt });
    var status = summarizeTreatmentStatus_(treatmentSummaryMap[treatmentKey]);
    return {
      line: b.line, jo: b.jo, color: b.color, backlog: b.backlog, lastReportDate: b.lastReportDate,
      displayCode: b.displayCode, treatmentStatus: status.label, treatmentStatusTier: status.tier,
      shipDate: shipDate, deadline: deadline, workingDaysRemaining: workingDaysRemaining,
      requiredSpeed: Math.round(requiredSpeed * 100) / 100,
      isUrgent: !!flag, urgentNote: flag ? flag.note : '', urgentSince: flag ? flag.created_ms : '',
      urgentFlagId: flag ? flag.id : '', urgentInfo: flag ? urgentInfoText_(flag) : '',
      planShipDate: shipDateIndex[key] || '', urgentShipDate: flag ? flag.ship_date : '',
      allocatedToday: 0, tier: '', reason: ''
    };
  });

  var remaining = dailyCapacityUnits;
  var result = [];
  var handledKeys = {};
  function keyOf(it) { return it.line + '|' + it.jo + '|' + it.color; }

  // Đơn đã xử lý xong hết các yêu cầu tẩy (Hoàn tất) thì không còn việc gì để làm hôm
  // nay — Tồn còn lại chỉ là hàng chưa có báo cáo lỗi mới. Loại ra trước mọi tầng để
  // không chiếm năng lực, không bị gắn Bắt buộc/Đơn khẩn, không bị cộng vào cảnh báo
  // thiếu năng lực; vẫn hiện cuối bảng để biết đơn đó còn Tồn.
  items.filter(function (it) { return it.treatmentStatusTier === 'done' || it.treatmentStatusTier === 'closed'; }).forEach(function (it) {
    it.tier = 'done';
    it.reason = 'Đã xử lý xong các yêu cầu tẩy — Tồn còn lại chưa có báo cáo lỗi mới';
    handledKeys[keyOf(it)] = true;
    result.push(it);
  });

  // Tầng 1 — Bắt buộc hôm nay (ALAP): hạn chốt đã tới hoặc đã qua.
  items.filter(function (it) { return it.deadline && it.workingDaysRemaining <= 0 && !handledKeys[keyOf(it)]; })
    .sort(function (a, b) { return a.deadline < b.deadline ? -1 : (a.deadline > b.deadline ? 1 : 0); })
    .forEach(function (it) {
      var alloc = Math.min(it.backlog, Math.max(remaining, 0));
      it.allocatedToday = alloc;
      it.tier = 'mandatory';
      it.reason = it.workingDaysRemaining < 0
        ? ('Đã trễ hạn ' + Math.abs(it.workingDaysRemaining) + ' ngày làm việc')
        : 'Đúng hạn chốt hôm nay';
      remaining -= alloc;
      handledKeys[keyOf(it)] = true;
      result.push(it);
    });

  // Tầng 3 — Đơn khẩn (chèn ngay sau tầng bắt buộc, trước khi chia phần dư).
  items.filter(function (it) { return it.isUrgent && !handledKeys[keyOf(it)]; })
    .sort(function (a, b) { return a.urgentSince < b.urgentSince ? -1 : 1; })
    .forEach(function (it) {
      var alloc = Math.min(it.backlog, Math.max(remaining, 0));
      it.allocatedToday = alloc;
      it.tier = 'urgent';
      it.reason = 'Được đánh dấu đơn khẩn' + (it.urgentInfo ? ' (' + it.urgentInfo + ')' : '') + (it.urgentNote ? (': ' + it.urgentNote) : '');
      remaining -= alloc;
      handledKeys[keyOf(it)] = true;
      result.push(it);
    });

  // Tầng 2 & 4 — chia phần năng lực còn lại theo tỉ lệ "tốc độ cần" (đơn nào cần
  // tốc độ cao hơn được chia phần lớn hơn = ưu tiên hơn cho các đơn sắp trễ), có
  // TRẦN % theo màu (max_color_share_pct) để 1 màu tồn quá nhiều (vd wht) không ăn
  // hết năng lực dư của ngày, bỏ đói các màu khác cũng đang cần xử lý. Trần tự bỏ
  // qua khi không còn màu nào khác đang tranh phần, để không lãng phí năng lực dư.
  var rest = items.filter(function (it) { return !handledKeys[keyOf(it)]; });
  if (remaining > 0 && rest.length > 0) {
    var pool = remaining;
    var pending = rest.slice();
    var guard = 0;
    var colorCap = Math.floor(remaining * (params.max_color_share_pct / 100));
    var colorAllocated = {};
    while (pool > 0 && pending.length > 0 && guard < 100) {
      guard++;
      // Món đã chạm trần màu (và vẫn còn màu khác đang chờ) bị loại khỏi mẫu số chia
      // phần vòng này — nếu không, tốc-độ-cần rất lớn của nó (vd wht tồn hàng nghìn)
      // vẫn làm "loãng" phần chia của các màu khác dù bản thân nó không nhận thêm gì.
      var colorLeftOf = {};
      pending.forEach(function (it) {
        var otherColorPending = pending.some(function (o) { return o !== it && o.color !== it.color; });
        colorLeftOf[keyOf(it)] = otherColorPending ? Math.max(colorCap - (colorAllocated[it.color] || 0), 0) : Infinity;
      });
      var eligible = pending.filter(function (it) { return colorLeftOf[keyOf(it)] > 0; });
      var speedSum = eligible.reduce(function (s, it) { return s + it.requiredSpeed; }, 0);
      var progressed = false;
      pending = pending.filter(function (it) {
        var need = it.backlog - it.allocatedToday;
        var colorLeft = colorLeftOf[keyOf(it)];
        var give = 0;
        if (colorLeft > 0) {
          var share = speedSum > 0 ? (it.requiredSpeed / speedSum) * pool : pool / eligible.length;
          if (colorLeft !== Infinity && Math.floor(share) > colorLeft) it.colorCapped = true;
          give = Math.min(need, Math.floor(share), colorLeft);
        }
        if (give > 0) {
          it.allocatedToday += give;
          colorAllocated[it.color] = (colorAllocated[it.color] || 0) + give;
          pool -= give;
          progressed = true;
        }
        return (it.backlog - it.allocatedToday) > 0;
      });
      if (!progressed) break;
    }
    remaining = pool;
  }
  rest.forEach(function (it) {
    var isRisk = it.deadline && it.workingDaysRemaining !== null && it.workingDaysRemaining <= 3;
    it.tier = isRisk ? 'risk' : 'surplus';
    var baseReason = isRisk
      ? ('Nguy cơ trễ — cần khoảng ' + it.requiredSpeed + ' SP/ngày làm việc để kịp hạn')
      : (it.deadline ? 'Còn nhiều thời gian tới hạn, chia sẻ năng lực dư' : 'Chưa có ngày xuất trong PLAN (đồng bộ lại để có hạn chốt)');
    it.reason = it.colorCapped
      ? (baseReason + ' — đã chạm trần ' + params.max_color_share_pct + '% năng lực/ngày cho màu ' + it.color + ', phần còn lại nhường cho màu khác')
      : baseReason;
    result.push(it);
  });

  var tierOrder = { mandatory: 0, urgent: 1, risk: 2, surplus: 3, done: 4 };
  result.sort(function (a, b) {
    if (tierOrder[a.tier] !== tierOrder[b.tier]) return tierOrder[a.tier] - tierOrder[b.tier];
    return b.requiredSpeed - a.requiredSpeed;
  });

  // Cảnh báo "cần tăng ca/thêm người" ngay khi mở trang — khác với Dashboard (chỉ xem
  // lại các ngày ĐÃ QUA), đây tính cho HÔM NAY: nếu tổng tồn của các đơn Bắt buộc/Đơn
  // khẩn (phải xử lý xong hôm nay, không thể dời) đã vượt quá năng lực hôm nay, thì dù
  // ưu tiên kiểu gì cũng không đủ sức làm hết — cần biết NGAY để kịp tăng ca/điều người
  // trong ngày, không phải đợi xem lại sau.
  var mustDoTodayBacklog = result
    .filter(function (it) { return it.tier === 'mandatory' || it.tier === 'urgent'; })
    .reduce(function (s, it) { return s + it.backlog; }, 0);
  var shortfallUnits = Math.max(0, mustDoTodayBacklog - dailyCapacityUnits);
  // Giờ công THỰC cần thêm (chia cho hiệu suất, cùng cách tính năng lực ngày ở trên),
  // rồi quy ra số người: tăng ca theo giờ tăng ca/người, hoặc thêm người làm nguyên ca.
  var shortfallHoursRaw = (avgSecPerUnit > 0 && params.efficiency > 0)
    ? shortfallUnits * avgSecPerUnit / 3600 / params.efficiency : 0;
  var shortfallHours = Math.round(shortfallHoursRaw * 10) / 10;
  var overtimePeople = shortfallHoursRaw > 0 ? Math.ceil(shortfallHoursRaw / params.overtime_hours_per_person) : 0;
  var extraFullShiftPeople = shortfallHoursRaw > 0 ? Math.ceil(shortfallHoursRaw / params.hours_per_day) : 0;

  return {
    ok: true,
    date: todayKey,
    dailyCapacityUnits: dailyCapacityUnits,
    hoursAvailable: hoursAvailable,
    bufferDays: params.buffer_days,
    shortfallUnits: shortfallUnits,
    shortfallHours: shortfallHours,
    overtimeHoursPerPerson: params.overtime_hours_per_person,
    overtimePeople: overtimePeople,
    hoursPerDay: params.hours_per_day,
    extraFullShiftPeople: extraFullShiftPeople,
    items: result
  };
}
