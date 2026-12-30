/**
 * AuditLog.gs — ghi & xem lịch sử thay đổi (chỉ Manager được xem).
 */

function recordAudit_(user, tableName, recordId, action, oldValue, newValue) {
  var sheet = getSheet_(SHEET_NAMES.AUDIT_LOG);
  sheet.appendRow([
    Utilities.getUuid(),
    new Date(),
    user.id,
    user.username,
    tableName,
    recordId,
    action,
    oldValue ? JSON.stringify(oldValue) : '',
    newValue ? JSON.stringify(newValue) : ''
  ]);
  // Mọi thao tác ghi dữ liệu đều đi qua đây -> báo cho bộ nhớ đệm và các màn tự làm mới.
  if (tableName === 'ALL') invalidateAllCaches_();
  else if (CACHED_SHEET_TTL_[tableName]) invalidateCache_(tableName);
  bumpDataVersion_();
}

function listAuditLog(token, filters) {
  requireManager_(token);
  filters = filters || {};
  var ss = getDb_();
  var sheet = ss.getSheetByName(SHEET_NAMES.AUDIT_LOG);
  var logs = sheetToObjects_(sheet);

  if (filters.recordId) {
    logs = logs.filter(function (l) { return String(l.record_id) === String(filters.recordId); });
  }
  if (filters.tableName) {
    logs = logs.filter(function (l) { return l.table_name === filters.tableName; });
  }
  logs.sort(function (a, b) { return new Date(b.timestamp) - new Date(a.timestamp); });
  var page = logs.slice(0, filters.limit || 500).map(function (l) {
    l.timestamp = new Date(l.timestamp).toISOString();
    return l;
  });
  return { ok: true, logs: page };
}
