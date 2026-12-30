/**
 * Users.gs — quản lý tài khoản (chỉ Manager).
 */

function getUsersSheet_() {
  return getSheet_(SHEET_NAMES.USERS);
}

function listUsers(token) {
  var manager = requireManager_(token);
  var users = sheetToObjects_(getUsersSheet_()).map(function (u) {
    return {
      id: u.id, username: u.username, full_name: u.full_name, role: u.role,
      assigned_pu: u.assigned_pu, assigned_line: u.assigned_line, is_active: u.is_active
    };
  });
  return { ok: true, users: users };
}

function createUser(token, input) {
  var manager = requireManager_(token);
  if (!input.username || !input.password || !input.full_name || !input.role) {
    return { ok: false, error: 'Thiếu thông tin bắt buộc.' };
  }
  if (!ROLE_LABELS[input.role]) return { ok: false, error: 'Vai trò không hợp lệ.' };
  var sheet = getUsersSheet_();
  var existing = sheetToObjects_(sheet).filter(function (u) {
    return String(u.username).toLowerCase() === String(input.username).toLowerCase();
  })[0];
  if (existing) return { ok: false, error: 'Tên đăng nhập đã tồn tại.' };

  if (input.role === ROLES.CUT) input.assigned_line = [CUT_LINE];
  var salt = generateSalt_();
  var hash = hashPassword_(input.password, salt);
  var record = {
    id: Utilities.getUuid(), username: input.username, password_hash: hash, salt: salt,
    full_name: input.full_name, role: input.role,
    assigned_pu: (input.assigned_pu || []).join(','), assigned_line: (input.assigned_line || []).join(','),
    is_active: true, created_at: new Date()
  };
  sheet.appendRow(USER_COLUMNS.map(function (c) { return record[c]; }));
  recordAudit_(manager, SHEET_NAMES.USERS, record.id, 'create', null, { username: record.username, role: record.role });
  return { ok: true };
}

function updateUser(token, id, input) {
  var manager = requireManager_(token);
  var sheet = getUsersSheet_();
  var row = findRowById_(sheet, id);
  if (row === -1) return { ok: false, error: 'Không tìm thấy tài khoản.' };
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (input.role !== undefined && !ROLE_LABELS[input.role]) return { ok: false, error: 'Vai trò không hợp lệ.' };
  if (input.full_name !== undefined) {
    input.full_name = String(input.full_name).trim();
    if (!input.full_name) return { ok: false, error: 'Họ tên không được để trống.' };
  }

  var allUsers = sheetToObjects_(sheet);
  var target = allUsers.filter(function (u) { return String(u.id) === String(id); })[0];

  if (input.username !== undefined) {
    var newUsername = String(input.username).trim();
    if (!newUsername) return { ok: false, error: 'Username không được để trống.' };
    var taken = allUsers.some(function (u) {
      return String(u.id) !== String(id) && String(u.username).toLowerCase() === newUsername.toLowerCase();
    });
    if (taken) return { ok: false, error: 'Username "' + newUsername + '" đã có người dùng.' };
    sheet.getRange(row, headers.indexOf('username') + 1).setValue(newUsername);
  }

  // Không cho đổi vai trò/khoá tài khoản Manager cuối cùng còn hoạt động — nếu không sẽ
  // không còn ai vào được trang quản trị để mở lại.
  var losesManager = target.role === ROLES.MANAGER && target.is_active !== false &&
    ((input.role !== undefined && input.role !== ROLES.MANAGER) || input.is_active === false);
  if (losesManager) {
    var otherActiveManagers = allUsers.filter(function (u) {
      return String(u.id) !== String(id) && u.role === ROLES.MANAGER && u.is_active !== false;
    }).length;
    if (otherActiveManagers === 0) return { ok: false, error: 'Phải còn ít nhất 1 tài khoản Manager đang hoạt động.' };
  }

  if (input.role === ROLES.CUT) input.assigned_line = [CUT_LINE];
  var fields = ['full_name', 'role', 'is_active'];
  fields.forEach(function (f) {
    if (input[f] !== undefined) sheet.getRange(row, headers.indexOf(f) + 1).setValue(input[f]);
  });
  if (input.assigned_pu !== undefined) {
    sheet.getRange(row, headers.indexOf('assigned_pu') + 1).setValue((input.assigned_pu || []).join(','));
  }
  if (input.assigned_line !== undefined) {
    sheet.getRange(row, headers.indexOf('assigned_line') + 1).setValue((input.assigned_line || []).join(','));
  }
  if (input.newPassword) {
    var salt = generateSalt_();
    var hash = hashPassword_(input.newPassword, salt);
    sheet.getRange(row, headers.indexOf('password_hash') + 1).setValue(hash);
    sheet.getRange(row, headers.indexOf('salt') + 1).setValue(salt);
  }
  // Không ghi mật khẩu mới (dạng chữ thường) vào Audit Log — chỉ ghi là có đổi.
  var auditInput = Object.assign({}, input);
  if (auditInput.newPassword) auditInput.newPassword = '(đã đặt lại)';
  recordAudit_(manager, SHEET_NAMES.USERS, id, 'update', null, auditInput);
  return { ok: true };
}
