/**
 * Auth.gs — đăng nhập/đăng xuất, băm mật khẩu, quản lý phiên (session).
 *
 * Lưu ý bảo mật: không có thư viện bcrypt thuần trong Apps Script, nên dùng
 * SHA-256 salt riêng từng user + lặp 1000 vòng (key stretching thủ công).
 * Đủ an toàn cho công cụ nội bộ chạy trong LAN công ty, không tương đương bcrypt.
 */

function generateSalt_() {
  return Utilities.getUuid();
}

function hashPassword_(password, salt) {
  var input = salt + ':' + password;
  for (var i = 0; i < 1000; i++) {
    var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input);
    input = Utilities.base64Encode(digest);
  }
  return input;
}

function loginUser(username, password) {
  if (MOVED_TO_URL) return { ok: false, error: movedError_().message };
  username = (username || '').trim();
  if (!username || !password) return { ok: false, error: 'Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu.' };

  // Đăng nhập luôn đọc thẳng sheet (không qua cache) để mật khẩu/khoá tài khoản vừa đổi có hiệu lực ngay.
  var users = sheetToObjects_(getSheet_(SHEET_NAMES.USERS));
  var user = users.filter(function (u) {
    return String(u.username).toLowerCase() === username.toLowerCase();
  })[0];

  if (!user) return { ok: false, error: 'Sai tên đăng nhập hoặc mật khẩu.' };
  if (user.is_active === false) return { ok: false, error: 'Tài khoản đã bị khoá.' };

  var hash = hashPassword_(password, user.salt);
  if (hash !== user.password_hash) return { ok: false, error: 'Sai tên đăng nhập hoặc mật khẩu.' };

  var token = Utilities.getUuid();
  var now = new Date();
  var expires = new Date(now.getTime() + SESSION_DURATION_MS);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sessionSheet = getSheet_(SHEET_NAMES.SESSIONS);
    pruneExpiredSessions_(sessionSheet);
    sessionSheet.appendRow([token, user.id, now, expires]);
  } finally {
    lock.releaseLock();
  }
  cacheSession_(token, { user_id: String(user.id), expires: expires.getTime() });

  return {
    ok: true,
    token: token,
    user: publicUser_(user)
  };
}

/**
 * Sheet Sessions trước đây chỉ thêm dòng (mỗi lần đăng nhập 1 dòng) nên ngày càng nặng.
 * Mỗi lần có người đăng nhập, dọn các phiên đã hết hạn: ghi đè 1 lần các phiên còn hạn
 * lên đầu rồi xoá phần đuôi — không có lúc nào phiên còn hạn bị mất khỏi sheet.
 * Gọi trong script lock (loginUser) để không đè mất phiên vừa thêm của người khác.
 */
function pruneExpiredSessions_(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return;
  var nowMs = Date.now();
  var keep = data.slice(1).filter(function (row) {
    return row[0] && new Date(row[3]).getTime() >= nowMs;
  });
  var removed = data.length - 1 - keep.length;
  if (removed <= 0) return;
  var width = data[0].length;
  if (keep.length) sheet.getRange(2, 1, keep.length, width).setValues(keep);
  sheet.getRange(2 + keep.length, 1, removed, width).clearContent();
}

function sessionCacheKey_(token) {
  return 'sess:' + token;
}

function cacheSession_(token, sess) {
  var ttl = Math.floor((sess.expires - Date.now()) / 1000);
  if (ttl <= 0) return;
  try {
    scriptCache_().put(sessionCacheKey_(token), JSON.stringify(sess), Math.min(ttl, CACHE_MAX_TTL_));
  } catch (e) { /* không cache được thì lần sau đọc sheet */ }
}

function logoutUser(token) {
  try { scriptCache_().remove(sessionCacheKey_(token)); } catch (e) { /* bỏ qua */ }
  var sessionSheet = getSheet_(SHEET_NAMES.SESSIONS);
  var data = sessionSheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (data[r][0] === token) {
      sessionSheet.deleteRow(r + 1);
      break;
    }
  }
  return { ok: true };
}

function publicUser_(user) {
  return {
    id: user.id,
    username: user.username,
    full_name: user.full_name,
    role: user.role,
    assigned_pu: user.assigned_pu,
    assigned_line: user.assigned_line
  };
}

/**
 * Trả về user hiện tại từ token, hoặc ném lỗi nếu phiên không hợp lệ/hết hạn.
 * Mọi hàm API nhận dữ liệu từ client đều phải gọi hàm này đầu tiên.
 */
function requireAuth_(token) {
  if (MOVED_TO_URL) throw movedError_();
  if (!token) throw new Error('AUTH: Chưa đăng nhập.');
  // Phiên + danh sách tài khoản lấy từ cache (xem Db.gs) — lệnh nào cũng qua đây nên trước
  // đây mỗi lệnh phải đọc 2 sheet Sessions/Users. Không có trong cache mới đọc sheet.
  var session = null;
  try {
    var cached = scriptCache_().get(sessionCacheKey_(token));
    if (cached) session = JSON.parse(cached);
  } catch (e) { session = null; }
  if (!session) {
    var row = sheetToObjects_(getSheet_(SHEET_NAMES.SESSIONS)).filter(function (s) { return s.token === token; })[0];
    if (row) {
      session = { user_id: String(row.user_id), expires: new Date(row.expires_at).getTime() };
      cacheSession_(token, session);
    }
  }
  if (!session) throw new Error('AUTH: Phiên đăng nhập không hợp lệ, vui lòng đăng nhập lại.');
  if (session.expires < Date.now()) {
    throw new Error('AUTH: Phiên đăng nhập đã hết hạn, vui lòng đăng nhập lại.');
  }
  var user = findUserById_(session.user_id);
  if (!user || user.is_active === false) throw new Error('AUTH: Tài khoản không còn hoạt động.');
  return user;
}

function findUserById_(id) {
  function match(u) { return String(u.id) === String(id); }
  var user = cachedSheetObjects_(SHEET_NAMES.USERS).filter(match)[0];
  if (!user) {
    // Tài khoản mới tạo ngoài web (vd chạy hàm tạo hàng loạt) chưa có trong cache -> đọc lại.
    invalidateCache_(SHEET_NAMES.USERS);
    user = cachedSheetObjects_(SHEET_NAMES.USERS).filter(match)[0];
  }
  return user;
}

function requireManager_(token) {
  var user = requireAuth_(token);
  if (user.role !== ROLES.MANAGER) throw new Error('AUTH: Chỉ Manager mới được thực hiện thao tác này.');
  return user;
}

function requireRole_(token, roles, message) {
  var user = requireAuth_(token);
  if (roles.indexOf(user.role) === -1) throw new Error('AUTH: ' + message);
  return user;
}

function getCurrentUser(token) {
  try {
    var user = requireAuth_(token);
    return { ok: true, user: publicUser_(user) };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

function changeOwnPassword(token, oldPassword, newPassword) {
  var user = requireAuth_(token);
  var hash = hashPassword_(oldPassword, user.salt);
  if (hash !== user.password_hash) return { ok: false, error: 'Mật khẩu cũ không đúng.' };
  if (!newPassword || newPassword.length < 6) return { ok: false, error: 'Mật khẩu mới phải từ 6 ký tự trở lên.' };

  var userSheet = getSheet_(SHEET_NAMES.USERS);
  var row = findRowById_(userSheet, user.id);
  var newSalt = generateSalt_();
  var newHash = hashPassword_(newPassword, newSalt);
  var headers = userSheet.getRange(1, 1, 1, userSheet.getLastColumn()).getValues()[0];
  userSheet.getRange(row, headers.indexOf('password_hash') + 1).setValue(newHash);
  userSheet.getRange(row, headers.indexOf('salt') + 1).setValue(newSalt);
  invalidateCache_(SHEET_NAMES.USERS);
  return { ok: true };
}
