// 14_Session.gs — phiên đăng nhập (v2)
//
// Quy tắc:
// 1. Mỗi tài khoản chỉ có MỘT phiên. Đăng nhập mới => xóa hẳn các phiên cũ và xóa khóa LIVE của chúng (kick ngay).
// 2. Sheet Sessions chỉ lưu SHA-256 của refresh token. Không lưu token gốc. Không dùng cột Revoked:
//    thu hồi = xóa dòng.
// 3. Access token không lưu thô: khóa cache là SHA-256 của token. Mỗi phiên có khóa LIVE_<sid>;
//    xóa khóa này là vô hiệu hóa mọi access token của phiên đó ngay lập tức.
// 4. Refresh xoay vòng. Token vừa bị xoay được chấp nhận trong ROTATION_GRACE_SEC để trả về 'ROTATED'
//    thay vì đăng xuất oan khi hai yêu cầu chạy gần nhau.

const SESSION_CONFIG = {
  ACCESS_TTL: 900,                 // 15 phút
  REFRESH_TTL: 7 * 86400,          // 7 ngày, gia hạn mỗi lần làm mới (giữ hành vi cũ)
  ROTATION_GRACE_SEC: 30,          // phải >= 30 (giới hạn của CacheService)
  SHEET: 'Sessions',
  HEADERS: ['RefreshTokenHash', 'Email', 'Code', 'CreatedAt', 'ExpiresAt', 'LastUsedAt', 'DeviceInfo', 'SessionId'],
};

// Chỉ số cột của sheet Sessions (khớp SESSION_CONFIG.HEADERS)
const SCOL_ = { HASH: 0, EMAIL: 1, CODE: 2, CREATED: 3, EXPIRES: 4, LAST_USED: 5, DEVICE: 6, SID: 7 };

// ---------- Tiện ích ----------
function sessionError_(message, code) {
  const err = new Error(message);
  err.code = code || 'SESSION_INVALID';
  return err;
}

function toMs_(v) {
  if (v instanceof Date) return v.getTime();
  const t = new Date(v).getTime();
  return isNaN(t) ? 0 : t;
}

function sessionCache_() { return CacheService.getScriptCache(); }
function keyAccess_(accessToken) { return 'AT_' + sha256Hex_(accessToken); }   // không lưu token thô trong cache
function keyLive_(sid) { return 'LIVE_' + sid; }
function keyGrace_(refreshHash) { return 'GRACE_' + refreshHash; }

function newRefreshToken_() {
  return 'RT_' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
}
function newAccessToken_() {
  return 'AT_' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
}

// ---------- Sheet ----------
// ---------- File HỆ THỐNG (Script Property SYSTEM_SPREADSHEET_ID) ----------
// File này chỉ backend dùng: Sessions (token đã băm) và AuditLog (nhật ký).
// Frontend không đọc file này. Không được trùng SPREADSHEET_ID (file dữ liệu nghiệp vụ).
let cachedSystemSS_ = null;
function getSystemSS_() {
  if (cachedSystemSS_) return cachedSystemSS_;
  const id = CONFIG.SYSTEM_SPREADSHEET_ID;
  if (!id) throw sessionError_('Chưa cấu hình SYSTEM_SPREADSHEET_ID trong Script Properties.', 'CONFIG');
  if (id === CONFIG.SPREADSHEET_ID) throw sessionError_('SYSTEM_SPREADSHEET_ID không được trùng SPREADSHEET_ID.', 'CONFIG');
  cachedSystemSS_ = SpreadsheetApp.openById(id);
  return cachedSystemSS_;
}

// Tab trong file hệ thống, tạo nếu chưa có (dùng cho AuditLog).
function systemSheetOrCreate_(name, headers) {
  const ss = getSystemSS_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

// Đọc toàn bộ dữ liệu của một tab trong file hệ thống (mảng rỗng nếu tab trống).
function systemRows_(name) {
  const sh = getSystemSS_().getSheetByName(name);
  return sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
}

// Dừng hẳn nếu sheet Sessions còn cấu trúc cũ: tránh ghi/đọc sai cột.
function ensureSessionSheet_() {
  const ss = getSystemSS_();
  const width = SESSION_CONFIG.HEADERS.length;
  let sh = ss.getSheetByName(SESSION_CONFIG.SHEET);
  if (!sh) {
    sh = ss.insertSheet(SESSION_CONFIG.SHEET);
    sh.getRange(1, 1, 1, width).setValues([SESSION_CONFIG.HEADERS]);
    return sh;
  }
  if (sh.getMaxColumns() < width) {
    throw sessionError_('Sheet Sessions chưa đúng cấu trúc. Chạy migrateSystemFileV2() từ editor.', 'CONFIG');
  }
  const head = sh.getRange(1, 1, 1, width).getValues()[0].map(text_).join('|');
  if (head !== SESSION_CONFIG.HEADERS.join('|')) {
    throw sessionError_('Sheet Sessions chưa đúng cấu trúc. Chạy migrateSystemFileV2() từ editor.', 'CONFIG');
  }
  return sh;
}

// Trả về [{row, rowNumber}] cho mọi dòng dữ liệu (bắt đầu từ dòng 2).
function sessionRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SESSION_CONFIG.HEADERS.length).getValues()
    .map((row, i) => ({ row: row, rowNumber: i + 2 }));
}

// Xóa dòng từ dưới lên để chỉ số không bị lệch.
function deleteSessionRows_(sh, rowNumbers) {
  rowNumbers.slice().sort((a, b) => b - a).forEach(n => sh.deleteRow(n));
}

// ---------- Cấp token ----------
function issueAccessToken_(identity, sid) {
  const at = newAccessToken_();
  const cache = sessionCache_();
  cache.put(keyAccess_(at),
    JSON.stringify({ sid: sid, identity: identity, exp: Date.now() + SESSION_CONFIG.ACCESS_TTL * 1000 }),
    SESSION_CONFIG.ACCESS_TTL);
  cache.put(keyLive_(sid), '1', SESSION_CONFIG.ACCESS_TTL);
  return at;
}

function sessionResponse_(identity, accessToken, refreshToken) {
  return {
    success: true,
    accessToken: accessToken,
    refreshToken: refreshToken,
    accessExpiresIn: SESSION_CONFIG.ACCESS_TTL,
    refreshExpiresIn: SESSION_CONFIG.REFRESH_TTL,
    user: identity
  };
}

// ---------- Đăng nhập: một tài khoản = một phiên ----------
function createSession_(idToken, deviceInfo) {
  const identity = authenticateRequest_(idToken);
  const email = identity.email;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw sessionError_('Hệ thống đang bận, thử lại sau.', 'BUSY');
  try {
    const sh = ensureSessionSheet_();
    const now = Date.now();

    // Kick mọi phiên cũ của tài khoản này: xóa khóa LIVE trước, rồi xóa dòng.
    const previous = sessionRows_(sh).filter(r => text_(r.row[SCOL_.EMAIL]).toLowerCase() === email);
    previous.forEach(r => sessionCache_().remove(keyLive_(text_(r.row[SCOL_.SID]))));
    deleteSessionRows_(sh, previous.map(r => r.rowNumber));

    const sid = Utilities.getUuid();
    const refreshToken = newRefreshToken_();
    sh.appendRow([
      sha256Hex_(refreshToken), email, identity.code,
      new Date(now), new Date(now + SESSION_CONFIG.REFRESH_TTL * 1000), new Date(now),
      String(deviceInfo || '').slice(0, 200), sid
    ]);
    const accessToken = issueAccessToken_(identity, sid);
    SpreadsheetApp.flush();

    const res = sessionResponse_(identity, accessToken, refreshToken);
    res.replacedSessions = previous.length;
    return res;
  } finally {
    lock.releaseLock();
  }
}

// ---------- Làm mới: xoay vòng refresh token ----------
function refreshSession_(refreshToken) {
  const token = text_(refreshToken);
  if (!token) throw sessionError_('Thiếu refresh token.');
  const hash = sha256Hex_(token);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw sessionError_('Hệ thống đang bận, thử lại sau.', 'BUSY');
  try {
    const sh = ensureSessionSheet_();
    const rows = sessionRows_(sh);
    const hit = rows.find(r => text_(r.row[SCOL_.HASH]) === hash);

    if (!hit) {
      // Token này vừa bị xoay và phiên vẫn còn: báo ROTATED để client đọc token mới từ bộ nhớ chung.
      // Nếu phiên đã bị kick trong khoảng đó thì trả SESSION_INVALID.
      const graceSid = sessionCache_().get(keyGrace_(hash));
      const alive = !!graceSid && rows.some(r => text_(r.row[SCOL_.SID]) === graceSid);
      throw alive
        ? sessionError_('Token đã được làm mới ở nơi khác.', 'ROTATED')
        : sessionError_('Phiên không còn hợp lệ. Có thể tài khoản đã đăng nhập ở nơi khác.');
    }

    const r = hit.row;
    const sid = text_(r[SCOL_.SID]);
    const email = text_(r[SCOL_.EMAIL]).toLowerCase();

    if (toMs_(r[SCOL_.EXPIRES]) < Date.now()) {
      deleteSessionRows_(sh, [hit.rowNumber]);
      sessionCache_().remove(keyLive_(sid));
      throw sessionError_('Phiên đã hết hạn, vui lòng đăng nhập lại.');
    }

    // Dựng lại quyền từ sheet Nhân sự mỗi lần làm mới.
    const staff = findStaffByEmail_(email);
    if (!staff) {
      deleteSessionRows_(sh, [hit.rowNumber]);
      sessionCache_().remove(keyLive_(sid));
      throw sessionError_('Tài khoản không còn trong hệ thống.');
    }
    const identity = buildIdentityFromStaff_(staff, email, '');

    const newRefresh = newRefreshToken_();
    const now = Date.now();
    sh.getRange(hit.rowNumber, 1, 1, SESSION_CONFIG.HEADERS.length).setValues([[
      sha256Hex_(newRefresh), email, identity.code, r[SCOL_.CREATED],
      new Date(now + SESSION_CONFIG.REFRESH_TTL * 1000), new Date(now), r[SCOL_.DEVICE] || '', sid
    ]]);
    sessionCache_().put(keyGrace_(hash), sid, SESSION_CONFIG.ROTATION_GRACE_SEC);

    const accessToken = issueAccessToken_(identity, sid);
    SpreadsheetApp.flush();
    return sessionResponse_(identity, accessToken, newRefresh);
  } finally {
    lock.releaseLock();
  }
}

// ---------- Đăng xuất / thu hồi: xóa dòng, không đánh dấu ----------
function revokeSession_(refreshToken) {
  const token = text_(refreshToken);
  if (!token) return { success: true };
  const hash = sha256Hex_(token);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw sessionError_('Hệ thống đang bận, thử lại sau.', 'BUSY');
  try {
    const sh = ensureSessionSheet_();
    const rows = sessionRows_(sh);
    const hit = rows.find(r => text_(r.row[SCOL_.HASH]) === hash);
    // Token đã bị xoay trong vòng GRACE: vẫn tìm được phiên qua khóa GRACE.
    const sid = hit ? text_(hit.row[SCOL_.SID]) : (sessionCache_().get(keyGrace_(hash)) || '');
    if (sid) {
      deleteSessionRows_(sh, rows.filter(r => text_(r.row[SCOL_.SID]) === sid).map(r => r.rowNumber));
      sessionCache_().remove(keyLive_(sid));
    }
    SpreadsheetApp.flush();
    return { success: true, message: 'Đã đăng xuất.' };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Dọn phiên hết hạn (chạy hằng ngày bằng trigger) ----------
function cleanupExpiredSessions_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 0;
  try {
    const sh = ensureSessionSheet_();
    const now = Date.now();
    const dead = sessionRows_(sh).filter(r => toMs_(r.row[SCOL_.EXPIRES]) < now);
    deleteSessionRows_(sh, dead.map(r => r.rowNumber));
    console.log('cleanupExpiredSessions_: removed ' + dead.length);
    return dead.length;
  } finally {
    lock.releaseLock();
  }
}

// ---------- Xác thực access token (gọi mỗi request) ----------
function validateAccessToken_(accessToken) {
  const at = text_(accessToken);
  if (!at) return null;
  const cache = sessionCache_();
  const raw = cache.get(keyAccess_(at));
  if (!raw) return null;

  let entry;
  try { entry = JSON.parse(raw); } catch (e) { return null; }
  if (!entry || !entry.sid || entry.exp < Date.now()) return null;

  // Phiên bị kick/đăng xuất thì khóa LIVE đã bị xóa => từ chối ngay.
  // Nếu khóa LIVE chỉ bị cache loại bỏ (không phải kick) thì client sẽ làm mới và khóa được tạo lại.
  if (!cache.get(keyLive_(entry.sid))) return null;
  return entry.identity;
}

// ---------- Migration MỘT LẦN (chạy từ editor: Run > migrateSystemFileV2) ----------
// Chạy lại được (idempotent). Không xóa tab nào; bạn tự xóa tab cũ sau khi kiểm tra.
// 1) Sessions ở file hệ thống: chỉ tạo/đặt lại header khi sai cấu trúc. KHÔNG xóa phiên đang có.
// 2) Làm trắng tab Sessions cũ trong file dữ liệu chính (token dạng rõ).
//    Hệ quả: mọi người phải đăng nhập lại một lần.
// 3) AuditLog: chuyển các dòng từ tab cũ sang file hệ thống, kiểm tra số dòng, rồi mới làm trắng tab cũ.
function migrateSystemFileV2() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Hệ thống đang bận, thử lại sau.');
  try {
    const sys = getSystemSS_();
    const width = SESSION_CONFIG.HEADERS.length;

    // 1) Sessions
    let sess = sys.getSheetByName(SESSION_CONFIG.SHEET);
    if (!sess) sess = sys.insertSheet(SESSION_CONFIG.SHEET);
    const head = sess.getMaxColumns() >= width
      ? sess.getRange(1, 1, 1, width).getValues()[0].map(text_).join('|') : '';
    if (head !== SESSION_CONFIG.HEADERS.join('|')) {
      sess.clear();
      if (sess.getMaxColumns() < width) sess.insertColumnsAfter(sess.getMaxColumns(), width - sess.getMaxColumns());
      sess.getRange(1, 1, 1, width).setValues([SESSION_CONFIG.HEADERS]);
      sess.setFrozenRows(1);
    }

    // 2) Tab Sessions cũ trong file dữ liệu chính
    const legacySess = getSS_().getSheetByName(SESSION_CONFIG.SHEET);
    if (legacySess) legacySess.clear();

    // 3) AuditLog
    const moved = migrateAuditToSystem_();
    SpreadsheetApp.flush();
    Logger.log('migrateSystemFileV2: Sessions đã sẵn sàng; tab Sessions cũ đã làm trắng; AuditLog đã chuyển ' + moved + ' dòng.');
  } finally {
    lock.releaseLock();
  }
}

// Trả về số dòng đã chuyển. Dừng (không xóa gì) nếu AuditLog ở file hệ thống đã có dữ liệu.
function migrateAuditToSystem_() {
  const legacy = getSS_().getSheetByName(SHEETS.AUDIT);
  const n = legacy ? legacy.getLastRow() - 1 : 0;
  if (n <= 0) return 0;

  const target = systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);
  if (target.getLastRow() > 1) {
    throw new Error('AuditLog ở file hệ thống đã có dữ liệu. Dừng để không trộn hai nguồn; kiểm tra thủ công.');
  }
  const cols = Math.max(AUDIT_HEADERS_.length, legacy.getLastColumn());
  if (target.getMaxColumns() < cols) target.insertColumnsAfter(target.getMaxColumns(), cols - target.getMaxColumns());
  target.getRange(1, 1, 1, AUDIT_HEADERS_.length).setValues([AUDIT_HEADERS_]);
  target.getRange(2, 1, n, cols).setValues(legacy.getRange(2, 1, n, cols).getValues());
  SpreadsheetApp.flush();

  if (target.getLastRow() !== legacy.getLastRow()) {
    throw new Error('Số dòng AuditLog sau khi chuyển không khớp. Tab cũ chưa bị làm trắng.');
  }
  clearDataRows_(legacy);   // giữ dòng tiêu đề; chỉ chạy khi đã kiểm tra xong
  return n;
}
