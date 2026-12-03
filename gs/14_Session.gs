// Phiên đăng nhập:
// - Access token (15 phút) chỉ nằm trong CacheService.
// - Refresh token (7 ngày) chỉ lưu dạng SHA-256 trong sheet Sessions, nên bản backup không dùng được để đăng nhập.
// - Làm mới phiên có khóa, và ghi đúng số cột của hàng Sessions.
const SESSION_CONFIG = {
  ACCESS_TTL: 900,
  REFRESH_TTL: 7 * 86400,
  SHEET: 'Sessions',
  HEADERS: ['RefreshTokenHash', 'Email', 'Code', 'CreatedAt', 'ExpiresAt', 'LastUsedAt', 'Revoked', 'DeviceInfo']
};

function ensureSessionSheet_() {
  return getSheetOrCreate_(SESSION_CONFIG.SHEET, SESSION_CONFIG.HEADERS);
}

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

// Cấp access token (lưu trong cache) và refresh token mới (trả về để client giữ).
function issueTokens_(identity) {
  const now = Date.now();
  const accessToken = 'AT_' + Utilities.getUuid();
  const refreshToken = 'RT_' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(
    accessToken,
    JSON.stringify({ identity: identity, expiresAt: now + SESSION_CONFIG.ACCESS_TTL * 1000 }),
    SESSION_CONFIG.ACCESS_TTL
  );
  return {
    accessToken: accessToken,
    refreshToken: refreshToken,
    refreshExpiresAt: new Date(now + SESSION_CONFIG.REFRESH_TTL * 1000)
  };
}

function createSession_(idToken, deviceInfo) {
  const identity = authenticateRequest_(idToken);
  const now = Date.now();
  const issued = issueTokens_(identity);
  ensureSessionSheet_().appendRow([
    sha256Hex_(issued.refreshToken), identity.email, identity.code,
    new Date(now), issued.refreshExpiresAt, new Date(now), '',
    String(deviceInfo || '').slice(0, 200)
  ]);
  return {
    success: true,
    accessToken: issued.accessToken,
    refreshToken: issued.refreshToken,
    accessExpiresIn: SESSION_CONFIG.ACCESS_TTL,
    refreshExpiresIn: SESSION_CONFIG.REFRESH_TTL,
    user: identity
  };
}

function refreshSession_(refreshToken) {
  const token = text_(refreshToken);
  if (!token) throw sessionError_('Thiếu refresh token.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw sessionError_('Hệ thống đang bận, thử lại sau.', 'BUSY');
  try {
    const sheet = ensureSessionSheet_();
    const hash = sha256Hex_(token);
    const rows = sheet.getDataRange().getValues();
    let foundRow = -1, foundData = null;
    for (let i = 1; i < rows.length; i++) {
      if (text_(rows[i][0]) === hash) { foundRow = i + 1; foundData = rows[i]; break; }
    }
    if (!foundData) throw sessionError_('Refresh token không hợp lệ.');
    if (text_(foundData[6])) throw sessionError_('Session đã bị thu hồi.');
    if (toMs_(foundData[4]) < Date.now()) throw sessionError_('Session đã hết hạn, vui lòng đăng nhập lại.');

    const email = text_(foundData[1]).toLowerCase();
    const staff = findStaffByEmail_(email);
    if (!staff) throw sessionError_('Tài khoản không còn trong hệ thống.');

    const identity = buildIdentityFromStaff_(staff, email, '');
    const issued = issueTokens_(identity);
    const now = new Date();
    // Ghi đúng 8 cột (A:H). Bản cũ ghi 7 cột với mảng 8 phần tử nên làm mới luôn lỗi.
    sheet.getRange(foundRow, 1, 1, SESSION_CONFIG.HEADERS.length).setValues([[
      sha256Hex_(issued.refreshToken), email, identity.code,
      foundData[3], issued.refreshExpiresAt, now, '', foundData[7] || ''
    ]]);

    return {
      success: true,
      accessToken: issued.accessToken,
      refreshToken: issued.refreshToken,
      accessExpiresIn: SESSION_CONFIG.ACCESS_TTL,
      refreshExpiresIn: SESSION_CONFIG.REFRESH_TTL,
      user: identity
    };
  } finally {
    lock.releaseLock();
  }
}

function revokeSession_(refreshToken) {
  const token = text_(refreshToken);
  if (!token) return { success: true };
  const sheet = ensureSessionSheet_();
  const hash = sha256Hex_(token);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === hash) {
      sheet.getRange(i + 1, 7).setValue(new Date());
      return { success: true, message: 'Đã đăng xuất.' };
    }
  }
  return { success: true };
}

// Xoá các phiên đã hết hạn quá 7 ngày. Chạy hằng ngày bằng trigger.
function cleanupExpiredSessions_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 0;
  try {
    const sheet = ensureSessionSheet_();
    const last = sheet.getLastRow();
    if (last < 2) return 0;
    const width = SESSION_CONFIG.HEADERS.length;
    const rows = sheet.getRange(2, 1, last - 1, width).getValues();
    const cutoff = Date.now() - 7 * 86400000;
    const keep = rows.filter(r => toMs_(r[4]) >= cutoff);
    const removed = rows.length - keep.length;
    if (removed > 0) {
      sheet.getRange(2, 1, rows.length, width).clearContent();
      if (keep.length) sheet.getRange(2, 1, keep.length, width).setValues(keep);
    }
    console.log('cleanupExpiredSessions_: removed ' + removed);
    return removed;
  } finally {
    lock.releaseLock();
  }
}

function validateAccessToken_(accessToken) {
  const cached = CacheService.getScriptCache().get(accessToken);
  if (!cached) return null;
  try {
    const parsed = JSON.parse(cached);
    if (parsed.expiresAt < Date.now()) return null;
    return parsed.identity;
  } catch (e) {
    return null;
  }
}
