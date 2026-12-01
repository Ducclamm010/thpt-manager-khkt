const SESSION_CONFIG = {
  ACCESS_TTL: 900,
  REFRESH_TTL: 7 * 86400,
  SHEET: 'Sessions',
  HEADERS: ['RefreshToken', 'Email', 'Code', 'CreatedAt', 'ExpiresAt', 'LastUsedAt', 'Revoked', 'DeviceInfo']
};

function ensureSessionSheet_() {
  return getSheetOrCreate_(SESSION_CONFIG.SHEET, SESSION_CONFIG.HEADERS);
}

function createSession_(idToken, deviceInfo) {
  const identity = authenticateRequest_(idToken);
  const now = Date.now();
  const accessToken  = 'AT_' + Utilities.getUuid();
  const refreshToken = 'RT_' + Utilities.getUuid();
  const accessExpiresIn  = SESSION_CONFIG.ACCESS_TTL;
  const refreshExpiresAt = new Date(now + SESSION_CONFIG.REFRESH_TTL * 1000);

  CacheService.getScriptCache().put(
    accessToken,
    JSON.stringify({ identity: identity, expiresAt: now + accessExpiresIn * 1000 }),
    accessExpiresIn
  );

  ensureSessionSheet_().appendRow([
    refreshToken, identity.email, identity.code,
    new Date(now), refreshExpiresAt, new Date(now), '',
    String(deviceInfo || '').slice(0, 200)
  ]);

  return {
    success: true,
    accessToken: accessToken,
    refreshToken: refreshToken,
    accessExpiresIn: accessExpiresIn,
    refreshExpiresIn: SESSION_CONFIG.REFRESH_TTL,
    user: identity
  };
}

function refreshSession_(refreshToken) {
  if (!refreshToken) throw new Error('Thiếu refresh token.');
  const sheet = ensureSessionSheet_();
  const rows = sheet.getDataRange().getValues();
  let foundRow = -1, foundData = null;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(refreshToken).trim()) {
      foundRow = i + 1;
      foundData = rows[i];
      break;
    }
  }

  if (!foundData) throw new Error('Refresh token không hợp lệ.');
  if (String(foundData[6]).trim()) throw new Error('Session đã bị thu hồi.');

  const expiresAt = foundData[4] instanceof Date ? foundData[4].getTime() : new Date(foundData[4]).getTime();
  if (expiresAt < Date.now()) throw new Error('Session đã hết hạn, vui lòng đăng nhập lại.');

  const email = String(foundData[1]).trim().toLowerCase();

  const staffSheet = getSS_().getSheetByName('Nhân sự');
  const staffRows = staffSheet.getDataRange().getValues();
  const staff = staffRows.slice(2).find(r => String(r[2] || '').trim().toLowerCase() === email);
  if (!staff) throw new Error('Tài khoản không còn trong hệ thống.');

  const sourceRole = String(staff[5] || 'GV').trim();
  const normalizedRole = sourceRole.toUpperCase();
  const isBgh = normalizedRole.includes('BGH') || normalizedRole.includes('HIỆU TRƯỞNG') || normalizedRole.includes('PHT');
  const isTtcm = normalizedRole.includes('TTCM') || normalizedRole.includes('TỔ TRƯỞNG') || normalizedRole === 'TT';
  const homeroom = String(staff[6] || '').trim();

  const permissions = ['kpi.read.self', 'kpi.register', 'leave.read', 'leave.create', 'equipment.read', 'equipment.write', 'plan.read', 'students.read.class'];
  if (isBgh) permissions.push('kpi.read.all', 'kpi.manage', 'leave.read.all', 'leave.assign', 'leave.approve', 'students.read.all', 'students.write.all', 'plan.write');
  if (isTtcm) permissions.push('leave.read.department', 'leave.assign');
  if (homeroom) permissions.push('students.read.class', 'students.write.class');

  const identity = {
    email: email, code: String(staff[0]).trim(), name: String(staff[1] || '').trim(),
    subject: String(staff[3] || '').trim(), department: String(staff[4] || '').trim(),
    role: isBgh ? 'BGH' : sourceRole, position: sourceRole, homeroom: homeroom,
    isTTCM: isBgh || isTtcm, permissions: permissions
  };

  const now = Date.now();
  const newAccessToken  = 'AT_' + Utilities.getUuid();
  const newRefreshToken = 'RT_' + Utilities.getUuid();
  const refreshExpiresAt = new Date(now + SESSION_CONFIG.REFRESH_TTL * 1000);

  CacheService.getScriptCache().put(
    newAccessToken,
    JSON.stringify({ identity: identity, expiresAt: now + SESSION_CONFIG.ACCESS_TTL * 1000 }),
    SESSION_CONFIG.ACCESS_TTL
  );

  sheet.getRange(foundRow, 1, 1, 7).setValues([[
    newRefreshToken, email, identity.code, foundData[3], refreshExpiresAt, new Date(now), '', foundData[7] || ''
  ]]);

  return {
    success: true, accessToken: newAccessToken, refreshToken: newRefreshToken,
    accessExpiresIn: SESSION_CONFIG.ACCESS_TTL, refreshExpiresIn: SESSION_CONFIG.REFRESH_TTL, user: identity
  };
}

function revokeSession_(refreshToken) {
  if (!refreshToken) return { success: true };
  const sheet = ensureSessionSheet_();
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(refreshToken).trim()) {
      sheet.getRange(i + 1, 7).setValue(new Date());
      return { success: true, message: 'Đã đăng xuất.' };
    }
  }
  return { success: true };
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
