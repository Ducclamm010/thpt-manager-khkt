function authenticateRequest_(idToken) {
  if (typeof idToken !== 'string' || idToken.length < 100 || idToken.length > 10000) {
    throw new Error('Vui lòng đăng nhập bằng tài khoản Google của trường.');
  }
  const cache = CacheService.getScriptCache();
  const cacheKey = 'AUTH_TOKEN_' + idToken.slice(-45);
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const resp = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
    { method: 'get', muteHttpExceptions: true }
  );
  if (resp.getResponseCode() !== 200) {
    throw new Error('Phiên đăng nhập Google không hợp lệ hoặc đã hết hạn.');
  }
  const claims = JSON.parse(resp.getContentText());
  if (claims.aud !== CONFIG.CLIENT_ID ||
      !['accounts.google.com', 'https://accounts.google.com'].includes(claims.iss) ||
      String(claims.email_verified) !== 'true' ||
      Number(claims.exp) * 1000 <= Date.now()) {
    throw new Error('Không thể xác thực tài khoản Google.');
  }

  const email = text_(claims.email).toLowerCase();
  const staffSheet = sheet_(SHEETS.STAFF);
  if (!email || !staffSheet) throw new Error('Thiếu email hoặc sheet Nhân sự.');

  const rows = staffSheet.getDataRange().getValues();
  const staff = rows.slice(2).find(row => text_(row[2]).toLowerCase() === email);
  if (!staff || !staff[0]) throw new Error('Tài khoản không có trong sheet Nhân sự.');

  const sourceRole = text_(staff[5]) || 'GV';
  const normRole   = sourceRole.toUpperCase();
  const isBgh      = /BGH|HIỆU TRƯỞNG|PHT|PHÓ HIỆU TRƯỞNG/.test(normRole);
  const isTtcm     = /TTCM|TỔ TRƯỞNG/.test(normRole) || normRole === 'TT';
  const homeroom   = text_(staff[6]);

  const permissions = [
    PERMISSIONS.KPI_READ_SELF, PERMISSIONS.KPI_REGISTER,
    PERMISSIONS.LEAVE_READ, PERMISSIONS.LEAVE_CREATE,
    PERMISSIONS.EQUIPMENT_READ, PERMISSIONS.EQUIPMENT_WRITE,
    PERMISSIONS.PLAN_READ, PERMISSIONS.STUDENT_READ_CLASS,
  ];
  if (isBgh) permissions.push(
    PERMISSIONS.KPI_READ_ALL, PERMISSIONS.KPI_MANAGE,
    PERMISSIONS.LEAVE_READ_ALL, PERMISSIONS.LEAVE_ASSIGN, PERMISSIONS.LEAVE_APPROVE,
    PERMISSIONS.STUDENT_READ_ALL, PERMISSIONS.STUDENT_WRITE_ALL,
    PERMISSIONS.PLAN_WRITE
  );
  if (isTtcm) permissions.push(PERMISSIONS.LEAVE_READ_DEPT, PERMISSIONS.LEAVE_ASSIGN);
  if (homeroom) permissions.push(PERMISSIONS.STUDENT_READ_CLASS, PERMISSIONS.STUDENT_WRITE_CLASS);

  const identity = {
    email: email,
    code: text_(staff[0]),
    name: text_(staff[1]) || text_(claims.name),
    subject: text_(staff[3]),
    department: text_(staff[4]),
    role: isBgh ? 'BGH' : sourceRole,
    position: sourceRole,
    homeroom: homeroom,
    isTTCM: isBgh || isTtcm,
    permissions: permissions,
  };
  cache.put(cacheKey, JSON.stringify(identity), CONFIG.AUTH_CACHE_TTL);
  return identity;
}

function authorizeAction_(identity, action) {
  const permissions = identity.permissions || [];

  const isBgh = permissions.includes('students.read.all') || identity.role === 'BGH';
  if (isBgh && ['getStudentViolations', 'saveViolation', 'getDiscipline', 'saveDiscipline'].includes(action)) {
    return;
  }

  const requiredPermission = ACTION_PERMS_[action];

  if (requiredPermission === 'public') return;

  if (!requiredPermission || permissions.indexOf(requiredPermission) === -1) {
    throw new Error('Bạn không có quyền thực hiện thao tác này.');
  }

  if (action === 'getDiscipline' && !isBgh && !identity.homeroom) {
    throw new Error('Tài khoản chưa được phân công lớp chủ nhiệm.');
  }
}
