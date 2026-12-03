// Dựng identity + quyền từ một dòng sheet Nhân sự. Đây là nguồn duy nhất cho quyền
// (dùng cho đăng nhập createSession và làm mới refreshSession).
// Cột Nhân sự: [0]Mã GV, [1]Họ tên, [2]Email, [3]Môn, [4]Tổ, [5]Chức vụ, [6]Lớp chủ nhiệm
function buildIdentityFromStaff_(staff, email, fallbackName) {
  const code = text_(staff[0]);
  const sourceRole = text_(staff[5]) || 'GV';
  const role = sourceRole.toUpperCase();
  const isBgh = /BGH|HIỆU TRƯỞNG|PHT|PHÓ HIỆU TRƯỞNG/.test(role);
  const isTtcm = !isBgh && (/TTCM|TỔ TRƯỞNG/.test(role) || role === 'TT');
  const isNv = !isBgh && !isTtcm && /^NV$|NHÂN VIÊN/.test(role);
  const homeroom = text_(staff[6]);

  // Mọi người: xem kế hoạch, thiết bị. NV (nhân viên văn phòng) không phải GV nên không đăng ký KPI, không tạo đơn nghỉ.
  const permissions = [PERMISSIONS.PLAN_READ, PERMISSIONS.EQUIPMENT_READ, PERMISSIONS.EQUIPMENT_WRITE];
  if (!isNv) {
    permissions.push(PERMISSIONS.KPI_READ_SELF, PERMISSIONS.KPI_REGISTER,
      PERMISSIONS.LEAVE_READ, PERMISSIONS.LEAVE_CREATE);
  }
  if (homeroom) permissions.push(PERMISSIONS.STUDENT_READ_CLASS, PERMISSIONS.STUDENT_WRITE_CLASS);
  if (isTtcm) permissions.push(PERMISSIONS.LEAVE_READ_DEPT, PERMISSIONS.LEAVE_ASSIGN);
  if (isBgh) permissions.push(
    PERMISSIONS.KPI_READ_ALL, PERMISSIONS.KPI_MANAGE,
    PERMISSIONS.LEAVE_READ_ALL, PERMISSIONS.LEAVE_ASSIGN, PERMISSIONS.LEAVE_APPROVE,
    PERMISSIONS.STUDENT_READ_ALL, PERMISSIONS.STUDENT_WRITE_ALL,
    PERMISSIONS.PLAN_WRITE
  );

  return {
    email: email,
    code: code,
    name: text_(staff[1]) || text_(fallbackName),
    subject: text_(staff[3]),
    department: text_(staff[4]),
    role: isBgh ? 'BGH' : sourceRole,
    position: sourceRole,
    homeroom: homeroom,
    isTTCM: isBgh || isTtcm,
    permissions: [...new Set(permissions)],
  };
}

function authenticateRequest_(idToken) {
  if (typeof idToken !== 'string' || idToken.length < 100 || idToken.length > 10000) {
    throw new Error('Vui lòng đăng nhập bằng tài khoản Google của trường.');
  }
  const cache = CacheService.getScriptCache();
  const cacheKey = 'AUTH_' + sha256Hex_(idToken);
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
  if (!email) throw new Error('Thiếu email tài khoản Google.');
  const staff = findStaffByEmail_(email);
  if (!staff) throw new Error('Tài khoản không có trong sheet Nhân sự.');

  const identity = buildIdentityFromStaff_(staff, email, claims.name);
  cache.put(cacheKey, JSON.stringify(identity), CONFIG.AUTH_CACHE_TTL);
  return identity;
}

function findStaffByEmail_(email) {
  const target = text_(email).toLowerCase();
  return sheetRows_(SHEETS.STAFF).slice(2)
    .find(row => text_(row[0]) && text_(row[2]).toLowerCase() === target) || null;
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
