// ===================== 00_Config.gs =====================
function getEnv_(key, fallback) {
  const val = PropertiesService.getScriptProperties().getProperty(key);
  return (val !== null && val !== undefined && String(val).trim() !== '')
    ? String(val).trim()
    : (fallback || '');
}

const SHEETS = {
  STAFF: 'Nhân sự',
  STUDENTS: 'HS',
  VIOLATIONS: 'dataHS',
  DISCIPLINE: 'NeNep',
  KPI_WAREHOUSE: 'Kho KPI',
  KPI_DATA: 'data',
  LEAVE: 'LichNghi',
  TKB: 'TKB',
  PLAN: 'KeHoach',
  AUDIT: 'AuditLog',
  META: 'Meta',
};

const CONFIG = {
  // Yêu cầu của tài khoản demo đi vào file sandbox (DEMO_SPREADSHEET_ID), không đụng dữ liệu thật.
  get SPREADSHEET_ID() { return dataSpreadsheetId_(); },
  get CLIENT_ID() { return getEnv_('CLIENT_ID'); },
  // File HỆ THỐNG: chỉ backend truy cập. Chứa Sessions (băm token) và AuditLog. Không chứa dữ liệu nghiệp vụ.
  get SYSTEM_SPREADSHEET_ID() { return getEnv_('SYSTEM_SPREADSHEET_ID'); },
  SNAPSHOT_FOLDER: 'System_Snapshots',
  BACKUP_FOLDER: 'System_Backups',
  EVIDENCE_FOLDER: 'Minh_Chung_KPI',
  PLAN_MONTH_FOLDER: 'KH THANG',
  PLAN_WEEK_FOLDER: 'KH TUAN',
  BACKUP_KEEP_DAYS: 7,
  BACKUP_MIN_KEEP: 3,
  // Chỉ các sheet này giữ dữ liệu trong bản backup. Mọi sheet khác (AuditLog, Sessions...) bị làm trắng trong bản copy.
  BACKUP_KEEP_SHEETS: [
    SHEETS.STAFF, SHEETS.STUDENTS, SHEETS.VIOLATIONS, SHEETS.LEAVE,
    SHEETS.KPI_WAREHOUSE, SHEETS.KPI_DATA, SHEETS.PLAN, SHEETS.TKB,
    SHEETS.DISCIPLINE, SHEETS.META
  ],
  // File hệ thống: chỉ giữ AuditLog. Sessions luôn bị làm trắng trong bản copy.
  BACKUP_KEEP_SYSTEM_SHEETS: [SHEETS.AUDIT],
  AUTH_CACHE_TTL: 60,
  IDEMPOTENCY_TTL: 21600,
  LOCK_TIMEOUT_MS: 15000,
  MAX_FILE_BYTES: 10 * 1024 * 1024,
  MAINTENANCE_ENABLED: false,
};

const READ_ACTIONS_ = new Set([
  'getInitialData', 'getData', 'getStudentViolations', 'getDiscipline',
  'getActionPlan', 'getActionPlanFile', 'LayLichDayTheoNgay',
  'getSubstituteSuggestions', 'GoiYDayBu', 'downloadKpiEvidence',
  'getAuditHistory', 'getChanges', 'getDomains', 'checkBghRoomAccess'
]);

const STATUS = {
  KPI_DOING: 'Đang thực hiện',
  KPI_DONE: 'Đã xong',
  KPI_WAIT: 'Chờ nghiệm thu',
  KPI_TODO: 'Còn việc',
  KPI_FULL: 'Hết việc',
  LEAVE_PENDING_TTCM: 'PENDING_TTCM',
  LEAVE_PENDING_BGH: 'PENDING_BGH',
  LEAVE_APPROVED: 'APPROVED_BGH',
};

const PERMISSIONS = {
  KPI_READ_SELF: 'kpi.read.self',
  KPI_READ_ALL: 'kpi.read.all',
  KPI_MANAGE: 'kpi.manage',
  KPI_REGISTER: 'kpi.register',
  LEAVE_READ: 'leave.read',
  LEAVE_READ_ALL: 'leave.read.all',
  LEAVE_READ_DEPT: 'leave.read.department',
  LEAVE_CREATE: 'leave.create',
  LEAVE_ASSIGN: 'leave.assign',
  LEAVE_APPROVE: 'leave.approve',
  STUDENT_READ_CLASS: 'students.read.class',
  STUDENT_READ_ALL: 'students.read.all',
  STUDENT_WRITE_CLASS: 'students.write.class',
  STUDENT_WRITE_ALL: 'students.write.all',
  EQUIPMENT_READ: 'equipment.read',
  EQUIPMENT_WRITE: 'equipment.write',
  PLAN_READ: 'plan.read',
  PLAN_WRITE: 'plan.write',
  BGH_ROOM: 'bgh.room',
};

const ACTION_PERMS_ = {
  getInitialData: 'public',
  getData: 'public',
  submitEvidence: PERMISSIONS.KPI_REGISTER,
  submitProof: PERMISSIONS.KPI_REGISTER,
  gradeKPI: PERMISSIONS.KPI_MANAGE,
  gradeTask: PERMISSIONS.KPI_MANAGE,
  registerKPI: PERMISSIONS.KPI_REGISTER,
  registerTask: PERMISSIONS.KPI_REGISTER,
  assignTask: PERMISSIONS.KPI_MANAGE,
  bulkAssignTask: PERMISSIONS.KPI_MANAGE,
  createTask: PERMISSIONS.KPI_MANAGE,
  addNewTask: PERMISSIONS.KPI_MANAGE,
  updateTask: PERMISSIONS.KPI_MANAGE,
  deleteTask: PERMISSIONS.KPI_MANAGE,
  getStudentViolations: PERMISSIONS.STUDENT_READ_CLASS,
  saveViolation: PERMISSIONS.STUDENT_WRITE_CLASS,
  getDiscipline: PERMISSIONS.STUDENT_READ_CLASS,
  saveDiscipline: PERMISSIONS.STUDENT_WRITE_CLASS,
  createLeaveRequest: PERMISSIONS.LEAVE_CREATE,
  updateLeaveStatus: PERMISSIONS.LEAVE_ASSIGN,
  getActionPlan: PERMISSIONS.PLAN_READ,
  getActionPlanFile: PERMISSIONS.PLAN_READ,
  uploadActionPlan: PERMISSIONS.PLAN_WRITE,
  LayLichDayTheoNgay: PERMISSIONS.LEAVE_CREATE,
  getSubstituteSuggestions: PERMISSIONS.LEAVE_ASSIGN,
  downloadKpiEvidence: PERMISSIONS.KPI_READ_SELF,
  GoiYDayBu: PERMISSIONS.LEAVE_ASSIGN,
  getAuditHistory: PERMISSIONS.KPI_READ_ALL,
  getChanges: 'public',
  getDomains: 'public',
  createSession: 'public',
  createDemoSession: 'public',
  refreshSession: 'public',
  revokeSession: 'public',
  checkBghRoomAccess: PERMISSIONS.BGH_ROOM,
};

const AUDIT_HEADERS_ = [
  'Timestamp', 'Email', 'Code', 'Name', 'Action',
  'TargetSheet', 'TargetKey', 'Before', 'After', 'RequestId', 'Version', 'Domains'
];

const META_VERSION_KEY = 'GLOBAL_VERSION';
// Các thao tác này tự kiểm tra trùng/chỉ tiêu trong lock, nên không cần chặn vì người khác vừa ghi.
const NO_VERSION_CHECK_ = new Set(['registerTask', 'registerKPI', 'createLeaveRequest', 'saveViolation', 'saveDiscipline', 'submitProof', 'submitEvidence']);
const META_MAINT_KEY = 'MAINTENANCE_WRITE';

// Tài khoản demo: đăng nhập bằng tên + mật khẩu (không cần Google). Mật khẩu đặt trong Script Properties,
// KHÔNG ghi trong code. Dữ liệu demo nằm ở file sandbox (DEMO_SPREADSHEET_ID), không chạm dữ liệu thật.
const DEMO_ACCOUNTS_ = {
  demo_bgh: { email: 'demo.bgh@demo.local', name: 'Hiệu trưởng (DEMO)', passwordProp: 'DEMO_BGH_PASSWORD' },
  demo_gv: { email: 'demo.gv@demo.local', name: 'Giáo viên TTCM (DEMO)', passwordProp: 'DEMO_GV_PASSWORD' },
};
function isDemoEmail_(email) {
  const e = text_(email).toLowerCase();
  return Object.keys(DEMO_ACCOUNTS_).some(k => DEMO_ACCOUNTS_[k].email === e);
}


// ===================== 01_Helpers.gs =====================
let cachedSS_ = null;
let cachedSSId_ = null;
// Phạm vi dữ liệu của yêu cầu hiện tại: false = file thật; true = file sandbox của tài khoản demo.
let DATA_SCOPE_DEMO_ = false;
function setDataScope_(isDemo) { DATA_SCOPE_DEMO_ = !!isDemo; }
function dataSpreadsheetId_() {
  return DATA_SCOPE_DEMO_ ? getEnv_('DEMO_SPREADSHEET_ID') : getEnv_('SPREADSHEET_ID');
}
function getSS_() {
  const id = dataSpreadsheetId_();
  if (!id) {
    throw new Error(DATA_SCOPE_DEMO_
      ? 'Chưa cấu hình DEMO_SPREADSHEET_ID. Chạy setupDemoSandbox() trong Apps Script trước.'
      : 'Chưa cấu hình SPREADSHEET_ID trong Script Properties. Chạy setupAll() trước.');
  }
  if (!cachedSS_ || cachedSSId_ !== id) {
    cachedSS_ = SpreadsheetApp.openById(id);
    cachedSSId_ = id;
  }
  return cachedSS_;
}

function text_(v) { return String(v === null || v === undefined ? '' : v).trim(); }
function upper_(v) { return text_(v).toUpperCase(); }
function num_(v) { const n = Number(v); return Number.isFinite(n) ? n : 0; }

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function ok_(data) { return Object.assign({ success: true }, data || {}); }
function fail_(msg, code) {
  return { success: false, error: msg || 'Lỗi không xác định.', code: code || 'ERROR' };
}

function sheet_(name) { return getSS_().getSheetByName(name); }
function kpiWarehouseSheet_() { return sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI'); }

function sheetRows_(sheetName) {
  const sh = sheet_(sheetName);
  return sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
}

function getOrCreateSheetInSS_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  return sh;
}

function getSheetOrCreate_(name, headers) {
  return getOrCreateSheetInSS_(getSS_(), name, headers);
}

function getMetaValue_(key, fallback) {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === key) return rows[i][1];
  }
  if (fallback !== undefined) sh.appendRow([key, fallback]);
  return fallback;
}

function setMetaValue_(key, value) {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === key) {
      sh.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sh.appendRow([key, value]);
}

function formatSheetDate_(value) {
  if (!value) return '';
  const key = dayKeyFromValue_(value);
  return key ? dayKeyToDisplay_(key) : text_(value);
}

function formatSheetDateTime_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, 'GMT+7', 'dd/MM/yyyy HH:mm');
  }
  return text_(value);
}

function parseApiDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  const source = text_(value);
  if (!source) return null;

  let m = source.match(/^(\d{4})-(\d{2})-(\d{2})T/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

  m = source.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return (d.getFullYear() === Number(m[1]) && d.getMonth() === Number(m[2]) - 1 &&
      d.getDate() === Number(m[3])) ? d : null;
  }

  m = source.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? parseApiDate_(m[3] + '-' + pad2_(m[2]) + '-' + pad2_(m[1])) : null;
}

function isoNow_() {
  return Utilities.formatDate(new Date(), 'GMT+7', "yyyy-MM-dd'T'HH:mm:ss");
}

function getOrCreateFolderBesideSheet_(folderName) {
  const sheetId = CONFIG.SPREADSHEET_ID;
  if (!sheetId) throw new Error('Thiếu SPREADSHEET_ID');

  const sheetFile = DriveApp.getFileById(sheetId);
  const parents = sheetFile.getParents();
  const parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  const it = parentFolder.getFoldersByName(folderName);
  return it.hasNext() ? it.next() : parentFolder.createFolder(folderName);
}

function safeFileName_(name, maxLen) {
  const clean = String(name || '').replace(/[\\/:*?"<>|]/g, '_').trim();
  return clean.slice(0, maxLen || 120) || 'file';
}

// ---------- Ngày & múi giờ ----------
function sheetTz_() {
  try {
    return getSS_().getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
  } catch (e) {
    return 'Asia/Ho_Chi_Minh';
  }
}

function pad2_(n) { return String(n).padStart(2, '0'); }

function dayKeyFromParts_(y, m, d) {
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return '';
  return y + '-' + pad2_(m) + '-' + pad2_(d);
}

function dayKeyFromValue_(v) {
  if (v instanceof Date) {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, sheetTz_(), 'yyyy-MM-dd');
  }
  const s = text_(v);
  if (!s) return '';
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (m) return dayKeyFromParts_(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) return dayKeyFromParts_(+m[3], +m[2], +m[1]);
  return '';
}

function dayKeyToDisplay_(key) {
  const m = String(key || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? m[3] + '/' + m[2] + '/' + m[1] : '';
}

function zonedMidnightFromKey_(key) {
  const m = String(key || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const guess = Date.UTC(+m[1], +m[2] - 1, +m[3]);
  const offStr = Utilities.formatDate(new Date(guess), sheetTz_(), 'Z');
  const sign = offStr.charAt(0) === '-' ? -1 : 1;
  const offMs = sign * (Number(offStr.substr(1, 2)) * 60 + Number(offStr.substr(3, 2))) * 60000;
  return new Date(guess - offMs);
}

// ---------- Bảo mật & chuẩn hóa chuỗi ----------
function sha256Hex_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8);
  return bytes.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

function sanitizeText_(v, maxLen) {
  return text_(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').slice(0, maxLen || 2000);
}

function isBghPosition_(pos) {
  return /BGH|HIỆU TRƯỞNG|PHT|PHÓ HIỆU TRƯỞNG/.test(upper_(pos));
}

function isTtcmPosition_(pos) {
  const u = upper_(pos);
  return /TTCM|TỔ TRƯỞNG/.test(u) || u === 'TT';
}

function isNvPosition_(pos) {
  return /^NV$|NHÂN VIÊN/.test(upper_(pos));
}

function normalizeSubjectKey_(sub) {
  const s = text_(sub).toLowerCase();
  if (!s) return '';
  if (['lí', 'lý', 'vật lý', 'vật lí'].includes(s)) return 'ly';
  if (['toán', 'toán học'].includes(s)) return 'toan';
  if (['ngữ văn', 'văn'].includes(s)) return 'van';
  if (['tiếng anh', 'anh', 'ngoại ngữ'].includes(s)) return 'anh';
  if (['hóa', 'hoá', 'hóa học'].includes(s)) return 'hoa';
  if (['sinh', 'sinh học'].includes(s)) return 'sinh';
  if (['sử', 'lịch sử'].includes(s)) return 'su';
  if (['địa', 'địa lí', 'địa lý'].includes(s)) return 'dia';
  return s;
}

function normalizeClassKey_(name) {
  return String(name || '').trim().toLowerCase().replace(/lớp/g, '').replace(/[^a-z0-9]/g, '');
}


// ===================== 02_Auth.gs =====================
// Cột Nhân sự: [0]Mã GV, [1]Họ tên, [2]Email, [3]Môn, [4]Tổ, [5]Chức vụ, [6]Lớp chủ nhiệm
function buildIdentityFromStaff_(staff, email, fallbackName) {
  const code = text_(staff[0]);
  const sourceRole = text_(staff[5]) || 'GV';
  const isBgh = isBghPosition_(sourceRole);
  const isTtcm = !isBgh && isTtcmPosition_(sourceRole);
  const isNv = !isBgh && !isTtcm && isNvPosition_(sourceRole);
  const homeroom = text_(staff[6]);

  const permissions = [PERMISSIONS.PLAN_READ, PERMISSIONS.EQUIPMENT_READ, PERMISSIONS.EQUIPMENT_WRITE];
  if (!isNv) {
    permissions.push(
      PERMISSIONS.KPI_READ_SELF, PERMISSIONS.KPI_REGISTER,
      PERMISSIONS.LEAVE_READ, PERMISSIONS.LEAVE_CREATE
    );
  }
  if (homeroom) permissions.push(PERMISSIONS.STUDENT_READ_CLASS, PERMISSIONS.STUDENT_WRITE_CLASS);
  if (isTtcm) permissions.push(PERMISSIONS.LEAVE_READ_DEPT, PERMISSIONS.LEAVE_ASSIGN);
  if (isBgh) {
    permissions.push(
      PERMISSIONS.KPI_READ_ALL, PERMISSIONS.KPI_MANAGE,
      PERMISSIONS.LEAVE_READ_ALL, PERMISSIONS.LEAVE_ASSIGN, PERMISSIONS.LEAVE_APPROVE,
      PERMISSIONS.STUDENT_READ_ALL, PERMISSIONS.STUDENT_WRITE_ALL,
      PERMISSIONS.PLAN_WRITE, PERMISSIONS.BGH_ROOM
    );
  }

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
    demo: isDemoEmail_(email),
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
  const isBgh = permissions.includes(PERMISSIONS.STUDENT_READ_ALL) || identity.role === 'BGH';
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


// ===================== 03_Versions.gs =====================
function getGlobalVersion_() {
  return num_(getMetaValue_(META_VERSION_KEY, 0));
}

function bumpGlobalVersion_() {
  const next = getGlobalVersion_() + 1;
  setMetaValue_(META_VERSION_KEY, next);
  return next;
}

function checkVersion_(clientVersion) {
  if (clientVersion === undefined || clientVersion === null || clientVersion === '') {
    return { ok: true };
  }
  const current = getGlobalVersion_();
  if (Number(clientVersion) !== current) {
    return { ok: false, current: current, clientVersion: Number(clientVersion) };
  }
  return { ok: true, current: current };
}

function getIdemKey_(userCode, requestId) {
  return 'IDEM_' + text_(userCode) + '_' + text_(requestId);
}

function checkIdempotency_(userCode, requestId) {
  if (!requestId) return null;
  const hit = CacheService.getScriptCache().get(getIdemKey_(userCode, requestId));
  return hit ? JSON.parse(hit) : null;
}

function saveIdempotency_(userCode, requestId, response) {
  if (!requestId) return;
  try {
    CacheService.getScriptCache().put(
      getIdemKey_(userCode, requestId),
      JSON.stringify(response),
      CONFIG.IDEMPOTENCY_TTL
    );
  } catch (e) {
    console.warn('saveIdempotency_ failed:', e);
  }
}


// ===================== 04_Audit.gs =====================
function appendAudit_(identity, action, targetSheet, targetKey, before, after, requestId, version, domains) {
  try {
    const sh = systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);
    sh.appendRow([
      new Date(),
      identity.email, identity.code, identity.name,
      action, targetSheet || '', targetKey || '',
      before ? JSON.stringify(before) : '',
      after ? JSON.stringify(after) : '',
      requestId || '', version || '', domains || ''
    ]);
  } catch (e) {
    console.error('appendAudit_ failed:', e);
  }
}

function buildAuditInfo_(action, data, result) {
  if (!result || !result.success) return null;
  const taskId = upper_(data.maViec || data.taskId);
  const gvId = upper_(data.maGV || data.teacherCode);
  switch (action) {
    case 'registerTask': case 'registerKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId, after: { taskId: taskId, teacherCode: gvId } };
    case 'gradeTask': case 'gradeKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId, after: { score: data.finalScore ?? data.score } };
    case 'submitProof': case 'submitEvidence':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + upper_(data.maGV), after: { fileName: data.fileName || '', hasFile: !!data.fileData } };
    case 'createTask': case 'addNewTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId, after: { title: text_(data.tenViec || data.title), score: data.dinhMuc ?? data.score } };
    case 'updateTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId, after: { title: text_(data.tenViec || data.title) } };
    case 'deleteTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId, before: { id: taskId }, after: null };
    case 'bulkAssignTask':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|bulk', after: { count: (result.assignedList || []).length, isNowFull: result.isNowFull } };
    case 'createLeaveRequest':
      return { sheet: SHEETS.LEAVE, key: text_(result.id), after: { id: result.id } };
    case 'updateLeaveStatus':
      return { sheet: SHEETS.LEAVE, key: text_(data.ticketId), after: { status: data.status } };
    case 'saveViolation':
      return { sheet: SHEETS.VIOLATIONS, key: text_(data.maHS), after: { date: data.ngay, errors: data.selectedErrors } };
    case 'saveDiscipline':
      return { sheet: SHEETS.DISCIPLINE, key: text_(data.class) + '|' + text_(data.student), after: { points: data.points, content: text_(data.content).slice(0, 200) } };
    case 'uploadActionPlan':
      return { sheet: SHEETS.PLAN, key: text_(data.id), after: { type: data.type, title: data.title } };
    default:
      return null;
  }
}

function getAuditHistory_(identity, filters) {
  const rows = systemRows_(SHEETS.AUDIT);
  if (rows.length < 2) return [];
  const from = filters && filters.fromDate ? parseApiDate_(filters.fromDate) : null;
  const to = filters && filters.toDate ? parseApiDate_(filters.toDate) : null;
  return rows.slice(1)
    .map(r => ({
      timestamp: r[0] instanceof Date
        ? Utilities.formatDate(r[0], 'GMT+7', 'dd/MM/yyyy HH:mm:ss')
        : text_(r[0]),
      email: text_(r[1]), code: text_(r[2]), name: text_(r[3]), action: text_(r[4]),
      targetSheet: text_(r[5]), targetKey: text_(r[6]),
      before: text_(r[7]), after: text_(r[8]),
      requestId: text_(r[9]), version: num_(r[10]),
      _ts: r[0] instanceof Date ? r[0].getTime() : 0,
    }))
    .filter(a => (!from || a._ts >= from.getTime()) && (!to || a._ts <= to.getTime()))
    .reverse();
}


// ===================== 05_Backup.gs =====================
const BACKUP_TARGETS_ = [
  { label: 'nghiệp vụ', prefix: 'Backup_', fileId: () => CONFIG.SPREADSHEET_ID, keep: () => CONFIG.BACKUP_KEEP_SHEETS },
  { label: 'hệ thống', prefix: 'BackupSys_', fileId: () => CONFIG.SYSTEM_SPREADSHEET_ID, keep: () => CONFIG.BACKUP_KEEP_SYSTEM_SHEETS },
];

function backupDaily_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) {
    console.error('backupDaily_: hệ thống đang bận, bỏ qua lần này.');
    return;
  }
  try {
    const folder = getOrCreateFolderBesideSheet_(CONFIG.BACKUP_FOLDER);
    assertFolderPrivate_(folder);

    const errors = [];
    BACKUP_TARGETS_.forEach(t => {
      try {
        backupOne_(t, folder);
      } catch (err) {
        console.error('backupDaily_ (' + t.label + '): ' + err.message);
        errors.push(t.label + ': ' + err.message);
      }
    });
    if (errors.length) throw new Error('backupDaily_ lỗi: ' + errors.join(' | '));
  } finally {
    lock.releaseLock();
  }
}

function backupOne_(t, folder) {
  const srcId = t.fileId();
  if (!srcId) throw new Error('thiếu ID file ' + t.label + ' trong Script Properties.');

  const keep = t.keep();
  const expected = {};
  SpreadsheetApp.openById(srcId).getSheets().forEach(sh => {
    if (isKept_(sh.getName(), keep)) expected[sh.getName()] = sh.getLastRow();
  });

  const stamp = Utilities.formatDate(new Date(), sheetTz_(), 'yyyy-MM-dd_HHmm');
  const copy = DriveApp.getFileById(srcId).makeCopy(t.prefix + stamp, folder);

  try {
    sanitizeBackupCopy_(copy.getId(), expected, keep);
  } catch (err) {
    try { clearAllDataRows_(copy.getId()); } catch (e2) { console.error('wipe failed', e2); }
    copy.setTrashed(true);
    throw err;
  }

  pruneOldBackups_(folder, t.prefix);
  console.log(t.prefix + ' xong: ' + copy.getName());
}

function isKept_(name, keep) {
  const n = String(name).toLowerCase();
  if (n === SESSION_CONFIG.SHEET.toLowerCase()) return false;
  return keep.some(k => k.toLowerCase() === n);
}

function clearDataRows_(sh) {
  const last = sh.getLastRow();
  const cols = Math.max(1, sh.getLastColumn());
  if (last > 1) sh.getRange(2, 1, last - 1, cols).clearContent();
}

function clearAllDataRows_(copyId) {
  SpreadsheetApp.openById(copyId).getSheets().forEach(clearDataRows_);
  SpreadsheetApp.flush();
}

function sanitizeBackupCopy_(copyId, expected, keep) {
  const ss = SpreadsheetApp.openById(copyId);
  ss.getSheets().forEach(sh => {
    if (!isKept_(sh.getName(), keep)) clearDataRows_(sh);
  });
  SpreadsheetApp.flush();

  ss.getSheets().forEach(sh => {
    if (!isKept_(sh.getName(), keep) && sh.getLastRow() > 1) {
      throw new Error('Backup: sheet ' + sh.getName() + ' chưa được làm trắng.');
    }
  });
  Object.keys(expected).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) throw new Error('Backup: bản copy thiếu sheet ' + name + '.');
    if (sh.getLastRow() !== expected[name]) {
      throw new Error('Backup: số dòng sheet ' + name + ' không khớp bản gốc.');
    }
  });
}

function assertFolderPrivate_(folder) {
  const access = folder.getSharingAccess();
  if (access === DriveApp.Access.ANYONE || access === DriveApp.Access.ANYONE_WITH_LINK) {
    throw new Error('Thư mục backup đang được chia sẻ công khai. Đặt lại quyền riêng tư trước khi backup.');
  }
}

function pruneOldBackups_(folder, prefix) {
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(prefix) === 0) files.push(f);
  }
  files.sort((a, b) => b.getDateCreated().getTime() - a.getDateCreated().getTime());
  const cutoff = Date.now() - CONFIG.BACKUP_KEEP_DAYS * 86400000;
  files.forEach((f, i) => {
    if (i >= CONFIG.BACKUP_MIN_KEEP && f.getDateCreated().getTime() < cutoff) f.setTrashed(true);
  });
}


// ===================== 06_Router.gs =====================
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  // Token không được đưa lên URL (URL bị ghi vào log). Client luôn dùng POST.
  if (params.accessToken || params.refreshToken || params.idToken) {
    return jsonResponse_({ success: false, error: 'Không gửi token qua đường dẫn. Dùng POST.' });
  }
  const data = Object.assign({}, params, { action: params.action || 'getInitialData' });
  if (!READ_ACTIONS_.has(data.action)) {
    return jsonResponse_({ success: false, error: 'Các thao tác ghi dữ liệu phải sử dụng POST.' });
  }
  return routeApiRequest_(data);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ success: false, error: 'Thiếu nội dung yêu cầu.' });
    }
    const data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== 'object' || Array.isArray(data)) {
      return jsonResponse_({ success: false, error: 'Dữ liệu yêu cầu không hợp lệ.' });
    }
    return routeApiRequest_(data);
  } catch (error) {
    console.error('API request error:', error);
    return jsonResponse_({ success: false, error: error.message || 'Không thể xử lý yêu cầu.' });
  }
}

function routeApiRequest_(data) {
  const requestId = text_(data.requestId) || Utilities.getUuid();
  const action = String(data.action || '');
  const start = Date.now();

  try {
    setDataScope_(false);
    if (action === 'createSession') return jsonResponse_(createSession_(data.idToken, data.deviceInfo));
    if (action === 'createDemoSession') return jsonResponse_(createDemoSession_(data.username, data.password, data.deviceInfo));
    if (action === 'refreshSession') return jsonResponse_(refreshSession_(data.refreshToken));
    if (action === 'revokeSession') return jsonResponse_(revokeSession_(data.refreshToken));

    if (!data.accessToken) {
      return jsonResponse_({
        success: false, code: 'UNAUTHORIZED',
        error: 'Thiếu Access Token. Vui lòng đăng nhập.', requestId: requestId
      });
    }

    const identity = validateAccessToken_(data.accessToken);
    if (!identity) {
      return jsonResponse_({
        success: false, code: 'TOKEN_EXPIRED',
        error: 'Phiên đăng nhập hết hạn hoặc không hợp lệ.', requestId: requestId
      });
    }

    authorizeAction_(identity, action);

    if (READ_ACTIONS_.has(action)) {
      const result = dispatchRead_(identity, action, data);
      return jsonResponse_(Object.assign({ requestId: requestId }, result));
    }

    if (CONFIG.MAINTENANCE_ENABLED && isWriteMaintenance_()) {
      return jsonResponse_({
        success: false, code: 'MAINTENANCE',
        error: 'Hệ thống đang bảo trì ngắn, vui lòng thử lại sau ít phút.', requestId: requestId
      });
    }

    return runWriteWithLock_(identity, action, data, requestId, start);
  } catch (error) {
    console.error('API action failed:', error);
    return jsonResponse_({
      success: false,
      code: error.code || undefined,
      error: error.message || 'Không thể xử lý yêu cầu.',
      requestId: requestId
    });
  }
}

function runWriteWithLock_(identity, action, data, requestId, start) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    return jsonResponse_({
      success: false, code: 'LOCK_TIMEOUT',
      error: 'Hệ thống đang bận, vui lòng thử lại.', requestId: requestId
    });
  }
  try {
    const idemHit = checkIdempotency_(identity.code, data.requestId);
    if (idemHit) return jsonResponse_(idemHit);

    const vCheck = NO_VERSION_CHECK_.has(action) ? { ok: true } : checkVersion_(data.baseVersion);
    if (!vCheck.ok) {
      return jsonResponse_({
        success: false, code: 'VERSION_CONFLICT',
        error: 'Dữ liệu đã bị thay đổi bởi người khác. Vui lòng tải lại.',
        currentVersion: vCheck.current, clientVersion: vCheck.clientVersion, requestId: requestId
      });
    }

    const result = dispatchWrite_(identity, action, data);

    let newVersion = null;
    let changedDomains = [];
    if (result && result.success) {
      newVersion = bumpGlobalVersion_();
      changedDomains = changedDomainsFor_(action);
      const auditInfo = buildAuditInfo_(action, data, result) || { sheet: '', key: '', before: null, after: null };
      appendAudit_(
        identity, action, auditInfo.sheet, auditInfo.key,
        auditInfo.before, auditInfo.after, requestId, newVersion, changedDomains.join(',')
      );
    }

    const finalResponse = Object.assign({}, result, {
      requestId: requestId,
      version: newVersion,
      changedDomains: changedDomains,
      elapsed: Date.now() - start
    });
    saveIdempotency_(identity.code, data.requestId, finalResponse);
    return jsonResponse_(finalResponse);
  } finally {
    lock.releaseLock();
  }
}

function dispatchRead_(identity, action, data) {
  switch (action) {
    case 'getInitialData':
    case 'getData':
      return getInitialData_(identity, data.v ?? data.version);
    case 'getStudentViolations':
      return getStudentViolations_(identity, data);
    case 'getDiscipline':
      return { success: true, disciplines: getDiscipline_(identity) };
    case 'getActionPlan':
      return getActionPlan_();
    case 'getActionPlanFile':
      return getActionPlanFile_(data);
    case 'LayLichDayTheoNgay':
      return { success: true, schedules: LayLichDayTheoNgay(identity.code, data.dateStr) };
    case 'GoiYDayBu':
      return {
        success: true,
        suggestion: GoiYDayBu(data.teacherACode, data.teacherBName, data.leaveDate, data.targetClass, data.targetSubject)
      };
    case 'getSubstituteSuggestions': {
      const r = GoiYDayThayThongMinh(
        data.leaveDate, data.periodTKB, data.session, data.class, data.subject, data.ticketId
      );
      return { success: true, group1: r.group1 || [], group2: r.group2 || [], busySubList: r.busySubList || [] };
    }
    case 'downloadKpiEvidence':
      return downloadKpiEvidence_(identity, data.fileId);
    case 'getAuditHistory':
      return { success: true, data: getAuditHistory_(identity, data) };
    case 'getChanges':
      return getChanges_(identity, data.v);
    case 'getDomains':
      return getDomains_(identity, data.domains);
    case 'checkBghRoomAccess':
      return { success: true, room: 'bgh' };
    default:
      throw new Error('Read action không hỗ trợ: ' + action);
  }
}

function dispatchWrite_(identity, action, data) {
  switch (action) {
    case 'submitEvidence':
    case 'submitProof':
      return submitProof(identity, data);
    case 'gradeKPI':
    case 'gradeTask':
      return gradeTask(data.teacherCode || data.maGV, data.taskId || data.maViec, data.finalScore ?? data.score);
    case 'registerKPI':
    case 'registerTask':
      return registerTask(identity.code, data.taskId || data.maViec, identity.name);
    case 'assignTask':
      return assignTask_(identity, data);
    case 'bulkAssignTask':
      return bulkAssignTask_(identity, data);
    case 'createTask':
    case 'addNewTask':
      return addNewTask(
        data.taskId || data.maViec, data.title || data.tenViec,
        data.desc || data.moTa, data.score ?? data.dinhMuc,
        data.deadline || data.hanChot, data.quota ?? data.chiTieu,
        data.creatorName || identity.name
      );
    case 'updateTask':
      return updateTask_(
        data.taskId || data.maViec, data.title || data.tenViec,
        data.desc || data.moTa, data.score ?? data.dinhMuc,
        data.deadline || data.hanChot, data.quota ?? data.chiTieu
      );
    case 'deleteTask':
      return deleteTask_(data.taskId || data.maViec);
    case 'saveViolation':
      return saveViolation_(identity, data);
    case 'saveDiscipline':
      return saveDiscipline_(identity, data);
    case 'createLeaveRequest':
      return createLeaveRequest_(identity, data.ticket);
    case 'updateLeaveStatus':
      return updateLeaveStatus_(identity, data);
    case 'uploadActionPlan':
      return uploadActionPlan_(data);
    default:
      throw new Error('Action không được hỗ trợ: ' + action);
  }
}


// ===================== 07_Kpi.gs =====================
const EVIDENCE_MIME_BY_EXT_ = {
  '.pdf': 'application/pdf', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png',
  '.gif': 'image/gif', '.webp': 'image/webp', '.doc': 'application/msword',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xls': 'application/vnd.ms-excel',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.ppt': 'application/vnd.ms-powerpoint',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.txt': 'text/plain'
};

function gradeTask(maGV, maViec, score) {
  const numericScore = Number(score);
  if (!text_(maGV) || !text_(maViec) || !Number.isFinite(numericScore) || numericScore < 0) {
    return { success: false, error: 'Mã giáo viên, mã việc hoặc điểm chấm chưa hợp lệ.' };
  }
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetData) return { success: false, message: 'Không tìm thấy sheet data' };

  const rawData = sheetData.getDataRange().getValues();
  const targetTask = upper_(maViec);
  const targetTeacher = upper_(maGV);

  for (let i = 1; i < rawData.length; i++) {
    if (upper_(rawData[i][0]) === targetTask && upper_(rawData[i][1]) === targetTeacher) {
      if (text_(rawData[i][3]) !== STATUS.KPI_WAIT) {
        return { success: false, error: 'Chỉ chấm được việc đang ở trạng thái "Chờ nghiệm thu" (GV phải nộp minh chứng trước).' };
      }
      const baseScore = Number(rawData[i][4]) || 0;
      if (numericScore > baseScore) {
        return { success: false, error: 'Điểm chấm không được vượt quá điểm KPI định mức.' };
      }
      sheetData.getRange(i + 1, 4).setValue(STATUS.KPI_DONE);
      sheetData.getRange(i + 1, 6).setValue(numericScore);
      SpreadsheetApp.flush();
      return { success: true, message: 'Đã chấm điểm thành công cho ' + maGV + '!' };
    }
  }
  return { success: false, message: 'Không tìm thấy nhiệm vụ trong sheet data' };
}

function registerTask(maGV, maViec, tenGV, dinhMuc) {
  const sheetData = sheet_(SHEETS.KPI_DATA);
  const sheetKho = kpiWarehouseSheet_();
  const sheetNS = sheet_(SHEETS.STAFF);
  if (!sheetData || !text_(maGV) || !text_(maViec)) {
    return { success: false, error: 'Thiếu sheet data hoặc mã giáo viên/mã việc.' };
  }

  const cleanTaskId = upper_(maViec);
  const cleanTeacherCode = upper_(maGV);

  if (!tenGV && sheetNS) {
    const foundStaff = sheetNS.getDataRange().getValues().slice(2)
      .find(r => upper_(r[0]) === cleanTeacherCode);
    if (foundStaff) tenGV = foundStaff[1];
  }

  let taskDinhMuc = Number(dinhMuc) || 0;
  let taskChiTieu = 0;
  let taskRow = -1;
  if (sheetKho) {
    const rawKho = sheetKho.getDataRange().getValues();
    for (let i = 0; i < rawKho.length; i++) {
      if (upper_(rawKho[i][0]) === cleanTaskId) {
        taskDinhMuc = Number(rawKho[i][3]) || taskDinhMuc;
        taskChiTieu = Number(rawKho[i][5]) || 0;
        taskRow = i + 1;
        break;
      }
    }
  }
  if (taskRow < 0) return { success: false, error: 'Không tìm thấy nhiệm vụ trong Kho KPI.' };

  const rawData = sheetData.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < rawData.length; i++) {
    if (upper_(rawData[i][0]) === cleanTaskId) {
      count++;
      if (upper_(rawData[i][1]) === cleanTeacherCode) {
        return { success: false, error: 'Giáo viên đã có trong danh sách phân công.' };
      }
    }
  }
  if (taskChiTieu > 0 && count >= taskChiTieu) {
    return { success: false, error: 'Nhiệm vụ đã đủ chỉ tiêu đăng ký.' };
  }

  sheetData.appendRow([cleanTaskId, cleanTeacherCode, tenGV || '', STATUS.KPI_DOING, taskDinhMuc, '', '']);
  if (taskChiTieu > 0 && count + 1 >= taskChiTieu && sheetKho) {
    sheetKho.getRange(taskRow, 7).setValue(STATUS.KPI_FULL);
  }
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã giao/đăng ký việc thành công và lưu vào sheet data!' };
}

function getKpiEvidenceFolder_() {
  return getOrCreateFolderBesideSheet_(CONFIG.EVIDENCE_FOLDER);
}

function submitProof(identity, data) {
  const sheetData = sheet_(SHEETS.KPI_DATA);
  const maGV = text_(identity.code);
  const maViec = upper_(data.taskId || data.maViec);
  if (!sheetData || !maGV || !maViec) {
    return { success: false, error: 'Thiếu thông tin mã giáo viên hoặc mã nhiệm vụ.' };
  }

  const rawData = sheetData.getDataRange().getValues();
  let targetRow = -1, oldEvidence = '', tenGV = text_(identity.name), currentLevel = '';
  for (let i = 1; i < rawData.length; i++) {
    if (upper_(rawData[i][0]) === maViec && upper_(rawData[i][1]) === upper_(maGV)) {
      targetRow = i + 1;
      if (!tenGV && rawData[i][2]) tenGV = text_(rawData[i][2]);
      oldEvidence = text_(rawData[i][6]);
      currentLevel = text_(rawData[i][3]);
      break;
    }
  }
  if (targetRow === -1) {
    return { success: false, error: 'Không tìm thấy nhiệm vụ trong danh sách phân công.' };
  }
  if (currentLevel === STATUS.KPI_DONE) {
    return { success: false, error: 'Nhiệm vụ đã được BGH chấm điểm, không thể nộp lại.' };
  }

  let evidenceValue = oldEvidence;
  if (data.fileData && data.fileName) {
    const originalFileName = text_(data.fileName);
    const lastDot = originalFileName.lastIndexOf('.');
    const ext = lastDot !== -1 ? originalFileName.substring(lastDot).toLowerCase() : '';
    const mime = EVIDENCE_MIME_BY_EXT_[ext];
    if (!mime) {
      return { success: false, error: 'Định dạng tệp không được chấp nhận. Chỉ nhận PDF, ảnh, Word, Excel, PowerPoint, TXT.' };
    }
    const base64 = String(data.fileData).split(',').pop();
    const maxBase64Length = Math.ceil(CONFIG.MAX_FILE_BYTES / 3) * 4;
    if (base64.length > maxBase64Length) {
      return { success: false, error: 'Dung lượng tệp vượt quá giới hạn 10MB.' };
    }
    const cleanTeacherName = safeFileName_(tenGV || maGV, 60);
    const cleanTaskId = maViec.replace(/[^A-Z0-9_.\-]/g, '');
    const standardizedFileName = cleanTaskId + '_' + cleanTeacherName + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, standardizedFileName);
    const newFile = getKpiEvidenceFolder_().createFile(blob);

    if (oldEvidence.startsWith('FILE:')) {
      const oldFileId = oldEvidence.slice(5).split('|')[0];
      if (oldFileId) {
        try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) {}
      }
    }
    evidenceValue = 'FILE:' + newFile.getId() + '|' + standardizedFileName;
  }

  sheetData.getRange(targetRow, 4).setValue(STATUS.KPI_WAIT);
  if (evidenceValue) sheetData.getRange(targetRow, 7).setValue(evidenceValue);
  SpreadsheetApp.flush();
  return {
    success: true,
    evidenceValue: evidenceValue,
    message: 'Đã lưu báo cáo hoàn thành và tệp minh chứng!'
  };
}

function downloadKpiEvidence_(identity, fileId) {
  const cleanId = text_(fileId);
  if (!cleanId) throw new Error('Thiếu mã tệp minh chứng.');
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetData) throw new Error('Thiếu sheet data.');

  const matchedRow = sheetData.getDataRange().getValues().slice(1)
    .find(r => String(r[6] || '').startsWith('FILE:' + cleanId + '|'));
  if (!matchedRow) throw new Error('Không tìm thấy bản ghi minh chứng này.');

  const isOwner = upper_(matchedRow[1]) === upper_(identity.code);
  const isBgh = identity.role === 'BGH' || (identity.permissions || []).includes(PERMISSIONS.KPI_MANAGE);
  if (!isOwner && !isBgh) {
    throw new Error('Bạn không có quyền tải tệp minh chứng của giáo viên khác.');
  }

  const originalName = String(matchedRow[6]).split('|')[1] || '';
  const file = DriveApp.getFileById(cleanId);
  const blob = file.getBlob();
  return {
    success: true,
    fileName: originalName || file.getName(),
    contentType: blob.getContentType() || 'application/octet-stream',
    fileData: Utilities.base64Encode(blob.getBytes())
  };
}

function validateTaskPayload_(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu) {
  const id = upper_(maViec);
  if (!/^[A-Z0-9][A-Z0-9_.\-]{0,29}$/.test(id)) {
    return { error: 'Mã việc chỉ gồm chữ, số, dấu gạch dưới, chấm hoặc gạch ngang (tối đa 30 ký tự).' };
  }
  const title = sanitizeText_(tenViec, 200);
  const desc = sanitizeText_(moTa, 2000);
  const score = Number(dinhMuc);
  const quota = Number(chiTieu);
  const deadlineStr = text_(hanChot);
  const parsedDeadline = deadlineStr ? parseApiDate_(deadlineStr) : null;

  if (!id || !title || !Number.isFinite(score) || score < 0 || !Number.isInteger(quota) || quota < 1) {
    return { error: 'Thông tin nhiệm vụ chưa hợp lệ.' };
  }
  if (deadlineStr && !parsedDeadline) {
    return { error: 'Hạn hoàn thành không hợp lệ.' };
  }
  return { id: id, title: title, desc: desc, score: score, quota: quota, deadline: parsedDeadline };
}

function addNewTask(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu, nguoiGiao) {
  const sheetKho = kpiWarehouseSheet_();
  if (!sheetKho) return { success: false, message: 'Thiếu sheet Kho KPI' };

  const v = validateTaskPayload_(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu);
  if (v.error) return { success: false, error: v.error };

  if (sheetKho.getDataRange().getValues().some(row => upper_(row[0]) === v.id)) {
    return { success: false, error: 'Mã việc đã tồn tại trong Kho KPI.' };
  }

  sheetKho.appendRow([v.id, v.title, v.desc, v.score, v.deadline || '', v.quota, STATUS.KPI_TODO, text_(nguoiGiao) || 'Ban Giám Hiệu']);
  SpreadsheetApp.flush();
  return { success: true, message: 'Tạo việc mới thành công!' };
}

function updateTask_(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu) {
  const sheetKho = kpiWarehouseSheet_();
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetKho) return { success: false, error: 'Thiếu sheet Kho KPI.' };

  const v = validateTaskPayload_(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu);
  if (v.error) return { success: false, error: v.error };

  let registeredCount = 0;
  if (sheetData && sheetData.getLastRow() >= 2) {
    const rawData = sheetData.getDataRange().getValues();
    for (let i = 1; i < rawData.length; i++) {
      if (upper_(rawData[i][0]) === v.id) {
        registeredCount++;
        if (Number(rawData[i][4]) !== v.score) sheetData.getRange(i + 1, 5).setValue(v.score);
      }
    }
  }
  const newStatus = (registeredCount >= v.quota) ? STATUS.KPI_FULL : STATUS.KPI_TODO;

  const rawKho = sheetKho.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 0; i < rawKho.length; i++) {
    if (upper_(rawKho[i][0]) === v.id) { foundRow = i + 1; break; }
  }
  if (foundRow === -1) return { success: false, error: 'Không tìm thấy mã nhiệm vụ [' + v.id + '] trong Kho KPI.' };

  sheetKho.getRange(foundRow, 2, 1, 6).setValues([[v.title, v.desc, v.score, v.deadline || '', v.quota, newStatus]]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã cập nhật nhiệm vụ [' + v.id + '] thành công!' };
}

function deleteTask_(maViec) {
  const sheetKho = kpiWarehouseSheet_();
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetKho) return { success: false, error: 'Thiếu sheet Kho KPI.' };

  const id = upper_(maViec);
  if (!id) return { success: false, error: 'Thiếu mã việc cần xóa.' };

  const rawKho = sheetKho.getDataRange().getValues();
  let deletedInKho = 0;
  for (let i = rawKho.length - 1; i >= 0; i--) {
    if (upper_(rawKho[i][0]) === id) { sheetKho.deleteRow(i + 1); deletedInKho++; }
  }
  if (deletedInKho === 0) return { success: false, error: 'Không tìm thấy nhiệm vụ [' + id + '] trong Kho KPI.' };

  if (sheetData && sheetData.getLastRow() >= 2) {
    const rawData = sheetData.getDataRange().getValues();
    for (let j = rawData.length - 1; j >= 1; j--) {
      if (upper_(rawData[j][0]) !== id) continue;
      const evidence = text_(rawData[j][6]);
      if (evidence.startsWith('FILE:')) {
        const fileId = evidence.slice(5).split('|')[0];
        if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
      }
      sheetData.deleteRow(j + 1);
    }
  }
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã xóa nhiệm vụ [' + id + '] và các lượt phân công liên quan!' };
}

function assignTask_(identity, data) {
  if (!identity.permissions.includes(PERMISSIONS.KPI_MANAGE)) throw new Error('Chỉ BGH mới được giao KPI.');
  const code = upper_(data.teacherCode || data.maGV);
  const staff = sheetRows_(SHEETS.STAFF).slice(2).find(row => upper_(row[0]) === code);
  if (!staff) return { success: false, error: 'Không tìm thấy giáo viên trong sheet Nhân sự.' };
  return registerTask(code, data.taskId || data.maViec, text_(staff[1]));
}

function bulkAssignTask_(identity, data) {
  if (!identity.permissions.includes(PERMISSIONS.KPI_MANAGE)) throw new Error('Chỉ BGH mới được giao KPI.');
  const taskId = upper_(data.taskId || data.maViec);
  const teacherCodes = Array.isArray(data.teacherCodes) ? data.teacherCodes.map(upper_) : [];
  if (!taskId || teacherCodes.length === 0) {
    return { success: false, error: 'Thiếu mã việc hoặc danh sách giáo viên.' };
  }

  const sheetData = sheet_(SHEETS.KPI_DATA);
  const sheetKho = kpiWarehouseSheet_();
  const sheetNS = sheet_(SHEETS.STAFF);
  if (!sheetData || !sheetKho || !sheetNS) return { success: false, error: 'Thiếu sheet dữ liệu.' };

  let taskDinhMuc = 0, taskChiTieu = 0, taskRow = -1;
  const rawKho = sheetKho.getDataRange().getValues();
  for (let i = 0; i < rawKho.length; i++) {
    if (upper_(rawKho[i][0]) === taskId) {
      taskDinhMuc = Number(rawKho[i][3]) || 0;
      taskChiTieu = Number(rawKho[i][5]) || 0;
      taskRow = i + 1;
      break;
    }
  }
  if (taskRow < 0) return { success: false, error: 'Không tìm thấy nhiệm vụ trong Kho KPI.' };

  const staffMap = {};
  sheetNS.getDataRange().getValues().slice(2).forEach(r => {
    if (r[0]) staffMap[upper_(r[0])] = text_(r[1]);
  });

  const rawData = sheetData.getDataRange().getValues();
  let currentCount = 0;
  const existingTeachers = new Set();
  for (let i = 1; i < rawData.length; i++) {
    if (upper_(rawData[i][0]) === taskId) {
      currentCount++;
      existingTeachers.add(upper_(rawData[i][1]));
    }
  }

  const newRows = [], assignedList = [];
  for (const code of teacherCodes) {
    if (!existingTeachers.has(code) && staffMap[code]) {
      if (taskChiTieu > 0 && (currentCount + newRows.length) >= taskChiTieu) break;
      newRows.push([taskId, code, staffMap[code], STATUS.KPI_DOING, taskDinhMuc, '', '']);
      assignedList.push({ teacherCode: code, teacherName: staffMap[code], baseScore: taskDinhMuc });
      existingTeachers.add(code);
    }
  }

  if (newRows.length > 0) {
    sheetData.getRange(sheetData.getLastRow() + 1, 1, newRows.length, 7).setValues(newRows);
  }
  const isNowFull = taskChiTieu > 0 && (currentCount + newRows.length) >= taskChiTieu;
  if (isNowFull) sheetKho.getRange(taskRow, 7).setValue(STATUS.KPI_FULL);
  return {
    success: true,
    assignedList: assignedList,
    isNowFull: isNowFull,
    message: 'Đã giao thành công cho ' + newRows.length + ' giáo viên.'
  };
}


// ===================== 08_Leave.gs =====================
function buildStaffMaps_() {
  const byCode = {};
  const byNameMulti = {};
  const nameCount = {};
  const uniqueNameToCode = {};

  sheetRows_(SHEETS.STAFF).slice(2).forEach(r => {
    const cd = upper_(r[0]);
    const nm = text_(r[1]);
    const nmKey = nm.toLowerCase();
    const subj = text_(r[3]);
    if (!cd) return;
    byCode[cd] = { code: cd, name: nm, subject: subj };
    if (nmKey) {
      (byNameMulti[nmKey] = byNameMulti[nmKey] || []).push(cd);
      nameCount[nmKey] = (nameCount[nmKey] || 0) + 1;
      uniqueNameToCode[nmKey] = cd;
    }
  });

  const codeByUniqueName = nameKey => (nameKey && nameCount[nameKey] === 1) ? uniqueNameToCode[nameKey] : '';
  return { byCode, byNameMulti, codeByUniqueName };
}

function getLeaveRequests_(identity) {
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const { codeByUniqueName } = buildStaffMaps_();
  const grouped = {};

  sheet.getDataRange().getValues().slice(1).forEach((row, index) => {
    const id = text_(row[0]);
    if (!id) return;
    const ticket = grouped[id] || (grouped[id] = {
      id: id, teacherCode: text_(row[1]), teacherName: text_(row[2]), subject: text_(row[3]),
      department: text_(row[4]), reasonCategory: text_(row[5]), reason: text_(row[6]),
      status: text_(row[17]) || STATUS.LEAVE_PENDING_TTCM, periods: []
    });
    const subName = text_(row[14]);
    const subCode = upper_(row[19]) || codeByUniqueName(subName.toLowerCase());
    ticket.periods.push({
      rowIndex: index + 2, leaveDate: formatSheetDate_(row[8]), dayOfWeek: '',
      session: text_(row[9]), class: text_(row[10]), periodTKB: row[11],
      periodPPCT: row[12], lessonName: text_(row[13]),
      subTeacher: subName, subTeacherCode: subCode,
      subSubject: text_(row[15]) || '',
      makeupSchedule: text_(row[16]) || 'Chưa dạy bù',
      subject: text_(row[3])
    });
  });

  const myCode = upper_(identity.code);
  const myDept = text_(identity.department).toLowerCase();
  const canDept = identity.permissions.includes(PERMISSIONS.LEAVE_READ_DEPT) && !!myDept;

  return Object.keys(grouped).map(id => {
    const ticket = grouped[id];
    ticket.periods.sort(comparePeriods_);
    const isOwner = !!myCode && upper_(ticket.teacherCode) === myCode;
    const isSub = !!myCode && ticket.periods.some(p => p.subTeacherCode === myCode);
    const isDept = canDept && ticket.department.toLowerCase() === myDept;
    const canRead = identity.permissions.includes(PERMISSIONS.LEAVE_READ_ALL) || isOwner || isSub || isDept;
    if (!canRead) return null;

    ticket.classesTeaching = [...new Set(ticket.periods.map(p => p.class).filter(Boolean))].join(', ');
    ticket.timeDisplay = [...new Set(ticket.periods.map(p => p.leaveDate))].join('; ');
    ticket.periods.forEach(period => {
      const date = parseApiDate_(period.leaveDate);
      if (date) period.dayOfWeek = ['Chủ nhật', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'][date.getDay()];
    });
    return ticket;
  }).filter(Boolean);
}

function comparePeriods_(a, b) {
  const da = parseApiDate_(a.leaveDate), db = parseApiDate_(b.leaveDate);
  const ta = da ? da.getTime() : Infinity, tb = db ? db.getTime() : Infinity;
  if (ta !== tb) return ta < tb ? -1 : 1;
  return (Number(a.periodTKB) || 0) - (Number(b.periodTKB) || 0);
}

function createLeaveRequest_(identity, ticket) {
  if (!ticket || !Array.isArray(ticket.periods) || ticket.periods.length === 0) {
    throw new Error('Dữ liệu đơn xin nghỉ hoặc danh sách tiết nghỉ không hợp lệ.');
  }
  if (ticket.periods.length > 20) throw new Error('Một đơn không được quá 20 tiết.');
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet) throw new Error('Không tìm thấy sheet LichNghi trên bảng tính.');

  const reasonCategory = sanitizeText_(ticket.reasonCategory || 'Việc riêng', 100);
  const reasonDetail = sanitizeText_(ticket.reason || '', 1000);
  if (!reasonDetail) throw new Error('Thiếu lý do xin nghỉ.');

  const prepared = ticket.periods.map(p => {
    const leaveDate = parseApiDate_(p.leaveDate || p.rawDate);
    if (!leaveDate) throw new Error('Ngày nghỉ không hợp lệ: ' + text_(p.leaveDate));
    return { p: p, dateFormatted: formatSheetDate_(leaveDate) };
  });

  const existing = sheet.getLastRow() > 1 ? sheet.getDataRange().getValues().slice(1) : [];
  const seenSlots = {};
  prepared.forEach(({ p, dateFormatted }) => {
    const dayKey = dayKeyFromValue_(dateFormatted);
    const periodNum = Number(p.periodTKB) || 1;
    const slot = dayKey + '|' + periodNum;
    if (seenSlots[slot]) throw new Error('Một đơn không được xin nghỉ trùng tiết ' + periodNum + ' ngày ' + dateFormatted + '.');
    seenSlots[slot] = true;
    const dup = existing.some(r =>
      upper_(r[1]) === upper_(identity.code) &&
      upper_(r[17]) !== 'REJECTED' &&
      dayKeyFromValue_(r[8]) === dayKey &&
      Number(r[11]) === periodNum);
    if (dup) throw new Error('Bạn đã có đơn nghỉ tiết ' + periodNum + ' ngày ' + dateFormatted + '.');
  });

  const lastRow = sheet.getLastRow();
  let maxIndex = 0;
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(row => {
      const m = String(row[0] || '').trim().match(/^DN-(\d+)$/i);
      if (m) { const num = parseInt(m[1], 10); if (num > maxIndex) maxIndex = num; }
    });
  }
  const newId = 'DN-' + String(maxIndex + 1).padStart(3, '0');

  const rowsToAppend = prepared.map(({ p, dateFormatted }) => [
    newId, identity.code, identity.name,
    sanitizeText_(p.subject || identity.subject, 100), identity.department, reasonCategory, reasonDetail,
    new Date(), dateFormatted,
    sanitizeText_(p.session || 'Sáng', 10), sanitizeText_(p.class, 20),
    Number(p.periodTKB) || 1, Number(p.periodPPCT) || 1, sanitizeText_(p.lessonName, 200),
    '', '', 'Chưa dạy bù',
    STATUS.LEAVE_PENDING_TTCM, new Date()
  ]);
  sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
  SpreadsheetApp.flush();
  return { success: true, id: newId };
}

function updateLeaveStatus_(identity, data) {
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet) return { success: false, error: 'Thiếu sheet LichNghi.' };
  const ticketId = text_(data.ticketId);
  if (!/^DN-\d+$/i.test(ticketId)) return { success: false, error: 'Mã đơn không hợp lệ.' };

  const rows = sheet.getDataRange().getValues();
  const matches = [];
  rows.slice(1).forEach((row, index) => {
    if (text_(row[0]) === ticketId) matches.push({ row: row, index: index + 2 });
  });
  if (!matches.length) return { success: false, error: 'Không tìm thấy đơn nghỉ.' };

  const status = text_(data.status);
  const currentStatuses = new Set(matches.map(m => text_(m.row[17])));
  const ownerCode = upper_(matches[0].row[1]);

  if (status === STATUS.LEAVE_PENDING_BGH) {
    const department = text_(matches[0].row[4]);
    if (!identity.permissions.includes(PERMISSIONS.LEAVE_ASSIGN) ||
        (!identity.permissions.includes(PERMISSIONS.LEAVE_READ_ALL) &&
         department.toLowerCase() !== text_(identity.department).toLowerCase())) {
      throw new Error('Bạn không có quyền phân công dạy thay cho đơn này.');
    }
    if (!currentStatuses.has(STATUS.LEAVE_PENDING_TTCM) ||
        !Array.isArray(data.periods) || data.periods.length !== matches.length) {
      throw new Error('Trạng thái đơn hoặc dữ liệu dạy thay không còn hợp lệ.');
    }

    const { byCode, byNameMulti } = buildStaffMaps_();
    const byRow = {};
    matches.forEach(m => { byRow[m.index] = m; });
    const useRowIndex = data.periods.every(p => byRow[Number(p.rowIndex)]);

    const plan = data.periods.map((period, i) => {
      let cd = upper_(period.subTeacherCode);
      if (cd) {
        if (!byCode[cd]) throw new Error('Giáo viên dạy thay không có trong sheet Nhân sự.');
      } else {
        const list = byNameMulti[text_(period.subTeacher).toLowerCase()] || [];
        if (list.length !== 1) {
          throw new Error('Không xác định được giáo viên dạy thay (không tồn tại hoặc trùng tên). Vui lòng chọn lại.');
        }
        cd = list[0];
      }
      if (cd === ownerCode) throw new Error('Giáo viên dạy thay không thể là chính giáo viên xin nghỉ.');
      const match = useRowIndex ? byRow[Number(period.rowIndex)] : matches[i];
      return {
        index: match.index,
        row: match.row,
        code: cd,
        name: byCode[cd].name,
        subSubject: text_(period.subSubject || '').slice(0, 50),
        makeup: text_(period.makeupSchedule || 'Chưa dạy bù').slice(0, 200)
      };
    });

    const seen = {};
    plan.forEach(item => {
      const dayKey = dayKeyFromValue_(item.row[8]);
      const periodNum = Number(item.row[11]);
      const slotKey = item.code + '|' + dayKey + '|' + periodNum;
      if (seen[slotKey]) throw new Error('Giáo viên ' + item.name + ' được xếp trùng tiết trong cùng đơn.');
      seen[slotKey] = true;
      if (subTeacherBusyInLeave_(item.code, dayKey, periodNum, ticketId, byNameMulti)) {
        throw new Error('Giáo viên ' + item.name + ' đã được xếp dạy thay tiết này ở đơn khác.');
      }
      const tkbClass = teacherTkbBusy_(item.code, dayNumOfKey_(dayKey), periodNum);
      if (tkbClass) {
        throw new Error('Giáo viên ' + item.name + ' đang có tiết dạy lớp ' + tkbClass + ' vào thời điểm này.');
      }
    });

    plan.forEach(item => {
      sheet.getRange(item.index, 15, 1, 3).setValues([[item.name.slice(0, 100), item.subSubject, item.makeup]]);
      sheet.getRange(item.index, 20).setValue(item.code);
    });
  } else if (status === STATUS.LEAVE_APPROVED) {
    if (!identity.permissions.includes(PERMISSIONS.LEAVE_APPROVE) ||
        !currentStatuses.has(STATUS.LEAVE_PENDING_BGH)) {
      throw new Error('Chỉ BGH mới được duyệt đơn đang chờ phê duyệt.');
    }
  } else {
    throw new Error('Trạng thái duyệt đơn không hợp lệ.');
  }

  matches.forEach(match => {
    sheet.getRange(match.index, 18).setValue(status);
    sheet.getRange(match.index, 19).setValue(new Date());
  });
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã cập nhật trạng thái đơn nghỉ.' };
}

function dayNumOfKey_(key) {
  const m = String(key).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return 0;
  const dow = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay();
  return dow === 0 ? 0 : dow + 1;
}

function teacherTkbBusy_(code, dayNum, periodNum) {
  if (!dayNum || !periodNum) return '';
  const tkb = sheetRows_(SHEETS.TKB);
  if (tkb.length < 2) return '';
  let currentDay = 0;
  for (let i = 1; i < tkb.length; i++) {
    const colA = text_(tkb[i][0]);
    const colB = text_(tkb[i][1]);
    if (colA) {
      const d = colA.replace(/\D/g, '');
      if (d) currentDay = parseInt(d, 10);
    }
    if (currentDay !== dayNum) continue;
    const pNum = parseInt(colB.replace(/\D/g, ''), 10) || 0;
    if (pNum !== periodNum) continue;
    for (let j = 2; j < tkb[0].length; j++) {
      const cell = text_(tkb[i][j]);
      const h = cell.lastIndexOf('-');
      if (h === -1) continue;
      if (upper_(cell.substring(h + 1)) === code) return text_(tkb[0][j]);
    }
  }
  return '';
}

function subTeacherBusyInLeave_(code, key, periodNum, ticketId, byNameMulti) {
  return sheetRows_(SHEETS.LEAVE).slice(1).some(r => {
    if (text_(r[0]) === ticketId) return false;
    if (upper_(r[17]) === 'REJECTED') return false;
    const rowCode = upper_(r[19])
      || ((byNameMulti[text_(r[14]).toLowerCase()] || []).length === 1 ? byNameMulti[text_(r[14]).toLowerCase()][0] : '');
    return rowCode === code && dayKeyFromValue_(r[8]) === key && Number(r[11]) === periodNum;
  });
}

function LayLichDayTheoNgay(teacherCode, dateStr) {
  if (!dateStr) return [];
  const sheetTKB = sheet_(SHEETS.TKB);
  const d = parseApiDate_(dateStr);
  if (!sheetTKB || !d) return [];
  const dayOfWeekNum = d.getDay();
  if (dayOfWeekNum === 0) return [];

  const targetDayNum = dayOfWeekNum + 1;
  const data = sheetTKB.getDataRange().getValues();
  if (data.length < 2) return [];

  const headers = data[0];
  const result = [];
  let currentThu = '';
  for (let i = 1; i < data.length; i++) {
    const colA = text_(data[i][0]);
    const colB = text_(data[i][1]);
    if (colA !== '') currentThu = colA;
    if (parseInt(currentThu, 10) === targetDayNum) {
      const periodNum = parseInt(colB.replace(/\D/g, ''), 10) || 1;
      for (let j = 2; j < headers.length; j++) {
        const className = text_(headers[j]);
        const cellVal = text_(data[i][j]);
        if (!cellVal) continue;
        const lastHyphenIdx = cellVal.lastIndexOf('-');
        if (lastHyphenIdx !== -1) {
          const tCode = cellVal.substring(lastHyphenIdx + 1).trim();
          const subjectName = cellVal.substring(0, lastHyphenIdx).trim();
          if (upper_(tCode) === upper_(teacherCode)) {
            result.push({
              session: periodNum <= 5 ? 'Sáng' : 'Chiều',
              dayOfWeek: 'Thứ ' + targetDayNum,
              leaveDate: dateStr,
              class: className,
              periodTKB: periodNum,
              subject: subjectName,
              lessonName: ''
            });
          }
        }
      }
    }
  }
  result.sort((a, b) => a.periodTKB - b.periodTKB);
  return result;
}

function GoiYDayThayThongMinh(leaveDate, periodTKB, session, targetClass, targetSubject, currentTicketId) {
  try {
    const sheetTKB = sheet_(SHEETS.TKB);
    const staffSheet = sheet_(SHEETS.STAFF) || sheet_('staff');
    if (!sheetTKB || !staffSheet) return { group1: [], group2: [], busySubList: [] };

    const normalizeDateStr = dVal => {
      const parsed = parseApiDate_(dVal);
      return parsed ? Utilities.formatDate(parsed, 'GMT+7', 'dd/MM/yyyy') : text_(dVal);
    };
    const targetDateNorm = normalizeDateStr(leaveDate);
    const targetSessionNorm = (text_(session) || 'Sáng').toLowerCase();
    const targetPeriodNum = Number(periodTKB) || 1;
    const currentTicketNorm = upper_(currentTicketId);

    const staffData = staffSheet.getDataRange().getValues();
    const staffMap = {}, staffList = [];
    for (let i = 1; i < staffData.length; i++) {
      const code = text_(staffData[i][0]);
      const name = text_(staffData[i][1]);
      const subject = text_(staffData[i][3]);
      if (!name || upper_(code) === 'MÃ GV' || upper_(name).includes('HỌ VÀ TÊN')) continue;
      const info = { name, code, subject };
      staffList.push(info);
      staffMap[name.toLowerCase()] = info;
      if (code) staffMap[code.toLowerCase()] = info;
    }

    const leaveRequestsSheet = sheet_(SHEETS.LEAVE) || sheet_('leaveRequests');
    const subCounts = {};
    staffList.forEach(s => { subCounts[s.name] = 0; });
    const busyByLichNghi = {};

    if (leaveRequestsSheet && leaveRequestsSheet.getLastRow() > 1) {
      const leaveData = leaveRequestsSheet.getDataRange().getValues();
      for (let i = 1; i < leaveData.length; i++) {
        const rowTicketId = upper_(leaveData[i][0]);
        const reqTeacherCode = text_(leaveData[i][1]).toLowerCase();
        const reqTeacherName = text_(leaveData[i][2]);
        const rowDateNorm = normalizeDateStr(leaveData[i][8]);
        const rowSessionNorm = (text_(leaveData[i][9]) || 'Sáng').toLowerCase();
        const rowClass = text_(leaveData[i][10]);
        const rowPeriodNum = Number(leaveData[i][11]) || 0;
        const subTeacher = text_(leaveData[i][14]);
        const rowStatus = upper_(leaveData[i][17]);
        if (['REJECTED', 'CANCELLED', 'ĐÃ HỦY'].includes(rowStatus)) continue;

        if (subTeacher && staffMap[subTeacher.toLowerCase()]) {
          const canonicalSubName = staffMap[subTeacher.toLowerCase()].name;
          subCounts[canonicalSubName] = (subCounts[canonicalSubName] || 0) + 1;
        }

        const isSameSlot = rowDateNorm === targetDateNorm &&
          rowPeriodNum === targetPeriodNum && rowSessionNorm === targetSessionNorm;

        if (isSameSlot) {
          if (reqTeacherName && staffMap[reqTeacherName.toLowerCase()]) {
            busyByLichNghi[staffMap[reqTeacherName.toLowerCase()].name.toLowerCase()] =
              'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          } else if (reqTeacherCode && staffMap[reqTeacherCode]) {
            busyByLichNghi[staffMap[reqTeacherCode].name.toLowerCase()] =
              'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          }

          const isCurrentEditingSlot = currentTicketNorm && rowTicketId === currentTicketNorm &&
            rowClass.toLowerCase() === text_(targetClass).toLowerCase();

          if (subTeacher && !isCurrentEditingSlot) {
            const subKey = staffMap[subTeacher.toLowerCase()]
              ? staffMap[subTeacher.toLowerCase()].name.toLowerCase()
              : subTeacher.toLowerCase();
            busyByLichNghi[subKey] = 'Đã xếp dạy thay Lớp ' + rowClass + ' (Đơn ' + rowTicketId + ')';
          }
        }
      }
    }

    const d = parseApiDate_(leaveDate);
    if (!d || d.getDay() === 0) return { group1: [], group2: [], busySubList: [] };
    const targetDayNum = d.getDay() + 1;

    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];
    const cleanTargetClass = normalizeClassKey_(targetClass);

    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassKey_(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }
    if (classColIndex === -1) return { group1: [], group2: [], busySubList: [] };

    const teachersTeachingThisClass = new Set();
    for (let i = 1; i < tkbData.length; i++) {
      const cellVal = text_(tkbData[i][classColIndex]);
      if (cellVal) {
        const lastHyphen = cellVal.lastIndexOf('-');
        const tCode = (lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1) : cellVal).trim().toLowerCase();
        if (staffMap[tCode]) teachersTeachingThisClass.add(staffMap[tCode].name);
      }
    }

    const busyOnTKB = new Set();
    let currentThu = 0;
    for (let i = 1; i < tkbData.length; i++) {
      const colA = text_(tkbData[i][0]);
      const colB = text_(tkbData[i][1]);
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        if (matchThu) currentThu = parseInt(matchThu, 10);
      }
      if (currentThu === targetDayNum) {
        const pNum = parseInt(colB.replace(/\D/g, ''), 10) || 0;
        const rowSession = pNum <= 5 ? 'sáng' : 'chiều';
        const normalizedPNum = pNum > 5 ? pNum - 5 : pNum;
        const isMatchingPeriod = (pNum === targetPeriodNum && (targetPeriodNum > 5 || rowSession === targetSessionNorm)) ||
          (targetSessionNorm === 'chiều' && pNum === (targetPeriodNum + 5)) ||
          (rowSession === targetSessionNorm && normalizedPNum === targetPeriodNum);
        if (isMatchingPeriod) {
          for (let j = 2; j < tkbHeaders.length; j++) {
            const cellVal = text_(tkbData[i][j]);
            if (cellVal) {
              const lastHyphen = cellVal.lastIndexOf('-');
              const tCode = (lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1) : cellVal).trim().toLowerCase();
              if (staffMap[tCode]) busyOnTKB.add(staffMap[tCode].name.toLowerCase());
            }
          }
        }
      }
    }

    const group1_ClassFree = [], group2_SubjectFree = [], busySubList = [];
    const cleanTargetSubject = normalizeSubjectKey_(targetSubject);
    staffList.forEach(s => {
      const nameKey = s.name.toLowerCase();
      const isFreeOnTKB = !busyOnTKB.has(nameKey);
      const lichNghiBusyReason = busyByLichNghi[nameKey];
      const isSameSubject = !!(cleanTargetSubject && normalizeSubjectKey_(s.subject) === cleanTargetSubject);
      const isTeachingTargetClass = teachersTeachingThisClass.has(s.name);
      if (isFreeOnTKB && !lichNghiBusyReason) {
        const candidate = { name: s.name, subject: s.subject, subCount: subCounts[s.name] || 0, status: 'FREE' };
        if (isTeachingTargetClass) group1_ClassFree.push(candidate);
        else if (isSameSubject) group2_SubjectFree.push(candidate);
      } else if (isFreeOnTKB && lichNghiBusyReason && (isTeachingTargetClass || isSameSubject)) {
        busySubList.push({
          name: s.name, subject: s.subject,
          subCount: subCounts[s.name] || 0, status: 'BUSY_LICHNGHI',
          busyReason: lichNghiBusyReason
        });
      }
    });

    const sortBySubCount = (a, b) => a.subCount - b.subCount;
    group1_ClassFree.sort(sortBySubCount);
    group2_SubjectFree.sort(sortBySubCount);
    return { group1: group1_ClassFree, group2: group2_SubjectFree, busySubList: busySubList };
  } catch (err) {
    Logger.log('Lỗi trong GoiYDayThayThongMinh: ' + err.message);
    return { group1: [], group2: [], busySubList: [] };
  }
}

function GoiYDayBu(teacherACode, teacherBName, leaveDate, targetClass, targetSubject) {
  try {
    const sheetTKB = sheet_(SHEETS.TKB);
    const staffSheet = sheet_(SHEETS.STAFF) || sheet_('staff');
    if (!sheetTKB || !staffSheet) return 'Chưa dạy bù';

    const staffData = staffSheet.getDataRange().getValues();
    let teacherBCode = '', teacherBSubject = '', teacherASubject = '';
    for (let i = 1; i < staffData.length; i++) {
      const code = text_(staffData[i][0]);
      const name = text_(staffData[i][1]);
      const subj = text_(staffData[i][3]);
      if (name.toLowerCase() === text_(teacherBName).toLowerCase()) {
        teacherBCode = code;
        teacherBSubject = subj;
      }
      if (upper_(code) === upper_(teacherACode)) {
        teacherASubject = subj;
      }
    }
    if (!teacherBCode) return 'Chưa dạy bù';

    const cleanTargetSub = normalizeSubjectKey_(targetSubject || teacherASubject || teacherBSubject);
    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];
    const cleanTargetClass = normalizeClassKey_(targetClass);
    const targetGradeMatch = cleanTargetClass.match(/^\d+/);
    const targetGrade = targetGradeMatch ? targetGradeMatch[0] : '';

    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassKey_(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }

    let currentThu = '';
    const scheduleB_SameClass = [], scheduleB_SameSubject = [], scheduleA_busy = {};
    for (let i = 1; i < tkbData.length; i++) {
      const colA = text_(tkbData[i][0]);
      const colB = text_(tkbData[i][1]);
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        currentThu = matchThu ? matchThu : colA;
      }
      const periodNum = parseInt(colB.replace(/\D/g, ''), 10) || 0;
      if (!currentThu || !periodNum) continue;

      for (let j = 2; j < tkbHeaders.length; j++) {
        const cellVal = text_(tkbData[i][j]);
        if (!cellVal) continue;
        const lastHyphen = cellVal.lastIndexOf('-');
        if (lastHyphen === -1) continue;
        const cellSubject = cellVal.substring(0, lastHyphen).trim();
        const tCode = cellVal.substring(lastHyphen + 1).trim();
        const classNameHeader = text_(tkbHeaders[j]);

        if (upper_(tCode) === upper_(teacherACode)) {
          scheduleA_busy[currentThu + '_' + periodNum] = true;
        }
        if (upper_(tCode) === upper_(teacherBCode)) {
          if (j === classColIndex) {
            scheduleB_SameClass.push({ thu: currentThu, tiet: periodNum, lop: classNameHeader, mon: cellSubject });
          } else {
            const isSameSub = !cleanTargetSub || (normalizeSubjectKey_(cellSubject) === cleanTargetSub);
            if (isSameSub) {
              const clsNorm = normalizeClassKey_(classNameHeader);
              const isSameGrade = targetGrade && clsNorm.indexOf(targetGrade) === 0;
              scheduleB_SameSubject.push({
                thu: currentThu, tiet: periodNum, lop: classNameHeader, mon: cellSubject,
                sameGrade: isSameGrade ? 1 : 0
              });
            }
          }
        }
      }
    }

    for (const slot1 of scheduleB_SameClass) {
      if (!scheduleA_busy[slot1.thu + '_' + slot1.tiet]) {
        const thuDisp1 = /^\d+$/.test(String(slot1.thu)) ? ('Thứ ' + slot1.thu) : slot1.thu;
        return thuDisp1 + ' (Tiết ' + slot1.tiet + ', Lớp ' + slot1.lop + ')';
      }
    }

    scheduleB_SameSubject.sort((a, b) => {
      if (b.sameGrade !== a.sameGrade) return b.sameGrade - a.sameGrade;
      return (parseInt(a.thu, 10) || 0) - (parseInt(b.thu, 10) || 0) || (a.tiet - b.tiet);
    });

    for (const slot2 of scheduleB_SameSubject) {
      if (!scheduleA_busy[slot2.thu + '_' + slot2.tiet]) {
        const thuDisp2 = /^\d+$/.test(String(slot2.thu)) ? ('Thứ ' + slot2.thu) : slot2.thu;
        return thuDisp2 + ' (Tiết ' + slot2.tiet + ', Lớp ' + slot2.lop + ' - Môn ' + slot2.mon + ')';
      }
    }
    return 'Chưa tìm thấy tiết phù hợp';
  } catch (err) {
    Logger.log('Lỗi GoiYDayBu: ' + err.message);
    return 'Chưa dạy bù';
  }
}


// ===================== 09_Student.gs =====================
// Cột HS: [0]Mã HS, [1]Lớp, [2]Họ tên
function getStudents_(identity) {
  const isAll = identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL);
  const homeroom = text_(identity.homeroom).toLowerCase();
  if (!isAll && !homeroom) return [];
  return sheetRows_(SHEETS.STUDENTS).slice(1)
    .filter(row => row[0] && (isAll || text_(row[1]).toLowerCase() === homeroom))
    .map(row => ({ maHS: text_(row[0]), lop: text_(row[1]), hoTen: text_(row[2]) }));
}

// Sheet dataHS: [0]Mã HS, [1]Ngày, [2]Lớp, [3]Họ tên, [4..]cột các lỗi (1 = có vi phạm)
function getStudentViolations_(identity, filters) {
  const sheet = sheet_(SHEETS.VIOLATIONS);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, data: [], excluded: 0 };

  const isBgh = identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL) || identity.role === 'BGH';
  const homeroom = text_(identity.homeroom).toLowerCase();
  const requestedClass = text_(filters.className || filters.lop).toLowerCase();
  const code = text_(filters.maHS).toLowerCase();
  const name = text_(filters.hoTen).toLowerCase();

  const fromRaw = text_(filters.fromDate), toRaw = text_(filters.toDate);
  const fromKey = dayKeyFromValue_(fromRaw);
  const toKey = dayKeyFromValue_(toRaw);
  if (fromRaw && !fromKey) return { success: false, error: 'Ngày bắt đầu không hợp lệ.' };
  if (toRaw && !toKey) return { success: false, error: 'Ngày kết thúc không hợp lệ.' };
  if (fromKey && toKey && fromKey > toKey) {
    return { success: false, error: 'Từ ngày không được lớn hơn đến ngày.' };
  }

  if (!isBgh && !homeroom) return { success: true, data: [], excluded: 0 };
  if (!isBgh && requestedClass && requestedClass !== homeroom) {
    throw new Error('Bạn chỉ được tra cứu lớp chủ nhiệm.');
  }

  const values = sheet.getDataRange().getValues();
  const typeCols = values[0].slice(4);
  const hasDateFilter = !!(fromKey || toKey);
  const data = [];
  let excluded = 0;

  values.slice(1).forEach((row, index) => {
    const maHS = text_(row[0]);
    const student = text_(row[3]);
    const cls = text_(row[2]);
    if (!maHS || !student) return;
    if (!isBgh && cls.toLowerCase() !== homeroom) return;
    if (requestedClass && cls.toLowerCase() !== requestedClass) return;
    if (code && !maHS.toLowerCase().includes(code)) return;
    if (name && !student.toLowerCase().includes(name)) return;

    const key = dayKeyFromValue_(row[1]);
    if (hasDateFilter && !key) { excluded++; return; }
    if (fromKey && key < fromKey) return;
    if (toKey && key > toKey) return;

    const errors = typeCols
      .map((label, j) => (text_(label) && Number(row[j + 4]) > 0 ? text_(label) : ''))
      .filter(Boolean);
    const displayDate = key ? dayKeyToDisplay_(key) : text_(row[1]);
    data.push({
      rowIndex: index + 2, maHS: maHS, date: displayDate, dayKey: key,
      class: cls, student: student, errors: errors,
      ngay: displayDate, lop: cls, hoTen: student
    });
  });

  data.sort((a, b) => (a.dayKey < b.dayKey ? 1 : a.dayKey > b.dayKey ? -1 : 0));
  return { success: true, data: data, excluded: excluded };
}

function saveViolation_(identity, data) {
  const targetSheet = sheet_(SHEETS.VIOLATIONS);
  if (!sheet_(SHEETS.STUDENTS) || !targetSheet) return { success: false, error: 'Thiếu sheet HS hoặc dataHS.' };

  const code = text_(data.maHS);
  const student = sheetRows_(SHEETS.STUDENTS).slice(1).find(row => text_(row[0]) === code);
  if (!student) return { success: false, error: 'Không tìm thấy học sinh trong sheet HS.' };

  const className = text_(student[1]);
  const canWriteAll = identity.permissions.includes(PERMISSIONS.STUDENT_WRITE_ALL);
  const homeroom = text_(identity.homeroom).toLowerCase();
  if (!canWriteAll && (!homeroom || className.toLowerCase() !== homeroom)) {
    throw new Error('Bạn chỉ được ghi nhận học sinh thuộc lớp chủ nhiệm.');
  }

  const typeCols = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0].slice(4);
  const validTypes = typeCols.map(text_).filter(Boolean);
  const selected = Array.isArray(data.selectedErrors) ? data.selectedErrors.map(text_).filter(Boolean) : [];
  if (!selected.length || selected.some(e => !validTypes.includes(e))) {
    return { success: false, error: 'Danh sách lỗi vi phạm không hợp lệ theo tiêu đề sheet dataHS.' };
  }

  const key = dayKeyFromValue_(data.ngay);
  if (!key) return { success: false, error: 'Ngày vi phạm không hợp lệ.' };
  if (key > dayKeyFromValue_(new Date())) {
    return { success: false, error: 'Ngày vi phạm không được ở tương lai.' };
  }

  const wanted = validTypes.filter(t => selected.includes(t)).join('|');
  const existing = targetSheet.getDataRange().getValues().slice(1);
  const duplicate = existing.some(r => {
    if (text_(r[0]) !== code || dayKeyFromValue_(r[1]) !== key) return false;
    const errs = typeCols
      .map((label, j) => (text_(label) && Number(r[j + 4]) > 0 ? text_(label) : ''))
      .filter(Boolean);
    return errs.join('|') === wanted;
  });
  if (duplicate) {
    return { success: false, error: 'Vi phạm này đã được ghi nhận cho học sinh vào ngày đó.' };
  }

  const row = [code, zonedMidnightFromKey_(key), className, text_(student[2])];
  typeCols.forEach(label => {
    const l = text_(label);
    row.push(l && selected.includes(l) ? 1 : '');
  });
  targetSheet.appendRow(row);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã lưu ghi nhận vi phạm.' };
}

// Sheet NeNep: [0]Ngày, [1]Mã HS, [2]Lớp, [3]Họ tên, [4]Nội dung, [5]Điểm, [6]Người ghi nhận
function getDiscipline_(identity) {
  const isAll = identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL);
  const homeroom = text_(identity.homeroom).toLowerCase();
  if (!isAll && !homeroom) return [];
  return sheetRows_(SHEETS.DISCIPLINE).slice(1)
    .filter(row => row[1] && (isAll || text_(row[2]).toLowerCase() === homeroom))
    .map(row => ({
      date: formatSheetDate_(row[0]), studentCode: text_(row[1]), class: text_(row[2]),
      student: text_(row[3]), content: text_(row[4]), points: Number(row[5]) || 0,
      recorder: text_(row[6])
    }));
}

function saveDiscipline_(identity, data) {
  const className = text_(data.class);
  const studentName = text_(data.student);
  const canWriteAll = identity.permissions.includes(PERMISSIONS.STUDENT_WRITE_ALL);
  const homeroom = text_(identity.homeroom).toLowerCase();
  if (!canWriteAll && (!homeroom || className.toLowerCase() !== homeroom)) {
    throw new Error('Bạn chỉ được ghi nhận học sinh thuộc lớp chủ nhiệm.');
  }

  const students = sheetRows_(SHEETS.STUDENTS).slice(1).filter(row =>
    text_(row[1]).toLowerCase() === className.toLowerCase() &&
    text_(row[2]).toLowerCase() === studentName.toLowerCase());
  if (students.length !== 1) {
    return { success: false, error: 'Không tìm thấy duy nhất một học sinh phù hợp trong sheet HS.' };
  }

  const content = sanitizeText_(data.content, 1000);
  const points = Number(data.points);
  if (!content || !Number.isFinite(points) || Math.abs(points) > 100) {
    return { success: false, error: 'Nội dung hoặc điểm nề nếp chưa hợp lệ.' };
  }

  const sh = getSheetOrCreate_(SHEETS.DISCIPLINE, ['Ngày', 'Mã HS', 'Lớp', 'Họ tên', 'Nội dung', 'Điểm', 'Người ghi nhận']);
  sh.appendRow([new Date(), text_(students[0][0]), className, studentName, content, points, identity.name]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã lưu ghi nhận nề nếp.' };
}


// ===================== 10_Plan.gs =====================
function getPlanFolder_(folderName) {
  return getOrCreateFolderBesideSheet_(folderName);
}

function getActionPlan_() {
  const sh = sheet_(SHEETS.PLAN);
  const rows = sh && sh.getLastRow() > 1 ? sh.getDataRange().getValues().slice(1) : [];
  const plans = rows.filter(row => row[0]).map(row => {
    const id = text_(row[0]);
    const type = text_(row[1]);
    let periodNum = Number(row[2]) || 0;
    const rawTitle = text_(row[3]);
    if (!periodNum && rawTitle) {
      const m = rawTitle.match(/\d+/);
      if (m) periodNum = Number(m[0]);
    }
    const periodLabel = type === 'month'
      ? (periodNum ? 'Tháng ' + periodNum : rawTitle)
      : (periodNum ? 'Tuần ' + periodNum : rawTitle);
    return {
      id: id, type: type, periodNum: periodNum, weekNum: periodNum,
      periodLabel: periodLabel, title: rawTitle || periodLabel,
      fileName: text_(row[4]), hasFile: Boolean(row[5]),
      updatedAt: row[6] ? formatSheetDateTime_(row[6]) : '--'
    };
  });
  return {
    success: true,
    months: plans.filter(p => p.type === 'month'),
    weeks: plans.filter(p => p.type === 'week')
  };
}

function uploadActionPlan_(data) {
  const type = text_(data.type);
  let id = upper_(data.id);
  const periodNum = Number(data.periodNum) || 0;
  const planTitle = sanitizeText_(data.title, 200);
  const fileName = text_(data.fileName);

  if (id && !/^[MW]-\d{1,4}$/i.test(id)) {
    return { success: false, error: 'Mã kế hoạch không hợp lệ.' };
  }

  const base64 = text_(data.fileData).split(',').pop();
  const maxBase64Length = Math.ceil(CONFIG.MAX_FILE_BYTES / 3) * 4;
  if (!['month', 'week'].includes(type) || !fileName.toLowerCase().endsWith('.pdf') ||
      !base64 || base64.length > maxBase64Length) {
    return { success: false, error: 'Chỉ nhận tệp PDF hợp lệ dưới 10 MB.' };
  }
  if (!periodNum || !planTitle) {
    return { success: false, error: 'Vui lòng nhập đầy đủ Tháng/Tuần và Tên kế hoạch.' };
  }

  const sh = sheet_(SHEETS.PLAN);
  if (!sh) return { success: false, error: 'Thiếu sheet KeHoach.' };

  const bytes = Utilities.base64Decode(base64);
  if (bytes.length < 5 || bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46) {
    return { success: false, error: 'Nội dung tải lên không phải định dạng PDF chuẩn.' };
  }
  const tail = Utilities.newBlob(bytes.slice(Math.max(0, bytes.length - 4096))).getDataAsString();
  if (tail.indexOf('%%EOF') === -1) {
    return { success: false, error: 'Tệp PDF bị hỏng hoặc không đầy đủ (thiếu phần kết thúc).' };
  }

  const folderName = type === 'month' ? CONFIG.PLAN_MONTH_FOLDER : CONFIG.PLAN_WEEK_FOLDER;
  const safeName = safeFileName_(fileName, 120);
  const file = getPlanFolder_(folderName).createFile(Utilities.newBlob(bytes, 'application/pdf', safeName));

  const rows = sh.getDataRange().getValues();
  let index = -1;
  if (id) {
    index = rows.findIndex((row, rowIndex) => rowIndex > 0 && text_(row[0]) === id && text_(row[1]) === type);
  }

  const now = new Date();
  if (index < 1) {
    if (!id) {
      const prefix = type === 'month' ? 'M-' : 'W-';
      let maxNum = 0;
      rows.slice(1).forEach(r => {
        const rId = upper_(r[0]);
        if (rId.startsWith(prefix)) {
          const n = parseInt(rId.replace(/\D/g, ''), 10);
          if (n > maxNum) maxNum = n;
        }
      });
      id = prefix + (type === 'week' ? String(maxNum + 1).padStart(2, '0') : String(maxNum + 1));
    }
    sh.appendRow([id, type, periodNum, planTitle, safeName, file.getId(), now]);
  } else {
    const previousId = text_(rows[index][5]);
    sh.getRange(index + 1, 3, 1, 5).setValues([[periodNum, planTitle, safeName, file.getId(), now]]);
    if (previousId) {
      try { DriveApp.getFileById(previousId).setTrashed(true); } catch (e) {}
    }
  }

  SpreadsheetApp.flush();
  return {
    success: true,
    item: {
      id: id, type: type, periodNum: periodNum, weekNum: periodNum,
      periodLabel: type === 'month' ? 'Tháng ' + periodNum : 'Tuần ' + periodNum,
      title: planTitle, fileName: safeName, hasFile: true,
      updatedAt: formatSheetDateTime_(now)
    },
    message: 'Đã lưu tệp vào thư mục "' + folderName + '" thành công.'
  };
}

function getActionPlanFile_(data) {
  const type = text_(data.type);
  const id = text_(data.id);
  const sh = sheet_(SHEETS.PLAN);
  if (!sh || sh.getLastRow() < 2) throw new Error('Không tìm thấy dữ liệu trong sheet KeHoach.');

  const targetRow = sh.getDataRange().getValues().slice(1)
    .find(r => text_(r[0]) === id && (!type || text_(r[1]) === type));
  if (!targetRow || !text_(targetRow[5])) {
    throw new Error('Kế hoạch này chưa có tệp đính kèm trên Google Drive.');
  }

  const file = DriveApp.getFileById(text_(targetRow[5]));
  const blob = file.getBlob();
  return {
    success: true,
    fileName: text_(targetRow[4]) || file.getName(),
    fileData: Utilities.base64Encode(blob.getBytes())
  };
}


// ===================== 11_InitialData.gs =====================
// ---------- Đồng bộ theo nhóm dữ liệu (delta sync) ----------
// Nhóm dữ liệu client có thể tải lại riêng. Phải khớp với SYNC_KEYS bên client.
const SYNC_DOMAINS_ = ['kpi', 'staff', 'students', 'violations', 'discipline', 'leave', 'plan'];

// Thao tác ghi nào làm nhóm nào thay đổi. Mặc định (không biết) = đổi tất cả, an toàn.
function changedDomainsFor_(action) {
  switch (action) {
    case 'registerTask': case 'registerKPI': case 'gradeTask': case 'gradeKPI':
    case 'submitProof': case 'submitEvidence': case 'assignTask': case 'bulkAssignTask':
    case 'createTask': case 'addNewTask': case 'updateTask': case 'deleteTask':
      return ['kpi'];
    case 'saveViolation': return ['violations'];
    case 'saveDiscipline': return ['discipline'];
    case 'createLeaveRequest': case 'updateLeaveStatus': return ['leave'];
    case 'uploadActionPlan': return ['plan'];
    default: return SYNC_DOMAINS_.slice();
  }
}

// Trả về nhóm đã đổi kể từ phiên bản `since`. Đọc đuôi AuditLog; nếu thiếu bản ghi
// (audit lỗi, log quá cũ, dòng cũ không có cột Domains) thì trả về "đổi tất cả".
function getChanges_(identity, sinceRaw) {
  const current = getGlobalVersion_();
  const hasSince = !(sinceRaw === null || sinceRaw === undefined || sinceRaw === '');
  const since = hasSince ? num_(sinceRaw) : -1;
  if (since < 0 || since > current) {
    return { success: true, version: current, domains: SYNC_DOMAINS_.slice(), full: true };
  }
  if (since === current) return { success: true, version: current, domains: [] };

  const sh = getSystemSS_().getSheetByName(SHEETS.AUDIT);
  const last = sh ? sh.getLastRow() : 1;
  const TAIL = 500;
  const first = Math.max(2, last - TAIL + 1);
  const rows = (sh && last >= first)
    ? sh.getRange(first, 1, last - first + 1, AUDIT_HEADERS_.length).getValues()
    : [];

  const seen = {}, changed = {};
  let full = false;
  for (let i = rows.length - 1; i >= 0; i--) {
    const v = num_(rows[i][10]);
    if (v <= since) break;
    seen[v] = true;
    const doms = text_(rows[i][11]);
    if (!doms) { full = true; continue; }
    doms.split(',').forEach(d => { if (text_(d)) changed[text_(d)] = true; });
  }
  for (let k = since + 1; k <= current && !full; k++) {
    if (!seen[k]) full = true;
  }
  if (full) return { success: true, version: current, domains: SYNC_DOMAINS_.slice(), full: true };
  return { success: true, version: current, domains: Object.keys(changed).filter(d => SYNC_DOMAINS_.indexOf(d) !== -1) };
}

function buildKpiPayload_(identity) {
  const ss = getSS_();
  const sheetKho = kpiWarehouseSheet_();
  const sheetData = ss.getSheetByName(SHEETS.KPI_DATA);
  const rawData = sheetData ? sheetData.getDataRange().getValues() : [];

  // Số lượt đăng ký thật của từng nhiệm vụ. "Còn việc / Hết việc" được tính lại từ đây,
  // không phụ thuộc cột trạng thái trong Kho KPI (cột này có thể lệch do sửa tay hoặc ghi dở).
  const regCount = {};
  rawData.forEach((row, i) => {
    if (i === 0) return;
    const key = upper_(row[0]);
    if (key) regCount[key] = (regCount[key] || 0) + 1;
  });

  const tasks = [];
  if (sheetKho) {
    sheetKho.getDataRange().getValues().slice(1).forEach(row => {
      const id = text_(row[0]);
      if (id && !upper_(id).includes('MÃ VIỆC') && !upper_(id).includes('BẢNG')) {
        const quota = Number(row[5]) || 0;
        const registered = regCount[upper_(id)] || 0;
        tasks.push({
          id: id,
          title: text_(row[1]),
          desc: text_(row[2]),
          score: Number(row[3]) || 0,
          deadline: formatSheetDate_(row[4]),
          quota: quota,
          registered: registered,
          status: (quota > 0 && registered >= quota) ? STATUS.KPI_FULL : STATUS.KPI_TODO,
          creatorName: text_(row[7]) || 'Ban Giám Hiệu'
        });
      }
    });
  }

  const registrations = [];
  if (sheetData) {
    const canReadAllKpi = !identity || identity.permissions.includes(PERMISSIONS.KPI_READ_ALL);
    const myCode = identity ? upper_(identity.code) : '';
    rawData.forEach((row, i) => {
      if (i === 0) return;
      if (row[0] && row[1] && (canReadAllKpi || upper_(row[1]) === myCode)) {
        registrations.push({
          rowIndex: i + 1,
          taskId: text_(row[0]),
          teacherCode: text_(row[1]),
          teacherName: text_(row[2]),
          level: text_(row[3]) || STATUS.KPI_DOING,
          baseScore: Number(row[4]) || 0,
          finalScore: (row[5] !== '' && row[5] !== null && row[5] !== undefined) ? Number(row[5]) : null,
          evidence: text_(row[6])
        });
      }
    });
  }
  return { tasks: tasks, registrations: registrations };
}

function buildStaffPayload_(identity) {
  const sheetNS = getSS_().getSheetByName(SHEETS.STAFF);
  const staff = [];
  if (sheetNS) {
    const isBgh = identity.permissions.includes(PERMISSIONS.KPI_READ_ALL);
    sheetNS.getDataRange().getValues().slice(2).forEach(row => {
      if (!row[0]) return;
      const code = text_(row[0]);
      const pos = text_(row[5]);
      const isBghStaff = isBghPosition_(pos);
      staff.push({
        code: code,
        name: text_(row[1]),
        email: isBgh ? text_(row[2]).toLowerCase() : '',
        subject: text_(row[3]),
        group: text_(row[4]),
        department: text_(row[4]),
        role: isBghStaff ? 'BGH' : (pos || 'GV'),
        position: pos,
        isTTCM: isTtcmPosition_(pos),
        homeroom: (isBgh || code === identity.code) ? text_(row[6]) : ''
      });
    });
  }
  return staff;
}

function buildViolationTypesPayload_() {
  const violationHeader = (sheetRows_(SHEETS.VIOLATIONS)[0]) || [];
  return violationHeader.slice(4).filter(Boolean).map(text_);
}

// Trả về phần dữ liệu của các nhóm được yêu cầu. Đọc version TRƯỚC khi đọc dữ liệu,
// nên dữ liệu trả về luôn mới bằng hoặc mới hơn version đó.
function getDomains_(identity, domainsRaw) {
  const version = getGlobalVersion_();
  const list = (Array.isArray(domainsRaw) ? domainsRaw : []).filter(d => SYNC_DOMAINS_.indexOf(d) !== -1);
  const payload = {
    success: true,
    version: version,
    user: identity,
    permissions: identity.permissions,
    domains: list
  };
  list.forEach(d => {
    if (d === 'kpi') Object.assign(payload, buildKpiPayload_(identity));
    else if (d === 'staff') payload.staff = buildStaffPayload_(identity);
    else if (d === 'students') payload.students = getStudents_(identity);
    else if (d === 'violations') payload.violationTypes = buildViolationTypesPayload_();
    else if (d === 'discipline') payload.disciplines = getDiscipline_(identity);
    else if (d === 'leave') payload.leaveRequests = getLeaveRequests_(identity);
    else if (d === 'plan') {
      const plans = getActionPlan_();
      payload.monthPlans = plans.months;
      payload.weekPlans = plans.weeks;
    }
  });
  return payload;
}

function getInitialData(identity) {
  const data = getDomains_(identity, SYNC_DOMAINS_);
  delete data.success;
  delete data.domains;
  data.success = true;
  return data;
}

// Trigger cài đặt: bắt việc sửa tay trong Google Sheets để client biết mà tải lại.
// Thay đổi do chính script ghi KHÔNG kích hoạt trigger này.
const MANUAL_EDIT_DOMAIN_ = {
  'nhân sự': 'staff', 'hs': 'students', 'datahs': 'violations', 'nenep': 'discipline',
  'kho kpi': 'kpi', 'data': 'kpi', 'lichnghi': 'leave', 'kehoach': 'plan'
};
function onManualEdit(e) {
  try {
    const name = e && e.range ? e.range.getSheet().getName().toLowerCase() : '';
    const domain = MANUAL_EDIT_DOMAIN_[name];
    if (!domain) return;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return;
    try {
      const version = bumpGlobalVersion_();
      const who = (e.user && e.user.email) ? e.user.email : 'manual';
      appendAudit_({ email: who, code: '', name: 'Sửa trực tiếp' }, 'manualEdit',
        e.range.getSheet().getName(), e.range.getA1Notation(), null, null, '', version, domain);
    } finally { lock.releaseLock(); }
  } catch (err) { console.error('onManualEdit: ' + err.message); }
}

function getInitialData_(identity, clientVersion) {
  const currentVersion = getGlobalVersion_();
  if (clientVersion !== undefined && clientVersion !== null && clientVersion !== '' &&
      Number(clientVersion) === currentVersion) {
    return { success: true, notModified: true, version: currentVersion };
  }
  const data = getInitialData(identity);
  data.version = currentVersion;
  return data;
}


// ===================== 12_Maintenance.gs =====================
function isWriteMaintenance_() {
  return text_(getMetaValue_(META_MAINT_KEY, 'false')) === 'true';
}

function setWriteMaintenance_(on) {
  setMetaValue_(META_MAINT_KEY, on ? 'true' : 'false');
}

function scheduledMaintenanceWindow() {
  if (!CONFIG.MAINTENANCE_ENABLED) {
    backupDaily_();
    return;
  }
  setWriteMaintenance_(true);
  try {
    Utilities.sleep(60 * 1000);
    backupDaily_();
  } finally {
    setWriteMaintenance_(false);
  }
}


// ===================== 13_Setup.gs =====================
function setupAll() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SPREADSHEET_ID')) {
    props.setProperty('SPREADSHEET_ID', '1qJyIXs80N_ds-lqsKoWYLgY63l86vnPZp7UX1-6Hg54');
  }
  if (!props.getProperty('CLIENT_ID')) {
    throw new Error('Chưa cấu hình CLIENT_ID. Vào Project Settings > Script Properties để thêm CLIENT_ID (cùng giá trị dùng khi build frontend).');
  }
  if (!props.getProperty('SYSTEM_SPREADSHEET_ID')) {
    throw new Error('Chưa cấu hình SYSTEM_SPREADSHEET_ID. Tạo một file Google Sheets trống (chỉ backend dùng), rồi dán ID vào Script Properties.');
  }
  ensureSheet_(SHEETS.META, ['Key', 'Value']);
  systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);
  ensureSessionSheet_();
  installTriggers();
  Logger.log('✅ Setup xong. CLIENT_ID = ' + props.getProperty('CLIENT_ID'));
}

function ensureSheet_(name, headers) {
  return getSheetOrCreate_(name, headers);
}

function installTriggers() {
  const managed = ['backupDaily_', 'scheduledMaintenanceWindow', 'cleanupExpiredSessions_', 'onManualEdit'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (managed.includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('backupDaily_').timeBased().atHour(0).nearMinute(5).everyDays(1).create();
  if (CONFIG.MAINTENANCE_ENABLED) {
    ScriptApp.newTrigger('scheduledMaintenanceWindow').timeBased().atHour(0).nearMinute(0).everyDays(1).create();
  }
  ScriptApp.newTrigger('cleanupExpiredSessions_').timeBased().atHour(2).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('onManualEdit').forSpreadsheet(CONFIG.SPREADSHEET_ID).onEdit().create();

  Logger.log('✅ Triggers đã được cài.');
}

function testBackupNow() {
  backupDaily_();
  Logger.log('✅ Backup test xong.');
}

function testAuditNow() {
  appendAudit_({ email: 'test@x', code: 'TEST', name: 'Test' }, 'test', 'SheetX', 'key1', null, { ok: true }, 'req-test', 0);
  Logger.log('✅ Test audit xong. Xem sheet AuditLog.');
}


// ===================== 13b_Demo.gs =====================
// Tạo file sandbox cho tài khoản demo và nạp dữ liệu mẫu. Chạy thủ công trong Apps Script.
// Chạy lại = đặt lại toàn bộ dữ liệu demo về mẫu ban đầu (không ảnh hưởng dữ liệu thật).
// Trước khi chạy, thêm vào Script Properties: DEMO_BGH_PASSWORD và DEMO_GV_PASSWORD.
function setupDemoSandbox() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const existingId = props.getProperty('DEMO_SPREADSHEET_ID');
  if (existingId) {
    try { ss = SpreadsheetApp.openById(existingId); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('TEST - Cổng thông tin (DEMO, không dùng số liệu thật)');
    props.setProperty('DEMO_SPREADSHEET_ID', ss.getId());
  }

  const spec = demoSandboxSpec_();
  Object.keys(spec).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    const rows = spec[name];
    const width = Math.max.apply(null, rows.map(r => r.length));
    sh.getRange(1, 1, rows.length, width)
      .setValues(rows.map(r => r.concat(Array(width - r.length).fill(''))));
  });
  ss.getSheets().forEach(sh => {
    if (!Object.prototype.hasOwnProperty.call(spec, sh.getName())) ss.deleteSheet(sh);
  });
  SpreadsheetApp.flush();

  if (!props.getProperty('DEMO_BGH_PASSWORD') || !props.getProperty('DEMO_GV_PASSWORD')) {
    Logger.log('⚠️ Chưa đặt DEMO_BGH_PASSWORD / DEMO_GV_PASSWORD trong Script Properties: đăng nhập demo sẽ không hoạt động.');
  }
  Logger.log('✅ Sandbox demo sẵn sàng: ' + ss.getUrl());
}

function demoSandboxSpec_() {
  return {
    [SHEETS.STAFF]: [
      ['DANH SÁCH NHÂN SỰ (DEMO)', '', '', '', '', '', ''],
      ['Mã GV', 'Họ tên', 'Email', 'Môn', 'Tổ', 'Chức vụ', 'Lớp chủ nhiệm'],
      ['BGH01', 'Hiệu trưởng (DEMO)', 'demo.bgh@demo.local', 'Toán', 'BGH', 'BGH', ''],
      ['GV01', 'Giáo viên TTCM (DEMO)', 'demo.gv@demo.local', 'Toán', 'Tổ Toán', 'TTCM', '10A1'],
      ['GV02', 'Trần Thị Hai', 'gv02.demo@demo.local', 'Văn', 'Tổ Văn', 'GV', '10A2'],
      ['GV03', 'Lê Văn Ba', 'gv03.demo@demo.local', 'Anh', 'Tổ Anh', 'GV', ''],
      ['GV04', 'Phạm Thị Bốn', 'gv04.demo@demo.local', 'Toán', 'Tổ Toán', 'GV', ''],
    ],
    [SHEETS.KPI_WAREHOUSE]: [
      ['Mã việc', 'Tên nhiệm vụ', 'Mô tả', 'Điểm định mức', 'Hạn chót', 'Chỉ tiêu', 'Trạng thái', 'Người giao'],
      ['T01', 'Soạn đề kiểm tra giữa kỳ', 'Soạn đề và đáp án', 5, '2026-12-31', 1, 'Còn việc', 'Ban Giám Hiệu'],
      ['T02', 'Dự giờ đồng nghiệp', 'Dự ít nhất 2 tiết', 5, '2026-12-31', 2, 'Còn việc', 'Ban Giám Hiệu'],
      ['T03', 'Xây dựng ngân hàng câu hỏi', 'Tối thiểu 30 câu', 3, '', 1, 'Còn việc', 'Ban Giám Hiệu'],
    ],
    [SHEETS.KPI_DATA]: [
      ['Mã việc', 'Mã GV', 'Tên giáo viên', 'Trạng thái', 'Điểm định mức', 'Điểm', 'Minh chứng'],
    ],
    [SHEETS.STUDENTS]: [
      ['Mã HS', 'Lớp', 'Họ tên'],
      ['HS001', '10A1', 'Nguyễn Minh Anh'],
      ['HS002', '10A1', 'Trần Quốc Bảo'],
      ['HS003', '10A1', 'Lê Thu Cúc'],
      ['HS004', '10A2', 'Phạm Gia Duy'],
      ['HS005', '10A2', 'Hoàng Mai Em'],
    ],
    [SHEETS.VIOLATIONS]: [
      ['Mã HS', 'Ngày', 'Lớp', 'Họ tên', 'Đi muộn', 'Không làm bài tập', 'Nói chuyện riêng'],
    ],
    [SHEETS.DISCIPLINE]: [
      ['Ngày', 'Mã HS', 'Lớp', 'Họ tên', 'Nội dung', 'Điểm', 'Người ghi nhận'],
    ],
    [SHEETS.LEAVE]: [
      ['Mã đơn', 'Mã GV', 'Họ tên', 'Môn', 'Tổ', 'Loại nghỉ', 'Lý do', 'Thời gian gửi', 'Ngày nghỉ', 'Buổi', 'Lớp', 'Tiết TKB', 'Tiết PPCT', 'Tên bài', 'GV dạy thay', 'Môn dạy thay', 'Lịch dạy bù', 'Trạng thái', 'Cập nhật', 'Mã GV dạy thay'],
    ],
    [SHEETS.TKB]: [
      ['Thứ', 'Tiết', '10A1', '10A2', '11B1'],
      ['Thứ 2', '1', 'Toán-GV01', 'Văn-GV02', 'Anh-GV03'],
      ['', '2', 'Toán-GV01', 'Văn-GV02', ''],
      ['Thứ 3', '1', 'Văn-GV02', 'Toán-GV01', 'Anh-GV03'],
      ['', '2', '', 'Toán-GV01', ''],
    ],
    [SHEETS.PLAN]: [
      ['Mã', 'Loại', 'Số', 'Tên', 'Tệp', 'Mã tệp', 'Cập nhật'],
    ],
    [SHEETS.META]: [
      ['Key', 'Value'],
      [META_VERSION_KEY, 0],
    ],
  };
}

// ===================== 14_Session.gs =====================
const SESSION_CONFIG = {
  ACCESS_TTL: 900,
  REFRESH_TTL: 7 * 86400,
  ROTATION_GRACE_SEC: 30,
  SHEET: 'Sessions',
  HEADERS: ['RefreshTokenHash', 'Email', 'Code', 'CreatedAt', 'ExpiresAt', 'LastUsedAt', 'DeviceInfo', 'SessionId'],
};

const SCOL_ = { HASH: 0, EMAIL: 1, CODE: 2, CREATED: 3, EXPIRES: 4, LAST_USED: 5, DEVICE: 6, SID: 7 };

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
function keyAccess_(accessToken) { return 'AT_' + sha256Hex_(accessToken); }
function keyLive_(sid) { return 'LIVE_' + sid; }
function keyGrace_(refreshHash) { return 'GRACE_' + refreshHash; }
const REPLACED_TTL = 21600; // giây (tối đa của CacheService)
function keyReplacedSid_(sid) { return 'REPL_SID_' + sid; }
function keyReplacedRt_(refreshHash) { return 'REPL_RT_' + refreshHash; }

function newRefreshToken_() { return 'RT_' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, ''); }
function newAccessToken_() { return 'AT_' + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, ''); }

let cachedSystemSS_ = null;
function getSystemSS_() {
  if (cachedSystemSS_) return cachedSystemSS_;
  const id = CONFIG.SYSTEM_SPREADSHEET_ID;
  if (!id) throw sessionError_('Chưa cấu hình SYSTEM_SPREADSHEET_ID trong Script Properties.', 'CONFIG');
  if (id === CONFIG.SPREADSHEET_ID) throw sessionError_('SYSTEM_SPREADSHEET_ID không được trùng SPREADSHEET_ID.', 'CONFIG');
  cachedSystemSS_ = SpreadsheetApp.openById(id);
  return cachedSystemSS_;
}

function systemSheetOrCreate_(name, headers) {
  return getOrCreateSheetInSS_(getSystemSS_(), name, headers);
}

function systemRows_(name) {
  const sh = getSystemSS_().getSheetByName(name);
  return sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
}

function ensureSessionSheet_() {
  const ss = getSystemSS_();
  const width = SESSION_CONFIG.HEADERS.length;
  let sh = ss.getSheetByName(SESSION_CONFIG.SHEET);
  if (!sh) {
    sh = ss.insertSheet(SESSION_CONFIG.SHEET);
    sh.getRange(1, 1, 1, width).setValues([SESSION_CONFIG.HEADERS]);
    return sh;
  }
  const head = sh.getMaxColumns() >= width
    ? sh.getRange(1, 1, 1, width).getValues()[0].map(text_).join('|')
    : '';
  if (head !== SESSION_CONFIG.HEADERS.join('|')) {
    throw sessionError_('Sheet Sessions chưa đúng cấu trúc. Chạy migrateSystemFileV2() từ editor.', 'CONFIG');
  }
  return sh;
}

function sessionRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SESSION_CONFIG.HEADERS.length).getValues()
    .map((row, i) => ({ row: row, rowNumber: i + 2 }));
}

function deleteSessionRows_(sh, rowNumbers) {
  rowNumbers.slice().sort((a, b) => b - a).forEach(n => sh.deleteRow(n));
}

function issueAccessToken_(identity, sid) {
  const at = newAccessToken_();
  const cache = sessionCache_();
  cache.put(
    keyAccess_(at),
    JSON.stringify({ sid: sid, identity: identity, exp: Date.now() + SESSION_CONFIG.ACCESS_TTL * 1000 }),
    SESSION_CONFIG.ACCESS_TTL
  );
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

function createSession_(idToken, deviceInfo) {
  setDataScope_(false);
  const identity = authenticateRequest_(idToken);
  if (identity.demo) throw sessionError_('Tài khoản này chỉ đăng nhập bằng tài khoản demo.', 'FORBIDDEN');
  // Mỗi tài khoản Google chỉ có một phiên: đăng nhập ở máy mới sẽ kết thúc phiên ở các máy khác.
  return issueSession_(identity, deviceInfo, true);
}

// Đăng nhập demo (không cần Google). Demo được đăng nhập đồng thời nhiều máy, không bị kết thúc phiên.
function createDemoSession_(username, password, deviceInfo) {
  const key = text_(username).toLowerCase();
  const acc = Object.prototype.hasOwnProperty.call(DEMO_ACCOUNTS_, key) ? DEMO_ACCOUNTS_[key] : null;
  const expected = acc ? getEnv_(acc.passwordProp) : '';
  if (!acc || !expected || String(password || '') !== expected) {
    throw sessionError_('Sai tên đăng nhập hoặc mật khẩu demo.', 'DEMO_LOGIN');
  }
  setDataScope_(true);
  const staff = findStaffByEmail_(acc.email);
  if (!staff) throw sessionError_('Chưa có dữ liệu demo. Chạy setupDemoSandbox() trong Apps Script.', 'CONFIG');
  return issueSession_(buildIdentityFromStaff_(staff, acc.email, acc.name), deviceInfo, false);
}

// Cấp phiên mới. replaceOthers = true: kết thúc mọi phiên cũ của cùng tài khoản và đánh dấu
// để máy cũ nhận mã SESSION_REPLACED (hiện thông báo "đã đăng nhập ở nơi khác").
function issueSession_(identity, deviceInfo, replaceOthers) {
  const email = identity.email;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw sessionError_('Hệ thống đang bận, thử lại sau.', 'BUSY');
  try {
    const sh = ensureSessionSheet_();
    const now = Date.now();

    const previous = sessionRows_(sh).filter(r => text_(r.row[SCOL_.EMAIL]).toLowerCase() === email);
    if (replaceOthers && previous.length) {
      const cache = sessionCache_();
      previous.forEach(r => {
        const oldSid = text_(r.row[SCOL_.SID]);
        cache.remove(keyLive_(oldSid));
        cache.put(keyReplacedSid_(oldSid), '1', REPLACED_TTL);
        cache.put(keyReplacedRt_(text_(r.row[SCOL_.HASH])), '1', REPLACED_TTL);
      });
      deleteSessionRows_(sh, previous.map(r => r.rowNumber));
    }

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
    res.replacedSessions = replaceOthers ? previous.length : 0;
    return res;
  } finally {
    lock.releaseLock();
  }
}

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
      if (sessionCache_().get(keyReplacedRt_(hash))) {
        throw sessionError_('Tài khoản vừa được đăng nhập ở nơi khác.', 'SESSION_REPLACED');
      }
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

    setDataScope_(isDemoEmail_(email));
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

function validateAccessToken_(accessToken) {
  const at = text_(accessToken);
  if (!at) return null;
  const cache = sessionCache_();
  const raw = cache.get(keyAccess_(at));
  if (!raw) return null;

  let entry;
  try { entry = JSON.parse(raw); } catch (e) { return null; }
  if (!entry || !entry.sid || entry.exp < Date.now()) return null;
  if (!cache.get(keyLive_(entry.sid))) {
    // Phiên này bị kết thúc vì đăng nhập ở máy khác: báo rõ để giao diện hiện thông báo.
    if (cache.get(keyReplacedSid_(entry.sid))) {
      throw sessionError_('Tài khoản vừa được đăng nhập ở nơi khác.', 'SESSION_REPLACED');
    }
    return null;
  }
  const email = text_(entry.identity.email).toLowerCase();
  setDataScope_(isDemoEmail_(email));
  // Đọc lại Nhân sự mỗi lần: đổi chức vụ/xóa khỏi danh sách có hiệu lực ngay, không chờ hết token.
  const staff = findStaffByEmail_(email);
  if (!staff) return null;
  return buildIdentityFromStaff_(staff, email, entry.identity.name);
}

function migrateSystemFileV2() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Hệ thống đang bận, thử lại sau.');
  try {
    const sys = getSystemSS_();
    const width = SESSION_CONFIG.HEADERS.length;

    let sess = sys.getSheetByName(SESSION_CONFIG.SHEET);
    if (!sess) sess = sys.insertSheet(SESSION_CONFIG.SHEET);
    const head = sess.getMaxColumns() >= width
      ? sess.getRange(1, 1, 1, width).getValues()[0].map(text_).join('|')
      : '';
    if (head !== SESSION_CONFIG.HEADERS.join('|')) {
      sess.clear();
      if (sess.getMaxColumns() < width) sess.insertColumnsAfter(sess.getMaxColumns(), width - sess.getMaxColumns());
      sess.getRange(1, 1, 1, width).setValues([SESSION_CONFIG.HEADERS]);
      sess.setFrozenRows(1);
    }

    const legacySess = getSS_().getSheetByName(SESSION_CONFIG.SHEET);
    if (legacySess) legacySess.clear();

    const moved = migrateAuditToSystem_();
    SpreadsheetApp.flush();
    Logger.log('migrateSystemFileV2: Sessions đã sẵn sàng; tab Sessions cũ đã làm trắng; AuditLog đã chuyển ' + moved + ' dòng.');
  } finally {
    lock.releaseLock();
  }
}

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
  clearDataRows_(legacy);
  return n;
}
