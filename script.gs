// Code.gs — gộp từ 15 file gs (00 → 14) theo thứ tự cũ. Nội dung không đổi, chỉ nối lại.

// ===================== 00_Config.gs =====================
function getEnv_(key, fallback) {
  const val = PropertiesService.getScriptProperties().getProperty(key);
  return (val !== null && val !== undefined && String(val).trim() !== '')
    ? String(val).trim()
    : (fallback || '');
}

const CONFIG = {
  get SPREADSHEET_ID() { return getEnv_('SPREADSHEET_ID'); },
  get CLIENT_ID()      { return getEnv_('CLIENT_ID'); },
  // File HỆ THỐNG: chỉ backend truy cập. Chứa Sessions (băm token) và AuditLog. Không chứa dữ liệu nghiệp vụ.
  get SYSTEM_SPREADSHEET_ID() { return getEnv_('SYSTEM_SPREADSHEET_ID'); },
  SNAPSHOT_FOLDER: 'System_Snapshots',
  BACKUP_FOLDER: 'System_Backups',
  BACKUP_KEEP_DAYS: 7,
  BACKUP_MIN_KEEP: 3,
  // Chỉ các sheet này giữ dữ liệu trong bản backup. Mọi sheet khác (AuditLog, Sessions...) bị làm trắng trong bản copy.
  BACKUP_KEEP_SHEETS: ['Nhân sự', 'HS', 'dataHS', 'LichNghi', 'kho KPI', 'data', 'KeHoach', 'TKB', 'NeNep', 'Meta'],
  // File hệ thống: chỉ giữ AuditLog. Sessions luôn bị làm trắng trong bản copy.
  BACKUP_KEEP_SYSTEM_SHEETS: ['AuditLog'],
  AUTH_CACHE_TTL: 600,
  LOCK_TIMEOUT_MS: 15000,
  MAX_FILE_BYTES: 10 * 1024 * 1024,
  MAINTENANCE_ENABLED: false,
};

const READ_ACTIONS_ = new Set([
  'getInitialData', 'getData', 'getStudentViolations', 'getDiscipline',
  'getActionPlan', 'getActionPlanFile', 'LayLichDayTheoNgay',
  'getSubstituteSuggestions', 'GoiYDayBu', 'downloadKpiEvidence',
  'getAuditHistory'
]);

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
};

const ACTION_PERMS_ = {
  getInitialData: PERMISSIONS.KPI_READ_SELF,
  getData: PERMISSIONS.KPI_READ_SELF,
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
  createSession: 'public',
  refreshSession: 'public',
  revokeSession: 'public',
};

const AUDIT_HEADERS_ = [
  'Timestamp', 'Email', 'Code', 'Name', 'Action',
  'TargetSheet', 'TargetKey', 'Before', 'After', 'RequestId', 'Version'
];

const META_VERSION_KEY = 'GLOBAL_VERSION';
const META_MAINT_KEY = 'MAINTENANCE_WRITE';


// ===================== 01_Helpers.gs =====================
let cachedSS_ = null;
function getSS_() {
  if (!cachedSS_) {
    const id = CONFIG.SPREADSHEET_ID;
    if (!id) throw new Error('Chưa cấu hình SPREADSHEET_ID trong Script Properties. Chạy setupAll() trước.');
    cachedSS_ = SpreadsheetApp.openById(id);
  }
  return cachedSS_;
}

function text_(v)  { return String(v === null || v === undefined ? '' : v).trim(); }
function upper_(v) { return text_(v).toUpperCase(); }
function num_(v)   { const n = Number(v); return Number.isFinite(n) ? n : 0; }

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function ok_(data) { return Object.assign({ success: true }, data || {}); }
function fail_(msg, code) {
  return { success: false, error: msg || 'Lỗi không xác định.', code: code || 'ERROR' };
}

function sheet_(name) { return getSS_().getSheetByName(name); }

function sheetRows_(sheetName) {
  const sh = sheet_(sheetName);
  return sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
}

function getSheetOrCreate_(name, headers) {
  let sh = getSS_().getSheetByName(name);
  if (!sh) {
    sh = getSS_().insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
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
// Mọi so sánh ngày dùng khóa chuỗi 'yyyy-MM-dd' tính theo múi giờ của bảng tính,
// nên không phụ thuộc múi giờ của script hay trình duyệt.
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

// Nhận Date, 'yyyy-mm-dd' (có hoặc không kèm giờ), 'd/m/yyyy' hoặc 'dd/mm/yyyy'. Trả '' nếu không đọc được.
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

// Thời điểm 00:00 của ngày theo múi giờ bảng tính, để ghi vào sheet mà đọc lại vẫn đúng ngày.
function zonedMidnightFromKey_(key) {
  const m = String(key || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const guess = Date.UTC(+m[1], +m[2] - 1, +m[3]);
  const offStr = Utilities.formatDate(new Date(guess), sheetTz_(), 'Z'); // ví dụ +0700
  const sign = offStr.charAt(0) === '-' ? -1 : 1;
  const offMs = sign * (Number(offStr.substr(1, 2)) * 60 + Number(offStr.substr(3, 2))) * 60000;
  return new Date(guess - offMs);
}

// ---------- Bảo mật ----------
function sha256Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

// Bỏ ký tự điều khiển (giữ xuống dòng), cắt độ dài tối đa.
function sanitizeText_(v, maxLen) {
  return text_(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').slice(0, maxLen || 2000);
}


// ===================== 02_Auth.gs =====================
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


// ===================== 03_Versions.gs =====================
function getGlobalVersion_() {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_VERSION_KEY) return num_(rows[i][1]);
  }
  sh.appendRow([META_VERSION_KEY, 0]);
  return 0;
}

function bumpGlobalVersion_() {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_VERSION_KEY) {
      const next = num_(rows[i][1]) + 1;
      sh.getRange(i + 1, 2).setValue(next);
      return next;
    }
  }
  sh.appendRow([META_VERSION_KEY, 1]);
  return 1;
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
      21600
    );
  } catch (e) {
    console.warn('saveIdempotency_ failed:', e);
  }
}


// ===================== 04_Audit.gs =====================
function appendAudit_(identity, action, targetSheet, targetKey, before, after, requestId, version) {
  try {
    const sh = systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);   // AuditLog nằm ở file hệ thống
    sh.appendRow([
      new Date(),
      identity.email, identity.code, identity.name,
      action, targetSheet || '', targetKey || '',
      before ? JSON.stringify(before) : '',
      after  ? JSON.stringify(after)  : '',
      requestId || '', version || ''
    ]);
  } catch (e) {
    console.error('appendAudit_ failed:', e);
  }
}

function buildAuditInfo_(action, data, result) {
  if (!result || !result.success) return null;
  const taskId = upper_(data.maViec || data.taskId);
  const gvId   = upper_(data.maGV || data.teacherCode);
  switch (action) {
    case 'registerTask': case 'registerKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId,
               after: { taskId: taskId, teacherCode: gvId } };
    case 'gradeTask': case 'gradeKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId,
               after: { score: data.finalScore ?? data.score } };
    case 'submitProof': case 'submitEvidence':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + upper_(data.maGV),
               after: { fileName: data.fileName || '', hasFile: !!data.fileData } };
    case 'createTask': case 'addNewTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId,
               after: { title: text_(data.tenViec || data.title), score: data.dinhMuc ?? data.score } };
    case 'updateTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId,
               after: { title: text_(data.tenViec || data.title) } };
    case 'deleteTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId, before: { id: taskId }, after: null };
    case 'bulkAssignTask':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|bulk',
               after: { count: (result.assignedList || []).length, isNowFull: result.isNowFull } };
    case 'createLeaveRequest':
      return { sheet: SHEETS.LEAVE, key: text_(result.id), after: { id: result.id } };
    case 'updateLeaveStatus':
      return { sheet: SHEETS.LEAVE, key: text_(data.ticketId), after: { status: data.status } };
    case 'saveViolation':
      return { sheet: SHEETS.VIOLATIONS, key: text_(data.maHS),
               after: { date: data.ngay, errors: data.selectedErrors } };
    case 'saveDiscipline':
      return { sheet: SHEETS.DISCIPLINE, key: text_(data.class) + '|' + text_(data.student),
               after: { points: data.points, content: text_(data.content).slice(0, 200) } };
    case 'uploadActionPlan':
      return { sheet: SHEETS.PLAN, key: text_(data.id),
               after: { type: data.type, title: data.title } };
    default:
      return null;
  }
}

function getAuditHistory_(identity, filters) {
  const rows = systemRows_(SHEETS.AUDIT);
  if (rows.length < 2) return [];
  const from = filters && filters.fromDate ? parseApiDate_(filters.fromDate) : null;
  const to   = filters && filters.toDate   ? parseApiDate_(filters.toDate)   : null;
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
// 05_Backup.gs — backup v3: hai file (nghiệp vụ và hệ thống)
//
// Quy trình cho MỖI file:
// 1. Tạo bản copy MỚI có timestamp. Không xóa bản cũ trước.
// 2. Làm trắng TRONG BẢN COPY mọi sheet không được giữ. Sessions luôn bị làm trắng.
//    Bản gốc không bị thay đổi.
// 3. Kiểm tra bản copy. Nếu sai: làm trắng rồi bỏ vào thùng rác, giữ nguyên các bản cũ.
// 4. Chỉ sau khi bản mới đạt mới dọn bản cũ CÙNG LOẠI, và luôn giữ tối thiểu CONFIG.BACKUP_MIN_KEEP bản.
//
// Chung: kiểm tra thư mục backup không được chia sẻ công khai (một lần). Giữ ScriptLock suốt quá trình.
// Một file lỗi không chặn file kia. Nếu có lỗi, cuối cùng ném lỗi để trigger báo thất bại.
//
// Tiền tố: 'Backup_' (file nghiệp vụ), 'BackupSys_' (file hệ thống). Hai tiền tố không trùng nhau.

const BACKUP_TARGETS_ = [
  { label: 'nghiệp vụ', prefix: 'Backup_',    fileId: () => CONFIG.SPREADSHEET_ID,        keep: () => CONFIG.BACKUP_KEEP_SHEETS },
  { label: 'hệ thống',  prefix: 'BackupSys_', fileId: () => CONFIG.SYSTEM_SPREADSHEET_ID, keep: () => CONFIG.BACKUP_KEEP_SYSTEM_SHEETS },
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

  // Số dòng của các sheet được giữ, đọc từ bản gốc để so sánh sau khi copy.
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
    // Làm trắng trước khi bỏ vào thùng rác, vì thùng rác vẫn giữ file tới 30 ngày.
    try { clearAllDataRows_(copy.getId()); } catch (e2) { console.error('wipe failed', e2); }
    copy.setTrashed(true);
    throw err;
  }

  pruneOldBackups_(folder, t.prefix);
  console.log(t.prefix + ' xong: ' + copy.getName());
}

// Sheet nào không nằm trong danh sách giữ đều bị làm trắng. Sessions không bao giờ được giữ.
function isKept_(name, keep) {
  const n = String(name).toLowerCase();
  if (n === SESSION_CONFIG.SHEET.toLowerCase()) return false;
  return keep.some(k => k.toLowerCase() === n);
}

function clearDataRows_(sh) {
  const last = sh.getLastRow();
  const cols = Math.max(1, sh.getLastColumn());
  if (last > 1) sh.getRange(2, 1, last - 1, cols).clearContent();   // giữ dòng 1 (tiêu đề)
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

  // Kiểm tra: mọi sheet không được giữ phải trắng; sheet được giữ phải đủ số dòng.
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

// Giữ tối thiểu CONFIG.BACKUP_MIN_KEEP bản gần nhất của đúng loại (theo tiền tố); chỉ xóa bản cũ hơn BACKUP_KEEP_DAYS.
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
    if (action === 'createSession') {
      return jsonResponse_(createSession_(data.idToken, data.deviceInfo));
    }
    if (action === 'refreshSession') {
      return jsonResponse_(refreshSession_(data.refreshToken));
    }
    if (action === 'revokeSession') {
      return jsonResponse_(revokeSession_(data.refreshToken));
    }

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

// Mọi thao tác ghi đều chạy trong khóa. Idempotency và kiểm tra version nằm TRONG khóa,
// nên hai yêu cầu đồng thời không thể cùng vượt qua kiểm tra rồi cùng ghi.
function runWriteWithLock_(identity, action, data, requestId, start) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    return jsonResponse_({
      success: false, code: 'LOCK_TIMEOUT',
      error: 'Hệ thống đang bận, vui lòng thử lại.', requestId: requestId
    });
  }
  try {
    // Yêu cầu đã ghi thành công trước đó (client gửi lại cùng requestId) trả kết quả cũ.
    // Kiểm tra này phải đứng TRƯỚC kiểm tra version, nếu không lần retry sẽ bị báo xung đột.
    const idemHit = checkIdempotency_(identity.code, data.requestId);
    if (idemHit) return jsonResponse_(idemHit);

    const vCheck = checkVersion_(data.baseVersion);
    if (!vCheck.ok) {
      return jsonResponse_({
        success: false, code: 'VERSION_CONFLICT',
        error: 'Dữ liệu đã bị thay đổi bởi người khác. Vui lòng tải lại.',
        currentVersion: vCheck.current, clientVersion: vCheck.clientVersion, requestId: requestId
      });
    }

    const result = dispatchWrite_(identity, action, data);

    let newVersion = null;
    if (result && result.success) {
      newVersion = bumpGlobalVersion_();
      const auditInfo = buildAuditInfo_(action, data, result);
      if (auditInfo) {
        appendAudit_(identity, action, auditInfo.sheet, auditInfo.key,
          auditInfo.before, auditInfo.after, requestId, newVersion);
      }
    }

    const finalResponse = Object.assign({}, result, {
      requestId: requestId,
      version: newVersion,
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
      return { success: true, suggestion: GoiYDayBu(
        data.teacherACode, data.teacherBName, data.leaveDate, data.targetClass, data.targetSubject) };
    case 'getSubstituteSuggestions': {
      const r = GoiYDayThayThongMinh(
        data.leaveDate, data.periodTKB, data.session, data.class, data.subject, data.ticketId);
      return { success: true, group1: r.group1 || [], group2: r.group2 || [], busySubList: r.busySubList || [] };
    }
    case 'downloadKpiEvidence':
      return downloadKpiEvidence_(identity, data.fileId);
    case 'getAuditHistory':
      return { success: true, data: getAuditHistory_(identity, data) };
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
      return gradeTask(data.teacherCode || data.maGV, data.taskId || data.maViec,
                       data.finalScore ?? data.score);
    case 'registerKPI':
    case 'registerTask':
      return registerTask(identity.code, data.taskId || data.maViec, identity.name);
    case 'assignTask':
      return assignTask_(identity, data);
    case 'bulkAssignTask':
      return bulkAssignTask_(identity, data);
    case 'createTask':
    case 'addNewTask':
      return addNewTask(data.taskId || data.maViec, data.title || data.tenViec,
                        data.desc || data.moTa, data.score ?? data.dinhMuc,
                        data.deadline || data.hanChot, data.quota ?? data.chiTieu,
                        data.creatorName || identity.name);
    case 'updateTask':
      return updateTask_(data.taskId || data.maViec, data.title || data.tenViec,
                         data.desc || data.moTa, data.score ?? data.dinhMuc,
                         data.deadline || data.hanChot, data.quota ?? data.chiTieu);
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
function gradeTask(maGV, maViec, score) {
  const numericScore = Number(score);
  if (!text_(maGV) || !text_(maViec) || !Number.isFinite(numericScore) || numericScore < 0) {
    return { success: false, error: 'Mã giáo viên, mã việc hoặc điểm chấm chưa hợp lệ.' };
  }
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetData) return { success: false, message: 'Không tìm thấy sheet data' };
  const rawData = sheetData.getDataRange().getValues();
  for (let i = 1; i < rawData.length; i++) {
    if (String(rawData[i][0]).trim().toUpperCase() === String(maViec).trim().toUpperCase() &&
        String(rawData[i][1]).trim().toUpperCase() === String(maGV).trim().toUpperCase()) {
      const row = i + 1;
      const baseScore = Number(rawData[i][4]) || 0;
      if (numericScore > baseScore) {
        return { success: false, error: 'Điểm chấm không được vượt quá điểm KPI định mức.' };
      }
      sheetData.getRange(row, 4).setValue(STATUS.KPI_DONE);
      sheetData.getRange(row, 6).setValue(numericScore);
      SpreadsheetApp.flush();
      return { success: true, message: 'Đã chấm điểm thành công cho ' + maGV + '!' };
    }
  }
  return { success: false, message: 'Không tìm thấy nhiệm vụ trong sheet data' };
}

function registerTask(maGV, maViec, tenGV, dinhMuc) {
  const sheetData = sheet_(SHEETS.KPI_DATA);
  const sheetKho = sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI');
  const sheetNS = sheet_(SHEETS.STAFF);
  if (!sheetData || !text_(maGV) || !text_(maViec)) {
    return { success: false, error: 'Thiếu sheet data hoặc mã giáo viên/mã việc.' };
  }
  if (!tenGV && sheetNS) {
    const rawNS = sheetNS.getDataRange().getValues();
    for (let i = 2; i < rawNS.length; i++) {
      if (String(rawNS[i][0]).trim().toUpperCase() === String(maGV).trim().toUpperCase()) {
        tenGV = rawNS[i][1];
        break;
      }
    }
  }
  let taskDinhMuc = Number(dinhMuc) || 0;
  let taskChiTieu = 0;
  let taskRow = -1;
  if (sheetKho) {
    const rawKho = sheetKho.getDataRange().getValues();
    for (let i = 0; i < rawKho.length; i++) {
      if (String(rawKho[i][0]).trim().toUpperCase() === String(maViec).trim().toUpperCase()) {
        taskDinhMuc = Number(rawKho[i][3]) || taskDinhMuc;
        taskChiTieu = Number(rawKho[i][5]) || 0;
        taskRow = i + 1;
        break;
      }
    }
  }
  const rawData = sheetData.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < rawData.length; i++) {
    if (String(rawData[i][0]).trim().toUpperCase() === String(maViec).trim().toUpperCase()) {
      count++;
      if (String(rawData[i][1]).trim().toUpperCase() === String(maGV).trim().toUpperCase()) {
        return { success: false, error: 'Giáo viên đã có trong danh sách phân công.' };
      }
    }
  }
  if (taskRow < 0) return { success: false, error: 'Không tìm thấy nhiệm vụ trong Kho KPI.' };
  if (taskChiTieu > 0 && count >= taskChiTieu) {
    return { success: false, error: 'Nhiệm vụ đã đủ chỉ tiêu đăng ký.' };
  }
  sheetData.appendRow([
    String(maViec).trim().toUpperCase(), String(maGV).trim().toUpperCase(),
    tenGV || '', STATUS.KPI_DOING, taskDinhMuc, '', ''
  ]);
  if (taskChiTieu > 0 && count + 1 >= taskChiTieu && taskRow > 0 && sheetKho) {
    sheetKho.getRange(taskRow, 7).setValue(STATUS.KPI_FULL);
  }
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã giao/đăng ký việc thành công và lưu vào sheet data!' };
}

function getKpiEvidenceFolder_() {
  const folderName = 'Minh_Chung_KPI';
  const sheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const sheetFile = DriveApp.getFileById(sheetId);

  const parents = sheetFile.getParents();
  const parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  const it = parentFolder.getFoldersByName(folderName);
  return it.hasNext() ? it.next() : parentFolder.createFolder(folderName);
}

// Định dạng minh chứng được chấp nhận. MIME do server tự suy từ đuôi tệp, không tin giá trị client gửi.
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

function submitProof(identity, data) {
  const sheetData = sheet_(SHEETS.KPI_DATA);
  const maGV = text_(identity.code);
  const maViec = text_(data.taskId || data.maViec).toUpperCase();
  if (!sheetData || !maGV || !maViec) {
    return { success: false, error: 'Thiếu thông tin mã giáo viên hoặc mã nhiệm vụ.' };
  }
  const rawData = sheetData.getDataRange().getValues();
  let targetRow = -1, oldEvidence = '', tenGV = text_(identity.name), currentLevel = '';
  for (let i = 1; i < rawData.length; i++) {
    if (String(rawData[i][0]).trim().toUpperCase() === maViec &&
        String(rawData[i][1]).trim().toUpperCase() === maGV.toUpperCase()) {
      targetRow = i + 1;
      if (!tenGV && rawData[i][2]) tenGV = String(rawData[i][2]).trim();
      oldEvidence = String(rawData[i][6] || '').trim();
      currentLevel = String(rawData[i][3] || '').trim();
      break;
    }
  }
  if (targetRow === -1) {
    return { success: false, error: 'Không tìm thấy nhiệm vụ trong danh sách phân công.' };
  }
  // Đã được BGH chấm thì không cho nộp lại, nếu không điểm đã chấm sẽ bị đặt lại trạng thái chờ.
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
    const maxBase64Length = Math.ceil((CONFIG.MAX_FILE_BYTES) / 3) * 4;
    if (base64.length > maxBase64Length) {
      return { success: false, error: 'Dung lượng tệp vượt quá giới hạn 10MB.' };
    }
    const cleanTeacherName = safeFileName_(tenGV || maGV, 60);
    const cleanTaskId = maViec.replace(/[^A-Z0-9_.\-]/g, '');
    const standardizedFileName = cleanTaskId + '_' + cleanTeacherName + ext;
    const bytes = Utilities.base64Decode(base64);
    const blob = Utilities.newBlob(bytes, mime, standardizedFileName);
    const newFile = getKpiEvidenceFolder_().createFile(blob);
    if (oldEvidence.startsWith('FILE:')) {
      const oldFileId = oldEvidence.slice(5).split('|')[0];
      if (oldFileId) { try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) {} }
    }
    evidenceValue = 'FILE:' + newFile.getId() + '|' + standardizedFileName;
  }
  sheetData.getRange(targetRow, 4).setValue(STATUS.KPI_WAIT);
  if (evidenceValue) sheetData.getRange(targetRow, 7).setValue(evidenceValue);
  SpreadsheetApp.flush();
  return {
    success: true, evidenceValue: evidenceValue,
    message: 'Đã lưu báo cáo hoàn thành và tệp minh chứng!'
  };
}

function downloadKpiEvidence_(identity, fileId) {
  const cleanId = text_(fileId);
  if (!cleanId) throw new Error('Thiếu mã tệp minh chứng.');
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetData) throw new Error('Thiếu sheet data.');
  // Chỉ chấp nhận đúng mã tệp đang nằm trong ô minh chứng của một dòng. Quyền kiểm tra trên chính dòng đó,
  // và tệp đọc từ Drive cũng là tệp của dòng đó (không đọc theo mã do client gửi tự do).
  const matchedRow = sheetData.getDataRange().getValues().slice(1)
    .find(r => String(r[6] || '').startsWith('FILE:' + cleanId + '|'));
  if (!matchedRow) throw new Error('Không tìm thấy bản ghi minh chứng này.');

  const isOwner = text_(matchedRow[1]).toUpperCase() === text_(identity.code).toUpperCase();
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

function addNewTask(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu, nguoiGiao) {
  const sheetKho = sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI');
  if (!sheetKho) return { success: false, message: 'Thiếu sheet Kho KPI' };
  const id = text_(maViec).toUpperCase();
  if (!/^[A-Z0-9][A-Z0-9_.\-]{0,29}$/.test(id)) return { success: false, error: 'Mã việc chỉ gồm chữ, số, dấu gạch dưới, chấm hoặc gạch ngang (tối đa 30 ký tự).' };
  const title = sanitizeText_(tenViec, 200);
  const score = Number(dinhMuc);
  const quota = Number(chiTieu);
  const deadline = text_(hanChot);
  const creator = text_(nguoiGiao) || 'Ban Giám Hiệu';
  if (!id || !title || !Number.isFinite(score) || score < 0 || !Number.isInteger(quota) || quota < 1) {
    return { success: false, error: 'Thông tin nhiệm vụ chưa hợp lệ.' };
  }
  if (deadline && !parseApiDate_(deadline)) return { success: false, error: 'Hạn hoàn thành không hợp lệ.' };
  if (sheetKho.getDataRange().getValues().some(row => text_(row[0]).toUpperCase() === id)) {
    return { success: false, error: 'Mã việc đã tồn tại trong Kho KPI.' };
  }
  sheetKho.appendRow([id, title, sanitizeText_(moTa, 2000), score, parseApiDate_(deadline) || '', quota, STATUS.KPI_TODO, creator]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Tạo việc mới thành công!' };
}

function updateTask_(maViec, tenViec, moTa, dinhMuc, hanChot, chiTieu) {
  const sheetKho = sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI');
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetKho) return { success: false, error: 'Thiếu sheet Kho KPI.' };
  const id = text_(maViec).toUpperCase();
  const title = text_(tenViec);
  const desc = sanitizeText_(moTa, 2000);
  const score = Number(dinhMuc);
  const quota = Number(chiTieu);
  const deadlineStr = text_(hanChot);
  const parsedDeadline = deadlineStr ? parseApiDate_(deadlineStr) : null;
  if (!id || !title || !Number.isFinite(score) || score < 0 || !Number.isInteger(quota) || quota < 1) {
    return { success: false, error: 'Thông tin nhiệm vụ cập nhật chưa hợp lệ.' };
  }
  if (deadlineStr && !parsedDeadline) return { success: false, error: 'Hạn hoàn thành không hợp lệ.' };

  let registeredCount = 0;
  if (sheetData && sheetData.getLastRow() >= 2) {
    const rawData = sheetData.getDataRange().getValues();
    for (let i = 1; i < rawData.length; i++) {
      if (text_(rawData[i][0]).toUpperCase() === id) {
        registeredCount++;
        if (Number(rawData[i][4]) !== score) sheetData.getRange(i + 1, 5).setValue(score);
      }
    }
  }
  const newStatus = (registeredCount >= quota) ? STATUS.KPI_FULL : STATUS.KPI_TODO;

  const rawKho = sheetKho.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 0; i < rawKho.length; i++) {
    if (text_(rawKho[i][0]).toUpperCase() === id) { foundRow = i + 1; break; }
  }
  if (foundRow === -1) return { success: false, error: 'Không tìm thấy mã nhiệm vụ [' + id + '] trong Kho KPI.' };

  sheetKho.getRange(foundRow, 2, 1, 6).setValues([[title, desc, score, parsedDeadline || '', quota, newStatus]]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã cập nhật nhiệm vụ [' + id + '] thành công!' };
}

function deleteTask_(maViec) {
  const sheetKho = sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI');
  const sheetData = sheet_(SHEETS.KPI_DATA);
  if (!sheetKho) return { success: false, error: 'Thiếu sheet Kho KPI.' };
  const id = text_(maViec).toUpperCase();
  if (!id) return { success: false, error: 'Thiếu mã việc cần xóa.' };
  const rawKho = sheetKho.getDataRange().getValues();
  let deletedInKho = 0;
  for (let i = rawKho.length - 1; i >= 0; i--) {
    if (text_(rawKho[i][0]).toUpperCase() === id) { sheetKho.deleteRow(i + 1); deletedInKho++; }
  }
  if (deletedInKho === 0) return { success: false, error: 'Không tìm thấy nhiệm vụ [' + id + '] trong Kho KPI.' };
  if (sheetData && sheetData.getLastRow() >= 2) {
    const rawData = sheetData.getDataRange().getValues();
    for (let j = rawData.length - 1; j >= 1; j--) {
      if (text_(rawData[j][0]).toUpperCase() === id) sheetData.deleteRow(j + 1);
    }
  }
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã xóa nhiệm vụ [' + id + '] và các lượt phân công liên quan!' };
}

function assignTask_(identity, data) {
  if (!identity.permissions.includes(PERMISSIONS.KPI_MANAGE)) throw new Error('Chỉ BGH mới được giao KPI.');
  const code = text_(data.teacherCode || data.maGV).toUpperCase();
  const staff = sheetRows_(SHEETS.STAFF).slice(2).find(row => text_(row[0]).toUpperCase() === code);
  if (!staff) return { success: false, error: 'Không tìm thấy giáo viên trong sheet Nhân sự.' };
  return registerTask(code, data.taskId || data.maViec, text_(staff[1]));
}

function bulkAssignTask_(identity, data) {
  if (!identity.permissions.includes(PERMISSIONS.KPI_MANAGE)) throw new Error('Chỉ BGH mới được giao KPI.');
  const taskId = text_(data.taskId || data.maViec).toUpperCase();
  const teacherCodes = Array.isArray(data.teacherCodes)
    ? data.teacherCodes.map(c => text_(c).toUpperCase()) : [];
  if (!taskId || teacherCodes.length === 0) {
    return { success: false, error: 'Thiếu mã việc hoặc danh sách giáo viên.' };
  }
  const sheetData = sheet_(SHEETS.KPI_DATA);
  const sheetKho = sheet_(SHEETS.KPI_WAREHOUSE) || sheet_('kho KPI');
  const sheetNS = sheet_(SHEETS.STAFF);
  if (!sheetData || !sheetKho || !sheetNS) return { success: false, error: 'Thiếu sheet dữ liệu.' };

  const rawKho = sheetKho.getDataRange().getValues();
  let taskDinhMuc = 0, taskChiTieu = 0, taskRow = -1;
  for (let i = 0; i < rawKho.length; i++) {
    if (text_(rawKho[i][0]).toUpperCase() === taskId) {
      taskDinhMuc = Number(rawKho[i][3]) || 0;
      taskChiTieu = Number(rawKho[i][5]) || 0;
      taskRow = i + 1;
      break;
    }
  }
  if (taskRow < 0) return { success: false, error: 'Không tìm thấy nhiệm vụ trong Kho KPI.' };

  const staffMap = {};
  sheetNS.getDataRange().getValues().slice(2).forEach(r => {
    if (r[0]) staffMap[text_(r[0]).toUpperCase()] = text_(r[1]);
  });
  const rawData = sheetData.getDataRange().getValues();
  let currentCount = 0;
  const existingTeachers = new Set();
  for (let i = 1; i < rawData.length; i++) {
    if (text_(rawData[i][0]).toUpperCase() === taskId) {
      currentCount++;
      existingTeachers.add(text_(rawData[i][1]).toUpperCase());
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
    success: true, assignedList: assignedList, isNowFull: isNowFull,
    message: 'Đã giao thành công cho ' + newRows.length + ' giáo viên.'
  };
}


// ===================== 08_Leave.gs =====================
// Cột LichNghi: [0]Mã đơn [1]Mã GV [2]Họ tên [3]Môn [4]Tổ [5]Loại lý do [6]Lý do [8]Ngày nghỉ
// [9]Buổi [10]Lớp [11]Tiết TKB [12]Tiết PPCT [13]Bài [14]GV dạy thay (tên) [15]Môn thay [16]Dạy bù
// [17]Trạng thái [19]Mã GV dạy thay (cột mới)
function getLeaveRequests_(identity) {
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet || sheet.getLastRow() < 2) return [];

  // Tra tên -> mã chỉ khi tên là duy nhất, tránh nhầm hai người trùng tên.
  const nameCount = {}, nameToCode = {};
  sheetRows_(SHEETS.STAFF).slice(2).forEach(r => {
    const nm = text_(r[1]).toLowerCase();
    const cd = text_(r[0]).toUpperCase();
    if (!nm || !cd) return;
    nameCount[nm] = (nameCount[nm] || 0) + 1;
    nameToCode[nm] = cd;
  });
  const codeByName = name => (name && nameCount[name] === 1) ? nameToCode[name] : '';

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
    const subCode = text_(row[19]).toUpperCase() || codeByName(subName.toLowerCase());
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

  const myCode = text_(identity.code).toUpperCase();
  const myDept = text_(identity.department).toLowerCase();
  const canDept = identity.permissions.includes(PERMISSIONS.LEAVE_READ_DEPT) && !!myDept;

  return Object.keys(grouped).map(id => {
    const ticket = grouped[id];
    ticket.periods.sort(comparePeriods_);
    const isOwner = !!myCode && ticket.teacherCode.toUpperCase() === myCode;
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

  // Kiểm tra toàn bộ tiết trước khi ghi, để không ghi nửa đơn.
  const prepared = ticket.periods.map(p => {
    const leaveDate = parseApiDate_(p.leaveDate || p.rawDate);
    if (!leaveDate) throw new Error('Ngày nghỉ không hợp lệ: ' + text_(p.leaveDate));
    return { p: p, dateFormatted: formatSheetDate_(leaveDate) };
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
  sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length)
    .setValues(rowsToAppend);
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
  const ownerCode = text_(matches[0].row[1]).toUpperCase();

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

    // Tra mã/tên giáo viên dạy thay từ sheet Nhân sự.
    const byCode = {}, byName = {};
    sheetRows_(SHEETS.STAFF).slice(2).forEach(r => {
      const cd = text_(r[0]).toUpperCase();
      const nm = text_(r[1]).toLowerCase();
      if (!cd) return;
      byCode[cd] = text_(r[1]);
      if (nm) (byName[nm] = byName[nm] || []).push(cd);
    });

    // Ghép từng tiết với dòng sheet: ưu tiên rowIndex (client giữ nguyên từ getInitialData).
    const byRow = {};
    matches.forEach(m => { byRow[m.index] = m; });
    const useRowIndex = data.periods.every(p => byRow[Number(p.rowIndex)]);

    const plan = data.periods.map((period, i) => {
      let cd = text_(period.subTeacherCode).toUpperCase();
      if (cd) {
        if (!byCode[cd]) throw new Error('Giáo viên dạy thay không có trong sheet Nhân sự.');
      } else {
        const list = byName[text_(period.subTeacher).toLowerCase()] || [];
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
        name: byCode[cd],
        subSubject: text_(period.subSubject || '').slice(0, 50),
        makeup: text_(period.makeupSchedule || 'Chưa dạy bù').slice(0, 200)
      };
    });

    // Chống xếp trùng: giáo viên dạy thay không được có tiết khác cùng lúc (theo TKB và các đơn khác).
    const seen = {};
    plan.forEach(item => {
      const dayKey = dayKeyFromValue_(item.row[8]);
      const periodNum = Number(item.row[11]);
      const slotKey = item.code + '|' + dayKey + '|' + periodNum;
      if (seen[slotKey]) throw new Error('Giáo viên ' + item.name + ' được xếp trùng tiết trong cùng đơn.');
      seen[slotKey] = true;
      if (subTeacherBusyInLeave_(item.code, dayKey, periodNum, ticketId, byName)) {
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

// Thứ trong tuần theo kiểu TKB: Thứ 2 = 2 ... Thứ 7 = 7 (Chủ nhật trả 0).
function dayNumOfKey_(key) {
  const m = String(key).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return 0;
  const dow = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay();
  return dow === 0 ? 0 : dow + 1;
}

// Trả tên lớp nếu giáo viên có tiết dạy vào đúng thứ/tiết đó trong TKB, ngược lại trả ''.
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
      if (cell.substring(h + 1).trim().toUpperCase() === code) return text_(tkb[0][j]);
    }
  }
  return '';
}

// Giáo viên đã được xếp dạy thay ở đơn khác cùng ngày và cùng tiết chưa.
function subTeacherBusyInLeave_(code, key, periodNum, ticketId, byName) {
  return sheetRows_(SHEETS.LEAVE).slice(1).some(r => {
    if (text_(r[0]) === ticketId) return false;
    if (text_(r[17]).toUpperCase() === 'REJECTED') return false;
    const rowCode = text_(r[19]).toUpperCase()
      || ((byName[text_(r[14]).toLowerCase()] || []).length === 1 ? byName[text_(r[14]).toLowerCase()][0] : '');
    return rowCode === code && dayKeyFromValue_(r[8]) === key && Number(r[11]) === periodNum;
  });
}

function LayLichDayTheoNgay(teacherCode, dateStr) {
  if (!dateStr) return [];
  const sheetTKB = sheet_(SHEETS.TKB);
  if (!sheetTKB) return [];
  const parts = dateStr.includes('-') ? dateStr.split('-') : dateStr.split('/');
  const d = parts[0].length === 4
    ? new Date(parts[0], parts[1] - 1, parts[2])
    : new Date(parts[2], parts[1] - 1, parts[0]);
  const dayOfWeekNum = d.getDay();
  if (dayOfWeekNum === 0) return [];
  const targetDayNum = dayOfWeekNum + 1;
  const data = sheetTKB.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  const result = [];
  let currentThu = '';
  for (let i = 1; i < data.length; i++) {
    const colA = String(data[i][0]).trim();
    const colB = String(data[i][1]).trim();
    if (colA !== '') currentThu = colA;
    if (parseInt(currentThu) === targetDayNum) {
      const periodNum = parseInt(colB.replace(/\D/g, '')) || 1;
      for (let j = 2; j < headers.length; j++) {
        const className = String(headers[j]).trim();
        const cellVal = String(data[i][j]).trim();
        if (!cellVal) continue;
        const lastHyphenIdx = cellVal.lastIndexOf('-');
        if (lastHyphenIdx !== -1) {
          const tCode = cellVal.substring(lastHyphenIdx + 1).trim();
          const subjectName = cellVal.substring(0, lastHyphenIdx).trim();
          if (tCode.toUpperCase() === teacherCode.toUpperCase()) {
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

    function normalizeDateStr(dVal) {
      const parsed = parseApiDate_(dVal);
      if (parsed) return Utilities.formatDate(parsed, 'GMT+7', 'dd/MM/yyyy');
      return String(dVal || '').trim();
    }
    const targetDateNorm = normalizeDateStr(leaveDate);
    const targetSessionNorm = String(session || 'Sáng').trim().toLowerCase();
    const targetPeriodNum = Number(periodTKB) || 1;
    const currentTicketNorm = String(currentTicketId || '').trim().toUpperCase();

    const staffData = staffSheet.getDataRange().getValues();
    const staffMap = {}, staffList = [];
    for (let i = 1; i < staffData.length; i++) {
      const code = String(staffData[i][0] || '').trim();
      const name = String(staffData[i][1] || '').trim();
      const subject = String(staffData[i][3] || '').trim();
      if (!name || code.toUpperCase() === 'MÃ GV' || name.toUpperCase().includes('HỌ VÀ TÊN')) continue;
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
        const rowTicketId = String(leaveData[i][0] || '').trim().toUpperCase();
        const reqTeacherCode = String(leaveData[i][1] || '').trim().toLowerCase();
        const reqTeacherName = String(leaveData[i][2] || '').trim();
        const rowDateNorm = normalizeDateStr(leaveData[i][8]);
        const rowSessionNorm = String(leaveData[i][9] || 'Sáng').trim().toLowerCase();
        const rowClass = String(leaveData[i][10] || '').trim();
        const rowPeriodNum = Number(leaveData[i][11]) || 0;
        const subTeacher = String(leaveData[i][14] || '').trim();
        const rowStatus = String(leaveData[i][17] || '').trim().toUpperCase();
        if (rowStatus === 'REJECTED' || rowStatus === 'CANCELLED' || rowStatus === 'ĐÃ HỦY') continue;

        if (subTeacher && staffMap[subTeacher.toLowerCase()]) {
          const canonicalSubName = staffMap[subTeacher.toLowerCase()].name;
          subCounts[canonicalSubName] = (subCounts[canonicalSubName] || 0) + 1;
        }

        const isSameSlot = rowDateNorm === targetDateNorm &&
          rowPeriodNum === targetPeriodNum && rowSessionNorm === targetSessionNorm;

        if (isSameSlot) {
          if (reqTeacherName && staffMap[reqTeacherName.toLowerCase()]) {
            const absentKey = staffMap[reqTeacherName.toLowerCase()].name.toLowerCase();
            busyByLichNghi[absentKey] = 'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          } else if (reqTeacherCode && staffMap[reqTeacherCode]) {
            const absentKeyByCode = staffMap[reqTeacherCode].name.toLowerCase();
            busyByLichNghi[absentKeyByCode] = 'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          }

          const isCurrentEditingSlot = currentTicketNorm && rowTicketId === currentTicketNorm &&
            String(rowClass).toLowerCase() === String(targetClass || '').trim().toLowerCase();

          if (subTeacher && !isCurrentEditingSlot) {
            if (staffMap[subTeacher.toLowerCase()]) {
              const subKey = staffMap[subTeacher.toLowerCase()].name.toLowerCase();
              busyByLichNghi[subKey] = 'Đã xếp dạy thay Lớp ' + rowClass + ' (Đơn ' + rowTicketId + ')';
            } else {
              busyByLichNghi[subTeacher.toLowerCase()] = 'Đã xếp dạy thay Lớp ' + rowClass + ' (Đơn ' + rowTicketId + ')';
            }
          }
        }
      }
    }

    const d = parseApiDate_(leaveDate);
    if (!d) return { group1: [], group2: [], busySubList: [] };
    const dayOfWeekNum = d.getDay();
    if (isNaN(dayOfWeekNum) || dayOfWeekNum === 0) return { group1: [], group2: [], busySubList: [] };
    const targetDayNum = dayOfWeekNum + 1;

    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];

    function normalizeClassName(name) {
      return String(name || '').trim().toLowerCase().replace(/lớp/g, '').replace(/[^a-z0-9]/g, '');
    }
    const cleanTargetClass = normalizeClassName(targetClass);
    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassName(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }
    if (classColIndex === -1) return { group1: [], group2: [], busySubList: [] };

    const teachersTeachingThisClass = new Set();
    for (let i = 1; i < tkbData.length; i++) {
      const cellVal = String(tkbData[i][classColIndex] || '').trim();
      if (cellVal) {
        const lastHyphen = cellVal.lastIndexOf('-');
        const tCode = lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1).trim().toLowerCase() : cellVal.trim().toLowerCase();
        if (staffMap[tCode]) teachersTeachingThisClass.add(staffMap[tCode].name);
      }
    }

    const busyOnTKB = new Set();
    let currentThu = 0;
    for (let i = 1; i < tkbData.length; i++) {
      const colA = String(tkbData[i][0] || '').trim();
      const colB = String(tkbData[i][1] || '').trim();
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        if (matchThu) currentThu = parseInt(matchThu, 10);
      }
      if (currentThu === targetDayNum) {
        const pNum = parseInt(colB.replace(/\D/g, '')) || 0;
        const rowSession = pNum <= 5 ? 'sáng' : 'chiều';
        const normalizedPNum = pNum > 5 ? pNum - 5 : pNum;
        const isMatchingPeriod = (pNum === targetPeriodNum && (targetPeriodNum > 5 || rowSession === targetSessionNorm)) ||
          (targetSessionNorm === 'chiều' && pNum === (targetPeriodNum + 5)) ||
          (rowSession === targetSessionNorm && normalizedPNum === targetPeriodNum);
        if (isMatchingPeriod) {
          for (let j = 2; j < tkbHeaders.length; j++) {
            const cellVal = String(tkbData[i][j] || '').trim();
            if (cellVal) {
              const lastHyphen = cellVal.lastIndexOf('-');
              const tCode = lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1).trim().toLowerCase() : cellVal.trim().toLowerCase();
              if (staffMap[tCode]) busyOnTKB.add(staffMap[tCode].name.toLowerCase());
            }
          }
        }
      }
    }

    function normalizeSub(sub) {
      if (!sub) return '';
      sub = String(sub).trim().toLowerCase();
      if (sub === 'lí' || sub === 'lý' || sub === 'vật lý' || sub === 'vật lí') return 'ly';
      if (sub === 'toán' || sub === 'toán học') return 'toan';
      if (sub === 'ngữ văn' || sub === 'văn') return 'van';
      if (sub === 'tiếng anh' || sub === 'anh') return 'anh';
      return sub;
    }
    const group1_ClassFree = [], group2_SubjectFree = [], busySubList = [];
    const cleanTargetSubject = normalizeSub(targetSubject);
    staffList.forEach(s => {
      const nameKey = s.name.toLowerCase();
      const isFreeOnTKB = !busyOnTKB.has(nameKey);
      const lichNghiBusyReason = busyByLichNghi[nameKey];
      const sSubjectClean = normalizeSub(s.subject);
      const isSameSubject = (cleanTargetSubject && sSubjectClean === cleanTargetSubject);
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

    function normalizeSub(sub) {
      if (!sub) return '';
      sub = String(sub).trim().toLowerCase();
      if (sub === 'lí' || sub === 'lý' || sub === 'vật lý' || sub === 'vật lí') return 'ly';
      if (sub === 'toán' || sub === 'toán học') return 'toan';
      if (sub === 'ngữ văn' || sub === 'văn') return 'van';
      if (sub === 'tiếng anh' || sub === 'anh' || sub === 'ngoại ngữ') return 'anh';
      if (sub === 'hóa' || sub === 'hoá' || sub === 'hóa học') return 'hoa';
      if (sub === 'sinh' || sub === 'sinh học') return 'sinh';
      if (sub === 'sử' || sub === 'lịch sử') return 'su';
      if (sub === 'địa' || sub === 'địa lí' || sub === 'địa lý') return 'dia';
      return sub;
    }
    function normalizeClassName(name) {
      return String(name || '').trim().toLowerCase().replace(/lớp/g, '').replace(/[^a-z0-9]/g, '');
    }

    const staffData = staffSheet.getDataRange().getValues();
    let teacherBCode = '', teacherBSubject = '', teacherASubject = '';
    for (let i = 1; i < staffData.length; i++) {
      const code = String(staffData[i][0] || '').trim();
      const name = String(staffData[i][1] || '').trim();
      const subj = String(staffData[i][3] || '').trim();
      if (name.toLowerCase() === String(teacherBName || '').trim().toLowerCase()) {
        teacherBCode = code; teacherBSubject = subj;
      }
      if (code.toUpperCase() === String(teacherACode || '').trim().toUpperCase()) {
        teacherASubject = subj;
      }
    }
    if (!teacherBCode) return 'Chưa dạy bù';
    const cleanTargetSub = normalizeSub(targetSubject || teacherASubject || teacherBSubject);

    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];
    const cleanTargetClass = normalizeClassName(targetClass);
    const targetGradeMatch = cleanTargetClass.match(/^\d+/);
    const targetGrade = targetGradeMatch ? targetGradeMatch[0] : '';

    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassName(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }
    let currentThu = '';
    const scheduleB_SameClass = [], scheduleB_SameSubject = [], scheduleA_busy = {};
    for (let i = 1; i < tkbData.length; i++) {
      const colA = String(tkbData[i][0] || '').trim();
      const colB = String(tkbData[i][1] || '').trim();
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        currentThu = matchThu ? matchThu : colA;
      }
      const periodNum = parseInt(colB.replace(/\D/g, '')) || 0;
      if (!currentThu || !periodNum) continue;
      for (let j = 2; j < tkbHeaders.length; j++) {
        const cellVal = String(tkbData[i][j] || '').trim();
        if (!cellVal) continue;
        const lastHyphen = cellVal.lastIndexOf('-');
        if (lastHyphen === -1) continue;
        const cellSubject = cellVal.substring(0, lastHyphen).trim();
        const tCode = cellVal.substring(lastHyphen + 1).trim();
        const classNameHeader = String(tkbHeaders[j] || '').trim();
        if (tCode.toUpperCase() === String(teacherACode || '').trim().toUpperCase()) {
          scheduleA_busy[currentThu + '_' + periodNum] = true;
        }
        if (tCode.toUpperCase() === teacherBCode.toUpperCase()) {
          if (j === classColIndex) {
            scheduleB_SameClass.push({ thu: currentThu, tiet: periodNum, lop: classNameHeader, mon: cellSubject });
          } else {
            const isSameSub = !cleanTargetSub || (normalizeSub(cellSubject) === cleanTargetSub);
            if (isSameSub) {
              const clsNorm = normalizeClassName(classNameHeader);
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
      const key1 = slot1.thu + '_' + slot1.tiet;
      if (!scheduleA_busy[key1]) {
        const thuDisp1 = /^\d+$/.test(String(slot1.thu)) ? ('Thứ ' + slot1.thu) : slot1.thu;
        return thuDisp1 + ' (Tiết ' + slot1.tiet + ', Lớp ' + slot1.lop + ')';
      }
    }
    scheduleB_SameSubject.sort((a, b) => {
      if (b.sameGrade !== a.sameGrade) return b.sameGrade - a.sameGrade;
      return (parseInt(a.thu) || 0) - (parseInt(b.thu) || 0) || (a.tiet - b.tiet);
    });
    for (const slot2 of scheduleB_SameSubject) {
      const key2 = slot2.thu + '_' + slot2.tiet;
      if (!scheduleA_busy[key2]) {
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
    if (hasDateFilter && !key) { excluded++; return; }   // ngày không đọc được: báo cho người dùng, không bỏ im lặng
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

  // Chống ghi trùng: cùng học sinh, cùng ngày, cùng tập lỗi (ví dụ bấm Lưu hai lần).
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
  // Kiểm tra quyền TRƯỚC khi tra cứu học sinh, để không lộ việc học sinh có tồn tại hay không.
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
  const sh = getSheetOrCreate_(SHEETS.DISCIPLINE,
    ['Ngày', 'Mã HS', 'Lớp', 'Họ tên', 'Nội dung', 'Điểm', 'Người ghi nhận']);
  sh.appendRow([new Date(), text_(students[0][0]), className, studentName, content, points, identity.name]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã lưu ghi nhận nề nếp.' };
}


// ===================== 10_Plan.gs =====================
function getPlanFolder_(folderName) {
  const sheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const sheetFile = DriveApp.getFileById(sheetId);

  const parents = sheetFile.getParents();
  const parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  const matchingFolders = parentFolder.getFoldersByName(folderName);
  if (matchingFolders.hasNext()) {
    return matchingFolders.next();
  }

  return parentFolder.createFolder(folderName);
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
    weeks:  plans.filter(p => p.type === 'week')
  };
}

function uploadActionPlan_(data) {
  const type = text_(data.type);
  let id = text_(data.id);
  const periodNum = Number(data.periodNum) || 0;
  const planTitle = sanitizeText_(data.title, 200);
  const fileName = text_(data.fileName);
  if (id && !/^[MW]-\d{1,4}$/i.test(id)) {
    return { success: false, error: 'Mã kế hoạch không hợp lệ.' };
  }
  id = id.toUpperCase();
  const base64 = text_(data.fileData).split(',').pop();
  const maxBase64Length = Math.ceil((CONFIG.MAX_FILE_BYTES) / 3) * 4;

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
  // PDF hợp lệ luôn kết thúc bằng %%EOF; file bị cắt cụt sẽ không mở được.
  const tail = Utilities.newBlob(bytes.slice(Math.max(0, bytes.length - 4096))).getDataAsString();
  if (tail.indexOf('%%EOF') === -1) {
    return { success: false, error: 'Tệp PDF bị hỏng hoặc không đầy đủ (thiếu phần kết thúc).' };
  }
  const folderName = type === 'month' ? 'KH THANG' : 'KH TUAN';
  const targetFolder = getPlanFolder_(folderName);
  const safeName = safeFileName_(fileName, 120);
  const file = targetFolder.createFile(Utilities.newBlob(bytes, 'application/pdf', safeName));

  const rows = sh.getDataRange().getValues();
  let index = -1;
  if (id) {
    index = rows.findIndex((row, rowIndex) =>
      rowIndex > 0 && text_(row[0]) === id && text_(row[1]) === type);
  }
  const now = new Date();
  if (index < 1) {
    if (!id) {
      const prefix = type === 'month' ? 'M-' : 'W-';
      let maxNum = 0;
      rows.slice(1).forEach(r => {
        const rId = text_(r[0]).toUpperCase();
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
    if (previousId) { try { DriveApp.getFileById(previousId).setTrashed(true); } catch (e) {} }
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
  const rows = sh.getDataRange().getValues();
  const targetRow = rows.slice(1).find(r =>
    text_(r[0]) === id && (!type || text_(r[1]) === type));
  if (!targetRow || !text_(targetRow[5])) {
    throw new Error('Kế hoạch này chưa có tệp đính kèm trên Google Drive.');
  }
  const fileId = text_(targetRow[5]);
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  return {
    success: true,
    fileName: text_(targetRow[4]) || file.getName(),
    fileData: Utilities.base64Encode(blob.getBytes())
  };
}


// ===================== 11_InitialData.gs =====================
function getInitialData(identity) {
  const ss = getSS_();
  const sheetKho = ss.getSheetByName(SHEETS.KPI_WAREHOUSE) || ss.getSheetByName('kho KPI');
  const tasks = [];
  if (sheetKho) {
    const rawKho = sheetKho.getDataRange().getValues();
    for (let i = 1; i < rawKho.length; i++) {   // dòng 0 là tiêu đề
      const id = text_(rawKho[i][0]);
      if (id && !id.toUpperCase().includes('MÃ VIỆC') && !id.toUpperCase().includes('BẢNG')) {
        tasks.push({
          id: id,
          title: text_(rawKho[i][1]),
          desc: text_(rawKho[i][2]),
          score: Number(rawKho[i][3]) || 0,
          deadline: formatSheetDate_(rawKho[i][4]),
          quota: Number(rawKho[i][5]) || 0,
          status: text_(rawKho[i][6]) || STATUS.KPI_TODO,
          creatorName: text_(rawKho[i][7]) || 'Ban Giám Hiệu'
        });
      }
    }
  }

  const sheetData = ss.getSheetByName(SHEETS.KPI_DATA);
  const registrations = [];
  if (sheetData) {
    const rawData = sheetData.getDataRange().getValues();
    for (let i = 1; i < rawData.length; i++) {
      if (rawData[i][0] && rawData[i][1] &&
          (!identity || identity.permissions.includes(PERMISSIONS.KPI_READ_ALL) ||
           text_(rawData[i][1]).toUpperCase() === identity.code.toUpperCase())) {
        registrations.push({
          rowIndex: i + 1,
          taskId: String(rawData[i][0]).trim(),
          teacherCode: String(rawData[i][1]).trim(),
          teacherName: String(rawData[i][2] || '').trim(),
          level: String(rawData[i][3] || STATUS.KPI_DOING).trim(),
          baseScore: Number(rawData[i][4]) || 0,
          finalScore: (rawData[i][5] !== '' && rawData[i][5] !== null && rawData[i][5] !== undefined)
            ? Number(rawData[i][5]) : null,
          evidence: String(rawData[i][6] || '').trim()
        });
      }
    }
  }

  const sheetNS = ss.getSheetByName(SHEETS.STAFF);
  const staff = [];
  if (sheetNS) {
    const rawNS = sheetNS.getDataRange().getValues();
    const isBgh = identity.permissions.includes(PERMISSIONS.KPI_READ_ALL);
    for (let i = 2; i < rawNS.length; i++) {
      if (rawNS[i][0]) {
        const pos = String(rawNS[i][5] || '').trim();
        const posU = pos.toUpperCase();
        const isBghStaff = /BGH|HIỆU TRƯỞNG|PHT|PHÓ HIỆU TRƯỞNG/.test(posU);
        // Email và lớp chủ nhiệm của người khác chỉ BGH được thấy.
        const code = String(rawNS[i][0]).trim();
        staff.push({
          code: code,
          name: String(rawNS[i][1] || '').trim(),
          email: isBgh ? String(rawNS[i][2] || '').trim().toLowerCase() : '',
          subject: String(rawNS[i][3] || '').trim(),
          group: String(rawNS[i][4] || '').trim(),
          department: String(rawNS[i][4] || '').trim(),
          role: isBghStaff ? 'BGH' : (pos || 'GV'),
          position: pos,
          isTTCM: /TTCM|TỔ TRƯỞNG/.test(posU),
          homeroom: (isBgh || code === identity.code) ? String(rawNS[i][6] || '').trim() : ''
        });
      }
    }
  }

  const violationHeader = (sheetRows_(SHEETS.VIOLATIONS)[0]) || [];
  const actionPlans = getActionPlan_();

  return {
    success: true,
    user: identity,
    permissions: identity.permissions,
    tasks: tasks,
    registrations: registrations,
    staff: staff,
    students: getStudents_(identity),
    violationTypes: violationHeader.slice(4).filter(Boolean).map(text_),
    disciplines: getDiscipline_(identity),
    leaveRequests: getLeaveRequests_(identity),
    monthPlans: actionPlans.months,
    weekPlans: actionPlans.weeks
  };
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
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_MAINT_KEY) return text_(rows[i][1]) === 'true';
  }
  return false;
}

function setWriteMaintenance_(on) {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_MAINT_KEY) {
      sh.getRange(i + 1, 2).setValue(on ? 'true' : 'false');
      return;
    }
  }
  sh.appendRow([META_MAINT_KEY, on ? 'true' : 'false']);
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
  // SPREADSHEET_ID: chỉ điền nếu chưa có. CLIENT_ID KHÔNG được hardcode: phải khớp với biến môi trường CLIENT_ID lúc build frontend.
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
  systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);   // AuditLog ở file hệ thống
  ensureSessionSheet_();                                // Sessions ở file hệ thống
  installTriggers();
  Logger.log('✅ Setup xong. CLIENT_ID = ' + props.getProperty('CLIENT_ID'));
}

function ensureSheet_(name, headers) {
  let sh = getSS_().getSheetByName(name);
  if (!sh) {
    sh = getSS_().insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function installTriggers() {
  const managed = ['backupDaily_', 'scheduledMaintenanceWindow', 'cleanupExpiredSessions_'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (managed.includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('backupDaily_')
    .timeBased().atHour(0).nearMinute(5).everyDays(1).create();

  if (CONFIG.MAINTENANCE_ENABLED) {
    ScriptApp.newTrigger('scheduledMaintenanceWindow')
    .timeBased().atHour(0).nearMinute(0).everyDays(1).create();
  }

  ScriptApp.newTrigger('cleanupExpiredSessions_')
    .timeBased().atHour(2).nearMinute(0).everyDays(1).create();

  Logger.log('✅ Triggers đã được cài.');
}

function testBackupNow() {
  backupDaily_();
  Logger.log('✅ Backup test xong.');
}

function testAuditNow() {
  const identity = {
    email: 'test@x', code: 'TEST', name: 'Test'
  };
  appendAudit_(identity, 'test', 'SheetX', 'key1', null, { ok: true }, 'req-test', 0);
  Logger.log('✅ Test audit xong. Xem sheet AuditLog.');
}


// ===================== 14_Session.gs =====================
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
