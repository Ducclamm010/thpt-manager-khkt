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
