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
