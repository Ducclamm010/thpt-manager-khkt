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
