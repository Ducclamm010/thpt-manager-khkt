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
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, 'GMT+7', 'dd/MM/yyyy');
  }
  return text_(value);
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

  m = source.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return m ? parseApiDate_(m[3] + '-' + m[2] + '-' + m[1]) : null;
}

function isoNow_() {
  return Utilities.formatDate(new Date(), 'GMT+7', "yyyy-MM-dd'T'HH:mm:ss");
}

function getOrCreateFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function safeFileName_(name, maxLen) {
  const clean = String(name || '').replace(/[\\/:*?"<>|]/g, '_').trim();
  return clean.slice(0, maxLen || 120) || 'file';
}
