const fs = require('fs');
const path = require('path');

// CLIENT_ID bắt buộc và phải khớp với CLIENT_ID trong Script Properties của Apps Script.
// Không dùng giá trị mặc định: một giá trị sai sẽ làm mọi lần đăng nhập thất bại.
const CLIENT_ID = "823837199328-abdc9isi91meo9oudg3d4emfoqcaea8k.apps.googleusercontent.com"
const MAPPING = {
  '1':  process.env.TITLE           || 'Cổng Thông Tin & Quản Lý Toàn Diện - THPT X',
  '2':  process.env.APP_TITLE       || 'CỔNG THÔNG TIN & ĐIỀU HÀNH',
  '3':  process.env.SCHOOL_FULL_NAME|| 'Trường THPT X - Tỉnh Y',
  '4':  process.env.BANNER_TAGLINE  || 'Cổng Giáo Dục Số & Điều Hành Tác Nghiệp',
  '5':  process.env.SCHOOL_NAME     || 'TRƯỜNG THPT X',
  '6':  process.env.SCHOOL_DESC     || 'Hệ thống số hóa toàn diện: Quản lý nhiệm vụ; đăng ký nghỉ và theo dõi lịch dạy thay, dạy bù; nề nếp học sinh; kế hoạch hoạt động giáo dục nhà trường.',
  '7':  process.env.SCHOOL_LOCATION || '📍 Tỉnh Y',
  '8':  process.env.SCHOOL_YEAR     || '🎓 Năm học hiện hành',
  '9':  process.env.API_URL          || 'https://script.google.com/macros/s/AKfycbzVj4u8bEwPK_Z5uf27MA-S0a8ZL6MUjNaHcIITYsm2HbigGSu0aBdwhPibDgVfY7yJ/exec',
  '10': CLIENT_ID
};

// Placeholder 1–8 nằm trong thẻ HTML (title, h1, p...) => escape kiểu HTML.
// Placeholder 9–10 nằm trong chuỗi JavaScript => escape kiểu JS.
const HTML_KEYS = new Set(['1', '2', '3', '4', '5', '6', '7', '8']);

const escHtml = s => s
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  .replace(/"/g, '&quot;').replace(/'/g, '&#39;');

const escJs = s => s
  .replace(/\\/g, '\\\\').replace(/"/g, '\\"')
  .replace(/\r/g, '').replace(/\n/g, '\\n')
  .replace(/</g, '\\u003c').replace(/>/g, '\\u003e')
  .replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');

const SRC = fs.existsSync('src/index.html') ? 'src/index.html' : 'index.html';
const OUT_DIR = 'public';
let html = fs.readFileSync(SRC, 'utf8');

const keys = Object.keys(MAPPING).sort((a, b) => b.length - a.length);
// Placeholder dạng {{N}} (không đụng vào quantifier regex như \d{4} trong JS).
for (const key of keys) {
  const raw = String(MAPPING[key]);
  const safe = HTML_KEYS.has(key) ? escHtml(raw) : escJs(raw);
  html = html.split(`{{${key}}}`).join(safe);
}
const leftover = html.match(/\{\{\d+\}\}/g);
if (leftover) {
  console.error('❌ Còn placeholder chưa thay: ' + [...new Set(leftover)].join(', '));
  process.exit(1);
}

if (!fs.existsSync(OUT_DIR)) fs.mkdirSync(OUT_DIR, { recursive: true });
fs.writeFileSync(path.join(OUT_DIR, 'index.html'), html);

['logo.jpg', 'banner.jpg', 'favicon.ico'].forEach(f => {
  if (fs.existsSync(f)) fs.copyFileSync(f, path.join(OUT_DIR, f));
});

console.log('✅ Build xong → public/index.html');
console.log('   Đã thay ' + keys.length + ' placeholder (CLIENT_ID = ' + CLIENT_ID.slice(0, 12) + '…).');
