const fs = require('fs');
const path = require('path');

const MAPPING = {
  '1':  process.env.TITLE           || 'Cổng Thông Tin & Quản Lý Toàn Diện - THPT Trần Phú',
  '2':  process.env.APP_TITLE       || 'CỔNG THÔNG TIN & ĐIỀU HÀNH',
  '3':  process.env.SCHOOL_FULL_NAME|| 'Trường THPT Trần Phú - Tỉnh Lào Cai',
  '4':  process.env.BANNER_TAGLINE  || 'Cổng Giáo Dục Số & Điều Hành Tác Nghiệp',
  '5':  process.env.SCHOOL_NAME     || 'TRƯỜNG THPT TRẦN PHÚ',
  '6':  process.env.SCHOOL_DESC     || 'Hệ thống số hóa toàn diện: Quản lý nhiệm vụ; đăng ký nghỉ và theo dõi lịch dạy thay, dạy bù; nề nếp học sinh; kế hoạch hoạt động giáo dục nhà trường.',
  '7':  process.env.SCHOOL_LOCATION || '📍 Tỉnh Lào Cai',
  '8':  process.env.SCHOOL_YEAR     || '🎓 Năm học hiện hành',
  '9':  process.env.API_URL          || 'https://script.google.com/macros/s/AKfycbxc2Ti5mRkVRTrUCutklXQzd5CCEuQxK2s3KIt2ahyeNOJfaloaFazu-Zgb8eLcBZd7/exec',
  '10': (process.env.CLIENT_ID       || '823837199328-abdc9isi91meo9oudg3d4emfoqcaea8k.apps.googleusercontent.com').replace(/\s+/g, '')
};

const SRC = fs.existsSync('src/index.html') ? 'src/index.html' : 'index.html';
const OUT_DIR = 'public';
let html = fs.readFileSync(SRC, 'utf8');

const keys = Object.keys(MAPPING).sort((a, b) => b.length - a.length);

for (const key of keys) {
  const rawValue = String(MAPPING[key]);
  const safeValue = rawValue
    .replace(/\\/g, '\\\\')
    .replace(/"/g, '\\"')
    .replace(/\n/g, '\\n')
    .replace(/\r/g, '');
  html = html.split(`{${key}}`).join(safeValue);
}

if (!fs.existsSync(OUT_DIR)) fs.mkdirSync(OUT_DIR, { recursive: true });
fs.writeFileSync(path.join(OUT_DIR, 'index.html'), html);

['logo.jpg', 'banner.jpg', 'favicon.ico'].forEach(f => {
  if (fs.existsSync(f)) fs.copyFileSync(f, path.join(OUT_DIR, f));
});

console.log('✅ Build xong → public/index.html');
console.log('   Đã thay ' + keys.length + ' placeholder:');
keys.forEach(k => {
  const v = MAPPING[k].length > 60 ? MAPPING[k].slice(0, 57) + '...' : MAPPING[k];
  console.log(`   {${k}} → ${v}`);
});
