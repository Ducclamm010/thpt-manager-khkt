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
