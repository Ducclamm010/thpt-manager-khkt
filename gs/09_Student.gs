function getStudents_(identity) {
  return sheetRows_(SHEETS.STUDENTS).slice(1)
    .filter(row => row[0] && (identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL) ||
      text_(row[1]).toLowerCase() === identity.homeroom.toLowerCase()))
    .map(row => ({ maHS: text_(row[0]), lop: text_(row[1]), hoTen: text_(row[2]) }));
}

function getStudentViolations_(identity, filters) {
  const sheet = sheet_(SHEETS.VIOLATIONS);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, data: [] };
  const values = sheet.getDataRange().getValues();
  const fromDate = parseApiDate_(filters.fromDate);
  const toDate = parseApiDate_(filters.toDate);
  const code = text_(filters.maHS).toLowerCase();
  const name = text_(filters.hoTen).toLowerCase();
  const requestedClass = text_(filters.className || filters.lop).toLowerCase();
  const isBgh = identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL) || identity.role === 'BGH';
  if (!isBgh && requestedClass && requestedClass !== identity.homeroom.toLowerCase()) {
    throw new Error('Bạn chỉ được tra cứu lớp chủ nhiệm.');
  }
  const types = values[0].slice(4);
  const data = values.slice(1).map((row, index) => {
    const date = formatSheetDate_(row[1]);
    return {
      rowIndex: index + 2, maHS: text_(row[0]), date: date,
      class: text_(row[2]), student: text_(row[3]),
      errors: types.filter((label, typeIndex) => label && Number(row[typeIndex + 4]) > 0).map(text_)
    };
  }).filter(item => item.maHS && item.student)
    .filter(item => isBgh || item.class.toLowerCase() === identity.homeroom.toLowerCase())
    .filter(item => !code || item.maHS.toLowerCase().includes(code))
    .filter(item => !name || item.student.toLowerCase().includes(name))
    .filter(item => !requestedClass || item.class.toLowerCase() === requestedClass)
    .filter(item => {
      const date = parseApiDate_(item.date);
      return (!fromDate || (date && date >= fromDate)) && (!toDate || (date && date <= toDate));
    })
    .map(item => Object.assign({}, item, { ngay: item.date, lop: item.class, hoTen: item.student }));
  return { success: true, data: data };
}

function saveViolation_(identity, data) {
  const studentsSheet = sheet_(SHEETS.STUDENTS);
  const targetSheet = sheet_(SHEETS.VIOLATIONS);
  if (!studentsSheet || !targetSheet) return { success: false, error: 'Thiếu sheet HS hoặc dataHS.' };
  const code = text_(data.maHS);
  const student = studentsSheet.getDataRange().getValues().slice(1)
    .find(row => text_(row[0]) === code);
  if (!student) return { success: false, error: 'Không tìm thấy học sinh trong sheet HS.' };
  const className = text_(student[1]);
  if (!identity.permissions.includes(PERMISSIONS.STUDENT_WRITE_ALL) &&
      className.toLowerCase() !== identity.homeroom.toLowerCase()) {
    throw new Error('Bạn chỉ được ghi nhận học sinh thuộc lớp chủ nhiệm.');
  }
  const header = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0];
  const validTypes = header.slice(4).filter(Boolean).map(text_);
  const selected = Array.isArray(data.selectedErrors) ? data.selectedErrors.map(text_) : [];
  if (!selected.length || selected.some(error => !validTypes.includes(error))) {
    return { success: false, error: 'Danh sách lỗi vi phạm không hợp lệ theo tiêu đề sheet dataHS.' };
  }
  const date = parseApiDate_(data.ngay);
  if (!date) return { success: false, error: 'Ngày vi phạm không hợp lệ.' };
  const row = [code, date, className, text_(student[2])];
  validTypes.forEach(type => row.push(selected.includes(type) ? 1 : ''));
  targetSheet.appendRow(row);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã lưu ghi nhận vi phạm.' };
}

function getDiscipline_(identity) {
  return sheetRows_(SHEETS.DISCIPLINE).slice(1)
    .filter(row => row[1] && (identity.permissions.includes(PERMISSIONS.STUDENT_READ_ALL) ||
      text_(row[2]).toLowerCase() === identity.homeroom.toLowerCase()))
    .map(row => ({
      date: formatSheetDate_(row[0]), studentCode: text_(row[1]), class: text_(row[2]),
      student: text_(row[3]), content: text_(row[4]), points: Number(row[5]) || 0,
      recorder: text_(row[6])
    }));
}

function saveDiscipline_(identity, data) {
  const className = text_(data.class);
  const studentName = text_(data.student);
  const students = sheetRows_(SHEETS.STUDENTS).slice(1).filter(row =>
    text_(row[1]).toLowerCase() === className.toLowerCase() &&
    text_(row[2]).toLowerCase() === studentName.toLowerCase());
  if (students.length !== 1) {
    return { success: false, error: 'Không tìm thấy duy nhất một học sinh phù hợp trong sheet HS.' };
  }
  if (!identity.permissions.includes(PERMISSIONS.STUDENT_WRITE_ALL) &&
      className.toLowerCase() !== identity.homeroom.toLowerCase()) {
    throw new Error('Bạn chỉ được ghi nhận học sinh thuộc lớp chủ nhiệm.');
  }
  const content = text_(data.content);
  const points = Number(data.points);
  if (!content || content.length > 1000 || !Number.isFinite(points) || Math.abs(points) > 100) {
    return { success: false, error: 'Nội dung hoặc điểm nề nếp chưa hợp lệ.' };
  }
  const sh = getSheetOrCreate_(SHEETS.DISCIPLINE,
    ['Ngày', 'Mã HS', 'Lớp', 'Họ tên', 'Nội dung', 'Điểm', 'Người ghi nhận']);
  sh.appendRow([new Date(), text_(students[0][0]), className, studentName, content, points, identity.name]);
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã lưu ghi nhận nề nếp.' };
}
