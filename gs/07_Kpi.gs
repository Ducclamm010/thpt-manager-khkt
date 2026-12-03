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
