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
