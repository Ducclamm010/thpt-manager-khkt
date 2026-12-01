function getLeaveRequests_(identity) {
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const grouped = {};
  sheet.getDataRange().getValues().slice(1).forEach((row, index) => {
    const id = text_(row[0]);
    if (!id) return;
    const ticket = grouped[id] || (grouped[id] = {
      id: id, teacherCode: text_(row[1]), teacherName: text_(row[2]), subject: text_(row[3]),
      department: text_(row[4]), reasonCategory: text_(row[5]), reason: text_(row[6]),
      status: text_(row[17]) || STATUS.LEAVE_PENDING_TTCM, periods: []
    });
    ticket.periods.push({
      rowIndex: index + 2, leaveDate: formatSheetDate_(row[8]), dayOfWeek: '',
      session: text_(row[9]), class: text_(row[10]), periodTKB: row[11],
      periodPPCT: row[12], lessonName: text_(row[13]), subTeacher: text_(row[14]),
      subSubject: text_(row[15]) || '',
      makeupSchedule: text_(row[16]) || 'Chưa dạy bù',
      subject: text_(row[3])
    });
  });
  return Object.keys(grouped).map(id => {
    const ticket = grouped[id];
    const canRead = identity.permissions.includes(PERMISSIONS.LEAVE_READ_ALL) ||
      ticket.teacherCode.toUpperCase() === identity.code.toUpperCase() ||
      ticket.periods.some(period => period.subTeacher.toLowerCase() === identity.name.toLowerCase()) ||
      (identity.permissions.includes(PERMISSIONS.LEAVE_READ_DEPT) &&
        ticket.department.toLowerCase() === identity.department.toLowerCase());
    if (!canRead) return null;
    ticket.classesTeaching = [...new Set(ticket.periods.map(p => p.class).filter(Boolean))].join(', ');
    ticket.timeDisplay = [...new Set(ticket.periods.map(p => p.leaveDate))].join('; ');
    ticket.periods.forEach(period => {
      const date = parseApiDate_(period.leaveDate);
      if (date) period.dayOfWeek = ['Chủ nhật','Thứ 2','Thứ 3','Thứ 4','Thứ 5','Thứ 6','Thứ 7'][date.getDay()];
    });
    return ticket;
  }).filter(Boolean);
}

function createLeaveRequest_(identity, ticket) {
  if (!ticket || !Array.isArray(ticket.periods) || ticket.periods.length === 0) {
    throw new Error('Dữ liệu đơn xin nghỉ hoặc danh sách tiết nghỉ không hợp lệ.');
  }
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet) throw new Error('Không tìm thấy sheet LichNghi trên bảng tính.');

  const lastRow = sheet.getLastRow();
  let maxIndex = 0;
  if (lastRow > 1) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    ids.forEach(row => {
      const m = String(row[0] || '').trim().match(/^DN-(\d+)$/i);
      if (m) { const num = parseInt(m[1], 10); if (num > maxIndex) maxIndex = num; }
    });
  }
  const newId = 'DN-' + String(maxIndex + 1).padStart(3, '0');

  const rowsToAppend = [];
  const teacherCode = identity.code;
  const teacherName = identity.name;
  const subject = identity.subject;
  const department = identity.department;
  const reasonCategory = text_(ticket.reasonCategory || 'Việc riêng');
  const reasonDetail = text_(ticket.reason || '');
  ticket.periods.forEach(p => {
    const leaveDate = parseApiDate_(p.leaveDate || p.rawDate);
    const dateFormatted = formatSheetDate_(leaveDate) || text_(p.leaveDate);
    rowsToAppend.push([
      newId, teacherCode, teacherName,
      text_(p.subject || subject), department, reasonCategory, reasonDetail,
      new Date(), dateFormatted,
      text_(p.session || 'Sáng'), text_(p.class),
      Number(p.periodTKB) || 1, Number(p.periodPPCT) || 1, text_(p.lessonName),
      '', '', 'Chưa dạy bù',
      STATUS.LEAVE_PENDING_TTCM, new Date()
    ]);
  });
  if (rowsToAppend.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length)
      .setValues(rowsToAppend);
  }
  SpreadsheetApp.flush();
  return { success: true, id: newId };
}

function updateLeaveStatus_(identity, data) {
  const sheet = sheet_(SHEETS.LEAVE);
  if (!sheet) return { success: false, error: 'Thiếu sheet LichNghi.' };
  const ticketId = text_(data.ticketId);
  const rows = sheet.getDataRange().getValues();
  const matches = [];
  rows.slice(1).forEach((row, index) => {
    if (text_(row[0]) === ticketId) matches.push({ row: row, index: index + 2 });
  });
  if (!matches.length) return { success: false, error: 'Không tìm thấy đơn nghỉ.' };
  const status = text_(data.status);
  const currentStatuses = new Set(matches.map(m => text_(m.row[17])));

  if (status === STATUS.LEAVE_PENDING_BGH) {
    const department = text_(matches[0].row[4]);
    if (!identity.permissions.includes(PERMISSIONS.LEAVE_ASSIGN) ||
        (!identity.permissions.includes(PERMISSIONS.LEAVE_READ_ALL) &&
         department.toLowerCase() !== identity.department.toLowerCase())) {
      throw new Error('Bạn không có quyền phân công dạy thay cho đơn này.');
    }
    if (!currentStatuses.has(STATUS.LEAVE_PENDING_TTCM) ||
        !Array.isArray(data.periods) || data.periods.length !== matches.length) {
      throw new Error('Trạng thái đơn hoặc dữ liệu dạy thay không còn hợp lệ.');
    }
    data.periods.forEach((period, index) => {
      if (!text_(period.subTeacher)) throw new Error('Mỗi tiết phải có giáo viên dạy thay.');
      sheet.getRange(matches[index].index, 15, 1, 3).setValues([[
        text_(period.subTeacher).slice(0, 100),
        text_(period.subSubject || '').slice(0, 50),
        text_(period.makeupSchedule || 'Chưa dạy bù').slice(0, 200)
      ]]);
    });
  } else if (status === STATUS.LEAVE_APPROVED) {
    if (!identity.permissions.includes(PERMISSIONS.LEAVE_APPROVE) ||
        !currentStatuses.has(STATUS.LEAVE_PENDING_BGH)) {
      throw new Error('Chỉ BGH mới được duyệt đơn đang chờ phê duyệt.');
    }
  } else {
    throw new Error('Trạng thái duyệt đơn không hợp lệ.');
  }
  matches.forEach(match => {
    sheet.getRange(match.index, 18).setValue(status);
    sheet.getRange(match.index, 19).setValue(new Date());
  });
  SpreadsheetApp.flush();
  return { success: true, message: 'Đã cập nhật trạng thái đơn nghỉ.' };
}

function LayLichDayTheoNgay(teacherCode, dateStr) {
  const sheetTKB = sheet_(SHEETS.TKB);
  if (!sheetTKB) return [];
  const parts = dateStr.includes('-') ? dateStr.split('-') : dateStr.split('/');
  const d = parts[0].length === 4
    ? new Date(parts[0], parts[1] - 1, parts[2])
    : new Date(parts[2], parts[1] - 1, parts[0]);
  const dayOfWeekNum = d.getDay();
  if (dayOfWeekNum === 0) return [];
  const targetDayNum = dayOfWeekNum + 1;
  const data = sheetTKB.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  const result = [];
  let currentThu = '';
  for (let i = 1; i < data.length; i++) {
    const colA = String(data[i][0]).trim();
    const colB = String(data[i][1]).trim();
    if (colA !== '') currentThu = colA;
    if (parseInt(currentThu) === targetDayNum) {
      const periodNum = parseInt(colB.replace(/\D/g, '')) || 1;
      for (let j = 2; j < headers.length; j++) {
        const className = String(headers[j]).trim();
        const cellVal = String(data[i][j]).trim();
        if (!cellVal) continue;
        const lastHyphenIdx = cellVal.lastIndexOf('-');
        if (lastHyphenIdx !== -1) {
          const tCode = cellVal.substring(lastHyphenIdx + 1).trim();
          const subjectName = cellVal.substring(0, lastHyphenIdx).trim();
          if (tCode.toUpperCase() === teacherCode.toUpperCase()) {
            result.push({
              session: periodNum <= 5 ? 'Sáng' : 'Chiều',
              dayOfWeek: 'Thứ ' + targetDayNum,
              leaveDate: dateStr,
              class: className,
              periodTKB: periodNum,
              subject: subjectName,
              lessonName: ''
            });
          }
        }
      }
    }
  }
  result.sort((a, b) => a.periodTKB - b.periodTKB);
  return result;
}

function GoiYDayThayThongMinh(leaveDate, periodTKB, session, targetClass, targetSubject, currentTicketId) {
  try {
    const sheetTKB = sheet_(SHEETS.TKB);
    const staffSheet = sheet_(SHEETS.STAFF) || sheet_('staff');
    if (!sheetTKB || !staffSheet) return { group1: [], group2: [], busySubList: [] };

    function normalizeDateStr(dVal) {
      const parsed = parseApiDate_(dVal);
      if (parsed) return Utilities.formatDate(parsed, 'GMT+7', 'dd/MM/yyyy');
      return String(dVal || '').trim();
    }
    const targetDateNorm = normalizeDateStr(leaveDate);
    const targetSessionNorm = String(session || 'Sáng').trim().toLowerCase();
    const targetPeriodNum = Number(periodTKB) || 1;
    const currentTicketNorm = String(currentTicketId || '').trim().toUpperCase();

    const staffData = staffSheet.getDataRange().getValues();
    const staffMap = {}, staffList = [];
    for (let i = 1; i < staffData.length; i++) {
      const code = String(staffData[i][0] || '').trim();
      const name = String(staffData[i][1] || '').trim();
      const subject = String(staffData[i][3] || '').trim();
      if (!name || code.toUpperCase() === 'MÃ GV' || name.toUpperCase().includes('HỌ VÀ TÊN')) continue;
      const info = { name, code, subject };
      staffList.push(info);
      staffMap[name.toLowerCase()] = info;
      if (code) staffMap[code.toLowerCase()] = info;
    }

    const leaveRequestsSheet = sheet_(SHEETS.LEAVE) || sheet_('leaveRequests');
    const subCounts = {};
    staffList.forEach(s => { subCounts[s.name] = 0; });
    const busyByLichNghi = {};

    if (leaveRequestsSheet && leaveRequestsSheet.getLastRow() > 1) {
      const leaveData = leaveRequestsSheet.getDataRange().getValues();
      for (let i = 1; i < leaveData.length; i++) {
        const rowTicketId = String(leaveData[i][0] || '').trim().toUpperCase();
        const reqTeacherCode = String(leaveData[i][1] || '').trim().toLowerCase();
        const reqTeacherName = String(leaveData[i][2] || '').trim();
        const rowDateNorm = normalizeDateStr(leaveData[i][8]);
        const rowSessionNorm = String(leaveData[i][9] || 'Sáng').trim().toLowerCase();
        const rowClass = String(leaveData[i][10] || '').trim();
        const rowPeriodNum = Number(leaveData[i][11]) || 0;
        const subTeacher = String(leaveData[i][14] || '').trim();
        const rowStatus = String(leaveData[i][17] || '').trim().toUpperCase();
        if (rowStatus === 'REJECTED' || rowStatus === 'CANCELLED' || rowStatus === 'ĐÃ HỦY') continue;

        if (subTeacher && staffMap[subTeacher.toLowerCase()]) {
          const canonicalSubName = staffMap[subTeacher.toLowerCase()].name;
          subCounts[canonicalSubName] = (subCounts[canonicalSubName] || 0) + 1;
        }

        const isSameSlot = rowDateNorm === targetDateNorm &&
          rowPeriodNum === targetPeriodNum && rowSessionNorm === targetSessionNorm;

        if (isSameSlot) {
          if (reqTeacherName && staffMap[reqTeacherName.toLowerCase()]) {
            const absentKey = staffMap[reqTeacherName.toLowerCase()].name.toLowerCase();
            busyByLichNghi[absentKey] = 'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          } else if (reqTeacherCode && staffMap[reqTeacherCode]) {
            const absentKeyByCode = staffMap[reqTeacherCode].name.toLowerCase();
            busyByLichNghi[absentKeyByCode] = 'Đang có đơn xin nghỉ tiết này (Lớp ' + rowClass + ')';
          }

          const isCurrentEditingSlot = currentTicketNorm && rowTicketId === currentTicketNorm &&
            String(rowClass).toLowerCase() === String(targetClass || '').trim().toLowerCase();

          if (subTeacher && !isCurrentEditingSlot) {
            if (staffMap[subTeacher.toLowerCase()]) {
              const subKey = staffMap[subTeacher.toLowerCase()].name.toLowerCase();
              busyByLichNghi[subKey] = 'Đã xếp dạy thay Lớp ' + rowClass + ' (Đơn ' + rowTicketId + ')';
            } else {
              busyByLichNghi[subTeacher.toLowerCase()] = 'Đã xếp dạy thay Lớp ' + rowClass + ' (Đơn ' + rowTicketId + ')';
            }
          }
        }
      }
    }

    const d = parseApiDate_(leaveDate);
    if (!d) return { group1: [], group2: [], busySubList: [] };
    const dayOfWeekNum = d.getDay();
    if (isNaN(dayOfWeekNum) || dayOfWeekNum === 0) return { group1: [], group2: [], busySubList: [] };
    const targetDayNum = dayOfWeekNum + 1;

    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];

    function normalizeClassName(name) {
      return String(name || '').trim().toLowerCase().replace(/lớp/g, '').replace(/[^a-z0-9]/g, '');
    }
    const cleanTargetClass = normalizeClassName(targetClass);
    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassName(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }
    if (classColIndex === -1) return { group1: [], group2: [], busySubList: [] };

    const teachersTeachingThisClass = new Set();
    for (let i = 1; i < tkbData.length; i++) {
      const cellVal = String(tkbData[i][classColIndex] || '').trim();
      if (cellVal) {
        const lastHyphen = cellVal.lastIndexOf('-');
        const tCode = lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1).trim().toLowerCase() : cellVal.trim().toLowerCase();
        if (staffMap[tCode]) teachersTeachingThisClass.add(staffMap[tCode].name);
      }
    }

    const busyOnTKB = new Set();
    let currentThu = 0;
    for (let i = 1; i < tkbData.length; i++) {
      const colA = String(tkbData[i][0] || '').trim();
      const colB = String(tkbData[i][1] || '').trim();
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        if (matchThu) currentThu = parseInt(matchThu, 10);
      }
      if (currentThu === targetDayNum) {
        const pNum = parseInt(colB.replace(/\D/g, '')) || 0;
        const rowSession = pNum <= 5 ? 'sáng' : 'chiều';
        const normalizedPNum = pNum > 5 ? pNum - 5 : pNum;
        const isMatchingPeriod = (pNum === targetPeriodNum && (targetPeriodNum > 5 || rowSession === targetSessionNorm)) ||
          (targetSessionNorm === 'chiều' && pNum === (targetPeriodNum + 5)) ||
          (rowSession === targetSessionNorm && normalizedPNum === targetPeriodNum);
        if (isMatchingPeriod) {
          for (let j = 2; j < tkbHeaders.length; j++) {
            const cellVal = String(tkbData[i][j] || '').trim();
            if (cellVal) {
              const lastHyphen = cellVal.lastIndexOf('-');
              const tCode = lastHyphen !== -1 ? cellVal.substring(lastHyphen + 1).trim().toLowerCase() : cellVal.trim().toLowerCase();
              if (staffMap[tCode]) busyOnTKB.add(staffMap[tCode].name.toLowerCase());
            }
          }
        }
      }
    }

    function normalizeSub(sub) {
      if (!sub) return '';
      sub = String(sub).trim().toLowerCase();
      if (sub === 'lí' || sub === 'lý' || sub === 'vật lý' || sub === 'vật lí') return 'ly';
      if (sub === 'toán' || sub === 'toán học') return 'toan';
      if (sub === 'ngữ văn' || sub === 'văn') return 'van';
      if (sub === 'tiếng anh' || sub === 'anh') return 'anh';
      return sub;
    }
    const group1_ClassFree = [], group2_SubjectFree = [], busySubList = [];
    const cleanTargetSubject = normalizeSub(targetSubject);
    staffList.forEach(s => {
      const nameKey = s.name.toLowerCase();
      const isFreeOnTKB = !busyOnTKB.has(nameKey);
      const lichNghiBusyReason = busyByLichNghi[nameKey];
      const sSubjectClean = normalizeSub(s.subject);
      const isSameSubject = (cleanTargetSubject && sSubjectClean === cleanTargetSubject);
      const isTeachingTargetClass = teachersTeachingThisClass.has(s.name);
      if (isFreeOnTKB && !lichNghiBusyReason) {
        const candidate = { name: s.name, subject: s.subject, subCount: subCounts[s.name] || 0, status: 'FREE' };
        if (isTeachingTargetClass) group1_ClassFree.push(candidate);
        else if (isSameSubject) group2_SubjectFree.push(candidate);
      } else if (isFreeOnTKB && lichNghiBusyReason && (isTeachingTargetClass || isSameSubject)) {
        busySubList.push({
          name: s.name, subject: s.subject,
          subCount: subCounts[s.name] || 0, status: 'BUSY_LICHNGHI',
          busyReason: lichNghiBusyReason
        });
      }
    });
    const sortBySubCount = (a, b) => a.subCount - b.subCount;
    group1_ClassFree.sort(sortBySubCount);
    group2_SubjectFree.sort(sortBySubCount);
    return { group1: group1_ClassFree, group2: group2_SubjectFree, busySubList: busySubList };
  } catch (err) {
    Logger.log('Lỗi trong GoiYDayThayThongMinh: ' + err.message);
    return { group1: [], group2: [], busySubList: [] };
  }
}

function GoiYDayBu(teacherACode, teacherBName, leaveDate, targetClass, targetSubject) {
  try {
    const sheetTKB = sheet_(SHEETS.TKB);
    const staffSheet = sheet_(SHEETS.STAFF) || sheet_('staff');
    if (!sheetTKB || !staffSheet) return 'Chưa dạy bù';

    function normalizeSub(sub) {
      if (!sub) return '';
      sub = String(sub).trim().toLowerCase();
      if (sub === 'lí' || sub === 'lý' || sub === 'vật lý' || sub === 'vật lí') return 'ly';
      if (sub === 'toán' || sub === 'toán học') return 'toan';
      if (sub === 'ngữ văn' || sub === 'văn') return 'van';
      if (sub === 'tiếng anh' || sub === 'anh' || sub === 'ngoại ngữ') return 'anh';
      if (sub === 'hóa' || sub === 'hoá' || sub === 'hóa học') return 'hoa';
      if (sub === 'sinh' || sub === 'sinh học') return 'sinh';
      if (sub === 'sử' || sub === 'lịch sử') return 'su';
      if (sub === 'địa' || sub === 'địa lí' || sub === 'địa lý') return 'dia';
      return sub;
    }
    function normalizeClassName(name) {
      return String(name || '').trim().toLowerCase().replace(/lớp/g, '').replace(/[^a-z0-9]/g, '');
    }

    const staffData = staffSheet.getDataRange().getValues();
    let teacherBCode = '', teacherBSubject = '', teacherASubject = '';
    for (let i = 1; i < staffData.length; i++) {
      const code = String(staffData[i][0] || '').trim();
      const name = String(staffData[i][1] || '').trim();
      const subj = String(staffData[i][3] || '').trim();
      if (name.toLowerCase() === String(teacherBName || '').trim().toLowerCase()) {
        teacherBCode = code; teacherBSubject = subj;
      }
      if (code.toUpperCase() === String(teacherACode || '').trim().toUpperCase()) {
        teacherASubject = subj;
      }
    }
    if (!teacherBCode) return 'Chưa dạy bù';
    const cleanTargetSub = normalizeSub(targetSubject || teacherASubject || teacherBSubject);

    const tkbData = sheetTKB.getDataRange().getValues();
    const tkbHeaders = tkbData[0];
    const cleanTargetClass = normalizeClassName(targetClass);
    const targetGradeMatch = cleanTargetClass.match(/^\d+/);
    const targetGrade = targetGradeMatch ? targetGradeMatch[0] : '';

    let classColIndex = -1;
    for (let j = 2; j < tkbHeaders.length; j++) {
      if (normalizeClassName(tkbHeaders[j]) === cleanTargetClass) { classColIndex = j; break; }
    }
    let currentThu = '';
    const scheduleB_SameClass = [], scheduleB_SameSubject = [], scheduleA_busy = {};
    for (let i = 1; i < tkbData.length; i++) {
      const colA = String(tkbData[i][0] || '').trim();
      const colB = String(tkbData[i][1] || '').trim();
      if (colA !== '') {
        const matchThu = colA.replace(/\D/g, '');
        currentThu = matchThu ? matchThu : colA;
      }
      const periodNum = parseInt(colB.replace(/\D/g, '')) || 0;
      if (!currentThu || !periodNum) continue;
      for (let j = 2; j < tkbHeaders.length; j++) {
        const cellVal = String(tkbData[i][j] || '').trim();
        if (!cellVal) continue;
        const lastHyphen = cellVal.lastIndexOf('-');
        if (lastHyphen === -1) continue;
        const cellSubject = cellVal.substring(0, lastHyphen).trim();
        const tCode = cellVal.substring(lastHyphen + 1).trim();
        const classNameHeader = String(tkbHeaders[j] || '').trim();
        if (tCode.toUpperCase() === String(teacherACode || '').trim().toUpperCase()) {
          scheduleA_busy[currentThu + '_' + periodNum] = true;
        }
        if (tCode.toUpperCase() === teacherBCode.toUpperCase()) {
          if (j === classColIndex) {
            scheduleB_SameClass.push({ thu: currentThu, tiet: periodNum, lop: classNameHeader, mon: cellSubject });
          } else {
            const isSameSub = !cleanTargetSub || (normalizeSub(cellSubject) === cleanTargetSub);
            if (isSameSub) {
              const clsNorm = normalizeClassName(classNameHeader);
              const isSameGrade = targetGrade && clsNorm.indexOf(targetGrade) === 0;
              scheduleB_SameSubject.push({
                thu: currentThu, tiet: periodNum, lop: classNameHeader, mon: cellSubject,
                sameGrade: isSameGrade ? 1 : 0
              });
            }
          }
        }
      }
    }
    for (const slot1 of scheduleB_SameClass) {
      const key1 = slot1.thu + '_' + slot1.tiet;
      if (!scheduleA_busy[key1]) {
        const thuDisp1 = /^\d+$/.test(String(slot1.thu)) ? ('Thứ ' + slot1.thu) : slot1.thu;
        return thuDisp1 + ' (Tiết ' + slot1.tiet + ', Lớp ' + slot1.lop + ')';
      }
    }
    scheduleB_SameSubject.sort((a, b) => {
      if (b.sameGrade !== a.sameGrade) return b.sameGrade - a.sameGrade;
      return (parseInt(a.thu) || 0) - (parseInt(b.thu) || 0) || (a.tiet - b.tiet);
    });
    for (const slot2 of scheduleB_SameSubject) {
      const key2 = slot2.thu + '_' + slot2.tiet;
      if (!scheduleA_busy[key2]) {
        const thuDisp2 = /^\d+$/.test(String(slot2.thu)) ? ('Thứ ' + slot2.thu) : slot2.thu;
        return thuDisp2 + ' (Tiết ' + slot2.tiet + ', Lớp ' + slot2.lop + ' - Môn ' + slot2.mon + ')';
      }
    }
    return 'Chưa tìm thấy tiết phù hợp';
  } catch (err) {
    Logger.log('Lỗi GoiYDayBu: ' + err.message);
    return 'Chưa dạy bù';
  }
}
