function getInitialData(identity) {
  const ss = getSS_();
  const sheetKho = ss.getSheetByName(SHEETS.KPI_WAREHOUSE) || ss.getSheetByName('kho KPI');
  const tasks = [];
  if (sheetKho) {
    const rawKho = sheetKho.getDataRange().getValues();
    for (let i = 1; i < rawKho.length; i++) {   // dòng 0 là tiêu đề
      const id = text_(rawKho[i][0]);
      if (id && !id.toUpperCase().includes('MÃ VIỆC') && !id.toUpperCase().includes('BẢNG')) {
        tasks.push({
          id: id,
          title: text_(rawKho[i][1]),
          desc: text_(rawKho[i][2]),
          score: Number(rawKho[i][3]) || 0,
          deadline: formatSheetDate_(rawKho[i][4]),
          quota: Number(rawKho[i][5]) || 0,
          status: text_(rawKho[i][6]) || STATUS.KPI_TODO,
          creatorName: text_(rawKho[i][7]) || 'Ban Giám Hiệu'
        });
      }
    }
  }

  const sheetData = ss.getSheetByName(SHEETS.KPI_DATA);
  const registrations = [];
  if (sheetData) {
    const rawData = sheetData.getDataRange().getValues();
    for (let i = 1; i < rawData.length; i++) {
      if (rawData[i][0] && rawData[i][1] &&
          (!identity || identity.permissions.includes(PERMISSIONS.KPI_READ_ALL) ||
           text_(rawData[i][1]).toUpperCase() === identity.code.toUpperCase())) {
        registrations.push({
          rowIndex: i + 1,
          taskId: String(rawData[i][0]).trim(),
          teacherCode: String(rawData[i][1]).trim(),
          teacherName: String(rawData[i][2] || '').trim(),
          level: String(rawData[i][3] || STATUS.KPI_DOING).trim(),
          baseScore: Number(rawData[i][4]) || 0,
          finalScore: (rawData[i][5] !== '' && rawData[i][5] !== null && rawData[i][5] !== undefined)
            ? Number(rawData[i][5]) : null,
          evidence: String(rawData[i][6] || '').trim()
        });
      }
    }
  }

  const sheetNS = ss.getSheetByName(SHEETS.STAFF);
  const staff = [];
  if (sheetNS) {
    const rawNS = sheetNS.getDataRange().getValues();
    const isBgh = identity.permissions.includes(PERMISSIONS.KPI_READ_ALL);
    for (let i = 2; i < rawNS.length; i++) {
      if (rawNS[i][0]) {
        const pos = String(rawNS[i][5] || '').trim();
        const posU = pos.toUpperCase();
        const isBghStaff = /BGH|HIỆU TRƯỞNG|PHT|PHÓ HIỆU TRƯỞNG/.test(posU);
        // Email và lớp chủ nhiệm của người khác chỉ BGH được thấy.
        const code = String(rawNS[i][0]).trim();
        staff.push({
          code: code,
          name: String(rawNS[i][1] || '').trim(),
          email: isBgh ? String(rawNS[i][2] || '').trim().toLowerCase() : '',
          subject: String(rawNS[i][3] || '').trim(),
          group: String(rawNS[i][4] || '').trim(),
          department: String(rawNS[i][4] || '').trim(),
          role: isBghStaff ? 'BGH' : (pos || 'GV'),
          position: pos,
          isTTCM: /TTCM|TỔ TRƯỞNG/.test(posU),
          homeroom: (isBgh || code === identity.code) ? String(rawNS[i][6] || '').trim() : ''
        });
      }
    }
  }

  const violationHeader = (sheetRows_(SHEETS.VIOLATIONS)[0]) || [];
  const actionPlans = getActionPlan_();

  return {
    success: true,
    user: identity,
    permissions: identity.permissions,
    tasks: tasks,
    registrations: registrations,
    staff: staff,
    students: getStudents_(identity),
    violationTypes: violationHeader.slice(4).filter(Boolean).map(text_),
    disciplines: getDiscipline_(identity),
    leaveRequests: getLeaveRequests_(identity),
    monthPlans: actionPlans.months,
    weekPlans: actionPlans.weeks
  };
}

function getInitialData_(identity, clientVersion) {
  const currentVersion = getGlobalVersion_();
  if (clientVersion !== undefined && clientVersion !== null && clientVersion !== '' &&
      Number(clientVersion) === currentVersion) {
    return { success: true, notModified: true, version: currentVersion };
  }
  const data = getInitialData(identity);
  data.version = currentVersion;
  return data;
}
