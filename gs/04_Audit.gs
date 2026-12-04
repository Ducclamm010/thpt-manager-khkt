function appendAudit_(identity, action, targetSheet, targetKey, before, after, requestId, version) {
  try {
    const sh = systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);   // AuditLog nằm ở file hệ thống
    sh.appendRow([
      new Date(),
      identity.email, identity.code, identity.name,
      action, targetSheet || '', targetKey || '',
      before ? JSON.stringify(before) : '',
      after  ? JSON.stringify(after)  : '',
      requestId || '', version || ''
    ]);
  } catch (e) {
    console.error('appendAudit_ failed:', e);
  }
}

function buildAuditInfo_(action, data, result) {
  if (!result || !result.success) return null;
  const taskId = upper_(data.maViec || data.taskId);
  const gvId   = upper_(data.maGV || data.teacherCode);
  switch (action) {
    case 'registerTask': case 'registerKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId,
               after: { taskId: taskId, teacherCode: gvId } };
    case 'gradeTask': case 'gradeKPI':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + gvId,
               after: { score: data.finalScore ?? data.score } };
    case 'submitProof': case 'submitEvidence':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|' + upper_(data.maGV),
               after: { fileName: data.fileName || '', hasFile: !!data.fileData } };
    case 'createTask': case 'addNewTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId,
               after: { title: text_(data.tenViec || data.title), score: data.dinhMuc ?? data.score } };
    case 'updateTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId,
               after: { title: text_(data.tenViec || data.title) } };
    case 'deleteTask':
      return { sheet: SHEETS.KPI_WAREHOUSE, key: taskId, before: { id: taskId }, after: null };
    case 'bulkAssignTask':
      return { sheet: SHEETS.KPI_DATA, key: taskId + '|bulk',
               after: { count: (result.assignedList || []).length, isNowFull: result.isNowFull } };
    case 'createLeaveRequest':
      return { sheet: SHEETS.LEAVE, key: text_(result.id), after: { id: result.id } };
    case 'updateLeaveStatus':
      return { sheet: SHEETS.LEAVE, key: text_(data.ticketId), after: { status: data.status } };
    case 'saveViolation':
      return { sheet: SHEETS.VIOLATIONS, key: text_(data.maHS),
               after: { date: data.ngay, errors: data.selectedErrors } };
    case 'saveDiscipline':
      return { sheet: SHEETS.DISCIPLINE, key: text_(data.class) + '|' + text_(data.student),
               after: { points: data.points, content: text_(data.content).slice(0, 200) } };
    case 'uploadActionPlan':
      return { sheet: SHEETS.PLAN, key: text_(data.id),
               after: { type: data.type, title: data.title } };
    default:
      return null;
  }
}

function getAuditHistory_(identity, filters) {
  const rows = systemRows_(SHEETS.AUDIT);
  if (rows.length < 2) return [];
  const from = filters && filters.fromDate ? parseApiDate_(filters.fromDate) : null;
  const to   = filters && filters.toDate   ? parseApiDate_(filters.toDate)   : null;
  return rows.slice(1)
    .map(r => ({
      timestamp: r[0] instanceof Date
        ? Utilities.formatDate(r[0], 'GMT+7', 'dd/MM/yyyy HH:mm:ss')
        : text_(r[0]),
      email: text_(r[1]), code: text_(r[2]), name: text_(r[3]), action: text_(r[4]),
      targetSheet: text_(r[5]), targetKey: text_(r[6]),
      before: text_(r[7]), after: text_(r[8]),
      requestId: text_(r[9]), version: num_(r[10]),
      _ts: r[0] instanceof Date ? r[0].getTime() : 0,
    }))
    .filter(a => (!from || a._ts >= from.getTime()) && (!to || a._ts <= to.getTime()))
    .reverse();
}
