function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const data = Object.assign({}, params, { action: params.action || 'getInitialData' });
  if (!READ_ACTIONS_.has(data.action)) {
    return jsonResponse_({ success: false, error: 'Các thao tác ghi dữ liệu phải sử dụng POST.' });
  }
  return routeApiRequest_(data);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ success: false, error: 'Thiếu nội dung yêu cầu.' });
    }
    const data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== 'object' || Array.isArray(data)) {
      return jsonResponse_({ success: false, error: 'Dữ liệu yêu cầu không hợp lệ.' });
    }
    return routeApiRequest_(data);
  } catch (error) {
    console.error('API request error:', error);
    return jsonResponse_({ success: false, error: error.message || 'Không thể xử lý yêu cầu.' });
  }
}

function routeApiRequest_(data) {
  const requestId = text_(data.requestId) || Utilities.getUuid();
  const action = String(data.action || '');
  const start = Date.now();

  try {
    if (action === 'createSession') {
      return jsonResponse_(createSession_(data.idToken, data.deviceInfo));
    }
    if (action === 'refreshSession') {
      return jsonResponse_(refreshSession_(data.refreshToken));
    }
    if (action === 'revokeSession') {
      return jsonResponse_(revokeSession_(data.refreshToken));
    }

    if (!data.accessToken) {
      return jsonResponse_({
        success: false, code: 'UNAUTHORIZED',
        error: 'Thiếu Access Token. Vui lòng đăng nhập.', requestId: requestId
      });
    }

    const identity = validateAccessToken_(data.accessToken);
    if (!identity) {
      return jsonResponse_({
        success: false, code: 'TOKEN_EXPIRED',
        error: 'Phiên đăng nhập hết hạn hoặc không hợp lệ.', requestId: requestId
      });
    }

    authorizeAction_(identity, action);

    if (READ_ACTIONS_.has(action)) {
      const result = dispatchRead_(identity, action, data);
      return jsonResponse_(Object.assign({ requestId: requestId }, result));
    }

    if (CONFIG.MAINTENANCE_ENABLED && isWriteMaintenance_()) {
      return jsonResponse_({
        success: false, code: 'MAINTENANCE',
        error: 'Hệ thống đang bảo trì ngắn, vui lòng thử lại sau ít phút.', requestId: requestId
      });
    }

    return runWriteWithLock_(identity, action, data, requestId, start);

  } catch (error) {
    console.error('API action failed:', error);
    return jsonResponse_({
      success: false,
      code: error.code || undefined,
      error: error.message || 'Không thể xử lý yêu cầu.',
      requestId: requestId
    });
  }
}

// Mọi thao tác ghi đều chạy trong khóa. Idempotency và kiểm tra version nằm TRONG khóa,
// nên hai yêu cầu đồng thời không thể cùng vượt qua kiểm tra rồi cùng ghi.
function runWriteWithLock_(identity, action, data, requestId, start) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(CONFIG.LOCK_TIMEOUT_MS)) {
    return jsonResponse_({
      success: false, code: 'LOCK_TIMEOUT',
      error: 'Hệ thống đang bận, vui lòng thử lại.', requestId: requestId
    });
  }
  try {
    // Yêu cầu đã ghi thành công trước đó (client gửi lại cùng requestId) trả kết quả cũ.
    // Kiểm tra này phải đứng TRƯỚC kiểm tra version, nếu không lần retry sẽ bị báo xung đột.
    const idemHit = checkIdempotency_(identity.code, data.requestId);
    if (idemHit) return jsonResponse_(idemHit);

    const vCheck = checkVersion_(data.baseVersion);
    if (!vCheck.ok) {
      return jsonResponse_({
        success: false, code: 'VERSION_CONFLICT',
        error: 'Dữ liệu đã bị thay đổi bởi người khác. Vui lòng tải lại.',
        currentVersion: vCheck.current, clientVersion: vCheck.clientVersion, requestId: requestId
      });
    }

    const result = dispatchWrite_(identity, action, data);

    let newVersion = null;
    if (result && result.success) {
      newVersion = bumpGlobalVersion_();
      const auditInfo = buildAuditInfo_(action, data, result);
      if (auditInfo) {
        appendAudit_(identity, action, auditInfo.sheet, auditInfo.key,
          auditInfo.before, auditInfo.after, requestId, newVersion);
      }
    }

    const finalResponse = Object.assign({}, result, {
      requestId: requestId,
      version: newVersion,
      elapsed: Date.now() - start
    });
    saveIdempotency_(identity.code, data.requestId, finalResponse);
    return jsonResponse_(finalResponse);
  } finally {
    lock.releaseLock();
  }
}

function dispatchRead_(identity, action, data) {
  switch (action) {
    case 'getInitialData':
    case 'getData':
      return getInitialData_(identity, data.v ?? data.version);
    case 'getStudentViolations':
      return getStudentViolations_(identity, data);
    case 'getDiscipline':
      return { success: true, disciplines: getDiscipline_(identity) };
    case 'getActionPlan':
      return getActionPlan_();
    case 'getActionPlanFile':
      return getActionPlanFile_(data);
    case 'LayLichDayTheoNgay':
      return { success: true, schedules: LayLichDayTheoNgay(identity.code, data.dateStr) };
    case 'GoiYDayBu':
      return { success: true, suggestion: GoiYDayBu(
        data.teacherACode, data.teacherBName, data.leaveDate, data.targetClass, data.targetSubject) };
    case 'getSubstituteSuggestions': {
      const r = GoiYDayThayThongMinh(
        data.leaveDate, data.periodTKB, data.session, data.class, data.subject, data.ticketId);
      return { success: true, group1: r.group1 || [], group2: r.group2 || [], busySubList: r.busySubList || [] };
    }
    case 'downloadKpiEvidence':
      return downloadKpiEvidence_(identity, data.fileId);
    case 'getAuditHistory':
      return { success: true, data: getAuditHistory_(identity, data) };
    default:
      throw new Error('Read action không hỗ trợ: ' + action);
  }
}

function dispatchWrite_(identity, action, data) {
  switch (action) {
    case 'submitEvidence':
    case 'submitProof':
      return submitProof(identity, data);
    case 'gradeKPI':
    case 'gradeTask':
      return gradeTask(data.teacherCode || data.maGV, data.taskId || data.maViec,
                       data.finalScore ?? data.score);
    case 'registerKPI':
    case 'registerTask':
      return registerTask(identity.code, data.taskId || data.maViec, identity.name);
    case 'assignTask':
      return assignTask_(identity, data);
    case 'bulkAssignTask':
      return bulkAssignTask_(identity, data);
    case 'createTask':
    case 'addNewTask':
      return addNewTask(data.taskId || data.maViec, data.title || data.tenViec,
                        data.desc || data.moTa, data.score ?? data.dinhMuc,
                        data.deadline || data.hanChot, data.quota ?? data.chiTieu,
                        data.creatorName || identity.name);
    case 'updateTask':
      return updateTask_(data.taskId || data.maViec, data.title || data.tenViec,
                         data.desc || data.moTa, data.score ?? data.dinhMuc,
                         data.deadline || data.hanChot, data.quota ?? data.chiTieu);
    case 'deleteTask':
      return deleteTask_(data.taskId || data.maViec);
    case 'saveViolation':
      return saveViolation_(identity, data);
    case 'saveDiscipline':
      return saveDiscipline_(identity, data);
    case 'createLeaveRequest':
      return createLeaveRequest_(identity, data.ticket);
    case 'updateLeaveStatus':
      return updateLeaveStatus_(identity, data);
    case 'uploadActionPlan':
      return uploadActionPlan_(data);
    default:
      throw new Error('Action không được hỗ trợ: ' + action);
  }
}
