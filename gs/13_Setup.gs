function setupAll() {
  const props = PropertiesService.getScriptProperties();
  // SPREADSHEET_ID: chỉ điền nếu chưa có. CLIENT_ID KHÔNG được hardcode: phải khớp với biến môi trường CLIENT_ID lúc build frontend.
  if (!props.getProperty('SPREADSHEET_ID')) {
    props.setProperty('SPREADSHEET_ID', '1qJyIXs80N_ds-lqsKoWYLgY63l86vnPZp7UX1-6Hg54');
  }
  if (!props.getProperty('CLIENT_ID')) {
    throw new Error('Chưa cấu hình CLIENT_ID. Vào Project Settings > Script Properties để thêm CLIENT_ID (cùng giá trị dùng khi build frontend).');
  }
  if (!props.getProperty('SYSTEM_SPREADSHEET_ID')) {
    throw new Error('Chưa cấu hình SYSTEM_SPREADSHEET_ID. Tạo một file Google Sheets trống (chỉ backend dùng), rồi dán ID vào Script Properties.');
  }
  ensureSheet_(SHEETS.META, ['Key', 'Value']);
  systemSheetOrCreate_(SHEETS.AUDIT, AUDIT_HEADERS_);   // AuditLog ở file hệ thống
  ensureSessionSheet_();                                // Sessions ở file hệ thống
  installTriggers();
  Logger.log('✅ Setup xong. CLIENT_ID = ' + props.getProperty('CLIENT_ID'));
}

function ensureSheet_(name, headers) {
  let sh = getSS_().getSheetByName(name);
  if (!sh) {
    sh = getSS_().insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function installTriggers() {
  const managed = ['backupDaily_', 'scheduledMaintenanceWindow', 'cleanupExpiredSessions_'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (managed.includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('backupDaily_')
    .timeBased().atHour(0).nearMinute(5).everyDays(1).create();

  if (CONFIG.MAINTENANCE_ENABLED) {
    ScriptApp.newTrigger('scheduledMaintenanceWindow')
    .timeBased().atHour(0).nearMinute(0).everyDays(1).create();
  }

  ScriptApp.newTrigger('cleanupExpiredSessions_')
    .timeBased().atHour(2).nearMinute(0).everyDays(1).create();

  Logger.log('✅ Triggers đã được cài.');
}

function testBackupNow() {
  backupDaily_();
  Logger.log('✅ Backup test xong.');
}

function testAuditNow() {
  const identity = {
    email: 'test@x', code: 'TEST', name: 'Test'
  };
  appendAudit_(identity, 'test', 'SheetX', 'key1', null, { ok: true }, 'req-test', 0);
  Logger.log('✅ Test audit xong. Xem sheet AuditLog.');
}
