function setupAll() {
  PropertiesService.getScriptProperties().setProperties({
    SPREADSHEET_ID: '1qJyIXs80N_ds-lqsKoWYLgY63l86vnPZp7UX1-6Hg54',
    CLIENT_ID: '575102440654-fvv1hcq0p7buoh4ov3rgjk4p56o2d3bk.apps.googleusercontent.com',
  });
  ensureSheet_(SHEETS.META, ['Key', 'Value']);
  ensureSheet_(SHEETS.AUDIT, AUDIT_HEADERS_);
  installTriggers();
  Logger.log('✅ Setup xong. SPREADSHEET_ID và CLIENT_ID đã được ghi vào Script Properties.');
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
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['backupDaily_', 'scheduledMaintenanceWindow'].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('backupDaily_')
    .timeBased().atHour(0).nearMinute(5).everyDays(1).create();

  ScriptApp.newTrigger('scheduledMaintenanceWindow')
    .timeBased().atHour(0).nearMinute(0).everyDays(1).create();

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
