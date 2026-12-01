function isWriteMaintenance_() {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_MAINT_KEY) return text_(rows[i][1]) === 'true';
  }
  return false;
}

function setWriteMaintenance_(on) {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_MAINT_KEY) {
      sh.getRange(i + 1, 2).setValue(on ? 'true' : 'false');
      return;
    }
  }
  sh.appendRow([META_MAINT_KEY, on ? 'true' : 'false']);
}

function scheduledMaintenanceWindow() {
  if (!CONFIG.MAINTENANCE_ENABLED) {
    backupDaily_();
    return;
  }
  setWriteMaintenance_(true);
  try {
    Utilities.sleep(60 * 1000);
    backupDaily_();
  } finally {
    setWriteMaintenance_(false);
  }
}
