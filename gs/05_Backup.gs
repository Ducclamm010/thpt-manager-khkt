function backupDaily_() {
  const folder = getOrCreateFolder_(CONFIG.BACKUP_FOLDER);
  const today = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd');
  const name = 'Backup_' + today;

  const dup = folder.getFilesByName(name);
  while (dup.hasNext()) dup.next().setTrashed(true);

  const srcId = CONFIG.SPREADSHEET_ID;
  if (!srcId) {
    console.error('backupDaily_: thiếu SPREADSHEET_ID');
    return;
  }
  DriveApp.getFileById(srcId).makeCopy(name, folder);

  const cutoff = new Date(Date.now() - CONFIG.BACKUP_KEEP_DAYS * 86400000);
  const files = folder.getFiles();
  let removed = 0;
  while (files.hasNext()) {
    const f = files.next();
    if (f.getDateCreated() < cutoff) { f.setTrashed(true); removed++; }
  }
  console.log('Backup ' + name + ' done. Cleaned: ' + removed);
}
