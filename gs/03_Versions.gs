function getGlobalVersion_() {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_VERSION_KEY) return num_(rows[i][1]);
  }
  sh.appendRow([META_VERSION_KEY, 0]);
  return 0;
}

function bumpGlobalVersion_() {
  const sh = getSheetOrCreate_(SHEETS.META, ['Key', 'Value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (text_(rows[i][0]) === META_VERSION_KEY) {
      const next = num_(rows[i][1]) + 1;
      sh.getRange(i + 1, 2).setValue(next);
      return next;
    }
  }
  sh.appendRow([META_VERSION_KEY, 1]);
  return 1;
}

function checkVersion_(clientVersion) {
  if (clientVersion === undefined || clientVersion === null || clientVersion === '') {
    return { ok: true };
  }
  const current = getGlobalVersion_();
  if (Number(clientVersion) !== current) {
    return { ok: false, current: current, clientVersion: Number(clientVersion) };
  }
  return { ok: true, current: current };
}

function getIdemKey_(userCode, requestId) {
  return 'IDEM_' + text_(userCode) + '_' + text_(requestId);
}

function checkIdempotency_(userCode, requestId) {
  if (!requestId) return null;
  const hit = CacheService.getScriptCache().get(getIdemKey_(userCode, requestId));
  return hit ? JSON.parse(hit) : null;
}

function saveIdempotency_(userCode, requestId, response) {
  if (!requestId) return;
  try {
    CacheService.getScriptCache().put(
      getIdemKey_(userCode, requestId),
      JSON.stringify(response),
      21600
    );
  } catch (e) {
    console.warn('saveIdempotency_ failed:', e);
  }
}
