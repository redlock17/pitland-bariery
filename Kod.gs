/**
 * Pitland – plán bariér: úložiště dat v Google tabulce.
 * Vlož celý tento kód do Rozšíření → Apps Script a nasaď jako Webovou aplikaci
 * (Spustit jako: Já, Kdo má přístup: Kdokoli).
 *
 * List „data“: A1 = čas poslední změny, B1 = číslo verze, od A2 dolů = plán (JSON po kusech).
 * List „zalohy“: automatická záloha nejvýš jednou za 10 minut (posledních 300).
 */
const DATA_SHEET = 'data';
const BACKUP_SHEET = 'zalohy';
const CHUNK = 40000;

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function version_(sh) {
  return Number(sh.getRange('B1').getValue() || 0);
}

function readState_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return null;
  const json = sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => r[0]).join('');
  return json ? JSON.parse(json) : null;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const sh = sheet_(DATA_SHEET);
  const v = version_(sh);
  if (e && e.parameter && e.parameter.check) return out_({ version: v });
  return out_({ version: v, state: readState_(sh) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet_(DATA_SHEET);
    const v = version_(sh);
    // někdo uložil mezitím → vrať jeho verzi, ať se nic nepřepíše naslepo
    if (typeof body.base === 'number' && body.base !== v) {
      return out_({ conflict: true, version: v, state: readState_(sh) });
    }
    const json = JSON.stringify(body.state);
    const chunks = [];
    for (let i = 0; i < json.length; i += CHUNK) chunks.push([json.slice(i, i + CHUNK)]);
    const last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, 1).clearContent();
    const rng = sh.getRange(2, 1, chunks.length, 1);
    rng.setNumberFormat('@');
    rng.setValues(chunks);
    const now = new Date();
    sh.getRange('A1').setValue(now);
    sh.getRange('B1').setValue(v + 1);
    backup_(json, now);
    return out_({ ok: true, version: v + 1 });
  } finally {
    lock.releaseLock();
  }
}

function backup_(json, now) {
  const b = sheet_(BACKUP_SHEET);
  const lastRow = b.getLastRow();
  if (lastRow >= 1) {
    const lastTime = b.getRange(lastRow, 1).getValue();
    if (lastTime instanceof Date && now - lastTime < 10 * 60 * 1000) return;
  }
  b.appendRow([now, json.length < 49000 ? json : '(záloha je moc velká pro jednu buňku)']);
  if (b.getLastRow() > 300) b.deleteRows(1, b.getLastRow() - 300);
}
