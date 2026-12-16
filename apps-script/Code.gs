// בונות קן: החיבור בין האפליקציה לגיליון "סידור הבית".
// מדביקים את כל הקובץ הזה בגיליון: תוספים ← Apps Script, ואז פריסה ← פריסה חדשה ← אפליקציית אינטרנט.
// הקוד הסודי נשמר רק ב-Apps Script עצמו: כותבים אותו במקום המילה SECRET למטה. לא לשמור אותו כאן ב-GitHub.
const KEY = 'SECRET';

const LIST = 'רשימה';
const ROOMS = 'חדרים';
const KIND = { task: 'משימה', buy: 'לקנות' };
const PR = { 1: 'דחוף', 2: 'בקרוב', 3: 'מתישהו' };
const PR_NUM = { 'דחוף': 1, 'בקרוב': 2, 'מתישהו': 3 };

function doGet(e) {
  if (!ok(e && e.parameter && e.parameter.key)) return json({ error: 'key' });
  return json(readAll());
}

function ok(k) {
  return KEY !== 'SECRET' && String(k || '') === KEY;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    if (!ok(b.key)) return json({ error: 'key' });
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(LIST);
    if (b.action === 'add') {
      sh.appendRow([!!b.done, String(b.room || ''), KIND[b.kind] || KIND.task, String(b.text || ''), PR[b.p] || '', String(b.id)]);
    } else if (b.action === 'update') {
      const r = findRow(sh, b.id);
      if (r) {
        if ('done' in b) sh.getRange(r, 1).setValue(!!b.done);
        if ('room' in b) sh.getRange(r, 2).setValue(String(b.room));
        if ('kind' in b) sh.getRange(r, 3).setValue(KIND[b.kind] || KIND.task);
        if ('text' in b) sh.getRange(r, 4).setValue(String(b.text));
        if ('p' in b) sh.getRange(r, 5).setValue(PR[b.p] || '');
      }
    } else if (b.action === 'delete') {
      const r = findRow(sh, b.id);
      if (r) sh.deleteRow(r);
    } else if (b.action === 'addRoom') {
      const rs = ss.getSheetByName(ROOMS);
      const names = roomNames(rs);
      if (b.name && names.indexOf(String(b.name)) < 0) rs.appendRow([String(b.name)]);
    } else if (b.action === 'delRoom') {
      const rs = ss.getSheetByName(ROOMS);
      const vals = rs.getLastRow() > 1 ? rs.getRange(2, 1, rs.getLastRow() - 1, 1).getValues() : [];
      for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === String(b.name)) rs.deleteRow(i + 2);
    }
    SpreadsheetApp.flush();
    return json(readAll());
  } finally {
    lock.releaseLock();
  }
}

function readAll() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(LIST);
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
  const items = [];
  rows.forEach(function (v, i) {
    if (!String(v[3]).trim()) return;
    let id = String(v[5] || '');
    if (!id) {
      id = 's' + Utilities.getUuid().slice(0, 8);
      sh.getRange(i + 2, 6).setValue(id);
    }
    items.push({
      id: id,
      done: v[0] === true,
      room: String(v[1] || ''),
      kind: String(v[2]) === KIND.buy ? 'buy' : 'task',
      text: String(v[3]),
      p: PR_NUM[String(v[4])] || 0,
      order: i
    });
  });
  const rooms = roomNames(ss.getSheetByName(ROOMS));
  items.forEach(function (it) { if (it.room && rooms.indexOf(it.room) < 0) rooms.push(it.room); });
  return { items: items, rooms: rooms };
}

function findRow(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const ids = sh.getRange(2, 6, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function roomNames(rs) {
  if (!rs || rs.getLastRow() < 2) return [];
  return rs.getRange(2, 1, rs.getLastRow() - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); })
    .filter(function (s) { return s; });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
