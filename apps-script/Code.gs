/**
 * Rewind me — 影片稍後看片單（Google Apps Script 版）
 * 資料存在這份試算表的「videos」工作表，一部影片一列。
 */
const SHEET = 'videos';
const COLS = ['id', 'url', 'title', 'cat', 'tags', 'status', 'pri', 'mins', 'plan', 'note', 'created', 'updated', 'watched'];
const DATE_COLS = ['created', 'updated', 'watched'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rewind me')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 第一次執行時建立工作表與標題列 */
function setup() {
  sheet_();
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getItems() {
  const sh = sheet_();
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const rows = sh.getDataRange().getValues().slice(1);
  return rows.filter(r => r[0] !== '' && r[0] != null).map(r => toObj_(r, tz));
}

function saveItem(item) {
  const o = clean_(item);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const row = findRow_(sh, o.id);
    if (row) sh.getRange(row, 1, 1, COLS.length).setValues([toRow_(o)]);
    else sh.appendRow(toRow_(o));
  } finally {
    lock.releaseLock();
  }
  return o.updated;
}

function deleteItem(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const row = findRow_(sh, String(id));
    if (row) sh.deleteRow(row);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** 匯入備份：同 id 的覆蓋，其餘新增 */
function importItems(arr) {
  if (!Array.isArray(arr)) throw new Error('備份格式不對');
  const list = [];
  arr.forEach(x => { try { list.push(clean_(x)); } catch (e) { /* 略過無效的 */ } });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_();
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const fresh = [];
    list.forEach(o => {
      const i = ids.indexOf(o.id);
      if (i >= 0) sh.getRange(i + 2, 1, 1, COLS.length).setValues([toRow_(o)]);
      else { fresh.push(toRow_(o)); ids.push(o.id); }
    });
    if (fresh.length) sh.getRange(sh.getLastRow() + 1, 1, fresh.length, COLS.length).setValues(fresh);
  } finally {
    lock.releaseLock();
  }
  return list.length;
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function clean_(x) {
  if (!x || typeof x.url !== 'string' || !/^https:\/\/\S+$/i.test(x.url)) throw new Error('連結不正確');
  return {
    id: String(x.id || '').slice(0, 40) || Utilities.getUuid(),
    url: x.url.slice(0, 2000),
    title: String(x.title || '').slice(0, 500),
    cat: String(x.cat || '').slice(0, 60),
    tags: Array.isArray(x.tags) ? x.tags.map(t => String(t).slice(0, 40)).slice(0, 20) : [],
    status: ['todo', 'review', 'done'].indexOf(x.status) >= 0 ? x.status : 'todo',
    pri: [0, 1, 2].indexOf(+x.pri) >= 0 ? +x.pri : 0,
    mins: String(x.mins || '').replace(/\D/g, '').slice(0, 4),
    plan: /^\d{4}-\d\d-\d\d$/.test(x.plan || '') ? x.plan : '',
    note: String(x.note || '').slice(0, 20000),
    created: +x.created || Date.now(),
    updated: Date.now(),
    watched: +x.watched || 0,
  };
}

// 開頭是 = + - @ 的文字會被試算表當成公式，前面加 ' 保持為純文字
const txt_ = s => (/^[=+\-@]/.test(s) ? "'" + s : s);

function toRow_(o) {
  return COLS.map(c => {
    if (DATE_COLS.indexOf(c) >= 0) return o[c] ? new Date(+o[c]) : '';
    if (c === 'tags') return txt_(o.tags.join(', '));
    if (c === 'pri') return o.pri;
    if (c === 'mins') return o.mins ? +o.mins : '';
    return txt_(String(o[c] == null ? '' : o[c]));
  });
}

function toObj_(r, tz) {
  const o = {};
  COLS.forEach((c, i) => {
    const v = r[i];
    if (DATE_COLS.indexOf(c) >= 0) o[c] = v instanceof Date ? v.getTime() : (+v || 0);
    else if (c === 'plan') o[c] = v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '');
    else if (c === 'pri') o[c] = +v || 0;
    else if (c === 'tags') o[c] = String(v || '').split(',').map(s => s.trim()).filter(String);
    else o[c] = v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v == null ? '' : v);
  });
  return o;
}
