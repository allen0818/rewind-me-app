/**
 * Rewind me — 影片稍後看片單（Google Apps Script 版）
 * 資料存在這份試算表的「videos」工作表，一部影片一列。
 */
const SHEET = 'videos';
const COLS = ['id', 'url', 'title', 'cat', 'tags', 'status', 'pri', 'mins', 'plan', 'note', 'created', 'updated', 'watched', 'thumb', 'author', 'img'];
const DATE_COLS = ['created', 'updated', 'watched'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rewind me')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 第一次執行時建立工作表與標題列 */
function setup() {
  sheet_();
  catSheet_();
  setSheet_();
  todoSheet_();
  imgFolder_(); // 順便建立圖片資料夾，並在第一次執行時要求 Google Drive 權限
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < COLS.length) {
    // 舊版工作表：補上新增的欄位名稱
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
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
  // 刪除後按「復原」：把移到垃圾桶的圖片拿回來
  if (o.img) try { const f = DriveApp.getFileById(o.img); if (f.isTrashed()) f.setTrashed(false); } catch (e) { /* 圖片已不存在 */ }
  return o.updated;
}

function deleteItem(id) {
  let img = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const row = findRow_(sh, String(id));
    if (row) {
      img = String(sh.getRange(row, COLS.indexOf('img') + 1).getValue() || '');
      sh.deleteRow(row);
    }
  } finally {
    lock.releaseLock();
  }
  // 圖片移到 Drive 垃圾桶（30 天內可救回，按「復原」也會拿回來）
  if (IMG_ID.test(img)) try { DriveApp.getFileById(img).setTrashed(true); } catch (e) { /* 圖片已不存在 */ }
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
    thumb: /^https:\/\/\S+$/i.test(x.thumb || '') ? String(x.thumb).slice(0, 1000) : '',
    author: String(x.author || '').slice(0, 200),
    img: IMG_ID.test(x.img || '') ? String(x.img) : '',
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

/* ---------- 自動抓影片資訊（標題、縮圖、頻道、片長） ---------- */

function getMeta(url) {
  if (typeof url !== 'string' || !/^https:\/\/\S+$/i.test(url)) return {};
  const host = ((url.match(/^https:\/\/([^\/?#]+)/i) || [])[1] || '').toLowerCase().replace(/^(www|m)\./, '');
  try {
    // YouTube 縮圖由網頁直接依影片 ID 產生（16:9 不留黑邊），這裡只取標題與頻道
    if (/(^|\.)youtube\.com$|^youtu\.be$/.test(host)) { const o = oembed_('https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent(url)); o.thumb = ''; return o; }
    if (/(^|\.)vimeo\.com$/.test(host)) return oembed_('https://vimeo.com/api/oembed.json?url=' + encodeURIComponent(url));
    return og_(url);
  } catch (e) {
    return {};
  }
}

function oembed_(u) {
  const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return {};
  const j = JSON.parse(r.getContentText());
  return pick_({ title: j.title, author: j.author_name, thumb: j.thumbnail_url, mins: j.duration ? Math.max(1, Math.round(j.duration / 60)) : '' });
}

function og_(u) {
  const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; RewindMe)' } });
  if (r.getResponseCode() >= 400) return {};
  const html = r.getContentText().slice(0, 400000);
  const meta = p => {
    const m = html.match(new RegExp('<meta[^>]+(?:property|name)=["\']' + p + '["\'][^>]*>', 'i'));
    if (!m) return '';
    const c = m[0].match(/content=["']([^"']*)["']/i);
    return c ? decode_(c[1]) : '';
  };
  let title = meta('og:title') || meta('twitter:title');
  if (!title) { const t = html.match(/<title[^>]*>([^<]*)<\/title>/i); title = t ? decode_(t[1]) : ''; }
  return pick_({ title, thumb: meta('og:image') || meta('twitter:image'), author: meta('og:site_name') });
}

function decode_(s) {
  return String(s)
    .replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(+d))
    .replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')
    .trim();
}

function pick_(o) {
  let thumb = String(o.thumb || '');
  if (thumb.indexOf('//') === 0) thumb = 'https:' + thumb;
  thumb = thumb.replace(/^http:/i, 'https:');
  return {
    title: String(o.title || '').slice(0, 500),
    author: String(o.author || '').slice(0, 200),
    thumb: /^https:\/\/\S+$/i.test(thumb) ? thumb.slice(0, 1000) : '',
    mins: o.mins ? String(o.mins) : '',
  };
}

/* ---------- 分享 App 連結 ---------- */

// 加上 openExternalBrowser=1：從 LINE 點開時改用手機瀏覽器（LINE 內建瀏覽器常無法登入 Google）
function appLink_() {
  const app = ScriptApp.getService().getUrl();
  return app + (app.indexOf('?') < 0 ? '?' : '&') + 'openExternalBrowser=1';
}

function getShareLinks() {
  const full = appLink_();
  const short = PropertiesService.getUserProperties().getProperty('short:' + full) || '';
  return { full: full, short: short };
}

// 用 TinyURL 產生短網址（只在按下按鈕時呼叫），結果記住，之後不再重複產生
function makeShortLink() {
  const full = appLink_();
  const props = PropertiesService.getUserProperties();
  const saved = props.getProperty('short:' + full);
  if (saved) return saved;
  const r = UrlFetchApp.fetch('https://tinyurl.com/api-create.php?url=' + encodeURIComponent(full), { muteHttpExceptions: true });
  const short = r.getContentText().trim();
  if (r.getResponseCode() !== 200 || !/^https:\/\/tinyurl\.com\/\S+$/.test(short)) throw new Error('短網址服務暫時無法使用');
  props.setProperty('short:' + full, short);
  return short;
}

/* ---------- 分類管理（存在「categories」工作表，一個分類一列） ---------- */

const CAT_SHEET = 'categories';
const DEF_CATS = ['學習', '技術', '工作', '娛樂', '運動'];

function catSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CAT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CAT_SHEET);
    sh.getRange(1, 1).setValue('name').setFontWeight('bold');
    sh.setFrozenRows(1);
    // 第一次：用現有影片的分類加上幾個常用分類當起點
    const seed = [];
    getItems().map(x => x.cat).concat(DEF_CATS).forEach(c => { if (c && seed.indexOf(c) < 0) seed.push(c); });
    if (seed.length) sh.getRange(2, 1, seed.length, 1).setValues(seed.map(c => [txt_(c)]));
  }
  return sh;
}

function getCats() {
  const sh = catSheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  const out = [];
  sh.getRange(2, 1, n - 1, 1).getValues().forEach(r => { const c = String(r[0]).trim(); if (c && out.indexOf(c) < 0) out.push(c); });
  return out;
}

function cleanCat_(name) {
  const c = String(name == null ? '' : name).replace(/\s+/g, ' ').trim().slice(0, 30);
  if (!c || c === '未分類') throw new Error('分類名稱不可空白或叫「未分類」');
  return c;
}

function writeCats_(list) {
  const sh = catSheet_();
  const n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, 1).clearContent();
  if (list.length) sh.getRange(2, 1, list.length, 1).setValues(list.map(c => [txt_(c)]));
}

function addCat(name) {
  const c = cleanCat_(name);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cats = getCats();
    if (cats.indexOf(c) < 0) { cats.push(c); writeCats_(cats); }
    return cats;
  } finally {
    lock.releaseLock();
  }
}

/** 改名（to 有值）或刪除（to 為空）分類；影片一併改成新名稱或「未分類」 */
function renameCat(from, to) {
  from = String(from || '');
  to = to ? cleanCat_(to) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cats = [];
    getCats().forEach(c => { const v = c === from ? to : c; if (v && cats.indexOf(v) < 0) cats.push(v); });
    writeCats_(cats);
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const rng = sh.getRange(2, COLS.indexOf('cat') + 1, last - 1, 1);
      const vals = rng.getValues();
      if (vals.some(r => String(r[0]) === from)) rng.setValues(vals.map(r => [txt_(String(r[0]) === from ? to : String(r[0]))]));
    }
    return cats;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 給自己的話（存在「settings」工作表：A 欄 key、B 欄 value） ---------- */

const SET_SHEET = 'settings';

function setSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SET_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SET_SHEET);
    sh.getRange(1, 1, 1, 2).setValues([['key', 'value']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getSetting_(key) {
  const sh = setSheet_();
  const n = sh.getLastRow();
  if (n < 2) return '';
  const rows = sh.getRange(2, 1, n - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) if (String(rows[i][0]) === key) return String(rows[i][1] == null ? '' : rows[i][1]);
  return '';
}

function setSetting_(key, value) {
  const sh = setSheet_();
  const n = sh.getLastRow();
  const keys = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : [];
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 2, 2).setValue(txt_(value));
  else sh.appendRow([key, txt_(value)]);
}

function getSheetUrl() {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl();
}

function getNote() {
  return getSetting_('note');
}

function saveNote(text) {
  const t = String(text == null ? '' : text).slice(0, 5000);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    setSetting_('note', t);
  } finally {
    lock.releaseLock();
  }
  return t;
}

/* ---------- 圖片（存在 Google Drive 的「Rewind me 圖片」資料夾，試算表只記檔案 ID） ---------- */

const IMG_ID = /^[\w-]{20,80}$/;
const IMG_FOLDER = 'Rewind me 圖片';

function imgFolder_() {
  const id = getSetting_('imgFolder');
  if (id) try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { /* 資料夾被刪了，重建 */ }
  const f = DriveApp.createFolder(IMG_FOLDER);
  setSetting_('imgFolder', f.getId());
  return f;
}

/** 收網頁壓縮好的圖片（data URL），存進圖片資料夾 */
function uploadImage(dataUrl) {
  const m = /^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('圖片格式不支援');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('圖片太大');
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const name = 'rewindme-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss') + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let folder;
  try { folder = imgFolder_(); } finally { lock.releaseLock(); }
  const f = folder.createFile(Utilities.newBlob(bytes, 'image/' + m[1], name));
  return { id: f.getId(), url: 'https://drive.google.com/file/d/' + f.getId() + '/view' };
}

/** 只處理圖片資料夾裡的檔案 */
function ownImg_(id) {
  const f = DriveApp.getFileById(id);
  const folderId = imgFolder_().getId();
  const ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === folderId) return f;
  throw new Error('不是 Rewind me 的圖片');
}

/** 上傳後沒用到的圖片（例如取消編輯）移到垃圾桶 */
function discardImage(id) {
  id = String(id || '');
  if (!IMG_ID.test(id)) return false;
  ownImg_(id).setTrashed(true);
  return true;
}

/** 卡片用的縮圖；只讀圖片資料夾裡的檔案 */
function getImgThumb(id) {
  id = String(id || '');
  if (!IMG_ID.test(id)) throw new Error('圖片 ID 不正確');
  const f = ownImg_(id);
  let b = null;
  try { b = f.getThumbnail(); } catch (e) { /* 剛上傳，Drive 還沒產生縮圖 */ }
  if (!b) b = f.getBlob();
  const type = /^image\/(jpeg|png|webp|gif)$/.test(b.getContentType()) ? b.getContentType() : 'image/png';
  return 'data:' + type + ';base64,' + Utilities.base64Encode(b.getBytes());
}

/* ---------- 稍後做：待訪／待買／待辦等清單（項目存在「lists」工作表，清單名稱存在 settings 的 todoLists） ---------- */

const TODO_SHEET = 'lists';
const TCOLS = ['id', 'list', 'text', 'url', 'note', 'due', 'done', 'created', 'updated', 'doneAt', 'img'];
const TDATE_COLS = ['created', 'updated', 'doneAt'];
const DEF_LISTS = ['待訪', '待買', '待辦'];

function todoSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TODO_SHEET);
  if (!sh) {
    sh = ss.insertSheet(TODO_SHEET);
    sh.getRange(1, 1, 1, TCOLS.length).setValues([TCOLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < TCOLS.length) {
    // 舊版工作表：補上新增的欄位名稱
    sh.getRange(1, 1, 1, TCOLS.length).setValues([TCOLS]).setFontWeight('bold');
  }
  return sh;
}

function getTodos() {
  const sh = todoSheet_();
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, TCOLS.length).getValues().filter(r => r[0] !== '' && r[0] != null).map(r => {
    const o = {};
    TCOLS.forEach((c, i) => {
      const v = r[i];
      if (TDATE_COLS.indexOf(c) >= 0) o[c] = v instanceof Date ? v.getTime() : (+v || 0);
      else if (c === 'done') o[c] = v === true || String(v).toUpperCase() === 'TRUE';
      else o[c] = v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v == null ? '' : v);
    });
    return o;
  });
}

function cleanTodo_(x) {
  if (!x) throw new Error('資料不正確');
  const text = String(x.text || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  if (!text) throw new Error('內容不可空白');
  return {
    id: String(x.id || '').slice(0, 40) || Utilities.getUuid(),
    list: String(x.list || '').slice(0, 30),
    text: text,
    url: /^https:\/\/\S+$/i.test(x.url || '') ? String(x.url).slice(0, 2000) : '',
    note: String(x.note || '').slice(0, 2000),
    due: /^\d{4}-\d\d-\d\d$/.test(x.due || '') ? x.due : '',
    done: x.done === true,
    created: +x.created || Date.now(),
    updated: Date.now(),
    doneAt: x.done === true ? (+x.doneAt || Date.now()) : 0,
    img: IMG_ID.test(x.img || '') ? String(x.img) : '',
  };
}

// 換掉或刪除的圖片移到 Drive 垃圾桶（30 天內可救回）；按「復原」時再拿回來
function imgTrash_(id, trash) {
  if (!IMG_ID.test(id || '')) return;
  try { const f = DriveApp.getFileById(id); if (f.isTrashed() !== trash) f.setTrashed(trash); } catch (e) { /* 圖片已不存在 */ }
}

function todoRow_(o) {
  return TCOLS.map(c => {
    if (TDATE_COLS.indexOf(c) >= 0) return o[c] ? new Date(+o[c]) : '';
    if (c === 'done') return o.done;
    return txt_(String(o[c] == null ? '' : o[c]));
  });
}

function saveTodo(item) {
  const o = cleanTodo_(item);
  let old = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = todoSheet_();
    const row = findRow_(sh, o.id);
    if (row) {
      old = String(sh.getRange(row, TCOLS.indexOf('img') + 1).getValue() || '');
      sh.getRange(row, 1, 1, TCOLS.length).setValues([todoRow_(o)]);
    } else sh.appendRow(todoRow_(o));
  } finally {
    lock.releaseLock();
  }
  imgTrash_(old !== o.img ? old : '', true);
  imgTrash_(o.img, false);
  return o.updated;
}

function deleteTodo(id) {
  let img = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = todoSheet_();
    const row = findRow_(sh, String(id));
    if (row) {
      img = String(sh.getRange(row, TCOLS.indexOf('img') + 1).getValue() || '');
      sh.deleteRow(row);
    }
  } finally {
    lock.releaseLock();
  }
  imgTrash_(img, true);
  return true;
}

function getTodoLists() {
  const raw = getSetting_('todoLists');
  if (!raw) return DEF_LISTS.slice();
  try {
    const a = JSON.parse(raw);
    return Array.isArray(a) ? a.map(String) : DEF_LISTS.slice();
  } catch (e) {
    return DEF_LISTS.slice();
  }
}

function cleanList_(name) {
  const c = String(name == null ? '' : name).replace(/\s+/g, ' ').trim().slice(0, 30);
  if (!c) throw new Error('清單名稱不可空白');
  return c;
}

function withListLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function addTodoList(name) {
  const c = cleanList_(name);
  return withListLock_(() => {
    const lists = getTodoLists();
    if (lists.indexOf(c) < 0) { lists.push(c); setSetting_('todoLists', JSON.stringify(lists)); }
    return lists;
  });
}

/** 改名清單，裡面的項目一起改 */
function renameTodoList(from, to) {
  from = String(from || '');
  to = cleanList_(to);
  return withListLock_(() => {
    const lists = [];
    getTodoLists().forEach(c => { const v = c === from ? to : c; if (lists.indexOf(v) < 0) lists.push(v); });
    setSetting_('todoLists', JSON.stringify(lists));
    const sh = todoSheet_();
    const n = sh.getLastRow();
    if (n > 1) {
      const rng = sh.getRange(2, TCOLS.indexOf('list') + 1, n - 1, 1);
      const vals = rng.getValues();
      if (vals.some(r => String(r[0]) === from)) rng.setValues(vals.map(r => [txt_(String(r[0]) === from ? to : String(r[0]))]));
    }
    return lists;
  });
}

/** 刪除清單；裡面還有項目時不刪，避免誤刪 */
function deleteTodoList(name) {
  name = String(name || '');
  return withListLock_(() => {
    const sh = todoSheet_();
    const n = sh.getLastRow();
    const used = n > 1 && sh.getRange(2, TCOLS.indexOf('list') + 1, n - 1, 1).getValues().some(r => String(r[0]) === name);
    if (used) throw new Error('「' + name + '」裡還有項目，請先刪除或移到其他清單');
    const lists = getTodoLists().filter(c => c !== name);
    setSetting_('todoLists', JSON.stringify(lists));
    return lists;
  });
}
