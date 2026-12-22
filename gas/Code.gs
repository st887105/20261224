/**
 * 車城國小｜洋蔥寶寶打字王 — GAS 後端（智慧路由：GET=JSONP、POST=text/plain）
 * 版本：v1.0（2026-12-22）
 *
 * 安裝步驟：
 *  1. 建立 Google 試算表，命名「車城國小｜洋蔥寶寶打字王」
 *  2. 擴充功能 → Apps Script，專案也命名「車城國小｜洋蔥寶寶打字王」，貼上本檔全部內容
 *  3. 執行 setupDatabase()（第一次會要求授權）→ 建好 Students、Config 兩個工作表
 *  4. 到 Config 工作表看 teacherPwd（建置時隨機產生的教師密碼，可改）、galleryFolder（畫廊資料夾名稱），各關過關門檻也可以在這裡調
 *  5. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 *  6. 把 Web App 網址貼到 index.html 的 DEFAULT_GAS_URL
 *  ⚠️ 之後改了程式：管理部署作業 → 編輯 → 版本選「新版本」→ 部署（網址不變）
 *
 * 個資：只存「班級＋座號」，不存姓名。
 * 打字成績存在 Students 的 typing 欄（JSON，每關：是否過關、最佳成績、最後一次成績、挑戰次數）。
 */

const SYSTEM_NAME = '車城國小｜洋蔥寶寶打字王';
const TOTAL_STEPS = 12;
const XP_PER_STEP = 100;
const MAX_FIELD_LEN = 5000;
const TZ = 'Asia/Taipei';

const STUDENT_HEADERS = ['account', 'name', 'step', 'xp', 'completed',
  'typing', 'galleryDone', 'reflect1', 'reflect2',
  'createdAt', 'updatedAt'];

// 學生可以用 saveProgress 寫入的欄位
const EDITABLE_FIELDS = ['typing', 'galleryDone', 'reflect1', 'reflect2'];

const CONFIG_DEFAULTS = [
  ['teacherPwd', '', '教師主控台密碼（setupDatabase 會隨機產生 6 位數）'],
  ['minReflectChars', '10', '心得每題最少字數'],
  ['galleryUrl', 'https://st887105.github.io/20261129/', '學生作品畫廊網址'],
  ['galleryFolder', '老師說的資料夾', '獎狀要交到畫廊的哪個資料夾'],
  ['l4PassScore', '10', '第4關 60 秒字母大亂鬥：過關分數（答對+5、答錯-1）'],
  ['l7MinWpm', '6', '第7關 Shift 單字：每分鐘最少字數（5 個字母算 1 字）'],
  ['l9PassCorrect', '15', '第9關 3 分鐘語詞：最少答對個數'],
  ['l11PassScore', '50', '第11關 3 分鐘大賽：過關分數（答對+5、答錯-1）']
];
const PUBLIC_CONFIG_KEYS = ['minReflectChars', 'galleryUrl', 'galleryFolder', 'l4PassScore', 'l7MinWpm', 'l9PassCorrect', 'l11PassScore']; // teacherPwd 絕不回傳

/* ===================== 路由 ===================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try { result = route(p); } catch (err) { result = { ok: false, error: String(err && err.message || err) }; }
  const json = JSON.stringify(result);
  const cb = p.callback;
  if (cb && /^[A-Za-z0-9_]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let result;
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    result = route(data);
  } catch (err) { result = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function route(p) {
  switch (p.action) {
    case 'getConfig': return { ok: true, config: publicConfig() };
    case 'login': return login(p.cls, p.seat);
    case 'saveProgress': return saveProgress(p);
    case 'getStudents':
      if (!checkPwd(p.pwd)) return { ok: false, error: '教師密碼錯誤' };
      return { ok: true, data: allStudents() };
    case 'resetStudent':
      if (!checkPwd(p.pwd)) return { ok: false, error: '教師密碼錯誤' };
      return resetStudent(p.account);
    default: return { ok: false, error: '未知的動作：' + p.action };
  }
}

/* ===================== 試算表工具 ===================== */
function getSS() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('找不到試算表，請先在試算表中執行 setupDatabase()');
  return ss;
}
function studentSheet() {
  const sh = getSS().getSheetByName('Students');
  if (!sh) throw new Error('找不到 Students 工作表，請先執行 setupDatabase()');
  return sh;
}
function headerMap(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const m = {};
  h.forEach((k, i) => { if (k) m[String(k).trim()] = i; });
  return { list: h, map: m };
}
function fmtDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}
function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function rowToStudent(row, hm) {
  const s = {};
  STUDENT_HEADERS.forEach(k => {
    const i = hm.map[k];
    s[k] = i === undefined ? '' : row[i];
  });
  s.account = String(s.account || '');
  s.name = String(s.name || '');
  s.step = Math.max(1, Number(s.step) || 1);
  s.xp = Number(s.xp) || 0;
  s.completed = s.completed === true || String(s.completed).toUpperCase() === 'TRUE';
  STUDENT_HEADERS.forEach(k => { if (['step', 'xp', 'completed'].indexOf(k) < 0 && typeof s[k] !== 'string') s[k] = fmtDate(s[k]); });
  return s;
}
function findRow(sh, hm, account) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const vals = sh.getRange(2, hm.map.account + 1, last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === account) return i + 2;
  return -1;
}
function readStudent(sh, hm, rowNo) {
  return rowToStudent(sh.getRange(rowNo, 1, 1, hm.list.length).getValues()[0], hm);
}
function writeStudent(sh, hm, rowNo, s) {
  const row = hm.list.map(k => {
    if (!k) return '';
    const v = s[k];
    return v === undefined || v === null ? '' : v;
  });
  sh.getRange(rowNo, 1, 1, row.length).setValues([row]);
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* 班級三碼（例：401＝四年一班）＋座號 1～40 → 帳號 401-07 */
function normClass(c) { c = String(c || '').trim(); return /^[1-6][0-9]{2}$/.test(c) ? c : ''; }
function normSeat(s) { const n = Number(String(s || '').trim()); return (n >= 1 && n <= 40 && Math.floor(n) === n) ? n : 0; }
function makeAccount(c, n) { return c + '-' + (n < 10 ? '0' + n : String(n)); }
function makeName(c, n) { return c.charAt(0) + '年' + Number(c.slice(1)) + '班 ' + n + '號'; }
function normAccount(a) { a = String(a || '').trim(); return /^[1-6][0-9]{2}-[0-9]{2}$/.test(a) ? a : ''; }

/* ===================== 設定 ===================== */
function readConfig() {
  const sh = getSS().getSheetByName('Config');
  const cfg = {};
  CONFIG_DEFAULTS.forEach(r => cfg[r[0]] = r[1]);
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) cfg[String(r[0]).trim()] = String(r[1]); });
  return cfg;
}
function publicConfig() {
  const c = readConfig(), out = {};
  PUBLIC_CONFIG_KEYS.forEach(k => out[k] = c[k]);
  return out;
}
function checkPwd(pwd) { const real = String(readConfig().teacherPwd || ''); return !!pwd && real.length >= 4 && String(pwd) === real; }

/* ===================== 學生 ===================== */
function login(cls, seat) {
  const c = normClass(cls), n = normSeat(seat);
  if (!c) return { ok: false, error: '班級請填三個數字，例如 401（四年一班）' };
  if (!n) return { ok: false, error: '座號請填 1～40' };
  const account = makeAccount(c, n);
  return withLock(() => {
    const sh = studentSheet(), hm = headerMap(sh);
    let rowNo = findRow(sh, hm, account);
    if (rowNo < 0) {
      rowNo = sh.getLastRow() + 1;
      if (rowNo > sh.getMaxRows()) {
        sh.insertRowsAfter(sh.getMaxRows(), 50);
        sh.getRange(rowNo, 1, 50, sh.getMaxColumns()).setNumberFormat('@');
      }
      writeStudent(sh, hm, rowNo, { account: account, name: makeName(c, n), step: 1, xp: 0, completed: false, createdAt: now(), updatedAt: now() });
    }
    return { ok: true, student: readStudent(sh, hm, rowNo) };
  });
}

function saveProgress(p) {
  const account = normAccount(p.account);
  if (!account) return { ok: false, error: '帳號格式不對，請重新登入' };
  return withLock(() => {
    const sh = studentSheet(), hm = headerMap(sh);
    const rowNo = findRow(sh, hm, account);
    if (rowNo < 0) return { ok: false, error: '找不到這個班級座號，請重新登入' };
    const s = readStudent(sh, hm, rowNo);
    const step = Math.min(TOTAL_STEPS + 1, Math.max(s.step, Number(p.step) || 1));
    s.step = step;
    s.xp = Math.min(TOTAL_STEPS * XP_PER_STEP, Math.max(s.xp, Number(p.xp) || 0)); // 只升不降，保護既有分數
    s.completed = step > TOTAL_STEPS;
    const f = p.fields || {};
    EDITABLE_FIELDS.forEach(k => {
      if (f[k] === undefined || f[k] === null) return;
      if (k === 'typing') { s[k] = mergeTyping(s[k], f[k]); return; }
      s[k] = String(f[k]).slice(0, MAX_FIELD_LEN);
    });
    s.updatedAt = now();
    writeStudent(sh, hm, rowNo, s);
    return { ok: true, student: readStudent(sh, hm, rowNo) };
  });
}

/* 打字成績：以關卡為單位合併。已過關的不會變回未過關，挑戰次數取較多的，最佳成績取網頁送來的（網頁端已比較過） */
function mergeTyping(oldJson, newJson) {
  let o = {}, n = {};
  try { o = JSON.parse(oldJson || '{}') || {}; } catch (e) { o = {}; }
  try { n = JSON.parse(newJson || '{}') || {}; } catch (e) { return String(oldJson || ''); }
  const out = {};
  Object.keys(o).concat(Object.keys(n)).forEach(k => {
    if (!/^L([1-9]|1[01])$/.test(k)) return;
    const a = o[k] || {}, b = n[k] || {};
    const r = Object.assign({}, a, b);
    r.passed = !!(a.passed || b.passed);
    r.tries = Math.max(Number(a.tries) || 0, Number(b.tries) || 0);
    if (!b.best && a.best) r.best = a.best;
    out[k] = r;
  });
  return JSON.stringify(out).slice(0, 20000);
}

function allStudents() {
  const sh = studentSheet(), hm = headerMap(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, hm.list.length).getValues()
    .filter(r => r[hm.map.account])
    .map(r => rowToStudent(r, hm));
}

function resetStudent(account) {
  account = normAccount(account);
  if (!account) return { ok: false, error: '帳號格式不對' };
  return withLock(() => {
    const sh = studentSheet(), hm = headerMap(sh);
    const rowNo = findRow(sh, hm, account);
    if (rowNo < 0) return { ok: false, error: '找不到這個班級座號' };
    const old = readStudent(sh, hm, rowNo);
    writeStudent(sh, hm, rowNo, { account: old.account, name: old.name, step: 1, xp: 0, completed: false, createdAt: old.createdAt, updatedAt: now() });
    return { ok: true, student: readStudent(sh, hm, rowNo) };
  });
}

/* ===================== 一鍵建表 ===================== */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());

  let st = ss.getSheetByName('Students');
  if (!st) st = ss.insertSheet('Students');
  if (st.getLastColumn() === 0) {
    st.getRange(1, 1, 1, STUDENT_HEADERS.length).setValues([STUDENT_HEADERS]);
  } else {
    const have = st.getRange(1, 1, 1, st.getLastColumn()).getValues()[0].map(String);
    const missing = STUDENT_HEADERS.filter(h => have.indexOf(h) < 0);
    if (missing.length) st.getRange(1, have.length + 1, 1, missing.length).setValues([missing]);
  }
  st.setFrozenRows(1);
  // 全部設為純文字，避免「401-07」或「3/4」被試算表自動轉成日期
  st.getRange(1, 1, st.getMaxRows(), st.getMaxColumns()).setNumberFormat('@');

  let cf = ss.getSheetByName('Config');
  if (!cf) cf = ss.insertSheet('Config');
  cf.getRange(1, 1, 1, 3).setValues([['key', 'value', 'note']]);
  const keys = cf.getLastRow() > 1 ? cf.getRange(2, 1, cf.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
  const add = CONFIG_DEFAULTS.filter(r => keys.indexOf(r[0]) < 0)
    .map(r => r[0] === 'teacherPwd' ? [r[0], String(Math.floor(100000 + Math.random() * 900000)), '教師主控台密碼（建置時隨機產生，可自行修改）'] : r);
  if (add.length) cf.getRange(cf.getLastRow() + 1, 1, add.length, 3).setValues(add);
  cf.setFrozenRows(1);

  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(def);

  const msg = '✅ 資料庫建置完成！\n\n1. 到 Config 工作表查看 teacherPwd（隨機產生的教師密碼）、galleryFolder（畫廊資料夾名稱），各關過關門檻也可以在這裡調\n2. 接著部署為網頁應用程式（執行身分：我／存取權：所有人）';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}
