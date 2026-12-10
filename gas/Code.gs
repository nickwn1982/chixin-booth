/**
 * C4 吃心絕對 美食攤位 APP － Google Apps Script 後端
 *
 * 部署：
 * 1. 建立一份 Google Sheet，把 ID 填入 SHEET_ID；到 script.google.com 新專案貼上本檔
 *    （或直接在試算表 擴充功能 → Apps Script 貼上，SHEET_ID 留空）
 * 2. 執行一次 setupSheets()（授權後自動建立 4 張工作表與欄位）
 * 3. 部署 → 新增部署作業 → 類型「網頁應用程式」
 *    執行身分：我｜存取權：任何人 → 取得 /exec 網址
 * 4. 把 /exec 網址貼到 index.html 的 CONFIG.GAS_URL
 *
 * 通關碼（不寫在程式碼裡）：專案設定 → 指令碼屬性 → TEAM_CODE（組員）、VENDOR_CODE（廠商）
 *   組員碼：讀寫全部資料；廠商碼：只能讀大會資訊與廠商確認單、只能寫廠商確認單
 *
 * API（皆需帶 code）：
 *   GET  ?action=auth&code=xxx              → 回傳角色 team / vendor
 *   GET  ?action=all                       → 4 張表全部資料（JSON，不含 Gmail 欄）
 *   GET  ?action=whoami&email=xxx          → Gmail 白名單比對，回傳組員姓名
 *   POST {action:'upsert', sheet, key, row}       → 依 key 欄更新或新增一列
 *   POST {action:'upsertMany', sheet, key, rows}  → 批次 upsert
 *   POST {action:'upload', name, mime, data(base64)} → 存到 Drive「C4吃心絕對_物資照片」，回傳檔案 id
 *   （前端用 text/plain 送出，避免 CORS 預檢）
 */

// 綁定的試算表（獨立專案用 ID 開啟；若改貼在試算表的 Apps Script 內，可留空自動用目前試算表）
const SHEET_ID = '1kiSJ9qaq7BAIR-Oe6XmE_7OOTAM6kdQPjgsYIkDqof8';
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

function role_(code) {
  const p = PropertiesService.getScriptProperties();
  const c = String(code || '').trim();
  if (!c) return '';
  if (c === String(p.getProperty('TEAM_CODE') || '')) return 'team';
  if (c === String(p.getProperty('VENDOR_CODE') || '')) return 'vendor';
  return '';
}

const SHEETS = {
  '大會與攤位': ['id', '類型', '名稱', '內容', '備註'],
  '組員班表':   ['id', '姓名', 'Gmail', '日期', '時段', '角色', '備註'],
  '物資清點表': ['id', '品名', '數量', '原認領人', '實際攜帶人', '已交接', '已裝箱', '已抵達', '已帶回', '備註', '更新時間', '更新者', '已刪除', '照片'],
  '廠商確認單': ['id', '廠商', '類型', '日期', '品項', '數量', '單位', '單價', '小計', '勾選', '確認時間', '備註', '總金額', '更新時間'],
};

function setupSheets() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(function (name) {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const head = SHEETS[name];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#FBE9E7');
    sh.setFrozenRows(1);
  });
  seedBasics_();
}

/** 初始資料：大會資訊與班表（可直接在試算表修改；Gmail 欄填入即啟用白名單登入） */
function seedBasics_() {
  const ss = ss_();
  const info = ss.getSheetByName('大會與攤位');
  if (info.getLastRow() < 2) {
    info.getRange(2, 1, 9, 5).setValues([
      ['E1', '活動', '2026 巴拿巴國際志工募款市集', '2026/12/12（六）–12/13（日）11:00–19:00｜大安森林公園', '12/12 佈置組 09:00 到場'],
      ['E2', '服裝', '服裝規定', '12/12 白色上衣、12/13 灰色上衣', '學院 T 或同色系'],
      ['E3', '物流', '進場', '5 號出入口（公車站旁）臨停卸貨，推車搬運', '公園內禁停'],
      ['E4', '物流', '垃圾', '自行運至 4 號出入口集中清運', ''],
      ['E5', '設備', '大會提供', '300×300cm 帳篷、白桌 ×2、椅子 ×4、110V', ''],
      ['C4', '攤位', '吃心絕對', '油飯、養生茶、十二籃豆乾、十二籃肉桂捲', '主推'],
      ['C5', '攤位', '天父的暖暖包', '', '大會輔助資訊'],
      ['C6', '攤位', '啵啵 快樂製造所', '', '大會輔助資訊'],
      ['M1', '截止', '園遊券兌換表＋擺攤損益表', '12/16（三）前繳交給漢堡', ''],
    ]);
  }
  const roster = ss.getSheetByName('組員班表');
  if (roster.getLastRow() < 2) {
    const rows = [];
    const add = function (d, t, names, acct) {
      names.forEach(function (n) { rows.push(['', n, '', d, t, n === acct ? '記帳' : '顧攤', '']); });
    };
    rows.push(['', '溫國政', '', '12/12', '送貨點收', '點收', '']);
    add('12/12', '09:00–13:00', ['房惠純', '楊雯祺', '呂衣綵'], '呂衣綵');
    add('12/12', '12:00–16:00', ['吳雨儂', '王傳霞', '李益芬', '房惠純'], '房惠純');
    add('12/12', '15:00–19:00', ['李玉雯', '溫國政', '李益芬', '吳雨儂', '王傳霞'], '李玉雯');
    rows.push(['', '溫國政', '', '12/13', '送貨點收', '點收', '']);
    add('12/13', '09:00–13:00', ['李益芬', '楊雯祺', '溫國政'], '李益芬');
    add('12/13', '12:00–16:00', ['吳雨儂', '王傳霞', '楊雯祺', '李玉雯'], '楊雯祺');
    add('12/13', '15:00–19:00', ['房惠純', '呂衣綵', '李玉雯', '溫國政'], '李玉雯');
    rows.forEach(function (r, i) { r[0] = 'R' + (i + 1); });
    roster.getRange(2, 1, rows.length, 7).setValues(rows);
  }
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'all';
  const role = role_(e && e.parameter && e.parameter.code);
  if (action === 'auth') return json_({ ok: !!role, role: role });
  if (!role) return json_({ ok: false, error: 'auth' });
  if (action === 'all' && role === 'vendor') {
    return json_({ ok: true, role: role, at: Date.now(), '大會與攤位': readSheet_('大會與攤位'), '廠商確認單': readSheet_('廠商確認單') });
  }
  if (action === 'all') {
    const out = { ok: true, role: role, at: Date.now() };
    Object.keys(SHEETS).forEach(function (n) { out[n] = readSheet_(n); });
    // Gmail 不對外公開：只回傳姓名欄，白名單比對改走 whoami
    out['組員班表'] = out['組員班表'].map(function (r) { const o = {}; Object.keys(r).forEach(function (k) { if (k !== 'Gmail') o[k] = r[k]; }); return o; });
    return json_(out);
  }
  if (action === 'whoami') {
    const email = String(e.parameter.email || '').toLowerCase().trim();
    const hit = readSheet_('組員班表').filter(function (r) { return String(r.Gmail).toLowerCase().trim() === email && email; })[0];
    return json_({ ok: !!hit, name: hit ? hit['姓名'] : '' });
  }
  return json_({ ok: false, error: 'unknown action' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const role = role_(body.code);
    if (!role) return json_({ ok: false, error: 'auth' });
    if (role === 'vendor' && body.sheet !== '廠商確認單') return json_({ ok: false, error: 'forbidden' });
    if (body.action === 'upload') return json_(upload_(body));
    if (!SHEETS[body.sheet]) return json_({ ok: false, error: 'bad sheet' });
    if (body.sheet === '組員班表' || body.sheet === '大會與攤位') return json_({ ok: false, error: 'read-only' });
    const key = body.key || 'id';
    if (body.action === 'upsert') upsert_(body.sheet, key, body.row);
    else if (body.action === 'upsertMany') (body.rows || []).forEach(function (r) { upsert_(body.sheet, key, r); });
    else return json_({ ok: false, error: 'unknown action' });
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function readSheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const head = v.shift();
  return v.filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o;
  });
}

function upsert_(name, key, row) {
  if (!row || row[key] === undefined || row[key] === '') return;
  const sh = ss_().getSheetByName(name);
  const head = SHEETS[name];
  const keyCol = head.indexOf(key) + 1;
  const last = sh.getLastRow();
  let r = -1;
  if (last >= 2) {
    const keys = sh.getRange(2, keyCol, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (String(keys[i][0]) === String(row[key])) { r = i + 2; break; }
  }
  // 較舊的寫入不覆蓋較新的資料（多人同時操作時的最後寫入者勝）
  if (r > 0 && head.indexOf('更新時間') >= 0) {
    const cur = Number(sh.getRange(r, head.indexOf('更新時間') + 1).getValue()) || 0;
    if (Number(row['更新時間'] || 0) < cur) return;
  }
  const values = head.map(function (h) { return row[h] === undefined ? '' : row[h]; });
  if (r > 0) sh.getRange(r, 1, 1, head.length).setValues([values]);
  else sh.appendRow(values);
}

/** 物資照片／檔案上傳：存到試算表同層的「C4吃心絕對_物資照片」資料夾，知道連結者可檢視 */
const PHOTO_FOLDER = 'C4吃心絕對_物資照片';
const MAX_UPLOAD = 25 * 1024 * 1024;
function photoFolder_() {
  const file = DriveApp.getFileById(ss_().getId());
  const parents = file.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : parent.createFolder(PHOTO_FOLDER);
}
function upload_(b) {
  if (!b.data || !b.mime) return { ok: false, error: 'no data' };
  const bytes = Utilities.base64Decode(b.data);
  if (bytes.length > MAX_UPLOAD) return { ok: false, error: 'too large' };
  const allowed = /^(image\/|video\/|application\/pdf)/;
  if (!allowed.test(b.mime)) return { ok: false, error: 'type not allowed' };
  const name = String(b.name || 'upload').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  const f = photoFolder_().createFile(Utilities.newBlob(bytes, b.mime, name));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, id: f.getId(), name: name, mime: b.mime, size: bytes.length };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
