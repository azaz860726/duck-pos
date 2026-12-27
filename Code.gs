/**
 * 1988東山鴨頭 點餐系統・雲端後台（Google Apps Script）
 * 功能：接收訂單寫入試算表、各分店菜單與打烊時間、打烊後 10 分鐘結算並推送 Telegram、逐筆訂單保留 3 個月
 *
 * 第一次使用：
 *  1. 專案設定 → 指令碼屬性：新增 TELEGRAM_TOKEN、TELEGRAM_CHAT_ID
 *  2. 上方選單選函式 setup → 執行（會要求授權）
 *  3. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」→ 複製網址貼到點餐 App「編輯 → 雲端網址」
 */

const TZ = 'Asia/Taipei';
const KEEP_DAYS = 90;          // 逐筆訂單保留天數
const SETTLE_DELAY_MIN = 10;   // 打烊後幾分鐘結算
const WEEKS = 4;               // 明日平均：參考最近幾個同星期幾
const DELIVERY_LAG_DAYS = 1;   // 庫存剩餘：叫貨幾天後到貨（0＝當天到、1＝隔天到）
const SALE_ALIAS = { '鴨頭(有脖子)': '鴨頭(整支)' };   // 點餐品名 → 盤點品名（其餘同名）

// 原始資料（隱藏分頁，程式讀寫用）
const SH = {
  BRANCH: '分店設定', MENU: '資料_菜單', ORDER: '資料_訂單', DAILY: '資料_每日統計', DITEM: '資料_每日品項',
  MONTHLY: '資料_每月統計', MITEM: '資料_每月品項', ERROR: '錯誤紀錄',
  SITEM: '資料_點貨品項', STOCK: '資料_點貨'
};
// 顯示用分頁：B1 下拉選分店，下面用公式帶出該店資料
const VIEW = { ORDER: '訂單', DAILY: '每日統計', DITEM: '每日品項', MONTHLY: '每月統計', MITEM: '每月品項', MENU: '菜單', CHART: '圖表',
  SORDER: '叫貨紀錄', SCOUNT: '盤點紀錄' };
const ALL = '全部分店';
const HEAD = {
  [SH.BRANCH]: ['分店', '打烊時間', '目前場次', '本場最後一號', '上次結算', '底色', 'Telegram通知', '報表內容'],
  [SH.MENU]: ['分店', '分類ID', '分類', '品名', '價格', '排序'],
  [SH.ORDER]: ['訂單ID', '分店', '場次', '日期', '時間', '號碼', '品項', '總計', '另計', '上傳時間', '資料', '來源', '狀態', '修改時間'],
  [SH.DAILY]: ['營業日', '星期', '分店', '單數', '營業額'],
  [SH.DITEM]: ['營業日', '星期', '分店', '分類', '品項', '份數'],
  [SH.MONTHLY]: ['月份', '分店', '營業天數', '單數', '營業額'],
  [SH.MITEM]: ['月份', '分店', '分類', '品項', '份數'],
  [SH.ERROR]: ['時間', '動作', '訊息'],
  [SH.SITEM]: ['清單', '分類ID', '分類', '品名', '每包份數', '可叫5份', '計量詞', '排序'],
  [SH.STOCK]: ['日期', '分店', '類型', '分類', '品項', '數量', '單位', '換算份數', '上傳時間']
};
const STOCK_KEEP_DAYS = 120;   // 點貨頁「紀錄」帶回手機的天數（試算表本身不刪）
const STYPE = { order: '叫貨', count: '盤點' };
const O_UP = 9, O_JSON = 10;   // 訂單分頁：上傳時間、原始資料欄（從 0 起算）；第 12～14 欄：來源、狀態（已修改／作廢）、修改時間
const DELIV = '外送單';        // 外送單：照品項計價、算進單數和營業額，但不抽號（號碼欄空白）
const CATS = [['duck', '鴨類・內臟'], ['tofu', '豆製品・火鍋料'], ['veg', '蔬菜']];
const WD = ['日', '一', '二', '三', '四', '五', '六'];
// 分店底色（淺色，依序分配，超過 10 間會循環；可在「分店設定」的底色欄改色碼）
const PALETTE = ['#FFE0E0', '#E3F2D9', '#DDEBFA', '#FFF2C2', '#EBE0F7', '#D6F2EE', '#FDE3CC', '#EDEDED', '#F6E0EE', '#E6EFC9'];

/* ========== 共用 ========== */
// 試算表 ID（網址 /d/ 和 /edit 中間那串）。留空＝使用綁定這支程式的試算表
const SHEET_ID = '1KjeY2eSQP45WmPBSBwi5fCW_h7Tdj0_w9jc7DwigfxA';
let _ss = null;
const ss = () => _ss || (_ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet());
function sheet(name) {
  let s = ss().getSheetByName(name);
  if (!s) {
    s = ss().insertSheet(name);
    if (HEAD[name]) { s.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold'); s.setFrozenRows(1); }
  }
  return s;
}
function rows(name) {
  const s = sheet(name), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, s.getLastColumn()).getValues();
}
const fmt = (d, p) => Utilities.formatDate(d, TZ, p);
function str(v) {                       // 試算表可能把日期/時間自動轉成 Date，統一轉回文字
  if (v instanceof Date) return v.getFullYear() < 1900 ? fmt(v, 'HH:mm') : fmt(v, 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}
function timeStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ss().getSpreadsheetTimeZone(), 'HH:mm');
  const m = String(v || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function logError(action, err) {
  try { sheet(SH.ERROR).appendRow([fmt(new Date(), 'yyyy-MM-dd HH:mm:ss'), action, String(err && err.stack || err)]); } catch (e) {}
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ========== 分店 ========== */
function branchTable() {
  return rows(SH.BRANCH).map((r, i) => ({
    row: i + 2, name: str(r[0]).trim(), close: timeStr(r[1]),
    session: Number(r[2]) || 1, lastNo: Number(r[3]) || 0, lastSettle: r[4] instanceof Date ? r[4] : (r[4] ? new Date(r[4]) : null),
    color: /^#[0-9a-f]{6}$/i.test(str(r[5]).trim()) ? str(r[5]).trim() : PALETTE[i % PALETTE.length],
    notify: str(r[6]).trim() !== '否', detail: str(r[7]).trim() !== '基本'
  })).filter(b => b.name);
}
function colorMap() { const m = {}; branchTable().forEach(b => { m[b.name] = b.color; }); return m; }
function nextColor(used) { return PALETTE.find(c => !used.includes(c)) || PALETTE[used.length % PALETTE.length]; }
function findBranch(name) { return branchTable().find(b => b.name === name) || null; }
function ensureBranch(name) {
  let b = findBranch(name);
  if (!b && name) {
    const s = sheet(SH.BRANCH);
    const color = nextColor(branchTable().map(x => x.color));
    s.appendRow([name, '', 1, 0, '', color, '是', '詳細']);
    s.getRange(s.getLastRow(), 1, 1, HEAD[SH.BRANCH].length).setBackground(color);
    b = findBranch(name);
    refreshViews();
  }
  return b;
}

/* ========== 版面：依分店上色、確保列數夠 ========== */
// 寫入前確保工作表列數夠用（保留最後一列空白，讓篩選範圍跟著長）
function ensureRows(s, lastNeeded) {
  const max = s.getMaxRows();
  if (lastNeeded >= max) s.insertRowsBefore(max, lastNeeded - max + 200);
}
// 把第 startRow 列起的資料依分店欄（從 0 起算 col）塗底色
function paintRows(s, startRow, data, col, width, colors) {
  if (!data.length) return;
  const m = colors || colorMap();
  s.getRange(startRow, 1, data.length, width).setBackgrounds(data.map(r => Array(width).fill(m[str(r[col])] || null)));
}
function repaintAll() {
  const m = colorMap();
  [[SH.BRANCH, 0], [SH.ORDER, 1], [SH.DAILY, 2], [SH.DITEM, 2], [SH.MONTHLY, 1], [SH.MITEM, 1], [SH.STOCK, 1]].forEach(([n, c]) => {
    const d = rows(n);
    if (d.length) paintRows(sheet(n), 2, d, c, HEAD[n].length, m);
  });
}

/* ========== 網頁 API ========== */
function doGet() { return out({ ok: true, msg: '1988東山鴨頭 雲端後台運作中' }); }

function doPost(e) {
  let req = {};
  try {
    req = JSON.parse(e.postData.contents);
    if (req.update_id != null) return tgUpdate(req);   // Telegram 機器人按鈕（不鎖、不影響出號）
    const fn = API[req.action];
    if (!fn) return out({ ok: false, error: '未知的動作：' + req.action });
    return out(Object.assign({ ok: true }, withLock(() => fn(req))));
  } catch (err) {
    logError('api:' + (req.action || '?'), err);
    return out({ ok: false, error: String(err.message || err) });
  }
}

// 訂單分頁的一列（新增和修改共用）
function orderRow(o, branch, sess, date, no, upTime) {
  const items = (o.items || []).map(([nm, q]) => nm + '×' + q).join('、');
  return [String(o.uid), branch, sess, date, o.time || '', no, items, Number(o.total) || 0,
    (o.extra || []).join('、'), upTime, JSON.stringify(o), String(o.src || ''),
    o.void ? '作廢' : o.edited ? '已修改' : '', o.rev ? fmt(new Date(Number(o.rev)), 'yyyy-MM-dd HH:mm:ss') : ''];
}

const API = {
  init(req) {
    const branches = branchTable().map(b => ({ name: b.name, close: b.close }));
    const b = req.branch ? findBranch(req.branch) : null;
    return { branches, branch: b ? { session: b.session, lastNo: b.lastNo, close: b.close } : null, menu: b ? readMenu(b.name) : null };
  },

  sync(req) {
    const list = Array.isArray(req.orders) ? req.orders : [];
    const accepted = [];
    if (list.length) {
      const s = sheet(SH.ORDER);
      const n = s.getLastRow();
      const ids = new Map();                          // 訂單ID → 列號
      if (n > 1) s.getRange(2, 1, n - 1, 1).getValues().forEach((r, i) => ids.set(String(r[0]), i + 2));
      const add = [], now = new Date(), touched = {}, late = {}, edits = {};
      list.forEach(o => {
        if (!o || !o.uid || !o.branch) return;
        accepted.push(o.uid);
        if (ids.has(String(o.uid))) {                // 已經有的單：有新的修改（rev 比較新）才覆蓋，否則是重送、略過
          if (!o.rev) return;
          const row = ids.get(String(o.uid));
          if (!row) return;                          // 同一批裡剛新增的單
          const r = s.getRange(row, 1, 1, HEAD[SH.ORDER].length).getValues()[0];
          let old = {}; try { old = JSON.parse(r[O_JSON]) || {}; } catch (e) {}
          if ((Number(old.rev) || 0) >= Number(o.rev)) return;
          const sess = Number(r[2]) || 0, br = str(r[1]);
          s.getRange(row, 1, 1, HEAD[SH.ORDER].length).setValues([orderRow(o, br, sess, str(r[3]), r[5], str(r[O_UP]))]);
          const b = touched[br] || (touched[br] = ensureBranch(br));
          if (b && sess < b.session) {                // 已經結算過的那一天：之後重算統計
            const e = (edits[br] = edits[br] || {});
            e[sess] = e[sess] || { n: 0, date: str(r[3]) }; e[sess].n++;
          }
          return;
        }
        ids.set(String(o.uid), 0);
        const b = touched[o.branch] || (touched[o.branch] = ensureBranch(o.branch));
        const no = Number(o.no) || 0;
        // 結算前就成立、結算後才傳上來的單（例如打烊時斷網）：歸回原本那一天，並補正統計
        let sess = b.session;
        if (b.lastSettle && o.ts && o.ts < b.lastSettle.getTime() && Number(o.session) > 0 && Number(o.session) < b.session) {
          sess = Number(o.session);
          (late[o.branch] = late[o.branch] || {})[sess] = ((late[o.branch] || {})[sess] || 0) + 1;
        } else b.lastNo = Math.max(b.lastNo, no);
        add.push(orderRow(o, o.branch, sess, o.date || fmt(now, 'yyyy-MM-dd'), o.src === DELIV ? '' : no, fmt(now, 'yyyy-MM-dd HH:mm:ss')));
      });
      if (add.length) {
        const at = s.getLastRow() + 1;
        ensureRows(s, at + add.length);
        s.getRange(at, 1, add.length, add[0].length).setValues(add);
        paintRows(s, at, add, 1, add[0].length);
      }
      Object.values(touched).forEach(b => sheet(SH.BRANCH).getRange(b.row, 4).setValue(b.lastNo));
      Object.keys(late).forEach(br => Object.keys(late[br]).forEach(se => {
        try {
          const a = aggregate(br, Number(se));
          if (a) {
            writeDaily(a.bizDate, br, a.count, a.revenue, a.qty);
            if (findBranch(br).notify) sendTelegram(`【1988東山鴨頭 ${br}】${a.bizDate} 補登 ${late[br][se]} 筆結算後才上傳的訂單，統計已更新：單數 ${a.count}、營業額 $${a.revenue.toLocaleString()}`);
          }
        } catch (err) { logError('補登統計', err); }
      }));
      // 結算後才傳上來的改單／作廢：重算那一天
      Object.keys(edits).forEach(br => Object.keys(edits[br]).forEach(se => {
        try {
          const a = aggregate(br, Number(se)), e = edits[br][se];
          const date = a ? a.bizDate : e.date, cnt = a ? a.count : 0, rev = a ? a.revenue : 0;
          writeDaily(date, br, cnt, rev, a ? a.qty : {});
          if (findBranch(br).notify) sendTelegram(`【1988東山鴨頭 ${br}】${date} 訂單修改 ${e.n} 筆，統計已更新：單數 ${cnt}、營業額 $${rev.toLocaleString()}`);
        } catch (err) { logError('改單統計', err); }
      }));
    }
    const b = req.branch ? findBranch(req.branch) : null;
    return { accepted, session: b ? b.session : null, lastNo: b ? b.lastNo : 0 };
  },

  today(req) {
    const b = findBranch(req.branch);
    if (!b) return { orders: [], session: null, lastNo: 0 };
    const orders = rows(SH.ORDER).filter(r => str(r[1]) === b.name && Number(r[2]) === b.session)
      .map(r => { try { return JSON.parse(r[O_JSON]); } catch (e) { return null; } }).filter(Boolean);
    return { orders, session: b.session, lastNo: b.lastNo };
  },

  setNext(req) {
    const b = ensureBranch(req.branch);
    const v = Math.max(0, (Number(req.next) || 1) - 1);
    sheet(SH.BRANCH).getRange(b.row, 4).setValue(v);
    return { session: b.session, lastNo: v };
  },

  saveMenu(req) {
    if (!req.branch || !Array.isArray(req.menu)) throw new Error('菜單資料不完整');
    ensureBranch(req.branch);
    const all = readMenus();
    all[req.branch] = req.menu;
    writeMenus(all);
    return {};
  },

  saveBranches(req) {
    const list = (req.list || []).filter(x => x && String(x.name || '').trim());
    const old = branchTable();
    const used = [];
    const result = list.map(x => {
      const prev = old.find(b => b.name === (x.from || x.name)) || old.find(b => b.name === x.name);
      const color = prev ? prev.color : nextColor(used.concat(old.map(b => b.color)));
      used.push(color);
      return [String(x.name).trim(), x.close || '', prev ? prev.session : 1, prev ? prev.lastNo : 0, prev && prev.lastSettle ? prev.lastSettle : '', color,
        prev && !prev.notify ? '否' : '是', prev && !prev.detail ? '基本' : '詳細'];
    });
    const s = sheet(SH.BRANCH);
    if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, HEAD[SH.BRANCH].length).clearContent();
    if (result.length) s.getRange(2, 1, result.length, HEAD[SH.BRANCH].length).setValues(result);
    // 分店改名：菜單一起改名；被刪掉的分店，菜單一起刪
    const rename = {};
    list.forEach(x => { if (x.from && x.from !== x.name) rename[x.from] = String(x.name).trim(); });
    const names = new Set(result.map(r => r[0]));
    const menus = readMenus(), next = {};
    Object.keys(menus).forEach(n => { const to = rename[n] || n; if (names.has(to)) next[to] = menus[n]; });
    writeMenus(next);
    repaintAll();
    refreshViews(rename);
    return {};
  },

  /* ---- 點貨頁 ---- */
  stockInit(req) {
    const branches = branchTable().map(b => b.name);
    return { branches, lists: readStockLists(), records: req.branch ? stockRecords(req.branch) : null };
  },

  stockSaveItems(req) {
    const L = req.lists || {};
    if (!Array.isArray(L.order) || !Array.isArray(L.count)) throw new Error('品項資料不完整');
    writeStockLists(L);
    return {};
  },

  // 存一天的叫貨或盤點：同一天＋同分店＋同類型，整批換成最新的（items 空的＝刪掉那天）
  stockSave(req) {
    const type = STYPE[req.type];
    if (!type || !req.branch || !/^\d{4}-\d{2}-\d{2}$/.test(String(req.date || ''))) throw new Error('點貨資料不完整');
    ensureBranch(req.branch);
    const s = sheet(SH.STOCK), data = rows(SH.STOCK);
    const hit = [];
    data.forEach((r, i) => { if (str(r[0]) === req.date && str(r[1]) === req.branch && str(r[2]) === type) hit.push(i + 2); });
    for (let k = hit.length - 1; k >= 0;) {      // 連續的列一次刪，從下面往上刪
      let end = k; while (k > 0 && hit[k - 1] === hit[k] - 1) k--;
      s.deleteRows(hit[k], hit[end] - hit[k] + 1); k--;
    }
    const now = fmt(new Date(), 'yyyy-MM-dd HH:mm:ss');
    const add = (Array.isArray(req.items) ? req.items : []).filter(x => x && x.n && Number(x.q) > 0)
      .map(x => [req.date, req.branch, type, String(x.c || ''), String(x.n), Number(x.q), String(x.u || ''), Number(x.s) || 0, now]);
    if (add.length) {
      const at = s.getLastRow() + 1;
      ensureRows(s, at + add.length);
      s.getRange(at, 1, add.length, 1).setNumberFormat('@');
      s.getRange(at, 1, add.length, add[0].length).setValues(add);
      paintRows(s, at, add, 1, add[0].length);
    }
    return { saved: add.length };
  }
};

/* ========== 點貨（資料_點貨品項：叫貨、盤點兩份清單，各分店共用） ========== */
function readStockLists() {
  const out = { order: null, count: null };
  rows(SH.SITEM).map((x, i) => [x, i]).sort((a, b) => (Number(a[0][7]) || 0) - (Number(b[0][7]) || 0) || a[1] - b[1]).forEach(([x]) => {
    const k = str(x[0]) === '盤點' ? 'count' : str(x[0]) === '叫貨' ? 'order' : null;
    if (!k) return;
    const L = out[k] || (out[k] = CATS.map(([id, name]) => ({ id, name, items: [] })));
    const c = L.find(c => c.id === str(x[1])); if (!c) return;
    if (str(x[2])) c.name = str(x[2]);
    const n = str(x[3]).trim(); if (!n) return;
    c.items.push({ n, per: Number(x[4]) > 0 ? Number(x[4]) : 10, five: str(x[5]) === '是', w: str(x[6]).trim() || '份' });
  });
  return out.order && out.count ? out : null;
}
function writeStockLists(L) {
  const s = sheet(SH.SITEM), W = HEAD[SH.SITEM].length, data = [];
  let k = 0;
  [['order', '叫貨'], ['count', '盤點']].forEach(([key, label]) => (L[key] || []).forEach(cat => {
    const items = cat.items || [];
    if (!items.length) data.push([label, cat.id, cat.name, '', '', '', '', ++k]);
    items.forEach(it => data.push([label, cat.id, cat.name, String(it.n), Number(it.per) > 0 ? Number(it.per) : 10, it.five ? '是' : '', it.w || '份', ++k]));
  }));
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, W).clearContent();
  if (!data.length) return;
  ensureRows(s, data.length + 1);
  s.getRange(2, 1, data.length, W).setValues(data);
}
// 某分店最近的叫貨／盤點：{ order: {日期: {品項: {q, u}}}, count: {...} }
function stockRecords(branch) {
  const cut = fmt(new Date(Date.now() - STOCK_KEEP_DAYS * 86400000), 'yyyy-MM-dd');
  const out = { order: {}, count: {} };
  rows(SH.STOCK).forEach(r => {
    const d = str(r[0]); if (str(r[1]) !== branch || d < cut) return;
    const k = str(r[2]) === '盤點' ? 'count' : str(r[2]) === '叫貨' ? 'order' : null; if (!k) return;
    const q = Number(r[5]) || 0; if (q <= 0) return;
    (out[k][d] || (out[k][d] = {}))[str(r[4])] = { q, u: str(r[6]) === '包' ? '包' : '份' };
  });
  return out;
}

/* ========== 菜單（資料_菜單：一列一品項；「菜單」分頁用下拉看各店） ========== */
function readMenus() { return parseMenuSheet(sheet(SH.MENU)); }
// 讀兩種格式：一列一品項（分店/分類ID/分類/品名/價格/排序），或舊版每店一個直列區塊
function parseMenuSheet(s) {
  const nr = s.getLastRow(), nc = s.getLastColumn();
  const out = {};
  if (nr < 1 || nc < 1) return out;
  const v = s.getRange(1, 1, nr, nc).getValues();
  if (str(v[0][0]) === '分店' && str(v[0][1]) === '分類ID') {
    v.slice(1).map((x, i) => [x, i]).sort((a, b) => (Number(a[0][5]) || 0) - (Number(b[0][5]) || 0) || a[1] - b[1]).forEach(([x]) => {
      const br = str(x[0]); if (!br) return;
      const menu = out[br] || (out[br] = CATS.map(([id, name]) => ({ id, name, items: [] })));
      const c = menu.find(c => c.id === str(x[1])); if (!c) return;
      if (str(x[2])) c.name = str(x[2]);
      if (!str(x[3]).trim()) return;                 // 空分類（只記分類名稱）
      const p = x[4] === '' || x[4] == null ? null : Number(x[4]);
      c.items.push([str(x[3]), Number.isFinite(p) ? p : null]);
    });
    return out;
  }
  for (let c = 0; c < nc; c += 3) {
    const br = str(v[0][c]).trim(); if (!br) continue;
    const menu = CATS.map(([id, name]) => ({ id, name, items: [] }));
    let k = 0, seen = false;
    for (let r = 2; r < nr; r++) {
      const t = str(v[r][c]).trim(); if (!t) continue;
      const sec = t.match(/^【(.*)】$/);
      if (sec) { if (seen) k = Math.min(k + 1, menu.length - 1); seen = true; if (sec[1]) menu[k].name = sec[1]; continue; }
      seen = true;
      const pv = v[r][c + 1], p = pv === '' || pv == null ? null : Number(pv);
      menu[k].items.push([t, Number.isFinite(p) ? p : null]);
    }
    out[br] = menu;
  }
  return out;
}
function readMenu(branch) { return readMenus()[branch] || null; }
function writeMenus(all) {
  const s = sheet(SH.MENU), m = colorMap(), W = HEAD[SH.MENU].length;
  const order = branchTable().map(b => b.name).filter(n => all[n]).concat(Object.keys(all).filter(n => !(n in m)));
  const data = [];
  order.forEach(n => {
    let k = 0;
    (all[n] || []).forEach(cat => {
      const items = cat.items || [];
      if (!items.length) data.push([n, cat.id, cat.name, '', '', ++k]);
      items.forEach(([nm, p]) => data.push([n, cat.id, cat.name, nm, p == null ? '' : p, ++k]));
    });
  });
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, W).clearContent();
  if (!data.length) return;
  ensureRows(s, data.length + 1);
  s.getRange(2, 1, data.length, W).setValues(data);
}

/* ========== 打烊結算（每 5 分鐘檢查一次） ========== */
function tick() {
  const now = new Date();
  branchTable().forEach(b => {
    if (!b.close) return;
    const due = new Date(new Date(fmt(now, 'yyyy-MM-dd') + 'T' + b.close + ':00+08:00').getTime() + SETTLE_DELAY_MIN * 60000);
    if (now < due) return;
    if (b.lastSettle && b.lastSettle.getTime() >= due.getTime() - 60000) return;
    try { settle(b.name, due); } catch (err) { logError('結算:' + b.name, err); }
  });
}

function settle(name, due) {
  // 1. 先換場次，之後送進來的單算新的一天
  const snap = withLock(() => {
    const b = findBranch(name);
    if (!b) return null;
    if (b.lastSettle && b.lastSettle.getTime() >= due.getTime() - 60000) return null;
    const s = sheet(SH.BRANCH);
    s.getRange(b.row, 3, 1, 3).setValues([[b.session + 1, 0, new Date()]]);
    return b;
  });
  if (!snap) return;

  // 2. 彙總這一場
  const a = aggregate(name, snap.session);
  if (!a) return;                                  // 沒有訂單：不推送、不寫統計
  const { count, srcs, bizDate, qty, extra, revenue } = a;

  // 3. 寫入每日統計（同一天同分店已存在就覆蓋；外送單不算單數）
  writeDaily(bizDate, name, count, revenue, qty);

  // 4. 明日叫貨建議
  const sug = suggest(name, bizDate);

  // 5. 推送 Telegram（分店設定可關通知；報表內容：基本＝單數營業額，詳細＝加品項和叫貨建議）
  if (snap.notify) sendTelegram(reportText(name, bizDate, count, revenue, extra, qty, sug, null, snap.detail, srcs));
}

function aggregate(name, session) {
  const os = rows(SH.ORDER).filter(r => str(r[1]) === name && Number(r[2]) === session)
    .map(r => { try { return JSON.parse(r[O_JSON]); } catch (e) { return null; } }).filter(o => o && !o.void);   // 作廢的單不算
  if (!os.length) return null;
  const bizDate = os.map(o => o.date).filter(Boolean).sort()[0] || fmt(new Date(), 'yyyy-MM-dd');
  const qty = {}, extra = new Set(), srcs = {};
  let revenue = 0, count = 0;
  os.forEach(o => {
    if (o.src) srcs[o.src] = (srcs[o.src] || 0) + 1;
    count++; revenue += Number(o.total) || 0;
    (o.items || []).forEach(([n, q]) => { qty[n] = (qty[n] || 0) + (Number(q) || 0); });
    (o.extra || []).forEach(n => extra.add(n));
  });
  return { os, count, srcs, bizDate, qty, extra, revenue };
}

// 品項依菜單順序排列，回傳 [[分類, 品項], ...]；菜單裡沒有的品項放「其他」
function orderedItems(branch, names, menuOverride) {
  const menu = menuOverride || readMenu(branch) || [], out = [], seen = new Set();
  menu.forEach(c => (c.items || []).forEach(([n]) => { if (names.includes(n) && !seen.has(n)) { seen.add(n); out.push([c.name, n]); } }));
  names.filter(n => !seen.has(n)).sort().forEach(n => out.push(['其他', n]));
  return out;
}
function writeDaily(date, branch, orders, revenue, qty) {
  const wd = WD[new Date(date + 'T12:00:00+08:00').getDay()];
  const colors = colorMap();
  // 每日統計：一天一店一列（同一天同分店已存在就覆蓋）
  const s = sheet(SH.DAILY);
  const row = [date, wd, branch, orders, revenue];
  const idx = rows(SH.DAILY).findIndex(r => str(r[0]) === date && str(r[2]) === branch);
  const at = idx >= 0 ? idx + 2 : s.getLastRow() + 1;
  ensureRows(s, at);
  s.getRange(at, 1, 1, 1).setNumberFormat('@');
  s.getRange(at, 1, 1, row.length).setValues([row]);
  paintRows(s, at, [row], 2, row.length, colors);
  // 每日品項：一個品項一列（先刪掉這天這店的舊資料再寫）
  const t = sheet(SH.DITEM), old = rows(SH.DITEM);
  const del = [];
  old.forEach((r, i) => { if (str(r[0]) === date && str(r[2]) === branch) del.push(i + 2); });
  for (let i = del.length - 1; i >= 0;) {            // 由下往上，連續的列一次刪
    let j = i; while (j > 0 && del[j - 1] === del[j] - 1) j--;
    t.deleteRows(del[j], del[i] - del[j] + 1); i = j - 1;
  }
  const items = orderedItems(branch, Object.keys(qty).filter(n => qty[n] > 0))
    .map(([c, n]) => [date, wd, branch, c, n, qty[n]]);
  if (!items.length) return;
  const at2 = t.getLastRow() + 1;
  ensureRows(t, at2 + items.length);
  t.getRange(at2, 1, items.length, 1).setNumberFormat('@');
  t.getRange(at2, 1, items.length, items[0].length).setValues(items);
  paintRows(t, at2, items, 2, items[0].length, colors);
}

function suggest(branch, bizDate) {
  const next = new Date(new Date(bizDate + 'T12:00:00+08:00').getTime() + 86400000);
  const wdIdx = next.getDay();
  const dates = rows(SH.DAILY).filter(r => str(r[2]) === branch && str(r[1]) === WD[wdIdx])
    .map(r => str(r[0])).sort().reverse().slice(0, WEEKS);
  const set = new Set(dates), sum = {};
  if (dates.length) rows(SH.DITEM).forEach(r => { if (str(r[2]) === branch && set.has(str(r[0]))) sum[str(r[4])] = (sum[str(r[4])] || 0) + (Number(r[5]) || 0); });
  const items = Object.keys(sum).filter(n => sum[n] > 0).map(n => [n, Math.ceil(sum[n] / dates.length)]);
  items.sort((a, b) => b[1] - a[1]);
  const note = dates.length >= 2 ? `最近 ${dates.length} 個星期${WD[wdIdx]}的平均，無條件進位`
    : dates.length === 1 ? '只有 1 週資料，僅供參考' : '還沒有同星期的資料';
  return { weekday: '星期' + WD[wdIdx], items, note };
}

/* ========== Telegram 結算報表（文字） ========== */
function reportText(name, bizDate, count, revenue, extra, qty, sug, menu, detail, srcs) {
  const wd = WD[new Date(bizDate + 'T12:00:00+08:00').getDay()];
  const sm = {}; sug.items.forEach(([n, v]) => { sm[n] = v; });
  const dn = srcs && srcs[DELIV] || 0;
  const L = [`【1988東山鴨頭 ${name}】${bizDate}（${wd}）結算`, `單數：${count}${dn ? `（含外送 ${dn} 單）` : ''}　營業額：$${revenue.toLocaleString()}`];
  if (extra && extra.size) L.push(`另計品項（不含在營業額）：${[...extra].join('、')}`);
  if (detail === false) return L.join('\n');
  L.push('', `品項：今日份數｜明日（${sug.weekday}）過去平均`, `（${sug.note}）`);
  const names = [...new Set(Object.keys(qty).filter(n => qty[n] > 0).concat(Object.keys(sm)))];
  let cat = null;
  orderedItems(name, names, menu).forEach(([c, n]) => {
    if (c !== cat) { L.push('', `▍${c}`); cat = c; }
    L.push(`${n}：${qty[n] || 0}｜${sm[n] == null ? '-' : sm[n]}`);
  });
  if (!names.length) L.push('', '今日沒有品項資料');
  return L.join('\n');
}

/* ========== Telegram ========== */
function sendTelegram(text, photo) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('TELEGRAM_TOKEN'), chat = p.getProperty('TELEGRAM_CHAT_ID');
  if (!token || !chat) { logError('Telegram', '尚未設定 TELEGRAM_TOKEN 或 TELEGRAM_CHAT_ID'); return; }
  const base = 'https://api.telegram.org/bot' + token + '/';
  const call = (method, payload) => {
    for (let i = 0; i < 3; i++) {
      try {
        const r = UrlFetchApp.fetch(base + method, { method: 'post', payload, muteHttpExceptions: true });
        if (r.getResponseCode() === 200) return true;
        logError('Telegram:' + method, r.getResponseCode() + ' ' + r.getContentText().slice(0, 300));
      } catch (e) { logError('Telegram:' + method, e); }
      Utilities.sleep(3000);
    }
    return false;
  };
  if (photo) call('sendPhoto', { chat_id: chat, photo });
  for (let i = 0; i < text.length; i += 3800) call('sendMessage', { chat_id: chat, text: text.slice(i, i + 3800) });
}

/* ========== Telegram 機器人按鈕：今日販賣／庫存剩餘／明日平均／收起（只回 TELEGRAM_CHAT_ID） ========== */
const TG_MENU = '1988東山鴨頭｜按下面的按鍵查看';
// 輸入框下方的大按鍵（兩欄）；左下「選單」放同樣的指令
const TG_BTN = [['📊 今日販賣', 'sale'], ['📦 庫存剩餘', 'stock'], ['📅 明日平均', 'avg'], ['⌨️ 收起選單', 'hide']];
const TG_CMDS = [['menu', '顯示按鍵'], ['sale', '今日販賣'], ['stock', '庫存剩餘'], ['avg', '明日平均']];
const tgKeyboard = () => JSON.stringify({ keyboard: [[TG_BTN[0][0], TG_BTN[1][0]], [TG_BTN[2][0], TG_BTN[3][0]]].map(r => r.map(text => ({ text }))), resize_keyboard: true, is_persistent: true });
function tgApi(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) return null;
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, { method: 'post', payload, muteHttpExceptions: true });
  let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
  if (!j.ok && !/not modified/.test(j.description || '')) logError('Telegram:' + method, r.getResponseCode() + ' ' + r.getContentText().slice(0, 300));
  return j;
}
// 按鍵文字或指令 → 動作
function tgAction(text) {
  const t = String(text || '').trim();
  const b = TG_BTN.find(([label]) => t === label || t === label.replace(/^\S+\s/, ''));
  if (b) return b[1];
  const m = t.match(/^\/(\w+)/);
  if (m) { const c = m[1].toLowerCase(); return c === 'start' || c === 'menu' ? 'menu' : ['sale', 'stock', 'avg', 'hide'].includes(c) ? c : 'menu'; }
  return 'menu';
}
function tgReply(chat, act) {
  if (act === 'hide') return tgApi('sendMessage', { chat_id: chat, text: '已收起。要再叫出來：按左下「選單」→ /menu，或打 /menu', reply_markup: JSON.stringify({ remove_keyboard: true }) });
  const text = act === 'sale' ? botSaleText() : act === 'stock' ? botStockText() : act === 'avg' ? botAvgText() : TG_MENU;
  tgApi('sendMessage', { chat_id: chat, text: text.slice(0, 4000), reply_markup: tgKeyboard() });
}
function tgUpdate(u) {
  try {
    const cache = CacheService.getScriptCache(), key = 'tg' + u.update_id;
    if (cache.get(key)) return HtmlService.createHtmlOutput('ok');   // Telegram 重送的同一則：不重複處理
    cache.put(key, '1', 21600);
    const me = String(PropertiesService.getScriptProperties().getProperty('TELEGRAM_CHAT_ID') || '');
    const cq = u.callback_query;
    if (cq) {                                          // 舊版訊息下方的按鈕：照樣回答，並把舊按鈕拿掉
      const chat = cq.message && cq.message.chat ? String(cq.message.chat.id) : '';
      tgApi('answerCallbackQuery', { callback_query_id: cq.id });
      if (!me || chat !== me) return HtmlService.createHtmlOutput('ok');
      tgApi('editMessageReplyMarkup', { chat_id: chat, message_id: cq.message.message_id, reply_markup: JSON.stringify({ inline_keyboard: [] }) });
      tgReply(chat, ['sale', 'stock', 'avg'].includes(cq.data) ? cq.data : 'menu');
    } else if (u.message && u.message.chat && me && String(u.message.chat.id) === me) {
      tgReply(me, tgAction(u.message.text));
    }
  } catch (err) { logError('Telegram 按鈕', err); }
  return HtmlService.createHtmlOutput('ok');
}
// 在編輯器執行一次：設定左下「選單」的指令，並送出新按鍵
function tgMenuSetup() {
  Logger.log(JSON.stringify(tgApi('setMyCommands', { commands: JSON.stringify(TG_CMDS.map(([command, description]) => ({ command, description }))) })));
  tgReply(PropertiesService.getScriptProperties().getProperty('TELEGRAM_CHAT_ID'), 'menu');
}
const nowStamp = () => fmt(new Date(), 'MM/dd HH:mm');
// 今日販賣：每間店目前這一場（還沒結算的）訂單
function botSaleText() {
  const L = [`【今日販賣】${nowStamp()}`];
  branchTable().forEach(b => {
    const a = aggregate(b.name, b.session);
    L.push('', `▍${b.name}`);
    if (!a) { L.push('這一場還沒有訂單（打烊結算後會從 0 重新算）'); return; }
    const dn = a.srcs[DELIV] || 0;
    L.push(`單數：${a.count}${dn ? `（含外送 ${dn} 單）` : ''}　營業額：$${a.revenue.toLocaleString()}`);
    orderedItems(b.name, Object.keys(a.qty).filter(n => a.qty[n] > 0)).forEach(([, n]) => L.push(`${n}：${a.qty[n]}`));
  });
  return L.join('\n');
}
// 明日平均：明天星期幾的過去平均（同每日回報）
function botAvgText() {
  const today = fmt(new Date(), 'yyyy-MM-dd'), L = [];
  branchTable().forEach(b => {
    const sug = suggest(b.name, today), sm = {};
    sug.items.forEach(([n, v]) => { sm[n] = v; });
    if (!L.length) L.push(`【明日（${sug.weekday}）過去平均】`);
    L.push('', `▍${b.name}`, `（${sug.note}）`);
    orderedItems(b.name, Object.keys(sm)).forEach(([, n]) => L.push(`${n}：${sm[n]}`));
  });
  return L.join('\n') || '還沒有分店資料';
}
// 份 → 包（往下取到 0.5 包）；還有剩但不到半包寫「不到 0.5 包」，負數標 ⚠
function packText(left, per) {
  if (left < 0) return '0 包 ⚠';
  const p = Math.floor(left / per * 2) / 2;
  return p > 0 ? `${p} 包` : left > 0 ? '不到 0.5 包' : '0 包';
}
const tsOf = v => v instanceof Date ? v.getTime() : Date.parse(String(v || '').replace(' ', 'T') + '+08:00') || 0;
// 庫存剩餘＝最近一次盤點＋之後到的貨－盤點上傳後賣掉的份數
function stockLeft(branch, nowMs) {
  const st = rows(SH.STOCK).filter(r => str(r[1]) === branch);
  const counts = st.filter(r => str(r[2]) === STYPE.count);
  if (!counts.length) return null;
  const cDate = counts.map(r => str(r[0])).sort().pop();
  const base = {}, inc = {}, sold = {};
  let cTime = 0;
  counts.filter(r => str(r[0]) === cDate).forEach(r => {
    const n = str(r[4]); base[n] = (base[n] || 0) + (Number(r[7]) || 0); cTime = Math.max(cTime, tsOf(r[8]));
  });
  const today = fmt(new Date(nowMs), 'yyyy-MM-dd');
  st.filter(r => str(r[2]) === STYPE.order).forEach(r => {
    const arrive = fmt(new Date(new Date(str(r[0]) + 'T12:00:00+08:00').getTime() + DELIVERY_LAG_DAYS * 86400000), 'yyyy-MM-dd');
    if (arrive > cDate && arrive <= today) { const n = str(r[4]); inc[n] = (inc[n] || 0) + (Number(r[7]) || 0); }
  });
  rows(SH.ORDER).forEach(r => {
    if (str(r[1]) !== branch) return;
    let o; try { o = JSON.parse(r[O_JSON]); } catch (e) { return; }
    if (!o || o.void || (Number(o.ts) || tsOf(r[O_UP])) <= cTime) return;
    (o.items || []).forEach(([n, q]) => { n = SALE_ALIAS[n] || n; sold[n] = (sold[n] || 0) + (Number(q) || 0); });
  });
  const lists = readStockLists(), names = [], seen = new Set(), per = {}, veg = new Set();
  const push = n => { if (!seen.has(n)) { seen.add(n); names.push(n); } };
  if (lists) ['order', 'count'].forEach(k => lists[k].forEach(c => c.items.forEach(x => {   // 每包份數以盤點清單為準
    per[x.n] = x.per; if (c.id === 'veg') veg.add(x.n);
  })));
  (readMenu(branch) || []).forEach(c => { if (c.id === 'veg') c.items.forEach(([n]) => veg.add(SALE_ALIAS[n] || n)); });
  if (lists) lists.count.forEach(c => c.items.forEach(x => push(x.n)));
  Object.keys(base).concat(Object.keys(inc)).forEach(push);
  const items = names.map(n => ({ n, per: per[n] || 10, veg: veg.has(n), base: base[n] || 0, inc: inc[n] || 0, sold: sold[n] || 0, left: (base[n] || 0) + (inc[n] || 0) - (sold[n] || 0) }));
  const unknown = Object.keys(sold).filter(n => !seen.has(n) && !veg.has(n) && sold[n] > 0).map(n => [n, sold[n]]);
  return { cDate, cTime, items, unknown };
}
function botStockText() {
  const L = [`【庫存剩餘】${nowStamp()}`, `（最近一次盤點＋${DELIVERY_LAG_DAYS ? `叫貨隔 ${DELIVERY_LAG_DAYS} 天到` : '叫貨當天到'}－賣出；以 0.5 包往下取，看個大概）`];
  branchTable().forEach(b => {
    const s = stockLeft(b.name, Date.now());
    L.push('', `▍${b.name}`);
    if (!s) { L.push('還沒有盤點紀錄，無法計算'); return; }
    L.push(`盤點：${s.cDate}（${fmt(new Date(s.cTime), 'MM/dd HH:mm')} 上傳）`);
    s.items.forEach(x => {
      if (x.veg || (!x.base && !x.inc && !x.sold)) return;   // 蔬菜不顯示庫存
      L.push(`${x.n}：${packText(x.left, x.per)}`);
    });
    if (s.items.some(x => !x.veg && x.left < 0)) L.push('⚠ 帳上是負的＝可能漏記叫貨或盤點');
    if (s.unknown.length) L.push(`無法計算（盤點清單沒有）：${s.unknown.map(([n, q]) => `${n} 賣${q}`).join('、')}`);
  });
  return L.join('\n');
}
// 在編輯器執行一次：把機器人接到這個網頁應用程式（之後 findChatId 要先 tgWebhookOff）
// 網址先貼到指令碼屬性 WEB_APP_URL（部署作業的 /exec 網址）；有多個部署時 getUrl() 可能指到別的部署
function tgWebhookOn() {
  const url = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || ScriptApp.getService().getUrl();
  if (!/\/exec$/.test(url || '')) { Logger.log('找不到 /exec 網址：' + url); return; }
  Logger.log(JSON.stringify(tgApi('setWebhook', { url, drop_pending_updates: true, allowed_updates: JSON.stringify(['message', 'callback_query']) })));
  tgMenuSetup();
}
function tgWebhookOff() { Logger.log(JSON.stringify(tgApi('deleteWebhook', {}))); }
function tgWebhookInfo() {
  const r = tgApi('getWebhookInfo', {}) || {}, x = r.result || {};
  Logger.log(JSON.stringify({ set: !!x.url, pending: x.pending_update_count, last_error: x.last_error_message || '', last_error_at: x.last_error_date ? new Date(x.last_error_date * 1000) : '' }));
}

/* ========== 每天凌晨整理：刪 3 個月前的逐筆訂單、重算每月統計 ========== */
function cleanup() {
  try {
    withLock(() => {
      const s = sheet(SH.ORDER), data = rows(SH.ORDER);
      const cut = fmt(new Date(Date.now() - KEEP_DAYS * 86400000), 'yyyy-MM-dd');
      let n = 0;
      while (n < data.length && str(data[n][O_UP]).slice(0, 10) < cut) n++;
      if (n) s.deleteRows(2, n);
    });
    rebuildMonthly();
  } catch (err) { logError('整理', err); }
}

function rebuildMonthly() {
  const agg = {}, iq = {}, colors = colorMap();
  rows(SH.DAILY).forEach(r => {
    const k = str(r[0]).slice(0, 7) + '|' + str(r[2]);
    const a = agg[k] || (agg[k] = { days: 0, orders: 0, rev: 0 });
    a.days++; a.orders += Number(r[3]) || 0; a.rev += Number(r[4]) || 0;
  });
  rows(SH.DITEM).forEach(r => {
    const k = str(r[0]).slice(0, 7) + '|' + str(r[2]) + '|' + str(r[3]) + '|' + str(r[4]);
    iq[k] = (iq[k] || 0) + (Number(r[5]) || 0);
  });
  const body = Object.keys(agg).sort().map(k => { const [mon, br] = k.split('|'), a = agg[k]; return [mon, br, a.days, a.orders, a.rev]; });
  const ib = Object.keys(iq).map(k => k.split('|').concat([iq[k]]))
    .sort((a, b) => a[0].localeCompare(b[0]) || a[1].localeCompare(b[1]) || b[4] - a[4]);
  [[SH.MONTHLY, body], [SH.MITEM, ib]].forEach(([n, data]) => {
    const m = sheet(n), w = HEAD[n].length;
    if (m.getLastRow() > 1) { const rg = m.getRange(2, 1, m.getLastRow() - 1, w); rg.clearContent(); rg.setBackground(null); }
    if (!data.length) return;
    ensureRows(m, data.length + 1);
    m.getRange(2, 1, data.length, 1).setNumberFormat('@');
    m.getRange(2, 1, data.length, w).setValues(data);
    paintRows(m, 2, data, 1, w, colors);
  });
}

/* ========== 顯示分頁：B1 下拉選分店 ========== */
const Q = n => "'" + n + "'!";
// 每個顯示分頁：標題、欄寬、可否選「全部分店」、公式（A4）
function viewSpec() {
  const O = Q(SH.ORDER), D = Q(SH.DAILY), I = Q(SH.DITEM), M = Q(SH.MONTHLY), MI = Q(SH.MITEM), MN = Q(SH.MENU), S = Q(SH.STOCK);
  const stock = (type, empty) => `=IFERROR(CHOOSECOLS(SORT(FILTER({${S}A2:A,${S}D2:H,ROW(${S}A2:A)},${S}B2:B=$B$1,${S}C2:C="${type}"),1,FALSE,7,TRUE),1,2,3,4,5,6),"${empty}")`;
  const one = '$B$1', isAll = '$B$1="' + ALL + '"';
  return [
    { name: VIEW.ORDER, all: false, head: ['日期', '時間', '號碼', '來源', '品項', '總計', '另計', '狀態'], widths: [95, 75, 50, 70, 320, 70, 140, 70], num: { F: '#,##0' },
      f: `=IFERROR(CHOOSECOLS(SORT(FILTER({${O}D2:I,${O}L2:M,ROW(${O}D2:D)},${O}B2:B=${one}),1,FALSE,9,FALSE),1,2,3,7,4,5,6,8),"（這間店還沒有訂單）")` },
    { name: VIEW.DAILY, all: true, head: ['營業日', '星期', '單數', '營業額'], widths: [95, 45, 60, 90], num: { D: '#,##0' },
      f: `=IFERROR(IF(${isAll},QUERY(${D}A2:E,"select A,B,sum(D),sum(E) where A <> '' group by A,B order by A desc label sum(D) '',sum(E) ''",0),SORT(FILTER({${D}A2:B,${D}D2:E},${D}C2:C=${one}),1,FALSE)),"（還沒有資料）")` },
    { name: VIEW.DITEM, all: true, head: ['營業日', '星期', '分類', '品項', '份數'], widths: [95, 45, 110, 140, 60], num: {},
      f: `=IFERROR(IF(${isAll},QUERY(${I}A2:F,"select A,B,D,E,sum(F) where A <> '' group by A,B,D,E order by A desc, sum(F) desc label sum(F) ''",0),CHOOSECOLS(SORT(FILTER({${I}A2:B,${I}D2:F,ROW(${I}A2:A)},${I}C2:C=${one}),1,FALSE,6,TRUE),1,2,3,4,5)),"（還沒有資料）")` },
    { name: VIEW.MONTHLY, all: true, head: ['月份', '營業天數', '單數', '營業額'], widths: [80, 80, 70, 100], num: { D: '#,##0' },
      f: `=IFERROR(IF(${isAll},QUERY(${M}A2:E,"select A,max(C),sum(D),sum(E) where A <> '' group by A order by A desc label max(C) '',sum(D) '',sum(E) ''",0),SORT(FILTER({${M}A2:A,${M}C2:E},${M}B2:B=${one}),1,FALSE)),"（還沒有資料）")` },
    { name: VIEW.MITEM, all: true, head: ['月份', '分類', '品項', '份數'], widths: [80, 110, 140, 70], num: {},
      f: `=IFERROR(IF(${isAll},QUERY(${MI}A2:E,"select A,C,D,sum(E) where A <> '' group by A,C,D order by A desc, sum(E) desc label sum(E) ''",0),CHOOSECOLS(SORT(FILTER({${MI}A2:A,${MI}C2:E,ROW(${MI}A2:A)},${MI}B2:B=${one}),1,FALSE,5,TRUE),1,2,3,4)),"（還沒有資料）")` },
    { name: VIEW.MENU, all: false, head: ['分類', '品名', '價格'], widths: [130, 150, 60], num: {}, note: '菜單請在手機 App「編輯」裡改，這頁只能看',
      f: `=IFERROR(FILTER(${MN}C2:E,${MN}A2:A=${one},${MN}D2:D<>""),"（這間店還沒有菜單）")` },
    { name: VIEW.SORDER, all: false, head: ['日期', '分類', '品項', '數量', '單位', '換算份數'], widths: [95, 110, 140, 60, 50, 80], num: {},
      note: '在點貨頁按「完成」或改數量後會自動上傳', f: stock('叫貨', '（這間店還沒有叫貨紀錄）') },
    { name: VIEW.SCOUNT, all: false, head: ['日期', '分類', '品項', '數量', '單位', '換算份數'], widths: [95, 110, 140, 60, 50, 80], num: {},
      note: '在點貨頁填數量後會自動上傳', f: stock('盤點', '（這間店還沒有盤點紀錄）') }
  ];
}
function chartFormulas() {
  const D = Q(SH.DAILY), I = Q(SH.DITEM);
  const cond = `&IF($B$1="${ALL}",""," and C = '"&$B$1&"'")&`;
  return {
    // 日期縮短成 12/18(五)，手機上才放得下
    rev: `=IFERROR(LET(q,QUERY(${D}A2:E,"select A,B,sum(E) where A >= '"&TEXT(TODAY()-29,"yyyy-mm-dd")&"'"${cond}" group by A,B order by A label sum(E) ''",0),` +
      `HSTACK(ARRAYFORMULA(TEXT(DATEVALUE(INDEX(q,,1)),"m/d")&"("&INDEX(q,,2)&")"),INDEX(q,,3))),"")`,
    item: `=IFERROR(QUERY(${I}A2:F,"select E,sum(F) where A >= '"&TEXT(TODAY()-6,"yyyy-mm-dd")&"'"${cond}" group by E order by sum(F) desc label sum(F) ''",0),"")`
  };
}
// 設 B1 下拉選單；目前選的店還在就保留，改名就跟著改，不在了就換第一個
function setPicker(s, all, rename) {
  const names = branchTable().map(b => b.name), list = (all ? [ALL] : []).concat(names);
  const c = s.getRange(1, 2);
  let cur = str(c.getValue()).trim();
  if (rename && rename[cur]) cur = rename[cur];
  if (!list.includes(cur)) cur = list[0] || '';
  c.clearDataValidations();
  if (list.length) c.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build());
  c.setValue(cur);
}
function buildViews() {
  viewSpec().forEach(v => {
    const s = sheet(v.name), keep = str(s.getRange(1, 2).getValue());
    s.clear(); s.getRange(1, 2).clearDataValidations();
    s.getRange(1, 1).setValue('分店').setFontWeight('bold');
    s.getRange(1, 2).setValue(keep).setFontWeight('bold').setBackground('#FFF2C2');
    s.getRange(1, 3).setValue('← 點這格選分店' + (v.note ? '　｜　' + v.note : '')).setFontColor('#888888');
    setPicker(s, v.all);
    s.getRange(3, 1, 1, v.head.length).setValues([v.head]).setFontWeight('bold').setBackground('#EEEEEE');
    s.getRange(4, 1).setFormula(v.f);
    s.setFrozenRows(3);
    v.widths.forEach((w, i) => s.setColumnWidth(i + 1, Math.max(w, i === 1 ? 120 : 0)));
    Object.keys(v.num).forEach(c => s.getRange(c + ':' + c).setNumberFormat(v.num[c]));
  });
  buildChartView();
}
// 圖表：近 30 天營業額（折線）、近 7 天品項份數（長條），跟著 B1 的分店變；手機看：每個品名和數字都顯示
function buildChartView() {
  const s = sheet(VIEW.CHART), keep = str(s.getRange(1, 2).getValue()), f = chartFormulas();
  s.getCharts().forEach(c => s.removeChart(c));
  s.clear(); s.getRange(1, 2).clearDataValidations();
  s.getRange(1, 1).setValue('分店').setFontWeight('bold');
  s.getRange(1, 2).setValue(keep).setFontWeight('bold').setBackground('#FFF2C2');
  s.getRange(1, 3).setValue('← 點這格選分店').setFontColor('#888888');
  setPicker(s, true);
  s.getRange(2, 1).setValue('近 30 天營業額').setFontWeight('bold');
  s.getRange(2, 4).setValue('近 7 天各品項份數').setFontWeight('bold');
  s.getRange(3, 1, 1, 2).setValues([['日期', '營業額']]).setFontWeight('bold');
  s.getRange(3, 4, 1, 2).setValues([['品項', '份數']]).setFontWeight('bold');
  s.getRange(4, 1).setFormula(f.rev);
  s.getRange(4, 4).setFormula(f.item);
  s.setFrozenRows(3);
  [95, 90, 24, 140, 60].forEach((w, i) => s.setColumnWidth(i + 1, Math.max(w, i === 1 ? 120 : 0)));
  const label = { dataLabel: 'value', dataLabelPlacement: 'outsideEnd' };
  s.insertChart(s.newChart().asLineChart().addRange(s.getRange(3, 1, 31, 2)).setNumHeaders(1).setPosition(3, 7, 0, 0)
    .setOption('title', '近 30 天營業額').setOption('legend', { position: 'none' }).setOption('pointSize', 6)
    .setOption('series', { 0: label }).setOption('hAxis', { slantedText: true, slantedTextAngle: 60, textStyle: { fontSize: 11 } })
    .setOption('width', 680).setOption('height', 380).build());
  s.insertChart(s.newChart().asBarChart().addRange(s.getRange(3, 4, 46, 2)).setNumHeaders(1).setPosition(24, 7, 0, 0)
    .setOption('title', '近 7 天各品項份數（由多到少）').setOption('legend', { position: 'none' })
    .setOption('series', { 0: label }).setOption('vAxis', { textStyle: { fontSize: 12 }, showTextEvery: 1 })
    .setOption('chartArea', { left: 110, top: 40, width: '70%', height: '92%' })
    .setOption('width', 680).setOption('height', 1100).build());
}
// 分店新增、改名、刪除後：更新各頁的下拉選單和分店設定的選單
function refreshViews(rename) {
  try {
    viewSpec().concat([{ name: VIEW.CHART, all: true }]).forEach(v => { const s = ss().getSheetByName(v.name); if (s) setPicker(s, v.all, rename); });
    branchOptions();
  } catch (err) { logError('更新下拉選單', err); }
}
// 分店設定：Telegram通知（是/否）、報表內容（基本/詳細）的下拉
function branchOptions() {
  const s = sheet(SH.BRANCH), n = Math.max(1, s.getMaxRows() - 1);
  s.getRange(2, 7, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['是', '否'], true).setAllowInvalid(false).build());
  s.getRange(2, 8, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['詳細', '基本'], true).setAllowInvalid(false).build());
}

/* ========== 設定與測試（在編輯器手動執行） ========== */
// 舊版分頁改成「資料_」隱藏分頁（只在資料分頁還不存在時做）
function renameOld() {
  [['ORDER'], ['DAILY'], ['DITEM'], ['MONTHLY'], ['MITEM']].forEach(([k]) => {
    const old = ss().getSheetByName(VIEW[k]);
    if (old && !ss().getSheetByName(SH[k]) && old.getLastRow() >= 1 && str(old.getRange(1, 1).getValue()) === HEAD[SH[k]][0]) old.setName(SH[k]);
  });
  const om = ss().getSheetByName(VIEW.MENU);
  if (om && !ss().getSheetByName(SH.MENU)) {
    const all = str(om.getRange(1, 1).getValue()) === '分店' && str(om.getRange(1, 2).getValue()) !== '分類ID' ? {} : parseMenuSheet(om);
    sheet(SH.MENU);
    if (Object.keys(all).length) writeMenus(all);
  }
}
// 舊版格式轉換：分店加底色和通知欄、刪不用的欄位、每日統計的品項欄搬到「資料_每日品項」
function migrate() {
  const b = sheet(SH.BRANCH);
  b.getRange(1, 1, 1, HEAD[SH.BRANCH].length).setValues([HEAD[SH.BRANCH]]).setFontWeight('bold');
  const bt = branchTable();
  bt.forEach(x => b.getRange(x.row, 6, 1, 3).setValues([[x.color, x.notify ? '是' : '否', x.detail ? '詳細' : '基本']]));
  // 刪掉不再記錄的欄位（辣度、胡椒、辣包、其他需求、金額調整、找零、收款）
  const dropCols = (n, names) => {
    const s = sheet(n), nc = s.getLastColumn(); if (!nc) return;
    const head = s.getRange(1, 1, 1, nc).getValues()[0].map(String);
    head.map((h, i) => names.includes(h) ? i + 1 : 0).filter(Boolean).reverse().forEach(c => s.deleteColumns(c, 1));
  };
  dropCols(SH.ORDER, ['辣度', '胡椒', '辣包', '其他需求', '金額調整', '找零', '收款']);
  sheet(SH.ORDER).getRange(1, 1, 1, HEAD[SH.ORDER].length).setValues([HEAD[SH.ORDER]]).setFontWeight('bold');
  dropCols(SH.DAILY, ['金額調整']);
  dropCols(SH.MONTHLY, ['金額調整']);
  const d = sheet(SH.DAILY), nc = d.getLastColumn(), W = HEAD[SH.DAILY].length;
  if (nc > W) {                          // 舊版：品項在每日統計的右邊，搬到「資料_每日品項」
    const head = d.getRange(1, 1, 1, nc).getValues()[0].map(String), data = rows(SH.DAILY);
    const t = sheet(SH.DITEM), add = [];
    data.forEach(r => orderedItems(str(r[2]), head.slice(W).filter((h, i) => Number(r[W + i]) > 0))
      .forEach(([c, n]) => add.push([str(r[0]), str(r[1]), str(r[2]), c, n, Number(r[head.indexOf(n)])])));
    if (add.length) { const at = t.getLastRow() + 1; ensureRows(t, at + add.length); t.getRange(at, 1, add.length, 6).setValues(add); }
    d.deleteColumns(W + 1, nc - W);
  }
  repaintAll();
}
// 版面：標題列固定、文字格式、分頁順序、資料分頁隱藏
function formatSheets() {
  const fmtCols = (n, spec) => { const s = sheet(n); Object.keys(spec).forEach(c => s.getRange(c + ':' + c).setNumberFormat(spec[c])); };
  Object.values(SH).forEach(n => {
    const s = sheet(n); s.setFrozenRows(1); s.getRange(1, 1, 1, HEAD[n].length).setFontWeight('bold');
  });
  fmtCols(SH.BRANCH, { A: '@', B: '@' });
  fmtCols(SH.ORDER, { D: '@', E: '@', J: '@' });
  fmtCols(SH.DAILY, { A: '@' });
  fmtCols(SH.DITEM, { A: '@' });
  fmtCols(SH.MONTHLY, { A: '@' });
  fmtCols(SH.MITEM, { A: '@' });
  fmtCols(SH.STOCK, { A: '@', I: '@' });
  [110, 80, 70, 100, 150, 80, 100, 80].forEach((w, i) => sheet(SH.BRANCH).setColumnWidth(i + 1, w));
  branchOptions();
  const data = [SH.MENU, SH.ORDER, SH.DAILY, SH.DITEM, SH.MONTHLY, SH.MITEM, SH.SITEM, SH.STOCK];
  [SH.BRANCH, VIEW.ORDER, VIEW.DAILY, VIEW.DITEM, VIEW.MONTHLY, VIEW.MITEM, VIEW.MENU, VIEW.CHART, VIEW.SORDER, VIEW.SCOUNT, SH.ERROR].concat(data)
    .forEach((n, i) => { ss().setActiveSheet(sheet(n)); ss().moveActiveSheet(i + 1); });
  ss().setActiveSheet(sheet(SH.BRANCH));
  data.forEach(n => sheet(n).hideSheet());
}
function setup() {
  renameOld();
  Object.values(SH).forEach(sheet);
  migrate();
  buildViews();
  formatSheets();
  const first = ss().getSheetByName('工作表1') || ss().getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss().getSheets().length > 1) ss().deleteSheet(first);
  ScriptApp.getProjectTriggers().forEach(t => { if (['tick', 'cleanup'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('cleanup').timeBased().atHour(4).everyDays(1).inTimezone(TZ).create();
  Logger.log('完成：已建立工作表與排程（每 5 分鐘檢查打烊、每天凌晨 4 點整理）');
}

function findChatId() {   // 先在 Telegram 對機器人說一句話，再執行這個函式（設了按鈕 webhook 後要先執行 tgWebhookOff）
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) { Logger.log('請先在指令碼屬性設定 TELEGRAM_TOKEN'); return; }
  const r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getUpdates').getContentText());
  const ids = {};
  (r.result || []).forEach(u => { const c = (u.message || u.channel_post || {}).chat; if (c) ids[c.id] = c.title || c.first_name || c.username || ''; });
  Logger.log(Object.keys(ids).length ? JSON.stringify(ids) : '沒找到：請先在 Telegram 對機器人傳一句話再執行');
}

function testTelegram() {
  const today = fmt(new Date(), 'yyyy-MM-dd');
  const sug = { weekday: '星期' + WD[(new Date(today + 'T12:00:00+08:00').getDay() + 1) % 7], note: '這是範例資料',
    items: [['鴨頭', 35], ['鴨翅', 22], ['米血', 18], ['玉米', 9]] };
  const menu = [{ name: '鴨類・內臟', items: [['鴨頭'], ['鴨翅']] }, { name: '豆製品・火鍋料', items: [['米血'], ['貢丸']] }, { name: '蔬菜', items: [['玉米']] }];
  sendTelegram('（測試訊息，以下為範例格式）\n' + reportText('範例分店', today, 48, 6820, new Set(),
    { '鴨頭': 32, '鴨翅': 20, '米血': 15, '玉米': 7, '貢丸': 4 }, sug, menu));
  Logger.log('已送出，請看 Telegram；沒收到就看「錯誤紀錄」分頁');
}

function settleNow() {   // 手動立刻結算所有分店（測試用）
  branchTable().forEach(b => { try { settle(b.name, new Date()); } catch (e) { logError('手動結算', e); } });
}
