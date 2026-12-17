/**
 * 1988東山鴨頭 點餐系統・雲端後台（Google Apps Script）
 * 功能：接收訂單寫入試算表、各分店菜單與打烊時間、打烊後 30 分鐘結算並推送 Telegram、逐筆訂單保留 3 個月
 *
 * 第一次使用：
 *  1. 專案設定 → 指令碼屬性：新增 TELEGRAM_TOKEN、TELEGRAM_CHAT_ID
 *  2. 上方選單選函式 setup → 執行（會要求授權）
 *  3. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」→ 複製網址貼到點餐 App「編輯 → 雲端網址」
 */

const TZ = 'Asia/Taipei';
const KEEP_DAYS = 90;          // 逐筆訂單保留天數
const SETTLE_DELAY_MIN = 30;   // 打烊後幾分鐘結算
const SAFETY = 1.1;            // 叫貨建議安全係數
const WEEKS = 4;               // 叫貨建議參考最近幾週

const SH = {
  BRANCH: '分店設定', MENU: '菜單', ORDER: '訂單', DAILY: '每日統計', DITEM: '每日品項',
  MONTHLY: '每月統計', MITEM: '每月品項', CHART: '圖表', ERROR: '錯誤紀錄'
};
const HEAD = {
  [SH.BRANCH]: ['分店', '打烊時間', '目前場次', '本場最後一號', '上次結算', '底色'],
  [SH.ORDER]: ['訂單ID', '分店', '場次', '日期', '時間', '號碼', '品項', '辣度', '胡椒', '辣包', '其他需求',
               '金額調整', '總計', '收款', '找零', '另計', '上傳時間', '資料'],
  [SH.DAILY]: ['營業日', '星期', '分店', '單數', '營業額', '金額調整'],
  [SH.DITEM]: ['營業日', '星期', '分店', '分類', '品項', '份數'],
  [SH.MONTHLY]: ['月份', '分店', '營業天數', '單數', '營業額', '金額調整'],
  [SH.MITEM]: ['月份', '分店', '分類', '品項', '份數'],
  [SH.ERROR]: ['時間', '動作', '訊息']
};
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
    color: /^#[0-9a-f]{6}$/i.test(str(r[5]).trim()) ? str(r[5]).trim() : PALETTE[i % PALETTE.length]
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
    s.appendRow([name, '', 1, 0, '', color]);
    s.getRange(s.getLastRow(), 1, 1, HEAD[SH.BRANCH].length).setBackground(color);
    b = findBranch(name);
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
  [[SH.BRANCH, 0], [SH.ORDER, 1], [SH.DAILY, 2], [SH.DITEM, 2], [SH.MONTHLY, 1], [SH.MITEM, 1]].forEach(([n, c]) => {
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
    const fn = API[req.action];
    if (!fn) return out({ ok: false, error: '未知的動作：' + req.action });
    return out(Object.assign({ ok: true }, withLock(() => fn(req))));
  } catch (err) {
    logError('api:' + (req.action || '?'), err);
    return out({ ok: false, error: String(err.message || err) });
  }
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
      const ids = new Set(n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : []);
      const add = [], now = new Date(), touched = {}, late = {};
      list.forEach(o => {
        if (!o || !o.uid || !o.branch) return;
        accepted.push(o.uid);
        if (ids.has(String(o.uid))) return;          // 重送的單：只回報收到，不重複寫入
        ids.add(String(o.uid));
        const b = touched[o.branch] || (touched[o.branch] = ensureBranch(o.branch));
        const no = Number(o.no) || 0;
        // 結算前就成立、結算後才傳上來的單（例如打烊時斷網）：歸回原本那一天，並補正統計
        let sess = b.session;
        if (b.lastSettle && o.ts && o.ts < b.lastSettle.getTime() && Number(o.session) > 0 && Number(o.session) < b.session) {
          sess = Number(o.session);
          (late[o.branch] = late[o.branch] || {})[sess] = ((late[o.branch] || {})[sess] || 0) + 1;
        } else b.lastNo = Math.max(b.lastNo, no);
        const items = (o.items || []).map(([nm, q]) => nm + '×' + q).join('、');
        add.push([String(o.uid), o.branch, sess, o.date || fmt(now, 'yyyy-MM-dd'), o.time || '', no, items,
          o.spice || '', o.pepper || '', o.pack ? '是' : '', (o.reqs || []).join('、'),
          Number(o.adj) || 0, Number(o.total) || 0, o.paid == null ? '' : o.paid, o.change == null ? '' : o.change,
          (o.extra || []).join('、'), fmt(now, 'yyyy-MM-dd HH:mm:ss'), JSON.stringify(o)]);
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
            writeDaily(a.bizDate, br, a.os.length, a.revenue, a.adjSum, a.qty);
            sendTelegram(`【1988東山鴨頭 ${br}】${a.bizDate} 補登 ${late[br][se]} 筆結算後才上傳的訂單，統計已更新：單數 ${a.os.length}、營業額 $${a.revenue.toLocaleString()}`);
          }
        } catch (err) { logError('補登統計', err); }
      }));
    }
    const b = req.branch ? findBranch(req.branch) : null;
    return { accepted, session: b ? b.session : null, lastNo: b ? b.lastNo : 0 };
  },

  today(req) {
    const b = findBranch(req.branch);
    if (!b) return { orders: [], session: null, lastNo: 0 };
    const orders = rows(SH.ORDER).filter(r => str(r[1]) === b.name && Number(r[2]) === b.session)
      .map(r => { try { return JSON.parse(r[17]); } catch (e) { return null; } }).filter(Boolean);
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
      return [String(x.name).trim(), x.close || '', prev ? prev.session : 1, prev ? prev.lastNo : 0, prev && prev.lastSettle ? prev.lastSettle : '', color];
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
    return {};
  }
};

/* ========== 菜單：每間分店一個直列區塊（品名｜價格），區塊間空一欄 ========== */
// 區塊格式：第 1 列店名、第 2 列「品名｜價格」、之後是【分類】列和品項列
function readMenus() {
  const s = sheet(SH.MENU), nr = s.getLastRow(), nc = s.getLastColumn();
  const out = {};
  if (nr < 1 || nc < 1) return out;
  const v = s.getRange(1, 1, nr, nc).getValues();
  if (str(v[0][0]) === '分店' && str(v[0][1]) === '分類ID') {        // 舊版（一列一品項）格式，讀進來轉換
    v.slice(1).sort((a, b) => (Number(a[5]) || 0) - (Number(b[5]) || 0)).forEach(x => {
      const br = str(x[0]); if (!br) return;
      const menu = out[br] || (out[br] = CATS.map(([id, name]) => ({ id, name, items: [] })));
      const c = menu.find(c => c.id === str(x[1])); if (!c) return;
      if (str(x[2])) c.name = str(x[2]);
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
  const s = sheet(SH.MENU), m = colorMap();
  const order = branchTable().map(b => b.name).filter(n => all[n]).concat(Object.keys(all).filter(n => !(n in m)));
  s.clear();
  if (!order.length) return;
  const blocks = order.map(n => {
    const rowsB = [[n, ''], ['品名', '價格']], bold = [true, true];
    (all[n] || []).forEach(cat => {
      rowsB.push(['【' + cat.name + '】', '']); bold.push(true);
      (cat.items || []).forEach(([nm, p]) => { rowsB.push([nm, p == null ? '' : p]); bold.push(false); });
    });
    return { n, rowsB, bold };
  });
  const H = Math.max(...blocks.map(b => b.rowsB.length)), W = order.length * 3 - 1;
  const vals = [], bg = [], fw = [];
  for (let r = 0; r < H; r++) { vals.push(Array(W).fill('')); bg.push(Array(W).fill(null)); fw.push(Array(W).fill('normal')); }
  blocks.forEach((b, i) => {
    const c = i * 3, col = m[b.n] || PALETTE[i % PALETTE.length];
    for (let r = 0; r < H; r++) {
      bg[r][c] = bg[r][c + 1] = col;
      if (r < b.rowsB.length) { vals[r][c] = b.rowsB[r][0]; vals[r][c + 1] = b.rowsB[r][1]; if (b.bold[r]) fw[r][c] = fw[r][c + 1] = 'bold'; }
    }
  });
  ensureRows(s, H + 1);
  const rg = s.getRange(1, 1, H, W);
  rg.setValues(vals); rg.setBackgrounds(bg); rg.setFontWeights(fw);
  s.setFrozenRows(2);
  blocks.forEach((b, i) => { s.setColumnWidth(i * 3 + 1, 140); s.setColumnWidth(i * 3 + 2, 60); if (i < blocks.length - 1) s.setColumnWidth(i * 3 + 3, 24); });
}

/* ========== 打烊結算（每 10 分鐘檢查一次） ========== */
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
  const { os, bizDate, qty, extra, revenue, adjSum } = a;

  // 3. 寫入每日統計（同一天同分店已存在就覆蓋）
  writeDaily(bizDate, name, os.length, revenue, adjSum, qty);

  // 4. 明日叫貨建議
  const sug = suggest(name, bizDate);

  // 5. 推送 Telegram（文字清單：照菜單分類，今日份數和明日叫貨建議並列）
  sendTelegram(reportText(name, bizDate, os.length, revenue, adjSum, extra, qty, sug));

  refreshCharts();
}

function aggregate(name, session) {
  const os = rows(SH.ORDER).filter(r => str(r[1]) === name && Number(r[2]) === session)
    .map(r => { try { return JSON.parse(r[17]); } catch (e) { return null; } }).filter(Boolean);
  if (!os.length) return null;
  const bizDate = os.map(o => o.date).filter(Boolean).sort()[0] || fmt(new Date(), 'yyyy-MM-dd');
  const qty = {}, extra = new Set();
  let revenue = 0, adjSum = 0;
  os.forEach(o => {
    revenue += Number(o.total) || 0; adjSum += Number(o.adj) || 0;
    (o.items || []).forEach(([n, q]) => { qty[n] = (qty[n] || 0) + (Number(q) || 0); });
    (o.extra || []).forEach(n => extra.add(n));
  });
  return { os, bizDate, qty, extra, revenue, adjSum };
}

// 品項依菜單順序排列，回傳 [[分類, 品項], ...]；菜單裡沒有的品項放「其他」
function orderedItems(branch, names, menuOverride) {
  const menu = menuOverride || readMenu(branch) || [], out = [], seen = new Set();
  menu.forEach(c => (c.items || []).forEach(([n]) => { if (names.includes(n) && !seen.has(n)) { seen.add(n); out.push([c.name, n]); } }));
  names.filter(n => !seen.has(n)).sort().forEach(n => out.push(['其他', n]));
  return out;
}
function writeDaily(date, branch, orders, revenue, adjSum, qty) {
  const wd = WD[new Date(date + 'T12:00:00+08:00').getDay()];
  const colors = colorMap();
  // 每日統計：一天一店一列（同一天同分店已存在就覆蓋）
  const s = sheet(SH.DAILY);
  const row = [date, wd, branch, orders, revenue, adjSum];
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
  const items = Object.keys(sum).filter(n => sum[n] > 0).map(n => [n, Math.ceil(sum[n] / dates.length * SAFETY)]);
  items.sort((a, b) => b[1] - a[1]);
  const note = dates.length >= 2 ? `參考最近 ${dates.length} 個星期${WD[wdIdx]}×${SAFETY}`
    : dates.length === 1 ? '只有 1 週資料，僅供參考' : '還沒有同星期的資料';
  return { weekday: '星期' + WD[wdIdx], items, note };
}

/* ========== Telegram 結算報表（文字） ========== */
function reportText(name, bizDate, count, revenue, adjSum, extra, qty, sug, menu) {
  const wd = WD[new Date(bizDate + 'T12:00:00+08:00').getDay()];
  const sm = {}; sug.items.forEach(([n, v]) => { sm[n] = v; });
  const L = [`【1988東山鴨頭 ${name}】${bizDate}（${wd}）結算`, `單數：${count}　營業額：$${revenue.toLocaleString()}`];
  if (adjSum) L.push(`金額調整合計：${adjSum > 0 ? '+' : ''}${adjSum}`);
  if (extra && extra.size) L.push(`另計品項（不含在營業額）：${[...extra].join('、')}`);
  L.push('', `品項：今日份數｜明日（${sug.weekday}）叫貨建議`, `（${sug.note}）`);
  const names = [...new Set(Object.keys(qty).filter(n => qty[n] > 0).concat(Object.keys(sm)))];
  let cat = null;
  orderedItems(name, names, menu).forEach(([c, n]) => {
    if (c !== cat) { L.push('', `▍${c}`); cat = c; }
    L.push(`${n}：${qty[n] || 0}｜${sm[n] == null ? '-' : sm[n]}`);
  });
  if (!names.length) L.push('', '今日沒有品項資料');
  return L.join('\n');
}

/* ========== 圖表（試算表內） ========== */
function refreshCharts() {
  const s = sheet(SH.CHART);
  s.getCharts().forEach(c => s.removeChart(c));
  s.clear();
  const data = rows(SH.DAILY);
  const branches = [...new Set(data.map(r => str(r[2])))];
  // 表一：近 30 天營業額（每間分店一欄）
  const from = fmt(new Date(Date.now() - 30 * 86400000), 'yyyy-MM-dd');
  const dates = [...new Set(data.map(r => str(r[0])).filter(d => d >= from))].sort();
  const t1 = [['日期'].concat(branches)].concat(dates.map(d => [d].concat(branches.map(b => {
    const r = data.find(x => str(x[0]) === d && str(x[2]) === b); return r ? Number(r[4]) || 0 : 0;
  }))));
  s.getRange(1, 1, 1, 1).setValue('近 30 天營業額').setFontWeight('bold');
  s.getRange(2, 1, t1.length, t1[0].length).setValues(t1);
  s.getRange(3, 1, Math.max(1, t1.length - 1), 1).setNumberFormat('@');
  // 表二：近 7 天各品項份數（全部分店合計）
  const from7 = fmt(new Date(Date.now() - 7 * 86400000), 'yyyy-MM-dd');
  const sum = {};
  rows(SH.DITEM).filter(r => str(r[0]) >= from7).forEach(r => { sum[str(r[4])] = (sum[str(r[4])] || 0) + (Number(r[5]) || 0); });
  const t2 = [['品項', '份數']].concat(Object.keys(sum).filter(k => sum[k] > 0).sort((a, b) => sum[b] - sum[a]).map(k => [k, sum[k]]));
  const col = t1[0].length + 2;
  s.getRange(1, col).setValue('近 7 天各品項份數').setFontWeight('bold');
  s.getRange(2, col, t2.length, 2).setValues(t2);
  if (t1.length > 1 && branches.length) {
    s.insertChart(s.newChart().asLineChart().addRange(s.getRange(2, 1, t1.length, t1[0].length))
      .setPosition(2, col + 3, 0, 0).setOption('title', '近 30 天營業額').setOption('width', 720).setOption('height', 360).build());
  }
  if (t2.length > 1) {
    s.insertChart(s.newChart().asBarChart().addRange(s.getRange(2, col, t2.length, 2))
      .setPosition(22, col + 3, 0, 0).setOption('title', '近 7 天各品項份數').setOption('legend', { position: 'none' })
      .setOption('width', 720).setOption('height', Math.max(360, 40 + t2.length * 24)).build());
  }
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

/* ========== 每天凌晨整理：刪 3 個月前的逐筆訂單、重算每月統計 ========== */
function cleanup() {
  try {
    withLock(() => {
      const s = sheet(SH.ORDER), data = rows(SH.ORDER);
      const cut = fmt(new Date(Date.now() - KEEP_DAYS * 86400000), 'yyyy-MM-dd');
      let n = 0;
      while (n < data.length && str(data[n][16]).slice(0, 10) < cut) n++;
      if (n) s.deleteRows(2, n);
    });
    rebuildMonthly();
    refreshCharts();
  } catch (err) { logError('整理', err); }
}

function rebuildMonthly() {
  const agg = {}, iq = {}, colors = colorMap();
  rows(SH.DAILY).forEach(r => {
    const k = str(r[0]).slice(0, 7) + '|' + str(r[2]);
    const a = agg[k] || (agg[k] = { days: 0, orders: 0, rev: 0, adj: 0 });
    a.days++; a.orders += Number(r[3]) || 0; a.rev += Number(r[4]) || 0; a.adj += Number(r[5]) || 0;
  });
  rows(SH.DITEM).forEach(r => {
    const k = str(r[0]).slice(0, 7) + '|' + str(r[2]) + '|' + str(r[3]) + '|' + str(r[4]);
    iq[k] = (iq[k] || 0) + (Number(r[5]) || 0);
  });
  const body = Object.keys(agg).sort().map(k => { const [mon, br] = k.split('|'), a = agg[k]; return [mon, br, a.days, a.orders, a.rev, a.adj]; });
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

/* ========== 設定與測試（在編輯器手動執行） ========== */
// 舊版格式轉換：分店加底色欄、菜單轉直列區塊、每日統計的品項欄搬到「每日品項」
function migrate() {
  const b = sheet(SH.BRANCH);
  b.getRange(1, 1, 1, HEAD[SH.BRANCH].length).setValues([HEAD[SH.BRANCH]]).setFontWeight('bold');
  const bt = branchTable();
  if (bt.length) b.getRange(2, 6, bt.length, 1).setValues(bt.map(x => [x.color]));
  writeMenus(readMenus());
  const d = sheet(SH.DAILY), nc = d.getLastColumn();
  if (nc > HEAD[SH.DAILY].length) {
    const head = d.getRange(1, 1, 1, nc).getValues()[0].map(String), data = rows(SH.DAILY);
    const t = sheet(SH.DITEM), add = [];
    data.forEach(r => orderedItems(str(r[2]), head.slice(6).filter((h, i) => Number(r[6 + i]) > 0))
      .forEach(([c, n]) => add.push([str(r[0]), str(r[1]), str(r[2]), c, n, Number(r[6 + head.indexOf(n) - 6])])));
    if (add.length) { const at = t.getLastRow() + 1; ensureRows(t, at + add.length); t.getRange(at, 1, add.length, 6).setValues(add); }
    d.getRange(1, 7, d.getMaxRows(), nc - 6).clearContent();
    d.getRange(1, 1, 1, HEAD[SH.DAILY].length).setValues([HEAD[SH.DAILY]]);
  }
  repaintAll();
}
// 版面：標題列固定、欄寬、數字格式、隱藏系統欄、加篩選
function formatSheets() {
  const fmtCols = (n, spec) => { const s = sheet(n); Object.keys(spec).forEach(c => s.getRange(c + ':' + c).setNumberFormat(spec[c])); };
  const widths = (n, ws) => { const s = sheet(n); ws.forEach((w, i) => { if (w) s.setColumnWidth(i + 1, w); }); };
  const filter = n => { const s = sheet(n); if (!s.getFilter()) s.getRange(1, 1, s.getMaxRows(), HEAD[n].length).createFilter(); };
  [SH.BRANCH, SH.ORDER, SH.DAILY, SH.DITEM, SH.MONTHLY, SH.MITEM, SH.ERROR].forEach(n => {
    const s = sheet(n); s.setFrozenRows(1); s.getRange(1, 1, 1, HEAD[n].length).setFontWeight('bold');
  });
  fmtCols(SH.BRANCH, { A: '@', B: '@' });
  fmtCols(SH.ORDER, { D: '@', E: '@', Q: '@', L: '#,##0', M: '#,##0', N: '#,##0', O: '#,##0' });
  fmtCols(SH.DAILY, { A: '@', E: '#,##0', F: '#,##0' });
  fmtCols(SH.DITEM, { A: '@' });
  fmtCols(SH.MONTHLY, { A: '@', E: '#,##0', F: '#,##0' });
  fmtCols(SH.MITEM, { A: '@' });
  widths(SH.BRANCH, [110, 80, 70, 100, 150, 80]);
  widths(SH.ORDER, [0, 90, 0, 95, 75, 50, 280, 60, 70, 50, 140, 70, 70, 60, 60, 120]);
  widths(SH.DAILY, [95, 45, 110, 60, 90, 80]);
  widths(SH.DITEM, [95, 45, 110, 110, 140, 60]);
  widths(SH.MONTHLY, [80, 110, 80, 70, 100, 80]);
  widths(SH.MITEM, [80, 110, 110, 140, 70]);
  const o = sheet(SH.ORDER);
  o.hideColumns(1); o.hideColumns(3); o.hideColumns(17, 2);   // 訂單ID、場次、上傳時間、原始資料：系統用
  [SH.ORDER, SH.DAILY, SH.DITEM].forEach(filter);
  // 分頁順序
  [SH.BRANCH, SH.MENU, SH.ORDER, SH.DAILY, SH.DITEM, SH.MONTHLY, SH.MITEM, SH.CHART, SH.ERROR]
    .forEach((n, i) => { ss().setActiveSheet(sheet(n)); ss().moveActiveSheet(i + 1); });
}
function setup() {
  [SH.BRANCH, SH.MENU, SH.ORDER, SH.DAILY, SH.DITEM, SH.MONTHLY, SH.MITEM, SH.CHART, SH.ERROR].forEach(sheet);
  migrate();
  formatSheets();
  const first = ss().getSheetByName('工作表1') || ss().getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss().getSheets().length > 1) ss().deleteSheet(first);
  ScriptApp.getProjectTriggers().forEach(t => { if (['tick', 'cleanup'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('cleanup').timeBased().atHour(4).everyDays(1).inTimezone(TZ).create();
  Logger.log('完成：已建立工作表與排程（每 10 分鐘檢查打烊、每天凌晨 4 點整理）');
}

function findChatId() {   // 先在 Telegram 對機器人說一句話，再執行這個函式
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
  sendTelegram('（測試訊息，以下為範例格式）\n' + reportText('範例分店', today, 48, 6820, -20, new Set(),
    { '鴨頭': 32, '鴨翅': 20, '米血': 15, '玉米': 7, '貢丸': 4 }, sug, menu));
  Logger.log('已送出，請看 Telegram；沒收到就看「錯誤紀錄」分頁');
}

function settleNow() {   // 手動立刻結算所有分店（測試用）
  branchTable().forEach(b => { try { settle(b.name, new Date()); } catch (e) { logError('手動結算', e); } });
}
