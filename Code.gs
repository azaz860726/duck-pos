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
  BRANCH: '分店設定', MENU: '菜單', ORDER: '訂單', DAILY: '每日統計',
  MONTHLY: '每月統計', CHART: '圖表', ERROR: '錯誤紀錄'
};
const HEAD = {
  [SH.BRANCH]: ['分店', '打烊時間', '目前場次', '本場最後一號', '上次結算'],
  [SH.MENU]: ['分店', '分類ID', '分類', '品名', '價格', '排序'],
  [SH.ORDER]: ['訂單ID', '分店', '場次', '日期', '時間', '號碼', '品項', '辣度', '胡椒', '辣包', '其他需求',
               '金額調整', '總計', '收款', '找零', '另計', '上傳時間', '資料'],
  [SH.DAILY]: ['營業日', '星期', '分店', '單數', '營業額', '金額調整'],
  [SH.MONTHLY]: ['月份', '分店', '營業天數', '單數', '營業額', '金額調整'],
  [SH.ERROR]: ['時間', '動作', '訊息']
};
const CATS = [['duck', '鴨類・內臟'], ['tofu', '豆製品・火鍋料'], ['veg', '蔬菜']];
const WD = ['日', '一', '二', '三', '四', '五', '六'];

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
    session: Number(r[2]) || 1, lastNo: Number(r[3]) || 0, lastSettle: r[4] instanceof Date ? r[4] : (r[4] ? new Date(r[4]) : null)
  })).filter(b => b.name);
}
function findBranch(name) { return branchTable().find(b => b.name === name) || null; }
function ensureBranch(name) {
  let b = findBranch(name);
  if (!b && name) {
    const s = sheet(SH.BRANCH);
    s.appendRow([name, '', 1, 0, '']);
    b = findBranch(name);
  }
  return b;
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
      if (add.length) s.getRange(s.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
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
    const s = sheet(SH.MENU);
    const keep = rows(SH.MENU).filter(r => str(r[0]) !== req.branch);
    const mine = [];
    req.menu.forEach(c => (c.items || []).forEach(([n, p], i) => mine.push([req.branch, c.id, c.name, n, p == null ? '' : p, i + 1])));
    const all = keep.concat(mine);
    if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, HEAD[SH.MENU].length).clearContent();
    if (all.length) s.getRange(2, 1, all.length, HEAD[SH.MENU].length).setValues(all);
    ensureBranch(req.branch);
    return {};
  },

  saveBranches(req) {
    const list = (req.list || []).filter(x => x && String(x.name || '').trim());
    const old = branchTable();
    const result = list.map(x => {
      const prev = old.find(b => b.name === (x.from || x.name)) || old.find(b => b.name === x.name);
      return [String(x.name).trim(), x.close || '', prev ? prev.session : 1, prev ? prev.lastNo : 0, prev && prev.lastSettle ? prev.lastSettle : ''];
    });
    const s = sheet(SH.BRANCH);
    if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, HEAD[SH.BRANCH].length).clearContent();
    if (result.length) s.getRange(2, 1, result.length, HEAD[SH.BRANCH].length).setValues(result);
    // 分店改名：菜單一起改名；被刪掉的分店，菜單一起刪
    const rename = {};
    list.forEach(x => { if (x.from && x.from !== x.name) rename[x.from] = String(x.name).trim(); });
    const names = new Set(result.map(r => r[0]));
    const menu = rows(SH.MENU).map(r => { if (rename[str(r[0])]) r[0] = rename[str(r[0])]; return r; }).filter(r => names.has(str(r[0])));
    const m = sheet(SH.MENU);
    if (m.getLastRow() > 1) m.getRange(2, 1, m.getLastRow() - 1, HEAD[SH.MENU].length).clearContent();
    if (menu.length) m.getRange(2, 1, menu.length, HEAD[SH.MENU].length).setValues(menu);
    return {};
  }
};

function readMenu(branch) {
  const r = rows(SH.MENU).filter(x => str(x[0]) === branch);
  if (!r.length) return null;
  const menu = CATS.map(([id, name]) => ({ id, name, items: [] }));
  r.sort((a, b) => (Number(a[5]) || 0) - (Number(b[5]) || 0)).forEach(x => {
    const c = menu.find(c => c.id === str(x[1]));
    if (!c) return;
    if (str(x[2])) c.name = str(x[2]);
    const p = x[4] === '' || x[4] == null ? null : Number(x[4]);
    c.items.push([str(x[3]), Number.isFinite(p) ? p : null]);
  });
  return menu;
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

  // 5. 推送 Telegram
  const top = Object.keys(qty).sort((a, b) => qty[b] - qty[a]);
  const wd = WD[new Date(bizDate + 'T12:00:00+08:00').getDay()];
  const L = [`【1988東山鴨頭 ${name}】${bizDate}（${wd}）結算`, `單數：${os.length}`, `營業額：$${revenue.toLocaleString()}（不含另計品項）`];
  if (adjSum) L.push(`金額調整合計：${adjSum > 0 ? '+' : ''}${adjSum}`);
  if (extra.size) L.push(`另計品項：${[...extra].join('、')}`);
  L.push('', '【今日各品項份數】');
  top.forEach(n => L.push(`${n} ${qty[n]}`));
  L.push('', `【明日（${sug.weekday}）叫貨建議】${sug.note}`);
  if (sug.items.length) sug.items.forEach(([n, v]) => L.push(`${n} ${v}`)); else L.push('尚無足夠資料');
  sendTelegram(L.join('\n'), top.length ? chartBlob(`${name} ${bizDate} 品項份數`, top.map(n => [n, qty[n]])) : null);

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

function writeDaily(date, branch, orders, revenue, adjSum, qty) {
  const s = sheet(SH.DAILY);
  let head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  Object.keys(qty).forEach(n => { if (!head.includes(n)) { head.push(n); s.getRange(1, head.length).setValue(n).setFontWeight('bold'); } });
  const wd = WD[new Date(date + 'T12:00:00+08:00').getDay()];
  const row = head.map((h, i) => i === 0 ? date : i === 1 ? wd : i === 2 ? branch : i === 3 ? orders : i === 4 ? revenue : i === 5 ? adjSum : (qty[h] || ''));
  const data = rows(SH.DAILY);
  const idx = data.findIndex(r => str(r[0]) === date && str(r[2]) === branch);
  const at = idx >= 0 ? idx + 2 : s.getLastRow() + 1;
  s.getRange(at, 1, 1, 1).setNumberFormat('@');
  s.getRange(at, 1, 1, row.length).setValues([row]);
}

function suggest(branch, bizDate) {
  const next = new Date(new Date(bizDate + 'T12:00:00+08:00').getTime() + 86400000);
  const wdIdx = next.getDay();
  const s = sheet(SH.DAILY);
  const head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  const same = rows(SH.DAILY).filter(r => str(r[2]) === branch && str(r[1]) === WD[wdIdx])
    .sort((a, b) => str(b[0]).localeCompare(str(a[0]))).slice(0, WEEKS);
  const items = [];
  if (same.length) {
    for (let c = 6; c < head.length; c++) {
      const sum = same.reduce((t, r) => t + (Number(r[c]) || 0), 0);
      if (sum > 0) items.push([head[c], Math.ceil(sum / same.length * SAFETY)]);
    }
    items.sort((a, b) => b[1] - a[1]);
  }
  const note = same.length >= 2 ? `（參考最近 ${same.length} 個星期${WD[wdIdx]}，×${SAFETY}）`
    : same.length === 1 ? '（只有 1 週資料，僅供參考）' : '（還沒有同星期的資料）';
  return { weekday: '星期' + WD[wdIdx], items, note };
}

/* ========== 圖表 ========== */
function chartBlob(title, pairs) {
  const dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, '品項').addColumn(Charts.ColumnType.NUMBER, '份數');
  pairs.forEach(p => dt.addRow(p));
  const chart = Charts.newBarChart().setDataTable(dt.build()).setTitle(title)
    .setLegendPosition(Charts.Position.NONE).setColors(['#d7261e'])
    .setDimensions(800, Math.max(300, 60 + pairs.length * 28)).build();
  return chart.getAs('image/png').setName('chart.png');
}

function refreshCharts() {
  const s = sheet(SH.CHART);
  s.getCharts().forEach(c => s.removeChart(c));
  s.clear();
  const data = rows(SH.DAILY);
  const head = data.length ? sheet(SH.DAILY).getRange(1, 1, 1, sheet(SH.DAILY).getLastColumn()).getValues()[0].map(String) : [];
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
  data.filter(r => str(r[0]) >= from7).forEach(r => { for (let c = 6; c < head.length; c++) sum[head[c]] = (sum[head[c]] || 0) + (Number(r[c]) || 0); });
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
  const d = sheet(SH.DAILY), data = rows(SH.DAILY);
  const head = d.getRange(1, 1, 1, d.getLastColumn()).getValues()[0].map(String);
  const items = head.slice(6), agg = {};
  data.forEach(r => {
    const k = str(r[0]).slice(0, 7) + '|' + str(r[2]);
    const a = agg[k] || (agg[k] = { days: 0, orders: 0, rev: 0, adj: 0, q: items.map(() => 0) });
    a.days++; a.orders += Number(r[3]) || 0; a.rev += Number(r[4]) || 0; a.adj += Number(r[5]) || 0;
    items.forEach((_, i) => { a.q[i] += Number(r[6 + i]) || 0; });
  });
  const m = sheet(SH.MONTHLY);
  m.clear();
  const hdr = HEAD[SH.MONTHLY].concat(items);
  const body = Object.keys(agg).sort().map(k => { const [mon, br] = k.split('|'), a = agg[k]; return [mon, br, a.days, a.orders, a.rev, a.adj].concat(a.q); });
  m.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
  m.setFrozenRows(1);
  if (body.length) { m.getRange(2, 1, body.length, 1).setNumberFormat('@'); m.getRange(2, 1, body.length, hdr.length).setValues(body); }
}

/* ========== 設定與測試（在編輯器手動執行） ========== */
function setup() {
  Object.keys(HEAD).forEach(sheet);
  sheet(SH.CHART);
  sheet(SH.BRANCH).getRange('A:B').setNumberFormat('@');
  sheet(SH.ORDER).getRange('D:E').setNumberFormat('@');
  sheet(SH.ORDER).getRange('Q:Q').setNumberFormat('@');
  sheet(SH.DAILY).getRange('A:A').setNumberFormat('@');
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
  sendTelegram('1988東山鴨頭 測試訊息：機器人連線正常', chartBlob('測試圖表', [['鴨頭', 12], ['鴨翅', 8], ['米血', 5]]));
  Logger.log('已送出，請看 Telegram；沒收到就看「錯誤紀錄」分頁');
}

function settleNow() {   // 手動立刻結算所有分店（測試用）
  branchTable().forEach(b => { try { settle(b.name, new Date()); } catch (e) { logError('手動結算', e); } });
}
