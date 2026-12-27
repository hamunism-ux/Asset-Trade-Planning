/** @OnlyCurrentDoc */
/**
 * ============================================================
 *  資產紀錄與交易規劃 Asset Records & Trade Planner｜網頁 App 版（Google Apps Script Web App）
 *  版本 2.0（2026-10）
 *
 *  Google 試算表只當資料庫，所有操作都在網頁介面上做。
 *  檔案：Code.gs（本檔）、Seed.gs（原 Excel 資料）、App.html（網頁介面）
 *
 *  安裝：
 *   1. 在 Apps Script 編輯器上方選函式「setup」→ 執行（第一次會要求授權）
 *   2. 部署 → 新增部署作業 → 類型「網頁應用程式」→ 執行身分「我」→ 存取權「只有我自己」→ 部署
 *   3. 打開部署後給的網址（可加入書籤，手機也能開）
 * ============================================================
 */

const APP_VER = '3.146';
const SH = { ORD: '掛單簿', LOG: '成交紀錄', REAL: '真實交易紀錄', DONE: '已結束項目', HOLD: '持倉', GRP: '組參數', ASSET: '資產', SET: '設定' };
const TABLES = ['ORD', 'LOG', 'REAL', 'DONE', 'HOLD', 'GRP', 'ASSET', 'SET'];
const OLD_SHEETS = ['儀表板', '階梯檢視', '說明與筆記', '_圖表資料'];   // v1 留下的工作表

const ST = { PLAN: '規劃', PLACED: '已掛單', FILLED: '已成交', PAUSED: '暫停' };
const STATUS_LIST = [ST.PLAN, ST.PLACED, ST.FILLED, ST.PAUSED];
const SIDE = { SELL: '賣', BUY: '買' };

const COLS = {
  ORD: ['ID', '帳戶', '資產', '方向', '層級', '設定價格', '基本數量', '手動調整', '最終數量', '狀態', '成交紀錄ID', '備註', '更新時間'],
  LOG: ['ID', '成交時間', '帳戶', '資產', '方向', '成交價', '成交數量', '成交金額', '手續費', '交易所', '對應掛單ID', '備註'],
  REAL: ['ID', '時間', '帳戶', '資產', '方向', '價格', '數量', '金額', '手續費', '交易所', '來源', '對應掛單成交ID', '已確認', '備註', '幣別', '類型'],
  DONE: ['ID', '帳戶', '項目', '已實現金額', '幣別', '年份', '備註'],
  HOLD: ['帳戶', '資產', '基準持倉量', '基準時間', '備註', '模式'],
  GRP: ['帳戶', '資產', '方向', '起始價', '價差模式', '價差', '層數', '曲線', '起值', '參數', '目標類型', '目標值', '更新時間', '備註'],
  ASSET: ['資產', 'GOOGLEFINANCE代碼', 'CoinGecko ID', '手動價格', '數量小數位', '價格小數位', 'GOOGLEFINANCE現價(公式)', '備註', '圖示網址', '計價幣別', '數量單位', '類別', '手動價格日期'],
  SET: ['項目', '值', '說明']
};
const KEYS = {
  ORD: ['id', 'acct', 'asset', 'side', 'lvl', 'price', 'base', 'adj', 'qty', 'status', 'logId', 'note', 'updated'],
  LOG: ['id', 'time', 'acct', 'asset', 'side', 'price', 'qty', 'amt', 'fee', 'exch', 'oid', 'note'],
  REAL: ['id', 'time', 'acct', 'asset', 'side', 'price', 'qty', 'amt', 'fee', 'exch', 'source', 'logId', 'confirmed', 'note', 'ccy', 'kind'],
  DONE: ['id', 'acct', 'name', 'amt', 'ccy', 'year', 'note'],
  HOLD: ['acct', 'asset', 'qty', 'time', 'note', 'mode'],
  GRP: ['acct', 'asset', 'side', 'start', 'stepMode', 'step', 'levels', 'curve', 'startQty', 'param', 'targetType', 'targetVal', 'updated', 'note'],
  ASSET: ['name', 'gf', 'cg', 'manual', 'qd', 'pd', 'gfPrice', 'note', 'logo', 'ccy', 'unit', 'cat', 'mdate'],
  SET: ['key', 'value', 'desc']
};
const SETTING_DEFS = [
  ['accounts', '帳戶清單', '我,MOM,DAD', '用逗號分隔'],
  ['alertPct', '提醒門檻', 0.15, '規劃中的單距離現價在此範圍內 → 提示可以掛單'],
  ['feeRate', '預設手續費率', 0.001, '登記成交時：手續費 = 成交金額 × 費率'],
  ['defExch', '預設交易所', '', '登記成交時預設帶入']
];
const AI_SHEET = 'AI診斷';
const AI_COLS = ['ID', '時間', '帳戶', '資產', '模型', '內容', '來源'];
const AI_MODELS = [
  ['claude-sonnet-5-5', 'Claude Sonnet 5.5（速度與品質平衡，建議）'],
  ['claude-opus-5-5', 'Claude Opus 5.5（分析較深入，較慢較貴）'],
  ['claude-haiku-5-5', 'Claude Haiku 5.5（最快最便宜）']
];
const NOTE_PREFIX = '筆記:';
const AVA_PREFIX = '頭像:';    // 每個帳戶的頭像（代號，例如 fox、grandma）
const AVATARS = ['fox', 'panda', 'cat', 'bear', 'rabbit', 'owl', 'penguin', 'koala', 'man', 'woman', 'grandpa', 'grandma', 'boy', 'girl', 'beard', 'curly'];
const CASHFLOW_PREFIX = '現金流:';   // 現金流量專區自己填的利率／金額／月份（JSON）
const INFLOW_PREFIX = '入戶:';   // 每個帳戶一列的「年度資金入戶紀錄」（純文字備忘）
const GIFT_PREFIX = '獲贈:';   // 每個帳戶一列的「獲贈紀錄」（純文字備忘，不計入任何資產）   // 每個帳戶一列：「筆記:我」「筆記:MOM」…
const OLD_IMPORT_NOTE = '原表匯入（成交日期／實際成交價待補）';
const IMPORT_NOTE = '原表匯入（2026 以前）';

// ───────────────────────── 入口 ─────────────────────────
function doGet(e) {
  // 開了手機離線版（有同步金鑰）之後，「任何人」部署的網址也會走到這裡，所以網頁介面要帶金鑰才顯示
  const key = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  if (key && !(e && e.parameter && e.parameter.k && safeEq_(String(e.parameter.k), key))) {
    return HtmlService.createHtmlOutput('<div style="font:15px/1.6 sans-serif;padding:40px;max-width:520px;margin:auto">' +
      '<h3>資產紀錄與交易規劃</h3><p>這個網址只提供手機離線版同步用。</p><p>要在這裡打開網頁介面，請在網址後面加上 <code>?k=同步金鑰</code>，或直接使用手機離線版（GitHub Pages 的網址）。</p></div>')
      .setTitle('資產紀錄與交易規劃');
  }
  return uiHtml_(e)
    .setTitle('資產紀錄與交易規劃 Asset Records & Trade Planner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ───────────────────────── 從 GitHub 取得介面／更新程式 ─────────────────────────
// 介面（App.html）預設直接從 GitHub 讀最新版，前端改了不用重新貼檔、不用重新部署。
// 伺服器程式（Code.gs）用 updateFromGitHub 一鍵更新並重新部署（需要一次性設定，見 README）。
const GH_RAW = 'https://raw.githubusercontent.com/hamunism-ux/Asset-Trade-Planning/main/gas/';
function ghFetch_(name) {
  const res = UrlFetchApp.fetch(GH_RAW + name + '?t=' + Date.now(), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('GitHub 回應 ' + res.getResponseCode() + '（' + name + '）');
  return res.getContentText();
}
/** 網頁介面的統一入口：只允許 api_ 開頭的功能 */
function rpc(name, args) {
  if (!/^api_[A-Za-z0-9_]+$/.test(String(name))) throw new Error('不支援的功能 ' + name);
  const f = (typeof __EXPORTS !== 'undefined' && __EXPORTS[name]) || globalThis[name];
  if (typeof f !== 'function') throw new Error('不支援的功能 ' + name);
  return f.apply(null, Array.isArray(args) ? args : []);
}
function uiSource_() { return PropertiesService.getScriptProperties().getProperty('UI_SOURCE') === 'local' ? 'local' : 'github'; }
/** 介面 HTML：GitHub 最新版（快取 10 分鐘）→ 失敗就用專案裡的 App.html */
function uiHtml_(e) {
  const forceLocal = e && e.parameter && e.parameter.local;
  if (uiSource_() !== 'local' && !forceLocal) {
    try {
      const cache = CacheService.getScriptCache();
      const meta = cache.get('ui:meta');
      let html = '';
      if (meta && !(e && e.parameter && e.parameter.fresh)) {
        const m = JSON.parse(meta); const parts = [];
        for (let i = 0; i < m.n; i++) { const c = cache.get('ui:' + i); if (c === null) { parts.length = 0; break; } parts.push(c); }
        html = parts.join('');
      }
      if (!html) {
        html = ghFetch_('App.html');
        if (html.indexOf('APP_UI_VER') < 0 || html.indexOf('</html>') < 0) throw new Error('GitHub 上的 App.html 不完整');
        const CH = 90000, n = Math.ceil(html.length / CH), kv = {};
        for (let i = 0; i < n; i++) kv['ui:' + i] = html.slice(i * CH, (i + 1) * CH);
        kv['ui:meta'] = JSON.stringify({ n: n, at: Date.now() });
        cache.putAll(kv, 180);
      }
      return HtmlService.createHtmlOutput(uiInject_(html, e));
    } catch (err) { console.warn('介面改用專案內的 App.html：' + err.message); }
  }
  return HtmlService.createHtmlOutput(uiInject_(HtmlService.createHtmlOutputFromFile('App').getContent(), e));
}
/** 把「重新載入最新介面」的網址塞進頁面（讓網頁在伺服器更新後可以一鍵重載） */
function uiInject_(html, e) {
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (x) { url = ''; }
  const k = e && e.parameter && e.parameter.k ? String(e.parameter.k) : '';
  const self = url ? url + '?fresh=1' + (k ? '&k=' + encodeURIComponent(k) : '') : '';
  return html.replace('__SELF_URL__', self.replace(/'/g, ''));
}
/** 選單：切換介面來源（GitHub 最新版 ↔ 專案裡的 App.html） */
function uiSourceToggle() {
  const p = PropertiesService.getScriptProperties();
  const next = uiSource_() === 'local' ? 'github' : 'local';
  p.setProperty('UI_SOURCE', next);
  CacheService.getScriptCache().remove('ui:meta');
  const msg = next === 'github' ? '介面改為：GitHub 最新版（前端更新不用再貼檔）' : '介面改為：專案裡的 App.html（要自己貼檔更新）';
  try { SpreadsheetApp.getUi().alert(msg); } catch (x) { console.log(msg); }
}
/** 選單：立刻改用 GitHub 上最新的程式與介面（清掉快取並重新抓一次） */
function updateFromGitHub() {
  const say = m => { console.log(m); try { SpreadsheetApp.getUi().alert('更新程式', m, SpreadsheetApp.getUi().ButtonSet.OK); } catch (x) { /* 編輯器執行 */ } return m; };
  const cache = CacheService.getScriptCache();
  cache.remove('ui:meta');
  let core;
  try { core = ghFetch_('core.js'); } catch (e) { return say('抓不到 GitHub 上的程式：' + e.message + '\n目前仍使用上次的版本。'); }
  const m = /APP_VER = '([^']+)'/.exec(core);
  if (!m || core.indexOf('function doGet') < 0) return say('GitHub 上的程式檔不完整，沒有更新。');
  if (typeof coreStore_ === 'function') coreStore_(core);
  return say('已更新：伺服器程式 v' + m[1] + '（目前執行中的是 v' + APP_VER + '）。重新整理網頁即可，不需要重新部署。');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🧭 掛單工具')
    .addItem('開啟網頁介面', 'showWebAppLink')
    .addItem('📱 手機離線版：同步金鑰與設定', 'syncSetup')
    .addSeparator()
    .addItem('⬆ 更新程式到最新版（GitHub）', 'updateFromGitHub')
    .addItem('介面來源：GitHub ↔ 專案內檔案', 'uiSourceToggle')
    .addSeparator()
    .addItem('初始化（建立資料表＋匯入原 Excel）', 'setup')
    .addToUi();
}

function showWebAppLink() {
  let url = '';
  try { url = ScriptApp.getService().getUrl(); } catch (e) { /* 尚未部署 */ }
  const html = url
    ? `<div style="font:14px system-ui;padding:8px"><p>網頁介面網址：</p><p><a href="${url}" target="_blank">${url}</a></p><p style="color:#666">建議加入書籤；手機登入同一個 Google 帳號也能開。</p></div>`
    : `<div style="font:14px system-ui;padding:8px"><p>還沒部署成網頁應用程式。</p><p>到 Apps Script 編輯器：部署 → 新增部署作業 → 類型選「網頁應用程式」→ 執行身分「我」→ 存取權「只有我自己」→ 部署。</p></div>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(200), '資產紀錄與交易規劃');
}

/** 在編輯器執行一次：建立資料表、匯入原 Excel 資料 */
function setup() {
  const msg = doSetup_(true, false);
  try { SpreadsheetApp.getUi().alert('資產紀錄與交易規劃', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* 從編輯器執行時沒有 UI */ }
  console.log(msg);
  return msg;
}

// ───────────────────────── 初始化 ─────────────────────────
/** 新版加入的資料表：舊安裝第一次用到時自動建立 */
function ensureTable_(t) {
  const ss = ss_();
  if (ss.getSheetByName(SH[t])) return;
  const s = ss.insertSheet(SH[t]);
  s.getRange(1, 1, 1, COLS[t].length).setValues([COLS[t]]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
  s.setFrozenRows(1);
}
function isReady_() {
  const sh = ss_().getSheetByName(SH.ORD);
  if (!sh || sh.getMaxColumns() < COLS.ORD.length) return false;
  const h = sh.getRange(1, 1, 1, COLS.ORD.length).getValues()[0];
  return h.join('|') === COLS.ORD.join('|') && !!ss_().getSheetByName(SH.ASSET) && !!ss_().getSheetByName(SH.SET);
}

function doSetup_(withSeed, force) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const ss = ss_();
    // 有資料就不動（除非 force）；舊版（v1）的資料會搬到新格式
    const existing = ss.getSheetByName(SH.ORD);
    const hasData = existing && existing.getLastRow() >= 2 && String(existing.getRange(2, 1).getValue()).trim();
    const v1 = force ? null : readV1_();
    if (hasData && !force && !v1) {
      return isReady_() ? '已經初始化過了（掛單簿有資料），沒有做任何變更。' : '「掛單簿」已有資料但格式認不得，為了安全沒有變更。';
    }
    // 清掉 v1 的命名範圍
    ss.getNamedRanges().forEach(n => {
      if (/^(O_|T_|H_|D_|V_|ASSET_|ACCT_|ALERT_PCT$|FEE_RATE$|DEF_EXCH$)/.test(n.getName())) n.remove();
    });
    // 先建一張暫存表，才能刪除舊表
    const tmp = ss.insertSheet('_setup_' + Date.now());
    const names = OLD_SHEETS.concat(TABLES.map(t => SH[t]));
    ss.getSheets().forEach(s => { if (names.indexOf(s.getName()) >= 0) ss.deleteSheet(s); });
    TABLES.forEach(t => {
      const s = ss.insertSheet(SH[t]);
      s.getRange(1, 1, 1, COLS[t].length).setValues([COLS[t]])
        .setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
      s.setFrozenRows(1);
      if (s.getMaxColumns() > COLS[t].length + 1) s.deleteColumns(COLS[t].length + 2, s.getMaxColumns() - COLS[t].length - 1);
    });
    const hasSeed = typeof SEED !== 'undefined';
    const seedAssets = hasSeed ? SEED.assets.map(a => ({ name: a[0], gf: a[1], cg: a[2], manual: '', qd: a[3], pd: a[4], note: a[5] })) : [];
    const notesText = hasSeed && SEED.notes ? SEED.notes.join('\n') : '';
    let msg = '資料表已建立。';
    if (v1) {
      // 舊版資料搬家
      writeSettings_(Object.assign({ notes: notesText }, v1.settings));
      writeAssets_(v1.assets.length ? v1.assets : seedAssets);
      writeOrders_(v1.orders);
      writeT_('LOG', v1.logs);
      writeT_('GRP', v1.groups);
      writeT_('HOLD', v1.holds);
      msg += `已從舊版搬過來：${v1.orders.length} 張掛單、${v1.logs.length} 筆成交紀錄、${v1.holds.length} 列持倉、${v1.groups.length} 組參數（狀態與修改都保留）。`;
    } else {
      writeSettings_({ accounts: hasSeed ? SEED.accounts : ['我'], alertPct: 0.15, feeRate: 0.001, defExch: '', notes: notesText });
      writeAssets_(seedAssets);
      if (withSeed && hasSeed) msg += seed_();
    }
    ss.deleteSheet(tmp);
    ss.getSheets().forEach(s => {
      if (/^(Sheet\d*|工作表\d*)$/.test(s.getName()) && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
    });
    // 試算表上留一個說明
    sheet_(SH.SET).getRange('D1').setValue('⚠ 請用網頁介面操作（試算表選單「🧭 掛單工具 → 開啟網頁介面」可看網址），不要直接改這幾張表的欄位順序。');
    ss.setActiveSheet(sheet_(SH.ORD));
    return msg + '\n\n下一步：部署 → 新增部署作業 → 網頁應用程式 → 執行身分「我」、存取權「只有我自己」→ 部署，打開給你的網址。';
  } finally {
    lock.releaseLock();
  }
}

/** 讀取舊版（v1：試算表內操作版）的資料；不是 v1 或沒有資料就回傳 null */
function readV1_() {
  const ss = ss_();
  const ord = ss.getSheetByName('掛單簿');
  if (!ord || ord.getMaxColumns() < 14 || ord.getLastRow() < 2) return null;
  const h = ord.getRange(1, 1, 1, 14).getValues()[0];
  if (str_(h[0]) !== 'ID' || str_(h[11]) !== '狀態' || str_(h[12]) !== '成交紀錄ID') return null;
  const rows = ord.getRange(2, 1, ord.getLastRow() - 1, 14).getValues();
  const orders = rows.filter(r => str_(r[0]) || num_(r[5])).map(r => ({
    id: str_(r[0]), acct: str_(r[1]), asset: str_(r[2]), side: str_(r[3]), lvl: num_(r[4]) === null ? '' : num_(r[4]),
    price: num_(r[5]), base: num_(r[7]) || 0, adj: num_(r[8]) || 0,
    status: STATUS_LIST.indexOf(str_(r[11])) >= 0 ? str_(r[11]) : ST.PLAN, logId: str_(r[12]), note: str_(r[13]), updated: new Date()
  })).filter(o => o.acct && o.asset && o.side && o.price > 0);
  if (!orders.length) return null;
  // 成交紀錄
  const logs = [];
  const log = ss.getSheetByName('成交紀錄');
  if (log && log.getMaxColumns() >= 13 && log.getLastRow() >= 2 && str_(log.getRange(1, 1).getValue()) === '紀錄ID') {
    log.getRange(2, 1, log.getLastRow() - 1, 13).getValues().forEach(r => {
      if (!str_(r[0])) return;
      const price = num_(r[5]), qty = num_(r[6]);
      logs.push({ id: str_(r[0]), time: r[1] instanceof Date ? r[1] : '', acct: str_(r[2]), asset: str_(r[3]), side: str_(r[4]),
        price: price, qty: qty, amt: price && qty ? round_(price * qty, 2) : '', fee: num_(r[8]) === null ? '' : num_(r[8]),
        exch: str_(r[10]), oid: str_(r[11]), note: str_(r[12]) });
    });
  }
  // 持倉
  const holds = [];
  const hold = ss.getSheetByName('持倉');
  if (hold && hold.getLastRow() >= 2 && str_(hold.getRange(1, 3).getValue()) === '基準持倉量') {
    const nc = Math.min(13, hold.getMaxColumns());
    hold.getRange(2, 1, hold.getLastRow() - 1, nc).getValues().forEach(r => {
      if (!str_(r[0]) || !str_(r[1])) return;
      holds.push({ acct: str_(r[0]), asset: str_(r[1]), qty: num_(r[2]) === null ? '' : num_(r[2]),
        time: r[3] instanceof Date ? r[3] : '', note: nc >= 13 ? str_(r[12]) : '' });
    });
  }
  // 組參數（欄位和新版相同）
  const groups = [];
  const grp = ss.getSheetByName('組參數');
  if (grp && grp.getMaxColumns() >= 14 && grp.getLastRow() >= 2) {
    grp.getRange(2, 1, grp.getLastRow() - 1, 14).getValues().forEach(r => {
      if (!str_(r[0]) || !str_(r[1]) || !str_(r[2])) return;
      const g = {};
      KEYS.GRP.forEach((k, i) => g[k] = r[i]);
      groups.push(g);
    });
  }
  // 設定（資產表 A4:K23、帳戶 M4:M13、參數 P4:P6）
  const assets = [];
  const settings = {};
  const set = ss.getSheetByName('設定');
  if (set && set.getMaxColumns() >= 16 && str_(set.getRange(3, 1).getValue()) === '資產') {
    set.getRange(4, 1, 20, 11).getValues().forEach(r => {
      if (!str_(r[0])) return;
      assets.push({ name: str_(r[0]), gf: str_(r[3]), cg: str_(r[5]), manual: num_(r[4]) === null ? '' : num_(r[4]),
        qd: intOr_(r[8], 4), pd: intOr_(r[9], 2), note: str_(r[10]) });
    });
    const accts = set.getRange(4, 13, 10, 1).getValues().map(r => str_(r[0])).filter(Boolean);
    if (accts.length) settings.accounts = accts;
    const p = set.getRange(4, 16, 3, 1).getValues();
    if (num_(p[0][0]) !== null) settings.alertPct = num_(p[0][0]);
    if (num_(p[1][0]) !== null) settings.feeRate = num_(p[1][0]);
    settings.defExch = str_(p[2][0]);
  }
  if (!settings.accounts) settings.accounts = orders.map(o => o.acct).filter((a, i, arr) => arr.indexOf(a) === i);
  if (settings.alertPct === undefined) settings.alertPct = 0.15;
  if (settings.feeRate === undefined) settings.feeRate = 0.001;
  if (settings.defExch === undefined) settings.defExch = '';
  return { orders: orders, logs: logs, holds: holds, groups: groups, assets: assets, settings: settings };
}

function seed_() {
  const assets = readAssetRows_();
  const am = {};
  assets.forEach(a => am[a.name] = a);
  const now = new Date();
  const orders = SEED.orders.map(o => {
    const base = o[5], adj = o[6] || 0, a = am[o[1]] || { qd: 6 };
    return {
      id: '', acct: o[0], asset: o[1], side: o[2], lvl: o[3], price: o[4], base: base, adj: adj,
      qty: round_(base + adj, intOr_(a.qd, 6)), status: o[7] === ST.FILLED ? SEED_FILLED_STATUS : o[7],
      logId: '', note: o[8] || '', updated: now
    };
  });
  assignIds_(orders, 'O');
  const logs = [];
  if (SEED_FILLED_STATUS === ST.FILLED) {
    orders.filter(o => o.status === ST.FILLED).forEach(o => {
      const id = 'T' + String(logs.length + 1).padStart(4, '0');
      o.logId = id;
      logs.push({ id: id, time: '', acct: o.acct, asset: o.asset, side: o.side, price: o.price, qty: o.qty,
        amt: round_(o.price * o.qty, 2), fee: '', exch: '', oid: o.id, note: IMPORT_NOTE });
    });
  }
  writeOrders_(orders);
  writeT_('LOG', logs);
  writeT_('GRP', SEED.groups.map(g => Object.assign({}, g, { updated: now })));
  const seen = {}, holds = [];
  SEED.groups.forEach(g => { const k = g.acct + '|' + g.asset; if (!seen[k]) { seen[k] = 1; holds.push({ acct: g.acct, asset: g.asset, qty: '', time: '', note: '' }); } });
  writeT_('HOLD', holds);
  return `已匯入 ${orders.length} 張掛單、${logs.length} 筆成交紀錄、${SEED.groups.length} 組參數。`;
}

// ───────────────────────── 讀取全部資料 ─────────────────────────
function api_load() {
  if (!isReady_()) return { needsSetup: true, hasSeed: typeof SEED !== 'undefined' };
  fixImportNotes_();
  ensureTable_('REAL');
  ensureTable_('DONE');
  fixRealKinds_();
  try { backfillRealFromFills_(); } catch (e) { console.warn('backfill real', e); }
  try { unifyHoldings_(); } catch (e) { console.warn('unify holdings', e); }
  try { lotToShares_(); } catch (e) { console.warn('lot to shares', e); }
  try { etfToStock_(); } catch (e) { console.warn('etf to stock', e); }
  const settings = readSettings_();
  const ai = aiCfg_();
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const trades = readT_('LOG').map(t => ({
    id: str_(t.id), time: ms_(t.time), d: t.time instanceof Date ? Utilities.formatDate(t.time, tz, 'yyyy-MM-dd') : '',
    acct: str_(t.acct), asset: str_(t.asset), side: str_(t.side),
    price: num_(t.price), qty: num_(t.qty), fee: num_(t.fee), exch: str_(t.exch), oid: str_(t.oid), note: str_(t.note)
  })).filter(t => t.id);
  const real = readT_('REAL').map(t => ({
    id: str_(t.id), time: ms_(t.time), d: t.time instanceof Date ? Utilities.formatDate(t.time, tz, 'yyyy-MM-dd') : '',
    acct: str_(t.acct), asset: str_(t.asset), side: str_(t.side), price: num_(t.price), qty: num_(t.qty), fee: num_(t.fee),
    exch: str_(t.exch), source: str_(t.source) || '手動', logId: str_(t.logId), confirmed: str_(t.confirmed) === '✓', note: str_(t.note),
    ccy: str_(t.ccy) ? normCcy_(t.ccy) : '',   // 空白 = 該資產的計價幣別
    kind: realKind_(t.kind, t.note)
  })).filter(t => t.id);
  return {
    fx: fxForLoad_(trades.concat(real)),
    real: real,
    snaps: readSnaps_(),
    snapAuto: !!PropertiesService.getScriptProperties().getProperty('SNAP_AUTO'),
    lab: (() => { try { return readLab_(); } catch (e) { console.warn('lab', e); return []; } })(),
    docs: (() => { try { return docList_(); } catch (e) { console.warn('docs', e); return []; } })(),
    done: readT_('DONE').map(d => ({ id: str_(d.id), acct: str_(d.acct), name: str_(d.name), amt: num_(d.amt) || 0, ccy: normCcy_(d.ccy || 'TWD'), year: str_(d.year), note: str_(d.note) })).filter(d => d.id && d.name),
    ver: APP_VER, now: Date.now(),
    ai: { hasKey: !!ai.key, hint: ai.key ? 'sk-ant-…' + ai.key.slice(-4) : '', model: ai.model, search: ai.search, models: AI_MODELS },
    settings: Object.assign({}, settings, { labkv: undefined }),
    assets: readAssets_(),
    orders: readT_('ORD').map(o => ({
      id: str_(o.id), acct: str_(o.acct), asset: str_(o.asset), side: str_(o.side), lvl: num_(o.lvl),
      price: num_(o.price), base: num_(o.base), adj: num_(o.adj) || 0, qty: num_(o.qty),
      status: str_(o.status) || ST.PLAN, logId: str_(o.logId), note: str_(o.note)
    })).filter(o => o.id || o.price),
    trades: trades,
    holdings: readT_('HOLD').map(h => ({ acct: str_(h.acct), asset: str_(h.asset), qty: num_(h.qty), time: ms_(h.time), note: str_(h.note), mode: str_(h.mode) === '真實交易' ? '真實交易' : '手動' }))
      .filter(h => h.acct && h.asset)
  };
}

function api_setup(force) {
  doSetup_(true, !!force);
  return api_load();
}

// ───────────────────────── 掛單操作 ─────────────────────────
/** 改狀態（不含已成交；已成交請用 api_recordFills）。opts.deleteLogs：從已成交改回時一併刪除成交紀錄 */
function api_setStatus(ids, status, opts) {
  if (STATUS_LIST.indexOf(status) < 0 || status === ST.FILLED) throw new Error('狀態不正確：' + status);
  opts = opts || {};
  return mutate_(() => {
    const orders = readOrders_();
    let logs = null;
    const set = toSet_(ids), now = new Date();
    orders.forEach(o => {
      if (!set[o.id] || o.status === status) return;
      if (o.status === ST.FILLED && o.logId && opts.deleteLogs) {
        logs = logs || readT_('LOG');
        logs = logs.filter(l => str_(l.id) !== o.logId);
        o.logId = '';
      }
      o.status = status; o.updated = now;
    });
    writeOrders_(orders);
    if (logs) writeT_('LOG', logs);
  });
}

/** 登記成交 items=[{id, price, qty}]，common={time(ms), feeRate(%), exch, note} */
function api_recordFills(items, common) {
  common = common || {};
  return mutate_(() => {
    const st = readSettings_();
    const rate = common.feeRate === '' || common.feeRate === null || common.feeRate === undefined ? st.feeRate : (num_(common.feeRate) || 0) / 100;
    const exch = common.exch === undefined ? st.defExch : str_(common.exch);
    const time = num_(common.time) ? new Date(num_(common.time)) : new Date();
    const orders = readOrders_();
    const logs = readT_('LOG');
    const real = readT_('REAL');
    const om = {};
    orders.forEach(o => om[o.id] = o);
    const ids = nextIds_('T', logs.map(l => l.id), items.length);
    const rids = nextIds_('R', real.map(r => r.id), items.length);
    let k = 0, kr = 0;
    items.forEach(it => {
      const o = om[it.id];
      if (!o || o.status === ST.FILLED) return;
      const price = num_(it.price) || o.price, qty = num_(it.qty) || o.qty || 0;
      const amt = round_(price * qty, 2), fee = round_(amt * rate, 2);
      let id = ids[k++];
      const c = cid_(it.logId);
      if (c && !logs.some(l => str_(l.id) === c)) id = c;
      logs.push({ id: id, time: time, acct: o.acct, asset: o.asset, side: o.side, price: price, qty: qty, amt: amt,
        fee: fee, exch: exch, oid: o.id, note: str_(common.note) });
      o.status = ST.FILLED; o.logId = id; o.updated = new Date();
      // 掛單成交了 → 自動寫一筆真實交易，標示待確認（v3.45 起不論原本是規劃或已掛單）
      if (!real.some(r => str_(r.logId) === id)) {
        let rid = rids[kr++];
        const rc = cid_(it.realId);
        if (rc && !real.some(r => str_(r.id) === rc)) rid = rc;
        real.push({ id: rid, time: time, acct: o.acct, asset: o.asset, side: o.side, price: price, qty: qty, amt: amt, fee: fee, exch: exch,
          source: '掛單成交', logId: id, confirmed: '', note: REAL_AUTO_NOTE, ccy: '', kind: '法幣' });
      }
    });
    if (!k) throw new Error('沒有可以登記的單（可能都已經是已成交）');
    writeT_('LOG', logs);
    if (kr) { ensureTable_('REAL'); writeT_('REAL', real); }
    writeOrders_(orders);
  });
}

function api_updateOrder(id, patch) {
  return mutate_(() => {
    const orders = readOrders_();
    const o = orders.find(x => x.id === id);
    if (!o) throw new Error('找不到掛單 ' + id);
    if (patch.qty !== undefined && num_(patch.qty) !== null) { o.base = num_(patch.qty); o.adj = 0; }
    ['price', 'base', 'adj'].forEach(k => { if (patch[k] !== undefined) o[k] = patch[k] === '' || patch[k] === null ? (k === 'adj' ? 0 : '') : num_(patch[k]); });
    ['note', 'acct', 'asset', 'side'].forEach(k => { if (patch[k] !== undefined) o[k] = str_(patch[k]); });
    if (!(o.price > 0)) throw new Error('價格要大於 0');
    o.updated = new Date();
    writeOrders_(orders);
  });
}

function api_addOrder(p) {
  return mutate_(() => {
    if (!p.acct || !p.asset || !p.side || !(num_(p.price) > 0)) throw new Error('請填帳戶、資產、方向與價格');
    const orders = readOrders_();
    const id = cid_(p.id);
    if (id && orders.some(o => o.id === id)) return;   // 已經新增過（重送）
    orders.push({ id: id, acct: str_(p.acct), asset: str_(p.asset), side: str_(p.side), lvl: num_(p.lvl) || '', price: num_(p.price),
      base: num_(p.base) || 0, adj: num_(p.adj) || 0, status: STATUS_LIST.indexOf(p.status) >= 0 && p.status !== ST.FILLED ? p.status : ST.PLAN,
      logId: '', note: str_(p.note), updated: new Date() });
    writeOrders_(orders);
  });
}

function api_deleteOrders(ids) {
  return mutate_(() => {
    const set = toSet_(ids);
    writeOrders_(readOrders_().filter(o => !set[o.id]));
  });
}

function api_duplicate(ids, newIds) {
  return mutate_(() => {
    const orders = readOrders_();
    const set = toSet_(ids), have = toSet_(orders.map(o => o.id));
    const nid = {}; (ids || []).forEach((id, i) => { const c = newIds && cid_(newIds[i]); if (c && !have[c]) nid[id] = c; });
    const copies = orders.filter(o => set[o.id]).map(o => Object.assign({}, o, {
      id: nid[o.id] || '', status: ST.PLAN, logId: '', note: ('複製自 ' + o.id + ' ' + (o.note || '')).trim(), updated: new Date()
    }));
    writeOrders_(orders.concat(copies));
  });
}

/** 模擬器：把一組新價位「新增」到掛單簿（不動既有掛單）
 *  p={acct, asset, side, status, note, skipDup, levels:[{lvl, price, qty}]} */
function api_addOrders(p) {
  return mutate_(() => {
    if (!p || !p.acct || !p.asset || !p.side) throw new Error('缺少帳戶／資產／方向');
    let orders = readOrders_();
    // 取代：先刪除這組（帳戶·資產·方向）所有未成交的單，已成交保留
    if (p.mode === 'replace') orders = orders.filter(o => !(o.acct === p.acct && o.asset === p.asset && o.side === p.side && o.status !== ST.FILLED));
    const have = {};
    orders.filter(o => o.acct === p.acct && o.asset === p.asset && o.side === p.side).forEach(o => have[String(o.price)] = 1);
    const status = p.status === ST.PLACED ? ST.PLACED : ST.PLAN;
    const now = new Date();
    let n = 0;
    (p.levels || []).forEach(l => {
      const price = num_(l.price), qty = num_(l.qty);
      if (!(price > 0) || !(qty > 0)) return;
      if (p.mode !== 'replace' && p.skipDup && have[String(price)]) return;
      const lid = cid_(l.id);
      if (lid && orders.some(o => o.id === lid)) return;
      orders.push({ id: lid, acct: p.acct, asset: p.asset, side: p.side, lvl: num_(l.lvl) || '', price: price, base: qty, adj: 0,
        status: status, logId: '', note: str_(p.note), updated: now });
      n++;
    });
    if (!n) throw new Error('沒有新增任何掛單（價位可能都重複了）');
    writeOrders_(orders);
  });
}

// ───────────────────────── 成交紀錄 ─────────────────────────
/** 新增或修改成交紀錄 t={id?, time(ms|null), acct, asset, side, price, qty, fee, exch, oid, note} */
function api_saveTrade(t) {
  return mutate_(() => {
    const price = num_(t.price), qty = num_(t.qty);
    if (!t.acct || !t.asset || !t.side || !(price > 0) || !(qty > 0)) throw new Error('請填帳戶、資產、方向、成交價、數量');
    const logs = readT_('LOG');
    let row = t.id ? logs.find(l => str_(l.id) === t.id) : null;
    if (t.id && !row && !(t._new && cid_(t.id))) throw new Error('找不到成交紀錄 ' + t.id);
    if (!row) { row = { id: t._new && cid_(t.id) ? cid_(t.id) : nextIds_('T', logs.map(l => l.id), 1)[0], oid: '' }; logs.push(row); }
    Object.assign(row, {
      time: num_(t.time) ? new Date(num_(t.time)) : '', acct: str_(t.acct), asset: str_(t.asset), side: str_(t.side),
      price: price, qty: qty, amt: round_(price * qty, 2), fee: num_(t.fee) === null ? '' : num_(t.fee), exch: str_(t.exch), note: str_(t.note)
    });
    writeT_('LOG', logs);
    // 同步到真實交易紀錄：沒有對應的就新增一筆待確認；有對應、還沒確認的跟著改；已確認的不動
    if (row.time instanceof Date) {
      ensureTable_('REAL');
      const real = readT_('REAL');
      let r = real.find(x => str_(x.logId) === str_(row.id));
      if (!r) {
        const rc = cid_(t.realId);
        r = { id: rc && !real.some(x => str_(x.id) === rc) ? rc : nextIds_('R', real.map(x => x.id), 1)[0], source: '掛單成交', logId: row.id, confirmed: '', note: REAL_AUTO_NOTE, ccy: '', kind: '法幣', exch: '' };
        real.push(r);
      } else if (str_(r.confirmed) === '✓') return;
      Object.assign(r, { time: row.time, acct: row.acct, asset: row.asset, side: row.side, price: price, qty: qty, amt: row.amt, fee: row.fee });
      writeT_('REAL', real);
    }
  });
}
const REAL_AUTO_NOTE = '由掛單成交自動寫入，請確認價格與數量';
/**
 * 一次性補登（v3.45）：之前規劃中直接標成已成交、或在「成交狀態」手動新增的成交，沒有寫進真實交易紀錄。
 * 有日期、沒有對應真實交易的成交都補一筆「待確認」；若真實交易裡已經有同帳戶、同資產、同方向、數量相近、日期 3 天內的紀錄（自己手動記過）就不補。
 */
function backfillRealFromFills_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('REAL_BACKFILL_1')) return 0;
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  let n = 0;
  try {
    ensureTable_('REAL');
    const logs = readT_('LOG'), real = readT_('REAL');
    const linked = {}; real.forEach(r => { if (str_(r.logId)) linked[str_(r.logId)] = 1; });
    logs.forEach(l => {
      if (!(l.time instanceof Date) || linked[str_(l.id)] || str_(l.note) === IMPORT_NOTE || str_(l.note) === OLD_IMPORT_NOTE) return;
      const q = num_(l.qty) || 0, t0 = l.time.getTime();
      const dup = real.some(r => str_(r.acct) === str_(l.acct) && str_(r.asset) === str_(l.asset) && str_(r.side) === str_(l.side) &&
        Math.abs((num_(r.qty) || 0) - q) <= Math.abs(q) * 0.001 + 1e-12 && r.time instanceof Date && Math.abs(r.time.getTime() - t0) <= 3 * 864e5);
      if (dup) return;
      real.push({ id: nextIds_('R', real.map(x => x.id), 1)[0], time: l.time, acct: str_(l.acct), asset: str_(l.asset), side: str_(l.side), price: num_(l.price), qty: q,
        amt: round_((num_(l.price) || 0) * q, 2), fee: l.fee, exch: str_(l.exch), source: '掛單成交', logId: str_(l.id), confirmed: '', note: REAL_AUTO_NOTE, ccy: '', kind: '法幣' });
      n++;
    });
    if (n) writeT_('REAL', real);
    props.setProperty('REAL_BACKFILL_1', new Date().toISOString() + ' +' + n);
  } finally { lock.releaseLock(); }
  return n;
}

/** 刪除掛單成交紀錄；若有對應掛單，掛單改回「已掛單」；自動寫入且尚未確認的真實交易一併移除（已確認的保留） */
function api_deleteTrade(id) {
  return mutate_(() => {
    const logs = readT_('LOG');
    writeT_('LOG', logs.filter(l => str_(l.id) !== id));
    const real = readT_('REAL');
    let rt = false;
    const keep = real.filter(r => { if (str_(r.logId) !== id) return true; if (str_(r.confirmed) === '✓') { r.logId = ''; r.note = (str_(r.note) + '（對應的掛單成交紀錄已刪除）').trim(); rt = true; return true; } rt = true; return false; });
    if (rt) writeT_('REAL', keep);
    const orders = readOrders_();
    let touched = false;
    orders.forEach(o => { if (o.logId === id) { o.logId = ''; if (o.status === ST.FILLED) o.status = ST.PLACED; o.updated = new Date(); touched = true; } });
    if (touched) writeOrders_(orders);
  });
}

// ───────────────────────── 真實交易紀錄 ─────────────────────────
/** 新增或修改 t={id?, _new?, time(ms|null), acct, asset, side, price, qty, fee, exch, note} */
function api_saveReal(t) {
  return mutate_(() => {
    ensureTable_('REAL');
    const price = num_(t.price), qty = num_(t.qty);
    if (!t.acct || !t.asset || !t.side || !(price >= 0) || !(qty > 0)) throw new Error('請填帳戶、資產、方向、價格、數量');
    const rows = readT_('REAL');
    let row = t.id ? rows.find(r => str_(r.id) === t.id) : null;
    if (t.id && !row && !(t._new && cid_(t.id))) throw new Error('找不到交易紀錄 ' + t.id);
    if (!row) { row = { id: t._new && cid_(t.id) ? cid_(t.id) : nextIds_('R', rows.map(r => r.id), 1)[0], source: '手動', logId: '', confirmed: '✓' }; rows.push(row); }
    else if (str_(row.source) === '掛單成交') row.confirmed = '✓';   // 使用者動手修改過，視同確認
    Object.assign(row, {
      time: num_(t.time) ? new Date(num_(t.time)) : '', acct: str_(t.acct), asset: str_(t.asset), side: str_(t.side),
      price: price, qty: qty, amt: round_(price * qty, 2), fee: num_(t.fee) === null ? '' : num_(t.fee), exch: str_(t.exch), note: str_(t.note),
      ccy: str_(t.ccy) ? normCcy_(t.ccy) : '', kind: REAL_KINDS.indexOf(str_(t.kind)) >= 0 ? str_(t.kind) : guessKind_(t.note)
    });
    writeT_('REAL', rows);
  });
}
function api_deleteReal(ids) {
  return mutate_(() => { const set = toSet_(ids); writeT_('REAL', readT_('REAL').filter(r => !set[str_(r.id)])); });
}
function api_confirmReal(ids) {
  return mutate_(() => {
    const set = toSet_(ids), rows = readT_('REAL');
    let n = 0;
    rows.forEach(r => { if (set[str_(r.id)] && str_(r.confirmed) !== '✓') { r.confirmed = '✓'; n++; } });
    if (n) writeT_('REAL', rows);
  });
}
/** 批次匯入 rows=[{id?, time(ms|null), asset, side, price, qty, fee, exch, note, ccy?}]，全部記在 acct 下；ccy = 這批價格的幣別（空白 = 各資產原幣） */
function api_importReal(acct, items, ccy) {
  return mutate_(() => {
    ensureTable_('REAL');
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    const assets = {}; readAssetRows_().forEach(a => assets[a.name.toUpperCase()] = a.name);
    const rows = readT_('REAL'), have = toSet_(rows.map(r => str_(r.id)));
    const ids = nextIds_('R', rows.map(r => r.id), (items || []).length);
    let k = 0, n = 0;
    (items || []).forEach(it => {
      const price = num_(it.price), qty = num_(it.qty), asset = assets[str_(it.asset).toUpperCase()];
      if (!asset || (it.side !== '買' && it.side !== '賣') || !(price >= 0) || !(qty > 0)) return;
      let id = ids[k++];
      const c = cid_(it.id);
      if (c) { if (have[c]) return; id = c; }
      have[id] = 1;
      rows.push({ id: id, time: num_(it.time) ? new Date(num_(it.time)) : '', acct: acct, asset: asset, side: it.side, price: price, qty: qty,
        amt: round_(price * qty, 2), fee: num_(it.fee) === null ? '' : num_(it.fee), exch: str_(it.exch), source: '匯入', logId: '', confirmed: '✓', note: str_(it.note),
        ccy: str_(it.ccy || ccy) ? normCcy_(it.ccy || ccy) : '', kind: REAL_KINDS.indexOf(str_(it.kind)) >= 0 ? str_(it.kind) : guessKind_(it.note) });
      n++;
    });
    if (!n) throw new Error('沒有可以匯入的資料（請檢查資產名稱、方向、價格與數量）');
    writeT_('REAL', rows);
  });
}

// ───────────────────────── 已結束項目（只記一個已實現金額） ─────────────────────────
function api_saveDone(d) {
  return mutate_(() => {
    ensureTable_('DONE');
    const name = str_(d.name), amt = num_(d.amt);
    if (!d.acct || !name || amt === null) throw new Error('請填帳戶、項目名稱與金額');
    const rows = readT_('DONE');
    let row = d.id ? rows.find(r => str_(r.id) === d.id) : null;
    if (d.id && !row && !(d._new && cid_(d.id))) throw new Error('找不到項目 ' + d.id);
    if (!row) { row = { id: d._new && cid_(d.id) ? cid_(d.id) : nextIds_('D', rows.map(r => r.id), 1)[0] }; rows.push(row); }
    Object.assign(row, { acct: str_(d.acct), name: name, amt: amt, ccy: normCcy_(d.ccy || 'TWD'), year: str_(d.year).slice(0, 12), note: str_(d.note) });
    writeT_('DONE', rows);
  });
}
function api_deleteDone(ids) {
  return mutate_(() => { const set = toSet_(ids); writeT_('DONE', readT_('DONE').filter(r => !set[str_(r.id)])); });
}

// ───────────────────────── 持倉／設定 ─────────────────────────
function api_saveHolding(h) {
  return mutate_(() => {
    if (!h.acct || !h.asset) throw new Error('請選帳戶與資產');
    const rows = readT_('HOLD');
    let r = rows.find(x => str_(x.acct) === h.acct && str_(x.asset) === h.asset);
    if (!r) { r = { acct: h.acct, asset: h.asset }; rows.push(r); }
    if (h.qty !== undefined) r.qty = num_(h.qty) === null ? '' : num_(h.qty);
    if (h.time !== undefined) r.time = num_(h.time) ? new Date(num_(h.time)) : '';
    if (h.note !== undefined) r.note = str_(h.note);
    if (h.mode !== undefined) r.mode = h.mode === '真實交易' ? '真實交易' : '手動';
    writeT_('HOLD', rows);
  });
}

function api_deleteHolding(acct, asset) {
  return mutate_(() => writeT_('HOLD', readT_('HOLD').filter(x => !(str_(x.acct) === acct && str_(x.asset) === asset))));
}

function api_saveSettings(s) {
  return mutate_(() => {
    const next = readSettings_();
    ['alertPct', 'feeRate'].forEach(k => { if (s[k] !== undefined && num_(s[k]) !== null) next[k] = num_(s[k]); });
    if (s.defExch !== undefined) next.defExch = String(s.defExch);
    writeSettings_(next);
  });
}

/** 帳戶頭像（動物） */
function api_setAvatar(acct, key) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    if (AVATARS.indexOf(key) < 0) throw new Error('沒有這個頭像');
    st.avatars[acct] = key;
    writeSettings_(st);
  });
}
/** 獲贈紀錄：每個帳戶一段純文字備忘（不計入資產） */
function api_saveGifts(acct, text) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    st.gifts[acct] = String(text || '').slice(0, 20000);
    writeSettings_(st);
  });
}
/** 現金流量：{ 資產: { rate 年利率 %, amt 一年金額, m 月份, off 不列入 } } */
const mon_ = a => (Array.isArray(a) ? a : []).map(num_).filter((x, i, l) => x >= 1 && x <= 12 && x % 1 === 0 && l.indexOf(x) === i).sort((x, y) => x - y);
function cleanCashflow_(map) {
  const o = {}; Object.keys(map || {}).slice(0, 200).forEach(k => { const t = map[k] || {}, r = num_(t.rate), a = num_(t.amt), m = mon_(t.m), x = {};
    if (r !== null && r >= 0 && r <= 1000) x.rate = r; else if (a !== null && a >= 0) x.amt = a; if (m.length) x.m = m; if (t.off) x.off = true; if (Object.keys(x).length) o[str_(k)] = x; });
  return o;
}
function api_saveCashflow(acct, map) {
  return mutate_(() => { const st = readSettings_(); if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct); st.cashflow[acct] = cleanCashflow_(map); writeSettings_(st); });
}
/** 股票最近一年多的配息（Yahoo，已含分割調整）：{ 資產: { sym, ccy, mult, d: [[除息日, 每股金額]…] } 或 { err } }。成功的快取 6 小時 */
function api_dividends(names) {
  const want = toSet_((names || []).slice(0, 80).map(str_)), rows = readAssetRows_().filter(a => want[a.name]), out = {}, cache = CacheService.getScriptCache();
  const items = rows.map(a => { let sym = null; try { sym = noPx_(a) || metalCode_(a) ? null : phYahooSymbol_(a); } catch (e) { /* 沒有代碼 */ } return { a: a, sym: sym, mult: (/\)\s*\*\s*(\d+(?:\.\d+)?)/.exec(String(a.gf || '')) || [0, 1])[1] * 1 || 1 }; });
  let left = []; items.forEach(x => { if (!x.sym) { out[x.a.name] = { err: '沒有代碼' }; return; } const c = cache.get('dv1:' + x.sym); if (c) { try { out[x.a.name] = Object.assign(JSON.parse(c), { mult: x.mult }); return; } catch (e) { /* 重抓 */ } } left.push(x); });
  ['query1', 'query2'].forEach((h, k) => {
    if (!left.length) return; if (k) Utilities.sleep(1500);
    let res = []; try { res = UrlFetchApp.fetchAll(left.map(x => ({ url: 'https://' + h + '.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(x.sym) + '?range=2y&interval=1mo&events=div', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' } }))); } catch (e) { console.warn('dividends', e); }
    left = left.filter((x, i) => {
      try {
        const r = res[i]; if (!r || r.getResponseCode() !== 200) { out[x.a.name] = { err: 'HTTP ' + (r ? r.getResponseCode() : '失敗') }; return true; }
        const c = JSON.parse(r.getContentText()).chart.result[0], ev = (c.events && c.events.dividends) || {}, from = Date.now() - 400 * 864e5;
        const d = Object.keys(ev).map(t => [num_(ev[t].date) || num_(t), num_(ev[t].amount)]).filter(z => z[0] * 1000 > from && z[1] > 0).sort((p, q) => p[0] - q[0]).map(z => [Utilities.formatDate(new Date(z[0] * 1000), 'Asia/Taipei', 'yyyy-MM-dd'), z[1]]);
        const o = { sym: x.sym, ccy: str_(c.meta && c.meta.currency).toUpperCase() || x.a.ccy, d: d };
        cache.put('dv1:' + x.sym, JSON.stringify(o), 21600); out[x.a.name] = Object.assign({}, o, { mult: x.mult }); return false;
      } catch (e) { out[x.a.name] = { err: '讀不懂資料' }; return true; }
    });
  });
  return out;
}
/** 年度資金入戶紀錄：每個帳戶一段純文字備忘（不計入資產） */
function api_saveInflow(acct, text) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    st.inflow[acct] = String(text || '').slice(0, 20000);
    writeSettings_(st);
  });
}
function api_saveNotes(acct, text) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    st.notes[acct] = String(text || '');
    writeSettings_(st);
  });
}

// ───────────────────────── AI 診斷 ─────────────────────────
/** API Key 存在「使用者屬性」（只有你自己的帳號讀得到），不會回傳到網頁 */
function aiCfg_() {
  const up = PropertiesService.getUserProperties();
  const model = up.getProperty('AI_MODEL');
  return { key: up.getProperty('ANTHROPIC_API_KEY') || '', model: AI_MODELS.some(m => m[0] === model) ? model : AI_MODELS[0][0],
    search: up.getProperty('AI_SEARCH') !== '0' };
}

function api_saveAi(c) {
  const up = PropertiesService.getUserProperties();
  if (c.clearKey) up.deleteProperty('ANTHROPIC_API_KEY');
  if (c.key) {
    const k = String(c.key).trim();
    if (!/^sk-ant-[A-Za-z0-9_\-]{20,}$/.test(k)) throw new Error('API Key 格式不對（應該是 sk-ant- 開頭）');
    up.setProperty('ANTHROPIC_API_KEY', k);
  }
  if (c.model && AI_MODELS.some(m => m[0] === c.model)) up.setProperty('AI_MODEL', c.model);
  if (c.search !== undefined) up.setProperty('AI_SEARCH', c.search ? '1' : '0');
  return api_load();
}

function aiSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(AI_SHEET);
  if (!sh) {
    sh = ss.insertSheet(AI_SHEET);
    sh.getRange(1, 1, 1, AI_COLS.length).setValues([AI_COLS]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 這個帳戶＋資產的歷次診斷（新到舊，最多 20 筆） */
function api_aiList(acct, asset) {
  const sh = ss_().getSheetByName(AI_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, AI_COLS.length).getValues()
    .filter(r => str_(r[2]) === acct && str_(r[3]) === asset)
    .map(r => ({ id: str_(r[0]), time: ms_(r[1]), model: str_(r[4]), content: String(r[5] || ''), sources: (() => { try { return JSON.parse(r[6] || '[]'); } catch (e) { return []; } })() }))
    .sort((a, b) => (b.time || 0) - (a.time || 0)).slice(0, 20);
}

function api_aiDelete(id) {
  const sh = ss_().getSheetByName(AI_SHEET);
  if (!sh || sh.getLastRow() < 2) return true;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (str_(ids[i][0]) === id) sh.deleteRow(i + 2);
  return true;
}

// Apps Script 的 UrlFetchApp 每個請求約 60 秒就會逾時，
// 所以診斷拆成三步（各自一次呼叫，網頁依序叫）：1 搜尋消息 → 2 掛單結構 → 3 市場、情境與建議
const AI_FAST_MODEL = 'claude-haiku-5-5';
const AI_BASE_RULES = [
  '你是一位專業、務實的加密貨幣與資產配置分析師，協助使用者檢視「階梯式限價掛單」計畫（賣單越漲越賣、買單越跌越買）。',
  '用繁體中文（台灣用語）、Markdown 回答，條理清楚、數字具體，不寒暄、不重複題目。',
  '只根據提供的資料推論，不要捏造數字；資料不足就直接說缺什麼。'
].join('\n');

function aiContext_(acct, asset) {
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const fmtD = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  const a = readAssets_().find(x => x.name === asset);
  if (!a) throw new Error('找不到資產 ' + asset);
  const orders = readOrders_().filter(o => o.acct === acct && o.asset === asset);
  const logs = readT_('LOG').filter(l => str_(l.acct) === acct && str_(l.asset) === asset);
  const hold = readT_('HOLD').find(h => str_(h.acct) === acct && str_(h.asset) === asset);
  const st = readSettings_();
  const cur = a.price;
  const L = [];
  L.push(`今天：${Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')}（${tz}）`);
  L.push(`帳戶：${acct}　資產：${asset}　現價：${cur || '未知'} ${a.ccy}（來源：${a.source || '無'}）。以下所有價格與金額都以 ${a.ccy} 計價。`);
  {
    const br = holdBreak_(acct, readT_('HOLD'), readT_('REAL'))[asset], cs = custSums_(acct)[asset];
    if (cs !== undefined) L.push(`目前持倉：${round_(cs, a.qd)} ${asset}（各保管處加總）${cur ? '，市值約 ' + Math.round(cs * cur) + ' ' + a.ccy : ''}`);
    else if (br) {
      const est = br.base + br.buy - br.sell;
      L.push(`估計目前持倉：${round_(est, a.qd)} ${asset}（基準 ${br.base}${br.t0 ? ' @ ' + Utilities.formatDate(new Date(br.t0), tz, 'yyyy-MM-dd') : '（沒有基準時間，全部真實交易都算）'}，之後買入 ${round_(br.buy, a.qd)}、賣出 ${round_(br.sell, a.qd)}）${cur ? '，市值約 ' + Math.round(est * cur) + ' ' + a.ccy : ''}`);
    } else L.push('持倉：使用者尚未設定');
  }

  [['賣', '賣單（價格由低到高）'], ['買', '買單（價格由高到低）']].forEach(sd => {
    const os = orders.filter(o => o.side === sd[0]).sort((x, y) => sd[0] === '買' ? y.price - x.price : x.price - y.price);
    if (!os.length) { L.push(`\n${sd[1]}：無`); return; }
    const by = s => os.filter(o => o.status === s);
    const q = l => round_(l.reduce((x, o) => x + (o.qty || 0), 0), a.qd), v = l => Math.round(l.reduce((x, o) => x + (o.qty || 0) * o.price, 0));
    L.push(`\n${sd[1]}：共 ${os.length} 張；已成交 ${by(ST.FILLED).length} 張 ${q(by(ST.FILLED))}；已掛單 ${by(ST.PLACED).length} 張 ${q(by(ST.PLACED))}；規劃 ${by(ST.PLAN).length} 張 ${q(by(ST.PLAN))}；暫停 ${by(ST.PAUSED).length} 張。未成交（已掛＋規劃）價值約 ${v(by(ST.PLAN).concat(by(ST.PLACED)))} ${a.ccy}`);
    L.push('價格 | 數量 | 狀態 | 距現價');
    os.slice(0, 150).forEach(o => L.push(`${o.price} | ${o.qty} | ${o.status} | ${cur ? ((o.price / cur - 1) * 100).toFixed(1) + '%' : ''}`));
    if (os.length > 150) L.push(`…（其餘 ${os.length - 150} 張省略）`);
  });
  const sum2 = side => { const l = logs.filter(x => str_(x.side) === side); const q = l.reduce((x, t) => x + (num_(t.qty) || 0), 0), v = l.reduce((x, t) => x + (num_(t.qty) || 0) * (num_(t.price) || 0), 0); return `${l.length} 筆，數量 ${round_(q, a.qd)}，金額 ${Math.round(v)} ${a.ccy}${q ? '，均價 ' + pxRound_(v / q, a.pd) : ''}`; };
  L.push(`\n成交紀錄：賣出 ${sum2('賣')}；買入 ${sum2('買')}。（沒有日期的是 2026 年以前從原表匯入的）`);
  const recent = logs.filter(l => l.time instanceof Date).sort((x, y) => y.time - x.time).slice(0, 10);
  if (recent.length) { L.push('最近成交：'); recent.forEach(l => L.push(`${fmtD(l.time)} ${str_(l.side)} ${num_(l.qty)} @ ${num_(l.price)}`)); }
  const reals = readT_('REAL').filter(r => str_(r.acct) === acct && str_(r.asset) === asset);
  if (reals.length) {
    // 紀錄若用別的幣別（例如台幣買的），依交易當天匯率換成資產的計價幣別
    const need = reals.filter(r => str_(r.ccy) && normCcy_(r.ccy) !== a.ccy && r.time instanceof Date).map(r => fmtD(r.time));
    let hist = {}; try { hist = need.length ? fxHist_(need) : {}; } catch (e) { hist = {}; }
    const latest = need.length ? fxLatest_() : null;
    const rate = (c, d) => c === 'USD' ? 1 : (hist[d] && hist[d][c]) || (latest && latest[c]) || null;
    const px = r => { const c = str_(r.ccy) ? normCcy_(r.ccy) : a.ccy; if (c === a.ccy) return num_(r.price) || 0; const d = r.time instanceof Date ? fmtD(r.time) : ''; const f = rate(c, d), t = rate(a.ccy, d); return f && t ? (num_(r.price) || 0) / f * t : 0; };
    const rb = reals.filter(r => str_(r.side) === '買'), rs = reals.filter(r => str_(r.side) === '賣');
    const q = l => l.reduce((x, t) => x + (num_(t.qty) || 0), 0), v = l => l.reduce((x, t) => x + (num_(t.qty) || 0) * px(t), 0);
    const fiat = reals.filter(r => realKind_(r.kind, r.note) === '法幣');
    const net = v(fiat.filter(r => str_(r.side) === '買')) - v(fiat.filter(r => str_(r.side) === '賣'));
    const gain = q(reals.filter(r => realKind_(r.kind, r.note) === '收益' && str_(r.side) === '買'));
    L.push(`\n真實交易紀錄（使用者實際成交的買賣，含掛單以外的交易）：買入 ${rb.length} 筆 ${round_(q(rb), a.qd)}（均價 ${q(rb) ? pxRound_(v(rb) / q(rb), a.pd) : '-'}）；賣出 ${rs.length} 筆 ${round_(q(rs), a.qd)}（均價 ${q(rs) ? pxRound_(v(rs) / q(rs), a.pd) : '-'}）；淨部位 ${round_(q(rb) - q(rs), a.qd)} ${asset}；法幣淨投入（只算用錢買賣，不含幣幣交換與轉帳）${net > 0 ? round_(net, 0) + ' ' + a.ccy : '已全部回本（多收回 ' + round_(-net, 0) + ' ' + a.ccy + '）'}${gain ? '；其中額外取得（質押收益、空投、贈與，零成本）' + round_(gain, a.qd) + ' ' + asset : ''}`);
    const rr = reals.filter(r => r.time instanceof Date).sort((x, y) => y.time - x.time).slice(0, 8);
    if (rr.length) { L.push('最近真實交易：'); rr.forEach(r => L.push(`${fmtD(r.time)} ${str_(r.side)} ${num_(r.qty)} @ ${pxRound_(px(r), a.pd)}${str_(r.note) ? '（' + str_(r.note).slice(0, 30) + '）' : ''}`)); }
  }
  const note = (st.notes[acct] || '').trim();
  L.push(`\n使用者的策略筆記：${note ? '\n' + note.slice(0, 2000) : '（無）'}`);
  return L.join('\n');
}

/**
 * 5.5 世代的模型預設會先「思考」，思考的 token 也算在 max_tokens 裡，
 * 而且會拉長回應時間（Apps Script 每次連線約 60 秒上限）。這裡依模型把思考關掉或壓低：
 * Haiku → 關閉；Sonnet → between_tools（不先思考）；Opus 無法關閉 → effort 設 low 並多留額度。
 */
function thinkingFor_(model) {
  if (/haiku/.test(model)) return { thinking: { type: 'disabled' } };
  if (/sonnet/.test(model)) return { thinking: { type: 'between_tools' } };
  if (/opus/.test(model)) return { output_config: { effort: 'low' }, extraTokens: 6000 };
  return {};
}

/** 呼叫一次 Claude（含 pause_turn 續跑）；回傳 { text, sources, usage, stop } */
function claude_(cfg, o) {
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const model = o.model || cfg.model, th = thinkingFor_(model);
  const base = { model: model, max_tokens: (o.maxTokens || 2000) + (th.extraTokens || 0), system: o.system };
  if (th.thinking) base.thinking = th.thinking;
  if (th.output_config) base.output_config = th.output_config;
  let fellBack = false;
  if (o.search) base.tools = [{ type: 'web_search_20250305', name: 'web_search', max_uses: o.search, user_location: { type: 'approximate', timezone: tz } }];
  const first = o.messages || [{ role: 'user', content: o.prompt }];
  let all = [], data = null;
  const usage = { input: 0, output: 0, searches: 0 };
  for (let round = 0; round < 4; round++) {
    const msgs = all.length ? first.concat([{ role: 'assistant', content: all }]) : first;
    let res;
    try {
      res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-api-key': cfg.key, 'anthropic-version': '2023-06-01' },
        payload: JSON.stringify(Object.assign({}, base, { messages: msgs }))
      });
    } catch (e) {
      const to = /timeout|timed out|逾時/i.test(e.message);
      throw new Error((o.label || 'AI') + (to ? ' 超過 Google 的 60 秒連線上限。' : ' 連線失敗：' + e.message + '。') +
        '再按一次通常就會過；常發生的話，到「設定 → AI 診斷」改用 Haiku 或關掉網路搜尋。');
    }
    const code = res.getResponseCode(), text = res.getContentText();
    try { data = JSON.parse(text); } catch (e) { data = null; }
    if (code === 400 && !fellBack && (base.thinking || base.output_config) && data && data.error && /thinking|effort|output_config/i.test(data.error.message || '')) {
      // 萬一這個模型不接受上面的思考設定：拿掉設定、加大額度再試一次
      console.warn('thinking config rejected, retrying without it:', data.error.message);
      delete base.thinking; delete base.output_config; base.max_tokens += 8000; fellBack = true; round--; continue;
    }
    if (code !== 200) {
      const m = data && data.error ? data.error.message : text.slice(0, 300);
      if (code === 401) throw new Error('API Key 無效或已撤銷（401）。請到設定重新填入。');
      if (code === 429 || code === 529) throw new Error('Anthropic 目前忙碌或達到速率上限（' + code + '），稍後再試。');
      if (code === 400 && /credit balance/i.test(m)) throw new Error('Anthropic 帳戶餘額不足，請到 Claude Console 的 Billing 加值。（' + m + '）');
      throw new Error('Anthropic API 錯誤 ' + code + '：' + m);
    }
    all = all.concat(data.content || []);
    if (data.usage) { usage.input += data.usage.input_tokens || 0; usage.output += data.usage.output_tokens || 0; if (data.usage.server_tool_use) usage.searches += data.usage.server_tool_use.web_search_requests || 0; }
    if (data.stop_reason !== 'pause_turn') break;
  }
  const sources = (o.sources || []).slice(), idx = {};
  sources.forEach((s, i) => idx[s.url] = i + 1);
  let out = '';
  all.forEach(b => {
    if (b.type === 'web_search_tool_result' && b.content && b.content.error_code) console.warn('web_search error', b.content.error_code);
    if (b.type !== 'text') return;
    out += b.text;
    const refs = [];
    (b.citations || []).forEach(c => {
      if (!c.url) return;
      if (!idx[c.url]) { sources.push({ url: c.url, title: c.title || c.url }); idx[c.url] = sources.length; }
      if (refs.indexOf(idx[c.url]) < 0) refs.push(idx[c.url]);
    });
    if (refs.length && !o.raw) out += refs.map(n => `[${n}]`).join('');
  });
  return { text: out.trim(), sources: sources, usage: usage, stop: data && data.stop_reason };
}

// ───────────────────────── 各分頁的 AI 診斷（可以接著聊） ─────────────────────────
// 網頁把「目前畫面上看到的內容」整理成文字送來；第一次先用 Haiku 搜尋相關資產的近期消息（可關），
// 再用你選的模型分析；之後每一句追問都帶著同一份畫面內容與對話紀錄。對話紀錄只存在你的瀏覽器。
const PAGE_AI = {
  overview: ['資產總覽', '整體資產配置診斷：集中度與單一資產風險、各類別與幣別曝險、流動性（現金與可變現資產）、負債與槓桿、近期淨資產走勢；結合市場情況，給出 3–6 點具體、可執行的配置或再平衡建議（附優先順序 高／中／低）。'],
  real: ['真實交易紀錄', '交易行為檢討：持倉成本與法幣淨投入、買賣時機與價格分布、加減碼節奏、幣幣與轉帳的影響、目前部位相對市況的風險；給出 3–6 點具體建議（何時、什麼價位、多少數量，附優先順序）。'],
  sim: ['掛單模擬', '評估畫面上這組階梯掛單參數：價格區間是否合理（相對現價、波動與關鍵價位）、張數與間距、數量分配曲線、總量占持倉的比例，以及上漲／盤整／下跌各情境下的結果；給出具體的參數調整建議（區間、張數、倍數、總量）。'],
  orders: ['掛單簿', '掛單結構評估：各資產買賣掛單的價格分布與密度、距現價、已掛單與規劃單是否合理、有沒有該掛未掛／該撤的單、賣超過持倉或買單資金不足、太集中或斷層；給出具體要新增、撤掉或調整的價位與數量（附優先順序）。'],
  trades: ['成交狀態', '掛單計畫的執行回顧：已成交的賣出與買入（數量、均價、兌現金額）、待賣待買的規模、完成度與節奏；結合市況判斷接下來可能先成交哪一側，並給出後續調整建議。']
};
function api_pageAi(acct, page, ctx, news, history) {
  const cfg = aiNeedKey_(), pg = PAGE_AI[page];
  if (!pg) throw new Error('這個分頁沒有 AI 診斷');
  const st = readSettings_();
  if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const note = (st.notes[acct] || '').trim();
  const first = `今天：${today}（${tz}）　帳戶：${acct}　分頁：${pg[0]}\n\n=== 使用者目前畫面上的內容 ===\n${String(ctx || '').slice(0, 30000)}\n\n` +
    `=== 使用者的策略筆記 ===\n${note ? note.slice(0, 2000) : '（無）'}\n\n` +
    `=== 近期市場消息（已搜尋整理）===\n${news && news.text ? news.text : (cfg.search ? '（這次沒有找到消息）' : '（使用者關閉了網路搜尋）')}\n\n` +
    `請做：${pg[1]}\n先用一到兩句話給結論，再分段說明。約 600–900 字。引用消息時保留原本的 [數字] 標記。最後單獨一行：「以上為 AI 依資料產生的參考意見，不構成投資建議。」`;
  const hist = (Array.isArray(history) ? history : []).filter(m => m && (m.role === 'user' || m.role === 'assistant') && str_(m.content))
    .map(m => ({ role: m.role, content: String(m.content).slice(0, 12000) }));
  // 對話太長就只留最近的部分（第一則畫面內容永遠保留）
  while (hist.length > 2 && hist.reduce((n, m) => n + m.content.length, 0) > 50000) hist.splice(0, 2);
  if (hist.length && hist[0].role !== 'assistant') hist.unshift({ role: 'assistant', content: '（前面的對話已省略）' });
  const followUp = hist.length > 0;
  const r = claude_(cfg, {
    label: 'AI 診斷（' + pg[0] + '）', maxTokens: followUp ? 2500 : 4000, raw: false,
    search: followUp && cfg.search ? 2 : 0, sources: (news && news.sources) || [],
    system: AI_BASE_RULES.replace('協助使用者檢視「階梯式限價掛單」計畫（賣單越漲越賣、買單越跌越買）。', '協助使用者管理個人資產與「階梯式限價掛單」計畫（賣單越漲越賣、買單越跌越買）。') +
      '\n使用者正在看「' + pg[0] + '」分頁，畫面內容在第一則訊息裡。使用者的持倉、價格、金額只用畫面上的數字；市場、產業、總經與資產本身的背景可以用你的知識，並和最新消息互相印證。之後的追問請直接回答、精簡具體；需要最新市場資訊時才用網路搜尋。',
    messages: [{ role: 'user', content: first }].concat(hist)
  });
  if (!r.text) throw new Error('AI 沒有回傳內容（' + r.stop + '），請再試一次');
  return { text: r.text + (r.stop === 'max_tokens' ? '\n\n（內容過長被截斷）' : ''), sources: r.sources, usage: r.usage, model: cfg.model };
}
/** 分頁 AI 的第一步：搜尋畫面上這些資產的近期消息（Haiku，較快） */
function api_pageAiNews(assets) {
  const cfg = aiNeedKey_();
  if (!cfg.search) return { text: '', sources: [] };
  const list = (Array.isArray(assets) ? assets : []).map(str_).filter(Boolean).slice(0, 12);
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const r = claude_(cfg, {
    label: '搜尋市場消息', model: AI_FAST_MODEL, maxTokens: 2500, search: 3,
    system: '你是金融研究助理。用網路搜尋找出資料，整理成精簡的繁體中文重點，每點都附日期。不要給投資建議。',
    prompt: `今天是 ${Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')}。請搜尋最近 1–4 週和這些資產最相關的重要資訊：${list.join('、') || '全球市場'}。` +
      '整理成 8–12 條重點（每條一行，開頭寫日期），涵蓋：價格與資金流、總體經濟（利率、通膨、美元、流動性、監管）、個別資產的重大消息。最後一行寫「整體氛圍：偏多／中性／偏空」並用一句話說明。總長 600 字以內。'
  });
  return { text: r.text, sources: r.sources, usage: r.usage };
}
function aiNeedKey_() {
  const cfg = aiCfg_();
  if (!cfg.key) throw new Error('請先到「設定 → AI 診斷」填入 Anthropic API Key');
  return cfg;
}

/**
 * 診斷的其中一步（網頁依序呼叫 news → p1 → p2）。
 * news：搜尋近期消息，整理成重點（用 Haiku，比較快）
 * p1：現況摘要＋掛單結構評估
 * p2：一句話結論、市場面、情境、建議；組合全文並存檔
 */
function api_aiStep(acct, asset, step, prev) {
  const cfg = aiNeedKey_();
  prev = prev || {};
  if (step === 'news') {
    if (!cfg.search) return { text: '', sources: [], usage: null };
    const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
    const r = claude_(cfg, {
      label: '第 1 步（搜尋消息）', model: AI_FAST_MODEL, maxTokens: 2500, search: 3,
      system: '你是金融研究助理。用網路搜尋找出資料，整理成精簡的繁體中文重點，每點都附日期。不要給投資建議。',
      prompt: `今天是 ${Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')}。請搜尋「${asset}」最近 1–4 週的重要資訊，整理成 8–12 條重點（每條一行，開頭寫日期），分三類：\n` +
        `### 價格、資金流與市場情緒\n### 總體經濟（利率、通膨、美元、流動性、監管）\n### 科技與產業發展\n最後一行寫「整體氛圍：偏多／中性／偏空」並用一句話說明。總長 500 字以內。`
    });
    return { text: r.text, sources: r.sources, usage: r.usage };
  }
  const ctx = aiContext_(acct, asset);
  if (step === 'p1') {
    const r = claude_(cfg, {
      label: '第 2 步（掛單結構）', maxTokens: 3500, system: AI_BASE_RULES,
      prompt: ctx + '\n\n請只輸出以下兩段（合計約 400–700 字）：\n' +
        '## 現況摘要\n（價格位置、持倉、已實現的賣出／買入、目前在階梯的哪一段）\n' +
        '## 掛單結構評估\n（價格分布與密度、距現價、每張數量的曲線形狀、未成交占持倉比例、均價；有沒有賣超過持倉、買單資金是否足夠、有沒有太集中或斷層）'
    });
    if (!r.text) throw new Error('第 2 步沒有回傳內容（' + r.stop + (r.stop === 'max_tokens' ? '：模型思考用完了額度' : '') + '），請再試一次或改用其他模型');
    return { text: r.text + (r.stop === 'max_tokens' ? '\n\n（這段內容過長被截斷）' : ''), usage: r.usage };
  }
  if (step === 'p2') {
    const news = prev.news || { text: '', sources: [] };
    const r = claude_(cfg, {
      label: '第 3 步（市場、情境與建議）', maxTokens: 4000, system: AI_BASE_RULES, sources: news.sources,
      prompt: ctx + '\n\n=== 前一步的分析 ===\n' + (prev.p1 || '（無）') +
        '\n\n=== 近期消息摘要 ===\n' + (news.text || '（使用者關閉了網路搜尋，沒有最新消息；請在市場段落說明這點，只做一般性的提醒）') +
        '\n\n請接著輸出以下段落（合計約 600–900 字）：\n' +
        '## 一句話結論\n（綜合以上，一到兩句）\n' +
        '## 市場、總經與科技面\n（根據消息摘要說明對這個資產的影響；引用消息時保留原本的 [數字] 標記與日期）\n' +
        '## 情境推演\n（上漲、盤整、下跌各一小段：會成交哪些掛單、兌現多少、剩多少持倉或要多少資金）\n' +
        '## 具體建議\n（3–6 點，可直接執行，附價格區間或數量，標註優先順序 高／中／低）\n' +
        '最後單獨一行：「以上為 AI 依資料產生的參考意見，不構成投資建議。」'
    });
    if (!r.text) throw new Error('第 3 步沒有回傳內容（' + r.stop + (r.stop === 'max_tokens' ? '：模型思考用完了額度' : '') + '），請再試一次或改用其他模型');
    // 把「一句話結論」移到最前面
    let t2 = r.text, concl = '';
    const m = /(^|\n)##\s*一句話結論[^\n]*\n([\s\S]*?)(?=\n##\s|$)/.exec(t2);
    if (m) { concl = '## 一句話結論\n' + m[2].trim(); t2 = (t2.slice(0, m.index) + t2.slice(m.index + m[0].length)).trim(); }
    const content = [concl, prev.p1 || '', t2].filter(Boolean).join('\n\n') + (r.stop === 'max_tokens' ? '\n\n（內容過長被截斷）' : '');
    const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
    const sh = aiSheet_();
    const id = 'A' + Date.now();
    const safe = t => /^[=+\-@]/.test(t) ? "'" + t : t;   // 避免被試算表當成公式
    sh.appendRow([id, new Date(), acct, asset, cfg.model + (cfg.search ? '+search' : ''), safe(content.slice(0, 45000)), JSON.stringify(r.sources)]);
    return { id: id, time: Date.now(), model: cfg.model, content: content, sources: r.sources, usage: r.usage, tz: tz };
  }
  throw new Error('未知的步驟 ' + step);
}

// ───────────────────────── 帳戶 ─────────────────────────

function cleanAcct_(n) {
  n = str_(n).replace(/[,，|]/g, '');
  if (!n) throw new Error('帳戶名稱不能空白');
  if (n.length > 20) throw new Error('帳戶名稱最多 20 個字');
  return n;
}

function api_addAccount(name) {
  return mutate_(() => {
    const st = readSettings_(), n = cleanAcct_(name);
    if (st.accounts.indexOf(n) >= 0) throw new Error('已經有帳戶「' + n + '」');
    st.accounts.push(n);
    writeSettings_(st);
  });
}

/** 改名：掛單、成交紀錄、持倉、組參數、筆記全部跟著改 */
function api_renameAccount(oldName, newName) {
  return mutate_(() => {
    const st = readSettings_(), n = cleanAcct_(newName), i = st.accounts.indexOf(oldName);
    if (i < 0) throw new Error('找不到帳戶 ' + oldName);
    if (n === oldName) return;
    if (st.accounts.indexOf(n) >= 0) throw new Error('已經有帳戶「' + n + '」');
    st.accounts[i] = n;
    if (st.notes[oldName] !== undefined) { st.notes[n] = st.notes[oldName]; delete st.notes[oldName]; }
    if (st.gifts[oldName] !== undefined) { st.gifts[n] = st.gifts[oldName]; delete st.gifts[oldName]; }
    if (st.cashflow[oldName] !== undefined) { st.cashflow[n] = st.cashflow[oldName]; delete st.cashflow[oldName]; }
    if (st.inflow[oldName] !== undefined) { st.inflow[n] = st.inflow[oldName]; delete st.inflow[oldName]; }
    if (st.avatars[oldName] !== undefined) { st.avatars[n] = st.avatars[oldName]; delete st.avatars[oldName]; }
    if (st.pw[oldName]) { delete st.pw[oldName]; }
    if (st.custody[oldName] !== undefined) { st.custody[n] = st.custody[oldName]; delete st.custody[oldName]; }
    if (st.reminders[oldName] !== undefined) { st.reminders[n] = st.reminders[oldName]; delete st.reminders[oldName]; }
    Object.keys(st.labkv).forEach(k => { if (k.split('|')[0] === oldName) { st.labkv[n + k.slice(oldName.length)] = st.labkv[k]; delete st.labkv[k]; } });   // 雜湊含帳戶名稱，改名後密碼失效，需重設
    const aiSh = ss_().getSheetByName(AI_SHEET);
    if (aiSh && aiSh.getLastRow() >= 2) {
      const rg = aiSh.getRange(2, 3, aiSh.getLastRow() - 1, 1), v = rg.getValues();
      if (v.some(r => str_(r[0]) === oldName)) rg.setValues(v.map(r => [str_(r[0]) === oldName ? n : r[0]]));
    }
    docRows_().forEach(d => { if (d.acct === oldName) ss_().getSheetByName(DOC_SHEET).getRange(d.row, 2).setValue(n); });
    { const lab = readLab_(); if (lab.some(x => x.acct === oldName)) { lab.forEach(x => { if (x.acct === oldName) x.acct = n; }); writeLab_(lab); } }
    ['ORD', 'LOG', 'REAL', 'DONE', 'HOLD', 'GRP'].forEach(t => {
      const rows = readT_(t);
      let touched = false;
      rows.forEach(r => { if (str_(r.acct) === oldName) { r.acct = n; touched = true; } });
      if (touched) writeT_(t, rows);
    });
    writeSettings_(st);
  });
}

/** 刪除帳戶：連同它的掛單、成交紀錄、持倉、組參數與筆記 */
function api_deleteAccount(name) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(name) < 0) throw new Error('找不到帳戶 ' + name);
    if (st.accounts.length <= 1) throw new Error('至少要保留一個帳戶');
    st.accounts = st.accounts.filter(a => a !== name);
    delete st.notes[name]; delete st.pw[name]; delete st.gifts[name]; delete st.inflow[name]; delete st.cashflow[name]; delete st.avatars[name];
    delete st.custody[name]; delete st.reminders[name];
    Object.keys(st.labkv).forEach(k => { if (k.split('|')[0] === name) delete st.labkv[k]; });
    const aiSh = ss_().getSheetByName(AI_SHEET);
    if (aiSh && aiSh.getLastRow() >= 2) {
      const v = aiSh.getRange(2, 3, aiSh.getLastRow() - 1, 1).getValues();
      for (let i = v.length - 1; i >= 0; i--) if (str_(v[i][0]) === name) aiSh.deleteRow(i + 2);
    }
    docDrop_(d => d.acct === name);
    { const lab = readLab_(), kl = lab.filter(x => x.acct !== name); if (kl.length !== lab.length) writeLab_(kl); }
    ['ORD', 'LOG', 'REAL', 'DONE', 'HOLD', 'GRP'].forEach(t => {
      const rows = readT_(t), keep = rows.filter(r => str_(r.acct) !== name);
      if (keep.length !== rows.length) writeT_(t, keep);
    });
    writeSettings_(st);
  });
}

function api_saveAssets(list) {
  return mutate_(() => {
    const seen = {};
    const prev = {}; readAssetRows_().forEach(a => prev[a.name] = a);
    const rows = (list || []).map(a => {
      const name = assetName_(a.name), o = prev[name] || {};
      const manual = num_(a.manual) === null ? '' : num_(a.manual);
      return { name: name, gf: str_(a.gf).replace(/^=+/, '').trim(), cg: str_(a.cg).toLowerCase(),
        manual: manual, qd: intOr_(a.qd, 4), pd: intOr_(a.pd, 2), note: str_(a.note), logo: str_(a.logo), ccy: normCcy_(a.ccy), unit: str_(a.unit).slice(0, 6),
        cat: a.cat !== undefined ? normCat_(a.cat, a.cg) : (o.cat || normCat_('', a.cg)),
        // 手動價格改了就記下日期（沒改就保留原本的日期）
        mdate: a.mdate !== undefined ? dateStr_(a.mdate) : (manual !== '' && manual === o.manual ? (o.mdate || '') : (manual !== '' ? todayStr_() : '')) };
    }).filter(a => a.name && !seen[a.name] && (seen[a.name] = 1));
    if (!rows.length) throw new Error('至少要有一個資產');
    // 已有掛單或成交紀錄的資產不能改計價幣別（舊的價格會被誤當成新幣別）
    const old = {}; readAssetRows_().forEach(a => old[a.name] = a.ccy);
    const used = {}; readT_('ORD').concat(readT_('LOG'), readT_('REAL')).forEach(r => used[str_(r.asset)] = 1);
    rows.forEach(a => { if (old[a.name] && old[a.name] !== a.ccy && used[a.name]) throw new Error(`${a.name} 已經有掛單或成交紀錄，不能把計價幣別從 ${old[a.name]} 改成 ${a.ccy}`); });
    writeAssets_(rows);
    CacheService.getScriptCache().remove(cgCacheKey_(rows.filter(a => !metalCode_(a) && !noPx_(a)).map(a => a.cg).filter(Boolean)));
  });
}

// ── 公司圖示：用各公司官網的網站圖示（favicon），存成 data URI 寫進資產的「圖示」欄 ──
// 不會自己畫 logo；只是把官網提供的圖示抓下來存著。圖示欄填「網址」就直接用，填「網域」（例如 apple.com）就抓它的網站圖示。
const LOGO_DOMAINS = {
  MSTR: 'strategy.com', '易方达沪深300': 'efunds.com.cn', '騰訊控股': 'tencent.com', '兆豐金': 'megabank.com.tw', '台積電': 'tsmc.com',
  GOOGL: 'google.com', GOOG: 'google.com', AAPL: 'apple.com', TSLA: 'tesla.com', 'BRK.B': 'berkshirehathaway.com', 'BRK.A': 'berkshirehathaway.com',
  MSFT: 'microsoft.com', NVDA: 'nvidia.com', AMZN: 'amazon.com', META: 'meta.com', NFLX: 'netflix.com', AMD: 'amd.com', COIN: 'coinbase.com', TSM: 'tsmc.com'
};
function logoDomain_(a) {
  const v = str_(a.logo);
  if (/^[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(v)) return v.toLowerCase();
  if (v && !/^data:/.test(v)) return '';   // 使用者自己填的圖片網址，不動
  const m = /#([a-z0-9.-]+)$/i.exec(v);       // 之前抓的時候把網域記在 data URI 後面
  if (m) return m[1].toLowerCase();
  return LOGO_DOMAINS[a.name] || LOGO_DOMAINS[String(a.name).toUpperCase()] || '';
}
function fetchFavicon_(domain) {
  const urls = ['https://www.google.com/s2/favicons?domain=' + encodeURIComponent(domain) + '&sz=64',
    'https://icons.duckduckgo.com/ip3/' + encodeURIComponent(domain) + '.ico'];
  for (let i = 0; i < urls.length; i++) {
    try {
      const res = UrlFetchApp.fetch(urls[i], { muteHttpExceptions: true, followRedirects: true });
      if (res.getResponseCode() !== 200) continue;
      const blob = res.getBlob(), bytes = blob.getBytes();
      let type = String(blob.getContentType() || '');
      if (!/^image\//.test(type)) type = /\.ico$/.test(urls[i]) ? 'image/x-icon' : 'image/png';
      if (bytes.length < 80 || bytes.length > 30000) continue;   // 空圖或太大（試算表一格最多 5 萬字）
      return 'data:' + type + ';base64,' + Utilities.base64Encode(bytes);
    } catch (e) { /* 試下一個來源 */ }
  }
  return '';
}
/** 幫沒有圖示的資產抓公司圖示（force=true 則連已經有的也重抓；只處理有網域可查的） */
function api_fetchLogos(opt) {
  opt = opt || {};
  const rows = readAssetRows_().map(a => ({ name: a.name, gf: a.gf, cg: a.cg, manual: a.manual, qd: a.qd, pd: a.pd, note: a.note, logo: a.logo, ccy: a.ccy, unit: a.unit, cat: a.cat, mdate: a.mdate }));
  const done = [], skip = [], fail = [];
  rows.forEach(a => {
    const d = logoDomain_(a);
    if (!d) { skip.push(a.name); return; }
    if (!opt.force && /^data:/.test(str_(a.logo))) { skip.push(a.name); return; }
    const uri = fetchFavicon_(d);
    if (uri) { a.logo = uri + '#' + d; done.push(a.name); } else fail.push(a.name + '（' + d + '）');
  });
  if (done.length) mutate_(() => writeAssets_(rows));
  return { done: done, skip: skip, fail: fail };
}

/** 更新手動價格（基金淨值、不動產估值…）；price 空白 = 取消手動價格。date 預設今天 */
function api_setManualPrice(name, price, date) {
  return mutate_(() => {
    const rows = readAssetRows_();
    const a = rows.find(x => x.name === name);
    if (!a) throw new Error('找不到資產 ' + name);
    const p = num_(price);
    if (p !== null && !(p > 0)) throw new Error('價格要大於 0');
    a.manual = p === null ? '' : p;
    a.mdate = p === null ? '' : (dateStr_(date) || todayStr_());
    writeAssets_(rows.map(x => Object.assign({}, x, { gfPrice: '' })));
  });
}
function todayStr_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd'); }

/**
 * 一次匯入一個帳戶的資產清單（在 Apps Script 編輯器從一次性腳本呼叫，不從網頁呼叫）。
 * items = [{ name, cat, qty, cfg: { gf, cg, ccy, unit, qd, pd, manual, mdate, note } }]
 * - 資產不存在 → 依 cfg 新增；已存在 → 只更新類別（cfg.manual 有給時也更新手動價格與日期），其他設定不動
 * - 持倉：跟隨真實交易紀錄的不動；手動持倉和清單相差 0.1% 以內的不動（避免四捨五入的數字蓋掉精確值）；其餘設成清單的數量、基準時間＝現在
 */
function importPortfolio(acct, items, opt) {
  opt = opt || {};
  const log = [];
  mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) { st.accounts.push(acct); writeSettings_(st); log.push('建立帳戶 ' + acct); }
    // 舊名稱 → 新名稱（item.rename: ['舊名', …]）
    (items || []).forEach(it => {
      const have = readAssetRows_().map(a => a.name), nu = assetName_(it.name);
      if (have.indexOf(nu) >= 0) return;
      const old = (it.rename || []).find(o => have.indexOf(o) >= 0);
      if (old) { renameAsset_(old, nu); log.push('改名 ' + old + ' → ' + nu); }
    });
    const assets = readAssetRows_().map(a => Object.assign({}, a, { gfPrice: '' }));
    const byName = {}; assets.forEach(a => byName[a.name.toUpperCase()] = a);
    const holds = readT_('HOLD');
    const now = new Date();
    (items || []).forEach(it => {
      const name = assetName_(it.name), c = it.cfg || {};
      let a = byName[name.toUpperCase()];
      if (!a) {
        a = { name: name, gf: str_(c.gf), cg: str_(c.cg).toLowerCase(), manual: num_(c.manual) === null ? '' : num_(c.manual), qd: intOr_(c.qd, 4), pd: intOr_(c.pd, 2),
          gfPrice: '', note: str_(it.note !== undefined ? it.note : c.note), logo: '', ccy: normCcy_(c.ccy), unit: str_(c.unit).slice(0, 6), cat: normCat_(it.cat, c.cg), mdate: num_(c.manual) > 0 ? (dateStr_(c.mdate) || todayStr_()) : '' };
        assets.push(a); byName[name.toUpperCase()] = a; log.push('新增資產 ' + name + '（' + a.cat + '，' + a.ccy + '）');
      } else {
        if (it.cat) a.cat = normCat_(it.cat, a.cg);
        if (it.note !== undefined && str_(it.note) !== a.note) { a.note = str_(it.note); log.push(name + ' 備註 → ' + a.note); }
        Object.keys(it.set || {}).forEach(k => { if (['gf', 'cg', 'unit', 'qd', 'pd'].indexOf(k) >= 0 && String(a[k]) !== String(it.set[k])) { a[k] = it.set[k]; log.push(name + ' ' + k + ' → ' + (it.set[k] === '' ? '（清空）' : it.set[k])); } });
        if (num_(c.manual) > 0 && num_(c.manual) !== a.manual) { a.manual = num_(c.manual); a.mdate = dateStr_(c.mdate) || todayStr_(); log.push(name + ' 手動價格 → ' + a.manual); }
      }
      const q = num_(it.qty);
      if (q === null) return;
      let h = holds.find(x => str_(x.acct) === acct && str_(x.asset) === a.name);
      if (h && str_(h.mode) === '真實交易') { log.push(a.name + '：持倉跟隨真實交易紀錄，沒有改（清單是 ' + q + '）'); return; }
      if (h && num_(h.qty) !== null && Math.abs(num_(h.qty) - q) <= Math.abs(q) * 0.001 && !opt.force) { log.push(a.name + '：持倉 ' + num_(h.qty) + (num_(h.qty) === q ? ' 不變' : '（和清單 ' + q + ' 幾乎相同，保留原值）')); return; }
      if (!h) { h = { acct: acct, asset: a.name, note: '', mode: '手動' }; holds.push(h); }
      log.push(a.name + '：持倉 ' + (num_(h.qty) === null ? '（未設定）' : num_(h.qty)) + ' → ' + q);
      h.qty = q; h.time = now; h.mode = '手動';
    });
    writeAssets_(assets);
    writeT_('HOLD', holds);
  });
  return log.join('\n');
}

/** 資產改名：資產表、持倉、掛單、成交、真實交易、組參數、AI 診斷、歷史價格一起改 */
function renameAsset_(oldName, newName) {
  newName = assetName_(newName);
  if (!newName) throw new Error('名稱不能空白');
  if (oldName === newName) return false;
  const rows = readAssetRows_();
  const a = rows.find(x => x.name === oldName);
  if (!a) throw new Error('找不到資產 ' + oldName);
  if (rows.some(x => x.name.toUpperCase() === newName.toUpperCase() && x !== a)) throw new Error('已經有資產「' + newName + '」');
  a.name = newName;
  writeAssets_(rows.map(x => Object.assign({}, x, { gfPrice: '' })));
  { const st = readSettings_(); let ch = false; Object.keys(st.cashflow).forEach(ac => { const m = st.cashflow[ac]; if (m[oldName] !== undefined) { m[newName] = m[oldName]; delete m[oldName]; ch = true; } }); Object.keys(st.custody).forEach(ac => { ['alloc', 'rest', 'sum'].forEach(k => { const m = (st.custody[ac] || {})[k]; if (m && m[oldName] !== undefined) { m[newName] = m[oldName]; delete m[oldName]; ch = true; } }); ((st.custody[ac] || {}).list || []).forEach(c => { const i = Array.isArray(c.vault) ? c.vault.indexOf(oldName) : -1; if (i >= 0) { c.vault[i] = newName; ch = true; } (Array.isArray(c.earn) ? c.earn : []).forEach(t => { if (t.asset === oldName) { t.asset = newName; ch = true; } }); }); }); if (ch) writeSettings_(st); }
  ['ORD', 'LOG', 'REAL', 'HOLD', 'GRP'].forEach(t => {
    const rs = readT_(t); let n = 0;
    rs.forEach(r => { if (str_(r.asset) === oldName) { r.asset = newName; n++; } });
    if (n) writeT_(t, rs);
  });
  [[AI_SHEET, 4], [PH_SHEET, 1]].forEach(x => {
    const sh = ss_().getSheetByName(x[0]);
    if (!sh || sh.getLastRow() < 2) return;
    const rg = sh.getRange(2, x[1], sh.getLastRow() - 1, 1), v = rg.getValues();
    if (v.some(r => str_(r[0]) === oldName)) rg.setValues(v.map(r => [str_(r[0]) === oldName ? newName : r[0]]));
  });
  return true;
}
/** 資產負債表的編輯視窗：改名稱與備註 */
function api_updateAssetInfo(name, info) {
  info = info || {};
  return mutate_(() => {
    let cur = name;
    if (info.name !== undefined && assetName_(info.name) !== name) { renameAsset_(name, info.name); cur = assetName_(info.name); }
    if (info.note !== undefined) {
      const rows = readAssetRows_(), a = rows.find(x => x.name === cur);
      if (!a) throw new Error('找不到資產 ' + cur);
      a.note = str_(info.note).slice(0, 200);
      writeAssets_(rows.map(x => Object.assign({}, x, { gfPrice: '' })));
    }
  });
}

/** 資產總覽「＋ 新增」：新增一個項目（或設定既有資產）並設定這個帳戶的持有數量 */
/** 價格四捨五入：低於 0.1 的自動多留幾位（至少 3 位有效數字），小幣才不會變成 0 */
function pxRound_(v, pd) { const x = Math.abs(Number(v) || 0); return round_(v, x > 0 && x < 0.1 ? Math.max(pd, Math.min(8, Math.ceil(-Math.log10(x)) + 2)) : pd); }

function api_addPortfolioItem(acct, item) {
  if (!item || !str_(item.name)) throw new Error('請填名稱');
  if (num_(item.qty) === null) throw new Error('請填數量');
  const st = readSettings_();
  if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
  importPortfolio(acct, [item], { force: true });
  return api_load();
}

function api_refreshPrices() {
  const ids = readAssetRows_().filter(a => !metalCode_(a) && !noPx_(a)).map(a => a.cg).filter(Boolean);
  const cache = CacheService.getScriptCache();
  cache.remove(cgCacheKey_(ids));
  cache.remove('cg2:fail');
  cache.remove('fx:latest');
  readAssetRows_().map(metalCode_).filter(Boolean).forEach(c => cache.remove('metal:' + c));
  cache.remove('alt:' + readAssetRows_().filter(a => a.cg && !noPx_(a)).map(a => a.name).sort().join(','));
  return api_load();
}

// 真實交易的類型：法幣（用錢買賣）、幣幣（用別的幣換）、轉帳（送出／收到，沒有買賣）
const REAL_KINDS = ['法幣', '幣幣', '轉帳', '收益'];   // 收益：質押、利息、空投、贈與（買、價格 0，不算法幣投入）
function realKind_(kind, note) {
  kind = str_(kind);
  if (REAL_KINDS.indexOf(kind) >= 0) return kind;
  return guessKind_(note);
}
function guessKind_(note) {
  const n = str_(note);
  if (/質押|staking|stak|利息|interest|reward|airdrop|空投|贈與|獲贈|額外取得/i.test(n)) return '收益';
  if (/轉出|轉入|give to|receive from|received from|transfer|送出|收到/i.test(n)) return '轉帳';
  if (/換成|換入|幣幣|exchange|swap|convert|hard fork|分叉|投入 |buy from (eth|btc|ada|usdt|usdc)/i.test(n)) return '幣幣';
  return '法幣';
}
/** 一次性：舊資料沒有「類型」欄的，依備註推斷並寫回 */
function fixRealKinds_() {
  const sh = ss_().getSheetByName(SH.REAL);
  if (!sh || sh.getLastRow() < 2) return;
  if (sh.getMaxColumns() < COLS.REAL.length) sh.insertColumnsAfter(sh.getMaxColumns(), COLS.REAL.length - sh.getMaxColumns());
  if (str_(sh.getRange(1, COLS.REAL.length).getValue()) !== '類型') sh.getRange(1, COLS.REAL.length).setValue('類型').setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
  const rows = readT_('REAL');
  if (!rows.some(r => str_(r.id) && !str_(r.kind))) return;
  rows.forEach(r => { if (!str_(r.kind)) r.kind = guessKind_(r.note); });
  writeT_('REAL', rows);
}

/** 一次性：把舊的「日期待補」說明改成「2026 以前」 */
function fixImportNotes_() {
  const logs = readT_('LOG');
  if (!logs.some(l => str_(l.note) === OLD_IMPORT_NOTE)) return;
  logs.forEach(l => { if (str_(l.note) === OLD_IMPORT_NOTE) l.note = IMPORT_NOTE; });
  writeT_('LOG', logs);
}

// ───────────────────────── 資料層 ─────────────────────────
function mutate_(fn) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { fn(); SpreadsheetApp.flush(); }
  finally { lock.releaseLock(); }
  return BATCH_ ? null : api_load();
}
let BATCH_ = false;   // 同步批次中：每個操作不必各自回傳整份資料
/** 前端（手機離線版）自己產生的 ID；格式不對就忽略，改用伺服器編號 */
function cid_(v) { v = str_(v); return /^[A-Za-z0-9_-]{4,40}$/.test(v) ? v : ''; }

function readT_(t) {
  const sh = ss_().getSheetByName(SH[t]);
  if (!sh) return [];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const nc = Math.min(COLS[t].length, sh.getMaxColumns());
  const v = sh.getRange(2, 1, n, nc).getValues();
  return v.filter(r => r.some(c => c !== '' && c !== null)).map(r => {
    const o = {};
    KEYS[t].forEach((k, i) => o[k] = r[i]);
    return o;
  });
}

function writeT_(t, objs) {
  const sh = sheet_(SH[t]);
  const nc = COLS[t].length;
  if (sh.getMaxColumns() < nc) sh.insertColumnsAfter(sh.getMaxColumns(), nc - sh.getMaxColumns());
  const old = Math.max(0, sh.getLastRow() - 1);
  const rows = objs.map(o => KEYS[t].map(k => cell_(o[k])));
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  if (rows.length) sh.getRange(2, 1, rows.length, nc).setValues(rows);
  if (old > rows.length) sh.getRange(rows.length + 2, 1, old - rows.length, nc).clearContent();
}

function readOrders_() {
  return readT_('ORD').map(o => ({
    id: str_(o.id), acct: str_(o.acct), asset: str_(o.asset), side: str_(o.side), lvl: o.lvl === '' ? '' : num_(o.lvl),
    price: num_(o.price), base: num_(o.base), adj: num_(o.adj) || 0, qty: num_(o.qty),
    status: str_(o.status) || ST.PLAN, logId: str_(o.logId), note: str_(o.note), updated: o.updated
  }));
}

/** 寫回全部掛單：排序、補 ID、重算最終數量 */
function writeOrders_(orders) {
  const st = readSettings_();
  const assets = readAssetRows_();
  const am = {};
  assets.forEach((a, i) => { am[a.name] = a; a.i = i; });
  const ai = n => { const i = st.accounts.indexOf(n); return i < 0 ? 999 : i; };
  const si = n => am[n] ? am[n].i : 999;
  orders.forEach(o => {
    const a = am[o.asset];
    const q = (num_(o.base) || 0) + (num_(o.adj) || 0);
    o.qty = a ? round_(q, intOr_(a.qd, 6)) : q;
  });
  orders.sort((a, b) => (ai(a.acct) - ai(b.acct)) || String(a.acct).localeCompare(String(b.acct)) ||
    (si(a.asset) - si(b.asset)) || String(a.asset).localeCompare(String(b.asset)) ||
    ((a.side === SIDE.SELL ? 0 : 1) - (b.side === SIDE.SELL ? 0 : 1)) ||
    (a.side === SIDE.BUY ? (b.price || 0) - (a.price || 0) : (a.price || 0) - (b.price || 0)));
  // 層級一律依價格順序：賣單由低到高、買單由高到低（每組從 1 開始）
  let prevKey = '', lv = 0;
  orders.forEach(o => { const k = o.acct + '|' + o.asset + '|' + o.side; lv = k === prevKey ? lv + 1 : 1; prevKey = k; o.lvl = lv; });
  assignIds_(orders, 'O');
  writeT_('ORD', orders);
}

function readSettings_() {
  const rows = readT_('SET');
  const m = {};
  rows.forEach(r => m[str_(r.key)] = r.value);
  const get = (label, def) => (m[label] !== undefined && m[label] !== '') ? m[label] : def;
  const d = {};
  SETTING_DEFS.forEach(x => d[x[0]] = get(x[1], x[2]));
  const accounts = String(d.accounts).split(',').map(x => x.trim()).filter(Boolean);
  const notes = {}, pw = {}, gifts = {}, avatars = {}, labkv = {}, custody = {}, reminders = {}, inflow = {}, cashflow = {};
  Object.keys(m).forEach(k => { if (k.indexOf(CASHFLOW_PREFIX) === 0) { try { cashflow[k.slice(CASHFLOW_PREFIX.length)] = cleanCashflow_(JSON.parse(String(m[k]))); } catch (e) { /* 壞掉的略過 */ } } });
  Object.keys(m).forEach(k => { if (k.indexOf(INFLOW_PREFIX) === 0 && str_(m[k])) inflow[k.slice(INFLOW_PREFIX.length)] = String(m[k]); });
  Object.keys(m).forEach(k => { if (k.indexOf(REM_PREFIX) === 0 && str_(m[k])) { try { const v = JSON.parse(String(m[k])); if (Array.isArray(v)) reminders[k.slice(REM_PREFIX.length)] = v; } catch (e) { /* 壞掉的略過 */ } } });
  Object.keys(m).forEach(k => { if (k.indexOf(CUST_PREFIX) === 0 && str_(m[k])) { try { custody[k.slice(CUST_PREFIX.length)] = JSON.parse(String(m[k])); } catch (e) { /* 壞掉的略過 */ } } if (k.indexOf(LABKV_PREFIX) === 0 && str_(m[k])) labkv[k.slice(LABKV_PREFIX.length)] = String(m[k]); if (k.indexOf(NOTE_PREFIX) === 0) notes[k.slice(NOTE_PREFIX.length)] = String(m[k]); if (k.indexOf(GIFT_PREFIX) === 0 && str_(m[k])) gifts[k.slice(GIFT_PREFIX.length)] = String(m[k]); if (k.indexOf(AVA_PREFIX) === 0 && AVATARS.indexOf(str_(m[k])) >= 0) avatars[k.slice(AVA_PREFIX.length)] = str_(m[k]); if (k.indexOf(PW_PREFIX) === 0 && str_(m[k])) pw[k.slice(PW_PREFIX.length)] = str_(m[k]); });
  // 舊版只有一份「筆記」→ 放到「我」（沒有「我」就放第一個帳戶）
  if (m['筆記'] !== undefined && String(m['筆記']).trim()) {
    const owner = accounts.indexOf('我') >= 0 ? '我' : accounts[0];
    if (owner && !notes[owner]) notes[owner] = String(m['筆記']);
  }
  return {
    accounts: accounts,
    alertPct: num_(d.alertPct) === null ? 0.15 : num_(d.alertPct),
    feeRate: num_(d.feeRate) === null ? 0.001 : num_(d.feeRate),
    defExch: str_(d.defExch), notes: notes, pw: pw, gifts: gifts, avatars: avatars, labkv: labkv, custody: custody, reminders: reminders, inflow: inflow, cashflow: cashflow
  };
}
const PW_PREFIX = '密碼:';
const REM_PREFIX = '提醒:';        // 每個帳戶自己寫的提醒（JSON 陣列）
const CUST_PREFIX = '保管處:';     // 每個帳戶的保管處清單與各資產的分配（JSON）
const LABKV_PREFIX = '研究室設定:';   // 研究室內建工具各帳戶的設定（JSON），鍵：研究室設定:帳戶|工具ID
/** 密碼雜湊（和網頁端用同一個算法：SHA-256( 帳戶 + ':' + 密碼 ) 的十六進位） */
function pwHash_(acct, pw) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, acct + ':' + pw, Utilities.Charset.UTF_8);
  return b.map(x => ('0' + ((x + 256) % 256).toString(16)).slice(-2)).join('');
}
/** 設定／更改／移除帳戶密碼。有舊密碼時要先驗證。newPw 空字串 = 移除 */
function api_setPassword(acct, oldPw, newPw) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    if (st.pw[acct] && !safeEq_(st.pw[acct], pwHash_(acct, String(oldPw || '')))) { Utilities.sleep(800); throw new Error('目前的密碼不正確'); }
    newPw = String(newPw || '');
    if (newPw && newPw.length < 4) throw new Error('密碼至少 4 個字');
    if (newPw) st.pw[acct] = pwHash_(acct, newPw); else delete st.pw[acct];
    writeSettings_(st);
  });
}

function writeSettings_(s) {
  const accounts = Array.isArray(s.accounts) ? s.accounts : String(s.accounts || '').split(',').map(x => x.trim()).filter(Boolean);
  let notes = s.notes || {};
  if (typeof notes === 'string') { const owner = accounts.indexOf('我') >= 0 ? '我' : accounts[0]; notes = {}; if (owner) notes[owner] = s.notes; }
  const rows = SETTING_DEFS.map(d => ({
    key: d[1], value: d[0] === 'accounts' ? accounts.join(',') : (s[d[0]] === undefined ? d[2] : s[d[0]]), desc: d[3]
  }));
  accounts.forEach(a => rows.push({ key: NOTE_PREFIX + a, value: notes[a] || '', desc: a + ' 的策略筆記' }));
  const pw = s.pw || {};
  accounts.forEach(a => { if (pw[a]) rows.push({ key: PW_PREFIX + a, value: pw[a], desc: a + ' 的密碼（雜湊）' }); });
  const avatars = s.avatars || {};
  accounts.forEach(a => { if (AVATARS.indexOf(avatars[a]) >= 0) rows.push({ key: AVA_PREFIX + a, value: avatars[a], desc: a + ' 的頭像' }); });
  const gifts = s.gifts || {};
  accounts.forEach(a => { if (str_(gifts[a])) rows.push({ key: GIFT_PREFIX + a, value: /^[=+\-@]/.test(gifts[a]) ? "'" + gifts[a] : gifts[a], desc: a + ' 的獲贈紀錄（備忘）' }); });
  const cashflow = s.cashflow || {};
  accounts.forEach(a => { if (cashflow[a] && Object.keys(cashflow[a]).length) rows.push({ key: CASHFLOW_PREFIX + a, value: JSON.stringify(cashflow[a]), desc: a + ' 的現金流量設定（利率、金額、月份）' }); });
  const inflow = s.inflow || {};
  accounts.forEach(a => { if (str_(inflow[a])) rows.push({ key: INFLOW_PREFIX + a, value: "'" + inflow[a], desc: a + ' 的年度資金入戶紀錄（備忘）' }); });   // 前面加 ' 固定存成文字，避免被當成日期或數字
  const custody = s.custody || {};
  accounts.forEach(a => { const c = custody[a]; if (c && ((c.list || []).length || Object.keys(c.alloc || {}).length)) rows.push({ key: CUST_PREFIX + a, value: JSON.stringify(c), desc: a + ' 的保管處（銀行、券商、錢包）與分配' }); });
  const reminders = s.reminders || {};
  accounts.forEach(a => { const r = reminders[a]; if (Array.isArray(r) && r.length) rows.push({ key: REM_PREFIX + a, value: JSON.stringify(r), desc: a + ' 的自訂提醒' }); });
  const labkv = s.labkv || {};
  Object.keys(labkv).sort().forEach(k => { const ac = k.split('|')[0]; if (accounts.indexOf(ac) >= 0 && str_(labkv[k])) rows.push({ key: LABKV_PREFIX + k, value: labkv[k], desc: '研究室工具設定（' + k.replace('|', '／') + '）' }); });
  writeT_('SET', rows);
}

function isGfExpr_(g) { return /[()*\/+]/.test(String(g || '')); }

function readAssetRows_() {
  return readT_('ASSET').map(a => ({
    name: str_(a.name), gf: str_(a.gf), cg: str_(a.cg), manual: num_(a.manual), qd: intOr_(a.qd, 4), pd: intOr_(a.pd, 2),
    gfPrice: num_(a.gfPrice), note: str_(a.note), logo: str_(a.logo), ccy: normCcy_(a.ccy), unit: str_(a.unit),
    cat: normCat_(a.cat, a.cg), mdate: dateStr_(a.mdate)
  })).filter(a => a.name);
}
// 資產類別：資產總覽的「資產負債表」依此分組；負債會從總資產扣掉
const CATS = ['加密貨幣', '股票', '基金', '貴金屬', '現金', '不動產', '負債'];   // ETF 併進股票（v3.106）
function normCat_(c, cg) { c = str_(c); if (c.toUpperCase() === 'ETF') return '股票'; return CATS.indexOf(c) >= 0 ? c : (str_(cg) ? '加密貨幣' : '股票'); }
function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ss_().getSpreadsheetTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd');
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(str_(v));
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
/** 名稱：像代號的（BTC、brk.b）一律大寫；其他（台積電、Vanguard Fund）照原樣 */
function assetName_(n) { n = str_(n); return /^[A-Za-z0-9.\-]{1,12}$/.test(n) ? n.toUpperCase() : n; }

function writeAssets_(rows) {
  const sh = sheet_(SH.ASSET);
  if (sh.getMaxColumns() < COLS.ASSET.length) sh.insertColumnsAfter(sh.getMaxColumns(), COLS.ASSET.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, COLS.ASSET.length).setValues([COLS.ASSET]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  if (rows.length) sh.getRange(2, 1, rows.length, 2).setNumberFormat('@');   // 名稱、代碼一律當文字（避免運算式被解讀）
  writeT_('ASSET', rows.map(a => Object.assign({}, a, { gfPrice: '' })));
  if (rows.length) {
    // 代碼欄可以是單純代碼（NASDAQ:AAPL），也可以是運算式（GOOGLEFINANCE("TPE:2330")*1000）
    const f = rows.map((a, i) => [isGfExpr_(a.gf) ? `=IFERROR(${String(a.gf).replace(/^=+/, '')},"")` : `=IFERROR(GOOGLEFINANCE(B${i + 2}),"")`]);
    sh.getRange(2, 7, rows.length, 1).setFormulas(f);
  }
}

/** 不抓價格的資產（各來源都抓不到，使用者決定不用抓）：現價與歷史價格都不查；填了手動價格就用手動的 */
const NO_PX = { names: ['HNS'], cg: ['handshake'] };
const noPx_ = a => !!a && (NO_PX.names.indexOf(str_(a.name).toUpperCase()) >= 0 || NO_PX.cg.indexOf(str_(a.cg).toLowerCase()) >= 0);
/** 資產＋現價（手動 ＞ CoinGecko ＞ Kraken／Coinbase ＞ GOOGLEFINANCE ＞ 上次抓到的 CoinGecko 舊價，並標示 stale） */
function readAssets_() {
  const rows = readAssetRows_();
  const isMetal = a => !!metalCode_(a);
  const cg = cgPrices_(rows.filter(a => !isMetal(a) && !noPx_(a)).map(a => a.cg).filter(Boolean));
  const stale = !!(cg.__meta && cg.__meta.stale);
  // CoinGecko 沒給到價格的加密貨幣（整批限流，或這個 ID 沒資料）→ Kraken／Coinbase → 小幣備援
  const cgMiss = a => !isMetal(a) && !noPx_(a) && !(a.manual > 0) && (a.cg || (a.cat === '加密貨幣' && !a.gf)) && (stale || !(a.cg && cg[a.cg] && cg[a.cg][a.ccy.toLowerCase()] > 0));
  const alt = rows.some(cgMiss) ? altPrices_(rows.filter(cgMiss).map(a => a.name)) : {};
  const scList = rows.filter(a => cgMiss(a) && !(alt[a.name] > 0));
  const sc = scList.length ? smallCoinPrices_(scList.map(a => ({ name: a.name, cg: a.cg }))) : {};
  const metals = metalPrices_(rows.filter(a => !(a.manual > 0)).map(metalCode_).filter(Boolean));
  let fx = null;
  const toCcy = (usd, ccy) => { if (ccy === 'USD') return usd; if (fx === null) fx = fxLatest_() || {}; return fx[ccy] > 0 ? usd * fx[ccy] : null; };
  return rows.map(a => {
    let price = null, source = '', asOf = '', at = null;
    const now = Date.now();
    const mc = metalCode_(a), mp = mc && metals[mc];
    const c = !mc && a.cg && cg[a.cg] && cg[a.cg][a.ccy.toLowerCase()] > 0 ? cg[a.cg][a.ccy.toLowerCase()] : null;
    if (a.manual > 0) { price = a.manual; source = '手動'; }
    else if (noPx_(a)) { /* 不抓 */ }
    else if (mp && !mp.stale && toCcy(mp.usd, a.ccy) > 0) { price = toCcy(mp.usd, a.ccy); source = mp.src; at = mp.at || now; }
    else if (c && !stale) { price = c; source = 'CoinGecko'; at = (cg.__meta && cg.__meta.at) || now; }
    else if (cgMiss(a) && alt[a.name] > 0 && toCcy(alt[a.name], a.ccy) > 0) { price = toCcy(alt[a.name], a.ccy); source = (alt.__src && alt.__src[a.name]) || 'Kraken'; at = alt.__at || now; }
    else if (cgMiss(a) && sc[a.name] > 0 && !(sc.__old && sc.__old[a.name]) && toCcy(sc[a.name], a.ccy) > 0) { price = toCcy(sc[a.name], a.ccy); source = sc.__src[a.name]; at = sc.__at || now; }
    else if (a.gfPrice > 0) { price = a.gfPrice; source = 'GOOGLEFINANCE'; at = now; }
    else if (c) { price = c; source = 'CoinGecko（舊資料）'; asOf = cg.__meta.at ? new Date(cg.__meta.at).toISOString() : ''; }
    else if (cgMiss(a) && sc[a.name] > 0 && toCcy(sc[a.name], a.ccy) > 0) { price = toCcy(sc[a.name], a.ccy); source = sc.__src[a.name]; asOf = sc.__old && sc.__old[a.name] ? new Date(sc.__old[a.name]).toISOString() : ''; }
    else if (mp && toCcy(mp.usd, a.ccy) > 0) { price = toCcy(mp.usd, a.ccy); source = mp.src + '（舊資料）'; asOf = mp.at ? new Date(mp.at).toISOString() : ''; }
    const o = { name: a.name, gf: a.gf, cg: a.cg, manual: a.manual, qd: a.qd, pd: a.pd, note: a.note, logo: a.logo, ccy: a.ccy, unit: a.unit, cat: a.cat, mdate: a.mdate, price: price, source: source };
    if (noPx_(a)) o.nopx = true;
    if (asOf) { o.stale = asOf; at = new Date(asOf).getTime() || null; }
    o.at = at;   // 這個現價是什麼時候抓到的（毫秒）；手動價格是 null（看 mdate）
    return o;
  });
}

// ── 貴金屬現貨價（每金衡盎司，美元）──
// 資產的 GOOGLEFINANCE 代碼填 CURRENCY:XAUUSD（黃金）、XAGUSD（白銀）、XPTUSD（鉑）、XPDUSD（鈀）就會用這裡的報價：
// gold-api.com（即時、免金鑰）→ Yahoo 期貨（GC=F 等）→ currency-api（每日）→ GOOGLEFINANCE。快取 5 分鐘。
const METAL_YAHOO = { XAU: 'GC=F', XAG: 'SI=F', XPT: 'PL=F', XPD: 'PA=F' };
function metalCode_(a) { const m = /^CURRENCY:(XAU|XAG|XPT|XPD)(USD)?$/i.exec(str_(a && a.gf)); return m ? m[1].toUpperCase() : ''; }
function metalPrices_(codes) {
  codes = codes.filter((c, i) => codes.indexOf(c) === i);
  const out = {};
  if (!codes.length) return out;
  const cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  const need = [];
  codes.forEach(c => { const h = cache.get('metal:' + c); if (h) { try { out[c] = JSON.parse(h); return; } catch (e) { /* 重抓 */ } } need.push(c); });
  if (!need.length) return out;
  const fetchAll = reqs => { try { return UrlFetchApp.fetchAll(reqs); } catch (e) { console.warn('metal', e); return reqs.map(() => null); } };
  const ok = (c, usd, src) => { if (!(usd > 0) || out[c]) return; out[c] = { usd: usd, src: src, at: Date.now() }; };
  // 1. gold-api.com
  fetchAll(need.map(c => ({ url: 'https://api.gold-api.com/price/' + c, muteHttpExceptions: true }))).forEach((r, i) => {
    try { if (r && r.getResponseCode() === 200) ok(need[i], +JSON.parse(r.getContentText()).price, 'gold-api'); } catch (e) { /* 下一個 */ }
  });
  // 2. Yahoo 期貨
  let left = need.filter(c => !out[c]);
  if (left.length) fetchAll(left.map(c => ({ url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(METAL_YAHOO[c]) + '?range=1d&interval=1d', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' } }))).forEach((r, i) => {
    try { if (r && r.getResponseCode() === 200) { const j = JSON.parse(r.getContentText()); ok(left[i], +j.chart.result[0].meta.regularMarketPrice, 'Yahoo ' + METAL_YAHOO[left[i]]); } } catch (e) { /* 下一個 */ }
  });
  // 3. currency-api（每日；1 USD = x 盎司）
  left = need.filter(c => !out[c]);
  if (left.length) {
    for (let k = 0; k < 2 && left.some(c => !out[c]); k++) {
      try {
        const r = UrlFetchApp.fetch(fxUrls_('latest')[k], { muteHttpExceptions: true });
        if (r.getResponseCode() === 200) { const u = JSON.parse(r.getContentText()).usd || {}; left.forEach(c => { const x = u[c.toLowerCase()]; if (x > 0) ok(c, 1 / x, 'currency-api'); }); }
      } catch (e) { /* 放棄 */ }
    }
  }
  need.forEach(c => {
    if (out[c]) { try { cache.put('metal:' + c, JSON.stringify(out[c]), 300); props.setProperty('metalLast:' + c, JSON.stringify(out[c])); } catch (e) { /* 無所謂 */ } return; }
    try { const last = JSON.parse(props.getProperty('metalLast:' + c) || 'null'); if (last) out[c] = Object.assign(last, { stale: true }); } catch (e) { /* 無 */ }
  });
  return out;
}

function cgCacheKey_(ids) { return 'cg2:' + ids.slice().sort().join(','); }

/** CoinGecko 現價；抓不到時回上次成功的結果並加上 __meta.stale（readAssets_ 會改用其他來源） */
function cgPrices_(ids) {
  if (!ids.length) return {};
  const cache = CacheService.getScriptCache();
  const key = cgCacheKey_(ids);
  const hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 重抓 */ } }
  const props = PropertiesService.getScriptProperties();
  let out = {};
  if (!cache.get('cg2:fail')) {   // 剛失敗過（429 限流）就先別再打，60 秒內直接用備援
    try {
      const url = 'https://api.coingecko.com/api/v3/simple/price?vs_currencies=usd,cny,twd,hkd&ids=' + ids.map(encodeURIComponent).join(',');
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        const data = JSON.parse(res.getContentText());
        ids.forEach(id => { if (data[id] && data[id].usd) out[id] = { usd: data[id].usd, cny: data[id].cny, twd: data[id].twd, hkd: data[id].hkd }; });
        if (Object.keys(out).length) {
          out.__meta = { at: Date.now() };
          cache.put(key, JSON.stringify(out), 180);
          props.setProperty('cgLast2', JSON.stringify(out));
          return out;
        }
      } else console.warn('CoinGecko HTTP ' + res.getResponseCode());
    } catch (e) { console.warn('CoinGecko', e); }
    try { cache.put('cg2:fail', '1', 60); } catch (e) { /* 無所謂 */ }
  }
  try { out = JSON.parse(props.getProperty('cgLast2') || 'null'); } catch (e) { out = null; }
  if (!out) {   // 舊版只存美元
    try { const o = JSON.parse(props.getProperty('cgLast') || '{}'); out = {}; Object.keys(o).forEach(k => out[k] = { usd: o[k] }); } catch (e) { out = {}; }
  }
  out.__meta = Object.assign({}, out.__meta || {}, { stale: true });
  return out;
}

/** CoinGecko 限流時的備援：Kraken（美元現價），再不行用 Coinbase。回 { 資產名: 美元價, __src } */
function altPrices_(names) {
  names = names.filter(n => /^[A-Za-z0-9]{2,10}$/.test(String(n || '')));   // 只有像代號的名稱能拿去 Kraken／Coinbase 查
  if (!names.length) return {};
  const cache = CacheService.getScriptCache();
  const key = 'alt:' + names.slice().sort().join(',');
  const hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 重抓 */ } }
  const out = {};
  const fetchAll = reqs => { try { return UrlFetchApp.fetchAll(reqs); } catch (e) { return reqs.map(() => null); } };
  // Kraken：每個資產一個請求（一次問多個時只要有一個代號不存在整批都會失敗）
  const kr = fetchAll(names.map(n => ({ url: 'https://api.kraken.com/0/public/Ticker?pair=' + (n.toUpperCase() === 'BTC' ? 'XBT' : n.toUpperCase()) + 'USD', muteHttpExceptions: true })));
  names.forEach((n, i) => {
    try {
      const r = kr[i]; if (!r || r.getResponseCode() !== 200) return;
      const j = JSON.parse(r.getContentText()); if (!j || (j.error && j.error.length)) return;
      const k = Object.keys(j.result || {})[0]; const p = k && j.result[k].c ? +j.result[k].c[0] : 0;
      if (p > 0) { out[n] = p; out.__src = out.__src || {}; out.__src[n] = 'Kraken'; }
    } catch (e) { /* 試 Coinbase */ }
  });
  const left = names.filter(n => !(out[n] > 0));
  if (left.length) {
    const cb = fetchAll(left.map(n => ({ url: 'https://api.coinbase.com/v2/prices/' + encodeURIComponent(n.toUpperCase()) + '-USD/spot', muteHttpExceptions: true })));
    left.forEach((n, i) => {
      try {
        const r = cb[i]; if (!r || r.getResponseCode() !== 200) return;
        const j = JSON.parse(r.getContentText()); const p = j && j.data ? +j.data.amount : 0;
        if (p > 0) { out[n] = p; out.__src = out.__src || {}; out.__src[n] = 'Coinbase'; }
      } catch (e) { /* 放棄 */ }
    });
  }
  out.__at = Date.now();
  try { cache.put(key, JSON.stringify(out), 120); } catch (e) { /* 無所謂 */ }
  return out;
}

/** 小幣備援（Kraken／Coinbase 沒上架的，例如 HNS）：CoinPaprika（代號-CoinGecko ID）→ MEXC → CoinEx（USDT 報價當美元）。
 *  回 { 名稱: 美元價, __src: {名稱: 來源}, __at }；都抓不到時用上次成功的價格並標 __old */
function smallCoinPrices_(items) {
  items = items.filter(x => /^[A-Za-z0-9]{2,10}$/.test(String(x.name || '')));
  if (!items.length) return {};
  const cache = CacheService.getScriptCache();
  const key = 'sc:' + items.map(x => x.name + '=' + (x.cg || '')).sort().join(',');
  const hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 重抓 */ } }
  const out = { __src: {}, __old: {} };
  const set = (n, p, src) => { if (p > 0 && !(out[n] > 0)) { out[n] = p; out.__src[n] = src; } };
  const fetchAll = reqs => { try { return UrlFetchApp.fetchAll(reqs); } catch (e) { return reqs.map(() => null); } };
  const json = r => { try { return r && r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : null; } catch (e) { return null; } };
  const left = () => items.filter(x => !(out[x.name] > 0));
  // CoinPaprika：代碼多半是「代號-名稱」，名稱和 CoinGecko ID 常常一樣（hns-handshake）；回來的代號要對得上才採用
  const pp = items.filter(x => /^[a-z0-9-]+$/.test(x.cg || ''));
  if (pp.length) {
    const rs = fetchAll(pp.map(x => ({ url: 'https://api.coinpaprika.com/v1/tickers/' + encodeURIComponent(x.name.toLowerCase() + '-' + x.cg) + '?quotes=USD', muteHttpExceptions: true })));
    pp.forEach((x, i) => { const j = json(rs[i]); if (j && String(j.symbol || '').toUpperCase() === x.name.toUpperCase() && j.quotes && j.quotes.USD) set(x.name, +j.quotes.USD.price, 'CoinPaprika'); });
  }
  let l = left();
  if (l.length) {
    const rs = fetchAll(l.map(x => ({ url: 'https://api.mexc.com/api/v3/ticker/price?symbol=' + x.name.toUpperCase() + 'USDT', muteHttpExceptions: true })));
    l.forEach((x, i) => { const j = json(rs[i]); if (j && j.price) set(x.name, +j.price, 'MEXC（USDT）'); });
  }
  l = left();
  if (l.length) {
    const rs = fetchAll(l.map(x => ({ url: 'https://api.coinex.com/v2/spot/ticker?market=' + x.name.toUpperCase() + 'USDT', muteHttpExceptions: true })));
    l.forEach((x, i) => { const j = json(rs[i]), d = j && j.code === 0 && j.data && j.data[0]; if (d && d.last) set(x.name, +d.last, 'CoinEx（USDT）'); });
  }
  out.__at = Date.now();
  const props = PropertiesService.getScriptProperties();
  let last = {}; try { last = JSON.parse(props.getProperty('scLast') || '{}'); } catch (e) { last = {}; }
  let changed = false;
  items.forEach(x => {
    if (out[x.name] > 0) { last[x.name] = { usd: out[x.name], src: out.__src[x.name], at: out.__at }; changed = true; }
    else if (last[x.name] && last[x.name].usd > 0) { out[x.name] = last[x.name].usd; out.__src[x.name] = last[x.name].src + '（舊資料）'; out.__old[x.name] = last[x.name].at; }
  });
  if (changed) { try { props.setProperty('scLast', JSON.stringify(last)); } catch (e) { /* 無所謂 */ } }
  try { cache.put(key, JSON.stringify(out), 180); } catch (e) { /* 無所謂 */ }
  return out;
}

// ───────────────────────── 重要時程（資料來自 hamunism-ux/investor-calendar） ─────────────────────────
// 那個 repo 的 GitHub Actions 每天自動更新 events_auto.json；人工事件在 events_manual.json。
// 這裡只讀取（快取 30 分鐘，抓不到用上次成功的資料），合併、篩選在網頁端做。
const CAL_RAW = 'https://raw.githubusercontent.com/hamunism-ux/investor-calendar/main/data/';
function api_calendar(force) {
  const cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  const getBig = (pre, store) => {
    const meta = store.get(pre + 'meta'); if (!meta) return null;
    try { const m = JSON.parse(meta), parts = []; for (let i = 0; i < m.n; i++) { const c = store.get(pre + i); if (c === null) return null; parts.push(c); } return JSON.parse(parts.join('')); } catch (e) { return null; }
  };
  const putBig = (pre, obj, put) => { const t = JSON.stringify(obj), CH = 8000, n = Math.ceil(t.length / CH), kv = {}; for (let i = 0; i < n; i++) kv[pre + i] = t.slice(i * CH, (i + 1) * CH); kv[pre + 'meta'] = JSON.stringify({ n: n }); put(kv); };
  const withAi = o => Object.assign({}, o, { ai: calAiSafe_() });
  if (!force) { const hit = getBig('cal:', cache); if (hit) return withAi(hit); }
  const files = ['holdings.json', 'events_manual.json', 'events_auto.json'];
  let res = [];
  try { res = UrlFetchApp.fetchAll(files.map(f => ({ url: CAL_RAW + f + '?t=' + Date.now(), muteHttpExceptions: true }))); } catch (e) { console.warn('calendar', e); }
  const got = files.map((f, i) => { try { return res[i] && res[i].getResponseCode() === 200 ? JSON.parse(res[i].getContentText()) : null; } catch (e) { return null; } });
  if (got[0] && got[1]) {
    const man = got[1], auto = got[2] || { events: [] };
    const out = { holdings: got[0], manual: Array.isArray(man) ? man : (man.events || []), manualUpdated: man.updated || null,
      auto: auto.events || [], autoUpdated: auto.updated || null, sources: auto.sources || {}, fetchedAt: Date.now() };
    try { putBig('cal:', out, kv => cache.putAll(kv, 1800)); } catch (e) { /* 快取失敗沒關係 */ }
    try { putBig('calLG:', out, kv => props.setProperties(kv)); } catch (e) { /* 存不了就算了 */ }
    return withAi(out);
  }
  const last = getBig('calLG:', { get: k => props.getProperty(k) });
  if (last) { last.stale = true; return withAi(last); }
  throw new Error('抓不到行事曆資料（GitHub 暫時連不上），請稍後再試');
}

// ── AI 整理重要日程：只針對「目前任何帳戶有持有」的標的＋總經大事，每週自動一次（每日觸發器順便跑），也可手動 ──
const CALAI_SHEET = '行事曆AI';
const CALAI_COLS = ['群組', '日期', '結束日', '類別', '代號', '事件', '類型', '時間', '狀態', '來源', '說明', '新增日', '變更日'];
const CALAI_DAYS = 120;          // 往後看幾天
const CALAI_EVERY = 6.5 * 864e5; // 自動更新間隔
const CALAI_ALIAS = { '台積電': '2330', '兆豐金': '2886', '騰訊控股': '0700', '易方达沪深300': 'CSI300', '易方達滬深300': 'CSI300' };
const CALAI_SKIP = ['現金', '負債', '不動產', '基金'];
function calSym_(a) {
  if (CALAI_ALIAS[a.name]) return CALAI_ALIAS[a.name];
  if (/^(GLD|IAU|GLDM|SGOL)$/i.test(a.name) || (a.cat === '貴金屬' && /XAU|GC=F|gold|黃金|金/i.test((a.gf || '') + a.name))) return 'GOLD';
  let m = /(?:TPE|TWO):(\d{4})/.exec(a.gf || ''); if (m) return m[1];
  m = /HKG:(\d+)/.exec(a.gf || ''); if (m) return ('0000' + m[1]).slice(-4);
  return String(a.name).toUpperCase();
}
function calMarket_(a, sym) {
  if (sym === 'GOLD' || a.cat === '貴金屬') return 'gold';
  if (a.cat === '加密貨幣') return 'crypto';
  const g = a.gf || '';
  if (/TPE:|TWO:/.test(g) || a.ccy === 'TWD') return 'tw';
  if (/HKG:/.test(g) || a.ccy === 'HKD') return 'hk';
  if (a.ccy === 'CNY') return 'cn';
  if (a.ccy === 'USD') return 'us';
  return null;
}
const CALAI_MK = { us: '美股', tw: '台股', hk: '港股', cn: '陸股', crypto: '加密貨幣', gold: '黃金' };
/** 要追蹤的標的（所有帳戶目前持有的）與分組（每組最多 4 檔，避免單次 AI 呼叫太久） */
function calAiPlan_() {
  const assets = {}; readAssets_().forEach(a => assets[a.name] = a);
  const bySym = {}, ccy = {};
  readSettings_().accounts.forEach(ac => {
    const est = holdingsEst_(ac);
    Object.keys(est).forEach(n => {
      const a = assets[n]; if (!est[n] || !a) return;
      ccy[a.ccy] = 1;
      if (CALAI_SKIP.indexOf(a.cat) >= 0) return;
      const sym = calSym_(a), mk = calMarket_(a, sym); if (!mk) return;
      if (!bySym[sym]) bySym[sym] = { sym: sym, name: sym === 'GOLD' ? '黃金' : n, market: mk, assets: [] };
      if (bySym[sym].assets.indexOf(n) < 0) bySym[sym].assets.push(n);
    });
  });
  const hold = Object.keys(bySym).sort().map(k => bySym[k]);
  const groups = [{ id: 'macro', label: '總經與大環境', syms: [] }];
  const chunk = (id, label, list) => {
    for (let i = 0; i < list.length; i += 4) {
      const many = list.length > 4, n = i / 4 + 1;
      groups.push({ id: id + (many ? n : ''), label: label + (many ? ' ' + n : ''), syms: list.slice(i, i + 4).map(h => h.sym) });
    }
  };
  chunk('us', '美股', hold.filter(h => h.market === 'us'));
  chunk('asia', '台港陸股', hold.filter(h => ['tw', 'hk', 'cn'].indexOf(h.market) >= 0));
  chunk('alt', '加密貨幣與黃金', hold.filter(h => ['crypto', 'gold'].indexOf(h.market) >= 0));
  hold.forEach(h => { const g = groups.filter(x => x.syms.indexOf(h.sym) >= 0)[0]; h.grp = g ? g.id : ''; });
  return { hold: hold, groups: groups, ccys: Object.keys(ccy) };
}
function calAiMeta_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CAL_AI_META') || '{}'); } catch (e) { return {}; } }
function calAiRows_() {
  const sh = ss_().getSheetByName(CALAI_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const ds = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : str_(v);
  return sh.getRange(2, 1, sh.getLastRow() - 1, CALAI_COLS.length).getValues().map(r => ({
    g: str_(r[0]), d: ds(r[1]), e: ds(r[2]) || null, c: str_(r[3]), sym: str_(r[4]) || null, t: str_(r[5]).replace(/^'(?=[=+\-@])/, ''), k: str_(r[6]) || null,
    tm: str_(r[7]) || null, st: str_(r[8]) === 'e' ? 'e' : 'o', u: str_(r[9]) || null, n: str_(r[10]) || null, added: ds(r[11]) || null, changed: ds(r[12]) || null
  })).filter(x => /^\d{4}-\d\d-\d\d$/.test(x.d) && x.t);
}
/** 給網頁：AI 事件（只留目前還持有的標的）、各組最後更新時間、持有標的清單 */
function calAiRead_() {
  const plan = calAiPlan_(), syms = {};
  plan.hold.forEach(h => syms[h.sym] = 1);
  const up = PropertiesService.getUserProperties();
  return { events: calAiRows_().filter(x => !x.sym || syms[x.sym]), meta: calAiMeta_(), hold: plan.hold, groups: plan.groups,
    days: CALAI_DAYS, auto: up.getProperty('CAL_AI_AUTO') !== '0', hasKey: !!up.getProperty('ANTHROPIC_API_KEY') };
}
function calAiSafe_() { try { return calAiRead_(); } catch (e) { console.warn('calAi read', e); return null; } }

const CALAI_JSON = '只輸出一個 JSON 陣列（不要其他文字、不要 markdown）。每筆格式：\n' +
  '{"d":"YYYY-MM-DD","e":"結束日 YYYY-MM-DD 或 null","sym":"代號或 null","c":"類別","t":"事件名稱（繁體中文，20 字內）","k":"earnings|agm|event|regulation|upgrade|macro|policy|other",' +
  '"tm":"時間（例：盤後；美東 14:00／台北 03:00）或 null","st":"o（官方已公告）或 e（依往例推估）","u":"查到的來源網址或 null","n":"為什麼重要（25 字內）或 null"}\n' +
  '日期一定要用網路搜尋確認；查不到官方日期才用往例推估並標 st:"e"。沒有符合標準的事件就輸出 []。';
function calAiPrompt_(g, plan, from, to) {
  if (g.id === 'macro') {
    const mk = {}; plan.hold.forEach(h => mk[CALAI_MK[h.market]] = 1);
    return '使用者持有：' + (Object.keys(mk).join('、') || '（無）') + '；資產幣別：' + plan.ccys.join('、') + '。\n' +
      `請整理 ${from} 到 ${to} 之間「最重要、會明顯影響這些資產」的總經與大環境日程。\n` +
      '必收：聯準會 FOMC 利率決議、美國 CPI、美國非農就業。\n' +
      '視影響程度收：日本央行與台灣央行利率決議（只在持有日圓／台幣資產時）、中國重要政治經濟會議（如全國人大、政治局經濟會議，只在持有陸港股時）、美國重大政策期限（關稅、債務上限、政府停擺）、重大選舉、與持股高度相關的大型科技展會（如 CES、Computex、NVIDIA GTC 若持有 NVDA）、加密貨幣重大監管期限（只在持有加密貨幣時）。\n' +
      '不要收：PMI、零售銷售、初領失業金、PPI、GDP 修正值、聯準會官員談話、休市日、一般數據、傳聞。最多 18 筆。\n' +
      '「c」用 macro（總經／央行）、politics（政治／政策）、tech（科技大會）、crypto（幣圈監管）；「sym」一律 null。\n' + CALAI_JSON;
  }
  const list = g.syms.map(s => { const h = plan.hold.filter(x => x.sym === s)[0]; return `- ${s}（${h.name}，${CALAI_MK[h.market]}）`; }).join('\n');
  return `請為下列持有標的，整理 ${from} 到 ${to} 之間「真正會影響價格的重要日程」：\n${list}\n` +
    '收錄標準（寧缺勿濫，每檔最多 3 筆，挑最重要的）：\n' +
    '1. 財報／法說會日期（股票必收）\n2. 公司自辦的重大發表會或開發者大會（如 Apple WWDC、NVIDIA GTC、Tesla 產品發表）\n' +
    '3. 會直接影響該標的的監管、司法、審批決定或期限；指數納入／剔除生效日\n4. 股東會：只在有重大表決（分拆、併購、董事改選爭議）時才收\n' +
    '5. 加密貨幣：主網升級／硬分叉、ETF 審批期限、重大監管法案表決、大型代幣解鎖\n6. 黃金：只收專屬黃金的重大事件（總經數據另外處理，這裡不要列）\n' +
    '不要收：除息日、月營收、例行分析師會議、券商論壇、休市日、價格預測、傳聞、已過去的事件。\n' +
    '「sym」必須是上面列出的代號之一；「c」用該標的的市場：us、tw、hk、cn、crypto（黃金用 macro）。\n' + CALAI_JSON;
}
function calAiParse_(txt) {
  const a = txt.indexOf('['), b = txt.lastIndexOf(']');
  if (a < 0 || b < a) throw new Error('AI 沒有回傳可用的日程格式');
  const arr = JSON.parse(txt.slice(a, b + 1));
  if (!Array.isArray(arr)) throw new Error('AI 回傳格式不對');
  return arr;
}
/** 跑一組：叫 AI 搜尋 → 驗證 → 取代這組（與這組標的）的舊資料 */
function calAiRun_(cfg, gid, plan) {
  plan = plan || calAiPlan_();
  const g = plan.groups.filter(x => x.id === gid)[0];
  if (!g) throw new Error('找不到群組 ' + gid + '（持有標的可能已變動，請重新整理）');
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const now = new Date(), from = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), to = Utilities.formatDate(new Date(now.getTime() + CALAI_DAYS * 864e5), tz, 'yyyy-MM-dd');
  const r = claude_(cfg, {
    label: 'AI 整理行事曆（' + g.label + '）', model: AI_FAST_MODEL, maxTokens: 4000, search: g.id === 'macro' ? 3 : 4, raw: true,
    system: `你是嚴謹的投資行事曆編輯。今天是 ${from}（${tz}）。你只挑真正重要的事件，寧可少列也不要列枝微末節。`,
    prompt: calAiPrompt_(g, plan, from, to)
  });
  const okSym = {}; g.syms.forEach(s => okSym[s] = 1);
  const C = ['us', 'tw', 'hk', 'cn', 'crypto', 'macro', 'politics', 'tech'], K = ['earnings', 'agm', 'event', 'regulation', 'upgrade', 'macro', 'policy', 'other'];
  const isD = v => typeof v === 'string' && /^\d{4}-\d\d-\d\d$/.test(v);
  const nul = v => (v === null || v === undefined || v === 'null' || v === '') ? null : String(v).trim();
  const per = {};
  let evs = calAiParse_(r.text).map(x => {
    if (!x || !isD(x.d) || !nul(x.t)) return null;
    if (x.d < from || x.d > to) return null;
    let sym = nul(x.sym); if (sym) sym = sym.toUpperCase();
    if (g.id === 'macro') sym = null; else if (!sym || !okSym[sym]) return null;
    let c = C.indexOf(x.c) >= 0 ? x.c : (g.id === 'macro' ? 'macro' : 'macro');
    if (g.id === 'macro' && ['macro', 'politics', 'tech', 'crypto'].indexOf(c) < 0) c = 'macro';
    const u = nul(x.u);
    return { g: g.id, d: x.d, e: isD(x.e) && x.e > x.d ? x.e : null, c: c, sym: sym, t: String(x.t).trim().slice(0, 40), k: K.indexOf(x.k) >= 0 ? x.k : 'other',
      tm: nul(x.tm), st: x.st === 'e' ? 'e' : 'o', u: u && /^https?:\/\//.test(u) ? u : null, n: nul(x.n) ? String(x.n).slice(0, 60) : null };
  }).filter(Boolean).filter(x => { const k = x.sym || '_'; per[k] = (per[k] || 0) + 1; return x.sym ? per[k] <= 3 : per[k] <= 18; });
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const ss = ss_();
    let sh = ss.getSheetByName(CALAI_SHEET);
    if (!sh) {
      sh = ss.insertSheet(CALAI_SHEET);
      sh.getRange(1, 1, 1, CALAI_COLS.length).setValues([CALAI_COLS]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    const old = calAiRows_(), mine = x => x.g === g.id || (x.sym && okSym[x.sym]);
    const keep = old.filter(x => !mine(x)), prev = old.filter(mine);
    const near = (a, b) => Math.abs(new Date(a.d) - new Date(b.d)) <= 21 * 864e5;
    evs.forEach(x => {
      // 沿用舊資料的「新增日」，日期改了記「變更日」（網頁上的「新」「改」標記）
      const o = prev.filter(p => (p.sym || '') === (x.sym || '') && (p.t === x.t || (x.k !== 'other' && x.k !== 'macro' && p.k === x.k && near(p, x))))[0];
      x.added = o ? (o.added || from) : from;
      x.changed = o ? (o.d !== x.d ? from : o.changed) : null;
    });
    const all = keep.concat(evs).sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : 0);
    const n0 = sh.getLastRow();
    if (n0 > 1) sh.getRange(2, 1, n0 - 1, CALAI_COLS.length).clearContent();
    if (all.length) {
      const rg = sh.getRange(2, 1, all.length, CALAI_COLS.length);
      rg.setNumberFormat('@');
      const safe = v => v === null || v === undefined ? '' : (/^[=+\-@]/.test(String(v)) ? "'" + v : String(v));
      rg.setValues(all.map(x => [x.g, x.d, x.e || '', x.c, x.sym || '', x.t, x.k || '', x.tm || '', x.st, x.u || '', x.n || '', x.added || '', x.changed || ''].map(safe)));
    }
    const props = PropertiesService.getScriptProperties(), meta = calAiMeta_();
    meta[g.id] = { at: Date.now(), from: from, to: to, n: evs.length, searches: r.usage.searches };
    Object.keys(meta).forEach(k => { if (!plan.groups.some(x => x.id === k)) delete meta[k]; });
    props.setProperty('CAL_AI_META', JSON.stringify(meta));
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { n: evs.length, usage: r.usage };
}
/** 網頁上的「🤖 AI 更新」逐組呼叫 */
function api_calAiStep(gid) {
  const cfg = aiNeedKey_();
  const r = calAiRun_(cfg, gid);
  return { gid: gid, n: r.n, usage: r.usage, ai: calAiRead_() };
}
function api_calAiSetAuto(on) {
  PropertiesService.getUserProperties().setProperty('CAL_AI_AUTO', on ? '1' : '0');
  return { ai: calAiRead_() };
}
/** 每日觸發器順便呼叫：超過一週沒更新的組才跑；時間不夠就留到明天 */
function calAiAuto_(t0) {
  const up = PropertiesService.getUserProperties(), cfg = aiCfg_();
  if (!cfg.key || up.getProperty('CAL_AI_AUTO') === '0') return '';
  const plan = calAiPlan_(), meta = calAiMeta_(), done = [], fail = [];
  for (let i = 0; i < plan.groups.length; i++) {
    const g = plan.groups[i];
    if (meta[g.id] && Date.now() - meta[g.id].at < CALAI_EVERY) continue;
    if (Date.now() - t0 > 150000) break;   // 觸發器最多跑 6 分鐘，留餘裕
    try { const r = calAiRun_(cfg, g.id, plan); done.push(g.label + ' ' + r.n + ' 筆'); }
    catch (e) { fail.push(g.label + '：' + e.message); }
  }
  return (done.length ? 'AI 行事曆已更新：' + done.join('、') : '') + (fail.length ? '\nAI 行事曆失敗：' + fail.join('；') : '');
}

// ───────────────────────── 研究室（自製研究工具與小應用） ─────────────────────────
// 每個帳戶各自一份。工具可以是「網頁連結」或「貼上的 HTML」（在網頁上以隔離的沙盒執行）。
// HTML 較長時分段存在同一列後面的欄位（每格最多 45,000 字，最多 8 格）。
const LAB_SHEET = '研究室';
const LAB_COLS = ['ID', '帳戶', '名稱', '說明', '類型', '更新時間', '內容'];
const LAB_CHUNK = 45000, LAB_MAXCH = 8;
function labSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(LAB_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LAB_SHEET);
    sh.getRange(1, 1, 1, LAB_COLS.length).setValues([LAB_COLS]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function readLab_() {
  const sh = ss_().getSheetByName(LAB_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const nc = Math.max(LAB_COLS.length, sh.getLastColumn());
  return sh.getRange(2, 1, sh.getLastRow() - 1, nc).getValues().map(r => ({
    id: str_(r[0]), acct: str_(r[1]), name: str_(r[2]), desc: str_(r[3]), kind: str_(r[4]) === 'html' ? 'html' : 'url',
    updated: ms_(r[5]), body: r.slice(6).map(v => v === null || v === undefined ? '' : String(v)).join('')
  })).filter(t => t.id && t.acct && t.name);
}
function writeLab_(list) {
  const sh = labSheet_();
  const safe = v => /^[=+\-@]/.test(String(v)) ? "'" + v : v;
  const rows = list.map(t => {
    const parts = [];
    for (let i = 0; i < Math.max(1, Math.ceil(t.body.length / LAB_CHUNK)); i++) parts.push(safe(t.body.slice(i * LAB_CHUNK, (i + 1) * LAB_CHUNK)));
    return [t.id, t.acct, safe(t.name), safe(t.desc), t.kind, t.updated ? new Date(t.updated) : new Date()].concat(parts);
  });
  const nc = Math.max(LAB_COLS.length, sh.getLastColumn(), ...rows.map(r => r.length));
  if (sh.getMaxColumns() < nc) sh.insertColumnsAfter(sh.getMaxColumns(), nc - sh.getMaxColumns());
  const old = Math.max(0, sh.getLastRow() - 1);
  if (old) sh.getRange(2, 1, old, nc).clearContent();
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    const full = rows.map(r => r.concat(Array(nc - r.length).fill('')));
    sh.getRange(2, 3, rows.length, 2).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, nc).setValues(full);
  }
}
/** 新增或修改工具 t={id, acct, name, desc, kind:'url'|'html', body} */
function api_saveLabTool(t) {
  return mutate_(() => {
    t = t || {};
    const st = readSettings_();
    if (st.accounts.indexOf(t.acct) < 0) throw new Error('找不到帳戶 ' + t.acct);
    const name = str_(t.name).slice(0, 60), kind = t.kind === 'html' ? 'html' : 'url', body = String(t.body || '').trim();
    if (!name) throw new Error('請填工具名稱');
    if (kind === 'url' && !/^https:\/\/\S+$/i.test(body)) throw new Error('網址要以 https:// 開頭');
    if (kind === 'html' && !body) throw new Error('請貼上 HTML');
    if (body.length > LAB_CHUNK * LAB_MAXCH) throw new Error('HTML 太長（上限約 ' + Math.round(LAB_CHUNK * LAB_MAXCH / 1000) + 'K 字），請改放到網站上用網址新增');
    const list = readLab_();
    const id = cid_(t.id) || 'L' + Date.now();
    let row = list.find(x => x.id === id);
    if (row && row.acct !== t.acct) throw new Error('找不到這個工具');
    if (!row) { row = { id: id, acct: t.acct }; list.push(row); }
    Object.assign(row, { name: name, desc: str_(t.desc).slice(0, 200), kind: kind, body: body, updated: Date.now() });
    writeLab_(list);
  });
}
/** 保管處：data = { list: [{ id, name, type, note }], alloc: { 資產: { 保管處id: 數量 } }, rest: { 資產: 保管處id }, sum: { 資產: true } }，整份取代。
 *  rest：剩下的（含之後交易的增減）都算在那一處；sum：持有數量＝各處加總（不看基準與交易） */
const CUST_TYPES = ['銀行', '券商', '交易所', '熱錢包', '冷錢包', '其他'];
const CUST_LOCS = ['TW', 'CN', 'HK', 'US', 'JP', 'SG', 'CHAIN', 'ONLINE'];
/** 銀行的選填資料：Bank Code、本幣／外幣帳號、約定轉帳（欄位與字數上限；App.html 的 CUST_BANK 要一致） */
const CUST_BANK = { bankCode: 40, acctLocal: 120, acctFx: 120, autoPay: 1000 };
function cleanBank_(c) { const o = {}; Object.keys(CUST_BANK).forEach(k => { const v = String(c && c[k] != null ? c[k] : '').trim().slice(0, CUST_BANK[k]); if (v) o[k] = v; });
  ['stPhrase', 'stRecovery', 'stHw'].forEach(k => { const v = String(c && c[k] != null ? c[k] : '').trim().slice(0, 300); if (v) o[k] = v; });   // 冷錢包：Phrase／Recovery Key／HW 的存放處（不是內容）
  if (c && c.multi === true) o.multi = true;   // 一個帳號收多種貨幣
  const cy = (c && Array.isArray(c.ccys) ? c.ccys : []).map(str_).filter((x, i, l) => /^[A-Z]{3}$/.test(x) && l.indexOf(x) === i).slice(0, 30); if (cy.length) o.ccys = cy;
  // 定存：幣別、金額、起始日、週期（n＋u：d 天、m 月、y 年）、年利率 %
  const td = (c && Array.isArray(c.td) ? c.td : []).slice(0, 30).map(t => ({ ccy: str_(t && t.ccy), amt: num_(t && t.amt), start: str_(t && t.start), n: num_(t && t.n), u: str_(t && t.u), rate: num_(t && t.rate) }))
    .filter(t => /^[A-Z]{3}$/.test(t.ccy) && t.amt > 0 && /^\d{4}-\d{2}-\d{2}$/.test(t.start) && t.n > 0 && t.n % 1 === 0 && /^[dmy]$/.test(t.u) && t.rate !== null && t.rate >= 0 && t.rate <= 100); if (td.length) o.td = td;
  // 保險：名稱（選填）、幣別、現金價值（包含在這間銀行的現金裡，不另外計入）
  const ins = (c && Array.isArray(c.ins) ? c.ins : []).slice(0, 20).map(t => { const o = { name: str_(t && t.name).slice(0, 40), ccy: str_(t && t.ccy), val: num_(t && t.val) }, r = num_(t && t.rate), m = mon_(t && t.m); if (r !== null && r >= 0 && r <= 100) o.rate = r; if (m.length) o.m = m; return o; }).filter(t => /^[A-Z]{3}$/.test(t.ccy) && t.val > 0); if (ins.length) o.ins = ins;
  // 貨幣基金（券商）：名稱（選填）、幣別、金額、約年利率 %（選填）；同樣包含在那裡的現金裡
  const mf = (c && Array.isArray(c.mmf) ? c.mmf : []).slice(0, 20).map(t => { const r = num_(t && t.rate); const all = !!(t && t.all === true); const o = { name: str_(t && t.name).slice(0, 40), ccy: str_(t && t.ccy), val: all ? 0 : num_(t && t.val), rate: r !== null && r >= 0 && r <= 100 ? r : null, all: all }, m = mon_(t && t.m); if (m.length) o.m = m; return o; }).filter(t => /^[A-Z]{3}$/.test(t.ccy) && (t.all || t.val > 0)); if (mf.length) o.mmf = mf;   // all：閒置現金全部放入，金額由網頁依現金算
  const lk = (c && Array.isArray(c.links) ? c.links : []).filter(l => l && /^https?:\/\/[^\s"'<>]+$/i.test(str_(l.url)) && str_(l.url).length <= 1000).slice(0, 20).map(l => ({ name: str_(l.name).slice(0, 80), url: str_(l.url) })); if (lk.length) o.links = lk;   // 文件連結
  return o; }
function cleanCustody_(d) {
  d = d || {};
  const list = (Array.isArray(d.list) ? d.list : []).slice(0, 60).map(c => Object.assign(cleanBank_(c), { id: (/^[A-Za-z0-9_-]{1,40}$/.test(str_(c && c.id)) ? str_(c.id) : 'k' + Utilities.getUuid().slice(0, 8)), name: str_(c && c.name).slice(0, 40),
    type: CUST_TYPES.indexOf(str_(c && c.type)) >= 0 ? str_(c.type) : '其他', loc: CUST_LOCS.indexOf(str_(c && c.loc)) >= 0 ? str_(c.loc) : '', note: String(c && c.note != null ? c.note : '').trim().slice(0, 5000), addr: /^0x[0-9a-fA-F]{40}$/.test(str_(c && c.addr)) ? str_(c.addr) : '', hns: /^hs1[02-9ac-hj-np-z]{39,59}$/.test(str_(c && c.hns)) ? str_(c.hns) : '', hideNote: !!(c && c.hideNote === true) })).filter(c => c.name);
  const ids = toSet_(list.map(c => c.id)), alloc = {};
  Object.keys(d.alloc || {}).slice(0, 300).forEach(asset => {
    const m = d.alloc[asset] || {}, o = {};
    Object.keys(m).forEach(id => { const q = num_(m[id]); if (ids[id] && q !== null && q > 0) o[id] = q; });
    if (Object.keys(o).length) alloc[str_(asset)] = o;
  });
  const rest = {}, sum = {};
  Object.keys(d.rest || {}).slice(0, 300).forEach(a => { if (ids[str_(d.rest[a])]) rest[str_(a)] = str_(d.rest[a]); });
  Object.keys(d.sum || {}).slice(0, 300).forEach(a => { if (d.sum[a]) sum[str_(a)] = true; });
  // 銀行的保險櫃：vault = 放在這間銀行保險櫃裡的資產名稱，只留還放在這一處的
  const vs = {}; (Array.isArray(d.list) ? d.list : []).forEach(c => { if (c && Array.isArray(c.vault)) vs[str_(c.id)] = c.vault; });
  list.forEach(c => { const v = (vs[c.id] || []).map(str_).filter((a, i, l) => l.indexOf(a) === i && ((alloc[a] || {})[c.id] > 0 || rest[a] === c.id)); if (v.length) c.vault = v; });
  // 生息（交易所、熱錢包、冷錢包）：資產、方式（選填）、數量、約年利率 %；all＝放在這裡的全部，數量由網頁算
  const es = {}; (Array.isArray(d.list) ? d.list : []).forEach(c => { if (c && Array.isArray(c.earn)) es[str_(c.id)] = c.earn; });
  list.forEach(c => { const v = (es[c.id] || []).slice(0, 40).map(t => { const all = !!(t && t.all === true); const o = { asset: str_(t && t.asset), name: str_(t && t.name).slice(0, 40), qty: all ? 0 : num_(t && t.qty), rate: num_(t && t.rate), all: all }, m = mon_(t && t.m); if (m.length) o.m = m; return o; })
    .filter(t => t.asset && (t.all || t.qty > 0) && t.rate !== null && t.rate >= 0 && t.rate <= 1000 && ((alloc[t.asset] || {})[c.id] > 0 || rest[t.asset] === c.id)); if (v.length) c.earn = v; });
  return { list: list, alloc: alloc, rest: rest, sum: sum };
}
/** 銀行文件：一列一份，內容轉 base64 切段放在隱藏工作表（每格 45000 字，前面加 ~ 避免被當成公式或數字）。清單隨 api_load 回傳，內容用 api_docGet 拿 */
const DOC_SHEET = '_保管處文件', DOC_META = 8, DOC_CH = 45000, DOC_MAX = 3 * 1024 * 1024, DOC_TOTAL = 30 * 1024 * 1024;
const DOC_MIME = { pdf: 'application/pdf', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp', doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', csv: 'text/csv', txt: 'text/plain' };
function docRows_() {
  const sh = ss_().getSheetByName(DOC_SHEET), n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, DOC_META).getValues().map((r, i) => ({ row: i + 2, id: str_(r[0]), acct: str_(r[1]), cust: str_(r[2]), name: str_(r[3]), mime: str_(r[4]), size: num_(r[5]) || 0, at: num_(r[6]) || 0, n: num_(r[7]) || 0 })).filter(d => d.id);
}
function docList_() { return docRows_().map(d => ({ id: d.id, acct: d.acct, cust: d.cust, name: d.name, size: d.size, at: d.at })); }
/** 刪掉符合條件的文件（由下往上刪，列號才不會跑掉） */
function docDrop_(test) { const ds = docRows_().filter(test); if (!ds.length) return 0; const sh = ss_().getSheetByName(DOC_SHEET); ds.sort((a, b) => b.row - a.row).forEach(d => { if (sh.getMaxRows() <= d.row) sh.insertRowsAfter(sh.getMaxRows(), 1); sh.deleteRow(d.row); }); return ds.length; }
function api_docAdd(acct, cust, f) {
  return mutate_(() => {
    f = f || {};
    const c = ((readSettings_().custody[acct] || {}).list || []).find(x => x.id === cust);
    if (!c) throw new Error('找不到這個保管處，請先儲存再上傳');
    const name = str_(f.name).replace(/[\\/\u0000-\u001f]/g, '_').slice(-120), ext = (/\.([A-Za-z0-9]+)$/.exec(name) || [])[1], mime = DOC_MIME[String(ext || '').toLowerCase()];
    if (!mime) throw new Error('不支援這種檔案格式');
    const data = String(f.data || ''); if (!data || !/^[A-Za-z0-9+/]+={0,2}$/.test(data)) throw new Error('檔案內容不完整，請重新上傳');
    const size = Math.floor(data.length * 3 / 4) - (/==$/.test(data) ? 2 : /=$/.test(data) ? 1 : 0);
    if (size > DOC_MAX) throw new Error('單檔上限 3 MB');
    const all = docRows_(), id = cid_(f.id) || 'd' + Utilities.getUuid().slice(0, 12);
    if (all.some(d => d.id === id)) return;   // 重送同一份
    if (all.reduce((t, d) => t + d.size, 0) + size > DOC_TOTAL) throw new Error('文件總量超過 30 MB，請先刪掉不用的');
    let sh = ss_().getSheetByName(DOC_SHEET);
    if (!sh) { sh = ss_().insertSheet(DOC_SHEET); sh.getRange(1, 1, 1, DOC_META).setValues([['文件 ID', '帳戶', '保管處 ID', '檔名', '格式', '大小', '上傳時間', '段數']]).setFontWeight('bold'); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) { /* 無所謂 */ } }
    const parts = []; for (let i = 0; i < data.length; i += DOC_CH) parts.push('~' + data.slice(i, i + DOC_CH));
    const nc = DOC_META + parts.length, r = sh.getLastRow() + 1;
    if (sh.getMaxColumns() < nc) sh.insertColumnsAfter(sh.getMaxColumns(), nc - sh.getMaxColumns());
    if (sh.getMaxRows() < r) sh.insertRowsAfter(sh.getMaxRows(), 1);
    sh.getRange(r, 1, 1, 5).setNumberFormat('@'); sh.getRange(r, DOC_META + 1, 1, parts.length).setNumberFormat('@');
    sh.getRange(r, 1, 1, nc).setValues([[id, acct, cust, name, mime, size, Date.now(), parts.length].concat(parts)]);
  });
}
function api_docGet(acct, id) {
  const d = docRows_().find(x => x.id === id && x.acct === acct); if (!d) throw new Error('找不到這份文件');
  const v = ss_().getSheetByName(DOC_SHEET).getRange(d.row, DOC_META + 1, 1, d.n).getValues()[0].map(String);
  if (v.some(x => x.charAt(0) !== '~')) throw new Error('文件內容不完整');
  return { name: d.name, mime: d.mime, data: v.map(x => x.slice(1)).join('') };
}
function api_docDelete(acct, id) { return mutate_(() => { if (!docDrop_(d => d.id === id && d.acct === acct)) throw new Error('找不到這份文件'); }); }
function api_saveCustody(acct, data) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    const c = cleanCustody_(data);
    if (JSON.stringify(c).length > 45000) throw new Error('保管處資料太多');
    const was = ((st.custody[acct] || {}).list || []).map(x => x.id), gone = was.filter(id => !c.list.some(x => x.id === id));
    st.custody[acct] = c;
    writeSettings_(st);
    if (gone.length) docDrop_(d => d.acct === acct && gone.indexOf(d.cust) >= 0);   // 保管處刪了，文件一起刪
  });
}
/** 自訂提醒：{ id, text（≤500 字）, on（顯示中）, at（建立）, off（關閉時間） }，每個帳戶最多 100 則 */
function cleanReminders_(list) {
  if (!Array.isArray(list)) return [];
  const now = Date.now(), seen = {};
  return list.slice(0, 100).map(x => {
    let id = str_(x && x.id);
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(id) || seen[id]) id = 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    seen[id] = 1;
    const on = !(x && x.on === false);
    return { id: id, text: String(x && x.text != null ? x.text : '').trim().slice(0, 500), on: on, at: num_(x && x.at) || now, off: on ? 0 : (num_(x && x.off) || now) };
  }).filter(x => x.text);
}
function api_saveReminders(acct, list) {
  return mutate_(() => {
    const st = readSettings_();
    if (st.accounts.indexOf(acct) < 0) throw new Error('找不到帳戶 ' + acct);
    const r = cleanReminders_(list);
    if (JSON.stringify(r).length > 45000) throw new Error('提醒太多了');
    st.reminders[acct] = r;
    writeSettings_(st);
  });
}
/** 研究室內建工具的設定：存在設定工作表（只有這份試算表看得到，不放 GitHub），每個帳戶、每個工具一份 JSON */
function labKvKey_(acct, tool) {
  const st = readSettings_();
  if (st.accounts.indexOf(str_(acct)) < 0) throw new Error('找不到帳戶 ' + acct);
  if (!/^[a-z0-9-]{2,30}$/.test(str_(tool))) throw new Error('工具代號不正確');
  return { st: st, k: str_(acct) + '|' + str_(tool) };
}
function api_labGet(acct, tool) {
  const r = labKvKey_(acct, tool), v = r.st.labkv[r.k];
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}
function api_labSet(acct, tool, obj) {
  const txt = obj === null || obj === undefined ? '' : JSON.stringify(obj);
  if (txt.length > 40000) throw new Error('設定太大（上限約 4 萬字）');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const r = labKvKey_(acct, tool);
    if (txt) r.st.labkv[r.k] = txt; else delete r.st.labkv[r.k];
    writeSettings_(r.st); SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return true;
}
function api_deleteLabTool(acct, id) {
  return mutate_(() => {
    const list = readLab_();
    const keep = list.filter(x => !(x.id === id && x.acct === acct));
    if (keep.length !== list.length) writeLab_(keep);
  });
}

// ───────────────────────── 研究室：BTC 網格體檢台的後端（v3.66 由獨立 Apps Script 搬進來） ─────────────────────────
// 原本是另一個 Apps Script 專案（Code.gs）。邏輯照搬、包在自己的範圍裡避免和主程式撞名；
// 差別：API Key 用主 App「設定 → AI 診斷」的 Key；不需要通行碼；屬性名加 GRID_ 前綴；history 只留 20 筆。
const GRID_ = (function () {
const DEFAULTS = {
  MODEL: 'claude-sonnet-5-5',
  AI_DAILY_LIMIT: 30,
  UPDATE_DAILY_LIMIT: 6,
  UPDATE_COOLDOWN_MIN: 30,
  TZ: 'Asia/Taipei'
};

// ---------------- 設定與次數 ----------------
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k, d) { const v = props_().getProperty(k); return v == null || v === '' ? d : v; }
function num_(k) { return Number(prop_(k, DEFAULTS[k])); }
function today_() { return Utilities.formatDate(new Date(), DEFAULTS.TZ, 'yyyy-MM-dd'); }

function used_(kind) { return Number(prop_('GRIDCNT_' + kind + '_' + today_(), 0)); }
function quota_() {
  return {
    aiLimit: num_('AI_DAILY_LIMIT'), aiLeft: Math.max(0, num_('AI_DAILY_LIMIT') - used_('ai')),
    updLimit: num_('UPDATE_DAILY_LIMIT'), updLeft: Math.max(0, num_('UPDATE_DAILY_LIMIT') - used_('update'))
  };
}
// 用掉一次額度；超過上限回傳 false
function bump_(kind, limit) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const key = 'GRIDCNT_' + kind + '_' + today_();
    const n = Number(prop_(key, 0));
    if (n >= limit) return false;
    const all = props_().getProperties();
    Object.keys(all).forEach(k => { if (k.indexOf('GRIDCNT_') === 0 && k.slice(-10) !== today_()) props_().deleteProperty(k); });
    props_().setProperty(key, String(n + 1));
    return true;
  } finally { lock.releaseLock(); }
}

// 呼叫失敗時把次數還回去
function refund_(kind) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const key = 'GRIDCNT_' + kind + '_' + today_();
    const n = Number(prop_(key, 0));
    if (n > 0) props_().setProperty(key, String(n - 1));
  } finally { lock.releaseLock(); }
}

function codeOk_() { return true; }   // 研究室版：由主 App 的登入／同步金鑰保護，不另設通行碼
function key_() { return aiCfg_().key; }
function fail_(code, message) { return { ok: false, code: code, message: message, quota: quota_() }; }

// ---------------- 頁面呼叫的三個功能 ----------------
function apiGetMarket() {
  const s = prop_('GRID_MARKET_JSON', '');
  return { ok: true, market: s ? JSON.parse(s) : null, needCode: false, quota: quota_() };
}

function apiUpdateMarket(code) {
  try {
    if (!codeOk_(code)) return fail_('bad_code', '無法調用：通行碼不正確。');
    if (!key_()) return fail_('no_key', '無法調用：請先到「設定 → AI 診斷」填入 Anthropic API Key。');
    const lastAt = Number(prop_('GRID_MARKET_AT', 0));
    const cool = num_('UPDATE_COOLDOWN_MIN') * 60000;
    if (lastAt && Date.now() - lastAt < cool) {
      const mins = Math.round((Date.now() - lastAt) / 60000);
      return { ok: true, market: JSON.parse(prop_('GRID_MARKET_JSON', 'null')), note: '數據 ' + mins + ' 分鐘前才更新過，先沿用這份。', quota: quota_() };
    }
    if (!bump_('update', num_('UPDATE_DAILY_LIMIT'))) return fail_('limit', '無法調用：今天的更新次數已用完，明天再試。');
    let r;
    try { r = buildMarket_(); } catch (e) { refund_('update'); throw e; }
    props_().setProperty('GRID_MARKET_JSON', JSON.stringify(r.market));
    props_().setProperty('GRID_MARKET_AT', String(Date.now()));
    return { ok: true, market: r.market, warning: r.warning || '', quota: quota_() };
  } catch (e) {
    return fail_(e.name && e.name.indexOf('api_') === 0 ? e.name : 'server_error', '無法調用：' + e.message);
  }
}

function apiAskClaude(code, data) {
  try {
    if (!codeOk_(code)) return fail_('bad_code', '無法調用：通行碼不正確。');
    if (!key_()) return fail_('no_key', '無法調用：請先到「設定 → AI 診斷」填入 Anthropic API Key。');
    const json = JSON.stringify(data || {});
    if (json.length > 40000) return fail_('too_big', '無法調用：資料太大。');
    if (!bump_('ai', num_('AI_DAILY_LIMIT'))) return fail_('limit', '無法調用：今天的解釋次數已用完，明天再試。');
    let text;
    try { text = claudeText_(explainPrompt_(json), { maxTokens: 1500 }); } catch (e) { refund_('ai'); throw e; }
    return { ok: true, text: text, quota: quota_() };
  } catch (e) {
    return fail_(e.name && e.name.indexOf('api_') === 0 ? e.name : 'server_error', '無法調用：' + e.message);
  }
}

// 解釋用的提示詞放在伺服器端，避免別人拿你的金鑰問其他問題
function explainPrompt_(json) {
  return '你在幫一位一般投資人看他在派網（Pionex）開的 BTC「做多」網格（params.mode 會說明是合約網格還是現貨網格）。他不熟術語，請用像朋友聊天一樣的白話繁體中文（台灣用語）回答，不要出現 σ、DVOL、ADX、實現波動率、蒙地卡羅這類詞；數字盡量講成「每天賺多少 U」「跌到多少會怎樣」。\n\n'
    + '請寫 200～400 字，用這三個小標題（Markdown 的 ##）：\n'
    + '## 一句話結論\n現在這組設定該不該開（或繼續跑）。\n'
    + '## 問題在哪\n最多 3 點，每點一句，附上具體數字。\n'
    + '## 建議你這樣做\n具體的區間、網格個數、槓桿，以及要不要等某個日期或事件之後再開。\n\n'
    + '如果 marketSignal.verdict 是 "wait" 或 "caution"，結論要先明講「不建議現在開」或「現在開要謹慎」，提醒網格賺不賺最主要看開單價夠不夠低，再把後面的建議當成「如果還是要開」的做法。\n'
    + '只根據下面的數據回答，不要編新的價格或新聞；不要寫免責聲明。\n數據：\n' + json;
}

// ---------------- Claude API ----------------
function apiErr_(code, message) { const e = new Error(message); e.name = 'api_' + code; return e; }

function callClaude_(body) {
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { 'x-api-key': key_(), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify(body)
  });
  const status = res.getResponseCode();
  const text = res.getContentText();
  let j = {};
  try { j = JSON.parse(text); } catch (e) {}
  if (status === 200) return j;
  const msg = (j.error && j.error.message) || text.slice(0, 200);
  if (status === 401 || status === 403) throw apiErr_('bad_key', 'API 金鑰無效或沒有權限。');
  if (/credit balance|billing/i.test(msg)) throw apiErr_('no_credit', 'API 餘額不足，請到 Anthropic Console 儲值。');
  if (status === 429) throw apiErr_('rate_limited', 'API 呼叫太頻繁或達到用量上限，請稍後再試。');
  if (status === 529 || status >= 500) throw apiErr_('overloaded', 'Claude 服務暫時忙碌或故障，請稍後再試。');
  throw apiErr_('error', 'API 錯誤：' + msg);
}

// 呼叫 Claude，回傳最後一次的完整回應；有網路搜尋時會自動接續 pause_turn
function claudeCall_(prompt, opt) {
  opt = opt || {};
  const messages = [{ role: 'user', content: prompt }];
  for (let i = 0; i < 4; i++) {
    const body = { model: prop_('GRID_MODEL', DEFAULTS.MODEL), max_tokens: opt.maxTokens || 1500, messages: messages };
    if (opt.tools) body.tools = opt.tools;
    const j = callClaude_(body);
    if (j.stop_reason === 'pause_turn') { messages.push({ role: 'assistant', content: j.content }); continue; }
    return j;
  }
  throw apiErr_('empty', 'Claude 搜尋太久沒有完成，請再試一次。');
}
function textOf_(j) { return (j.content || []).filter(b => b.type === 'text').map(b => b.text).join(''); }
function claudeText_(prompt, opt) {
  const out = textOf_(claudeCall_(prompt, opt));
  if (!out.trim()) throw apiErr_('empty', 'Claude 沒有回傳內容，請再試一次。');
  return out;
}

// 從一段文字裡找出第一個能解析的 JSON 物件（容忍前後多餘文字、結尾逗號）
function parseJsonLoose_(text) {
  for (let start = text.indexOf('{'); start >= 0; start = text.indexOf('{', start + 1)) {
    let depth = 0, inStr = false, esc = false;
    for (let i = start; i < text.length; i++) {
      const ch = text[i];
      if (inStr) { if (esc) esc = false; else if (ch === '\\') esc = true; else if (ch === '"') inStr = false; continue; }
      if (ch === '"') inStr = true;
      else if (ch === '{') depth++;
      else if (ch === '}' && --depth === 0) {
        const cand = text.slice(start, i + 1);
        for (const s of [cand, cand.replace(/,\s*([}\]])/g, '$1').replace(/[“”]/g, '"')]) {
          try { return JSON.parse(s); } catch (e) {}
        }
        break;
      }
    }
  }
  return null;
}

// ---------------- 市場數據 ----------------
function fetchJson_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'btc-grid-checkup/1.0' } });
  const code = res.getResponseCode();
  if (code !== 200) throw new Error(url.split('/')[2] + ' HTTP ' + code);
  return JSON.parse(res.getContentText());
}

// 日 K：[{t,o,h,l,c}] 由舊到新
function candles_() {
  const errs = [];
  try { return coinbaseCandles_(); } catch (e) { errs.push(e.message); }
  try { return krakenCandles_(); } catch (e) { errs.push(e.message); }
  throw new Error('抓不到 BTC 日 K（' + errs.join('；') + '）');
}
function coinbaseCandles_() {
  const day = 86400000, map = {};
  let end = Date.now();
  for (let i = 0; i < 2; i++) {
    const start = end - 299 * day;
    const arr = fetchJson_('https://api.exchange.coinbase.com/products/BTC-USD/candles?granularity=86400&start='
      + new Date(start).toISOString() + '&end=' + new Date(end).toISOString());
    arr.forEach(a => { map[a[0]] = { t: a[0] * 1000, l: a[1], h: a[2], o: a[3], c: a[4] }; });
    end = start - day;
  }
  const list = Object.keys(map).map(k => map[k]).sort((a, b) => a.t - b.t);
  if (list.length < 220) throw new Error('coinbase 日 K 不足');
  return list;
}
function krakenCandles_() {
  const j = fetchJson_('https://api.kraken.com/0/public/OHLC?pair=XBTUSD&interval=1440');
  if (j.error && j.error.length) throw new Error('kraken ' + j.error.join(','));
  const key = Object.keys(j.result).filter(k => k !== 'last')[0];
  return j.result[key].map(a => ({ t: a[0] * 1000, o: +a[1], h: +a[2], l: +a[3], c: +a[4] }));
}
function spot_() {
  try { return +fetchJson_('https://api.exchange.coinbase.com/products/BTC-USD/ticker').price || null; }
  catch (e) {
    try { const j = fetchJson_('https://api.kraken.com/0/public/Ticker?pair=XBTUSD'); const k = Object.keys(j.result)[0]; return +j.result[k].c[0]; }
    catch (e2) { return null; }
  }
}
// 永續資金費率（每 8 小時 %）
function funding_() {
  const tries = [
    ['OKX', () => +fetchJson_('https://www.okx.com/api/v5/public/funding-rate?instId=BTC-USDT-SWAP').data[0].fundingRate * 100],
    ['Binance', () => +fetchJson_('https://fapi.binance.com/fapi/v1/premiumIndex?symbol=BTCUSDT').lastFundingRate * 100],
    ['Bybit', () => +fetchJson_('https://api.bybit.com/v5/market/tickers?category=linear&symbol=BTCUSDT').result.list[0].fundingRate * 100]
  ];
  for (let i = 0; i < tries.length; i++) {
    try { const v = tries[i][1](); if (isFinite(v)) return { v: v, src: tries[i][0] }; } catch (e) {}
  }
  return null;
}
function dvol_() {
  try {
    const now = Date.now();
    const j = fetchJson_('https://www.deribit.com/api/v2/public/get_volatility_index_data?currency=BTC&resolution=3600&start_timestamp='
      + (now - 6 * 3600000) + '&end_timestamp=' + now);
    const d = j.result.data;
    return d.length ? Math.round(+d[d.length - 1][4] * 10) / 10 : null;
  } catch (e) { return null; }
}

// 指標
function rv_(closes, n) {
  const r = [];
  for (let i = closes.length - n; i < closes.length; i++) r.push(Math.log(closes[i] / closes[i - 1]));
  const m = r.reduce((s, x) => s + x, 0) / r.length;
  const v = r.reduce((s, x) => s + (x - m) * (x - m), 0) / (r.length - 1);
  return Math.round(Math.sqrt(v * 365) * 1000) / 10;
}
function ema_(closes, n) {
  if (closes.length < n) return null;
  const k = 2 / (n + 1);
  let e = closes.slice(0, n).reduce((s, x) => s + x, 0) / n;
  for (let i = n; i < closes.length; i++) e = closes[i] * k + e * (1 - k);
  return Math.round(e);
}
function adx_(cs, n) {
  n = n || 14;
  const tr = [], pdm = [], ndm = [];
  for (let i = 1; i < cs.length; i++) {
    const up = cs[i].h - cs[i - 1].h, dn = cs[i - 1].l - cs[i].l;
    pdm.push(up > dn && up > 0 ? up : 0);
    ndm.push(dn > up && dn > 0 ? dn : 0);
    tr.push(Math.max(cs[i].h - cs[i].l, Math.abs(cs[i].h - cs[i - 1].c), Math.abs(cs[i].l - cs[i - 1].c)));
  }
  const sum = a => a.reduce((s, x) => s + x, 0);
  let atr = sum(tr.slice(0, n)), p = sum(pdm.slice(0, n)), q = sum(ndm.slice(0, n));
  const dx = [];
  for (let i = n; i < tr.length; i++) {
    atr = atr - atr / n + tr[i]; p = p - p / n + pdm[i]; q = q - q / n + ndm[i];
    const pdi = 100 * p / atr, ndi = 100 * q / atr;
    dx.push(100 * Math.abs(pdi - ndi) / ((pdi + ndi) || 1));
  }
  let adx = sum(dx.slice(0, n)) / n;
  for (let i = n; i < dx.length; i++) adx = (adx * (n - 1) + dx[i]) / n;
  return Math.round(adx);
}
// 近 90 天的轉折高低點，當作備用的支撐與壓力
function swings_(cs, price) {
  const last = cs.slice(-90), lows = [], highs = [];
  for (let i = 3; i < last.length - 3; i++) {
    const win = last.slice(i - 3, i + 4);
    if (last[i].l === Math.min.apply(null, win.map(c => c.l))) lows.push(last[i].l);
    if (last[i].h === Math.max.apply(null, win.map(c => c.h))) highs.push(last[i].h);
  }
  const tidy = (arr, below) => {
    const out = [];
    arr.map(v => Math.round(v / 100) * 100)
      .filter(v => below ? v < price : v > price)
      .sort((a, b) => below ? b - a : a - b)
      .forEach(v => { if (!out.some(o => Math.abs(o / v - 1) < 0.01)) out.push(v); });
    return out.slice(0, 4).sort((a, b) => a - b);
  };
  return { supports: tidy(lows, true), resistances: tidy(highs, false) };
}

function buildMarket_() {
  const prev = JSON.parse(prop_('GRID_MARKET_JSON', 'null')) || {};
  const cs = candles_();
  const closes = cs.map(c => c.c);
  const price = spot_() || closes[closes.length - 1];
  const year = Number(Utilities.formatDate(new Date(), DEFAULTS.TZ, 'yyyy'));
  const yi = cs.findIndex(c => new Date(c.t).getUTCFullYear() === year);
  const last14 = cs.slice(-14);
  const fund = funding_();
  const m = {
    updatedAt: new Date().toISOString(),
    price: Math.round(price),
    rv7: rv_(closes, 7), rv14: rv_(closes, 14), rv30: rv_(closes, 30),
    rv365: closes.length > 366 ? rv_(closes, 365) : null,
    dvol: dvol_(),
    funding8h: fund ? Math.round(fund.v * 1e5) / 1e5 : null,
    range14d: { low: Math.round(Math.min.apply(null, last14.map(c => c.l))), high: Math.round(Math.max.apply(null, last14.map(c => c.h))) },
    yearOpen: yi >= 0 ? Math.round(cs[yi].o) : prev.yearOpen || null,
    ytdLow: yi >= 0 ? Math.round(Math.min.apply(null, cs.slice(yi).map(c => c.l))) : prev.ytdLow || null,
    cycleHigh: Math.round(Math.max.apply(null, cs.map(c => c.h))),
    ema50: ema_(closes, 50), ema100: ema_(closes, 100), ema200: ema_(closes, 200),
    adx: adx_(cs, 14),
    events: [], supports: [], resistances: [],
    sources: [{ title: '價格與日K：' + (cs.length > 400 ? 'Coinbase' : 'Coinbase / Kraken'), url: 'https://exchange.coinbase.com' }]
  };
  if (fund) m.sources.push({ title: '資金費率：' + fund.src, url: '' });
  if (m.dvol != null) m.sources.push({ title: 'DVOL：Deribit', url: 'https://www.deribit.com' });

  const sw = swings_(cs, m.price);
  let warning = '';
  try {
    const ai = researchWithClaude_(m);
    const toNum = v => typeof v === 'number' ? v : Number(String(v).replace(/[^\d.\-]/g, ''));
    const near = v => isFinite(v) && v > m.price * 0.6 && v < m.price * 1.6;
    m.events = (ai.events || []).filter(e => e && /^\d{4}-\d{2}-\d{2}$/.test(e.date) && e.name)
      .sort((a, b) => a.date < b.date ? -1 : 1).slice(0, 8);
    m.supports = (ai.supports || []).map(toNum).filter(v => near(v) && v < m.price).sort((a, b) => a - b);
    m.resistances = (ai.resistances || []).map(toNum).filter(v => near(v) && v > m.price).sort((a, b) => a - b);
    if (m.funding8h == null && isFinite(toNum(ai.funding8h)) && ai.funding8h != null) m.funding8h = toNum(ai.funding8h);
    if (m.dvol == null && isFinite(toNum(ai.dvol)) && ai.dvol != null) m.dvol = toNum(ai.dvol);
    m.regime = { summary: ai.summary || '' };
    (ai.sources || []).slice(0, 6).forEach(s => { if (s && s.url) m.sources.push({ title: String(s.title || s.url).slice(0, 60), url: s.url }); });
  } catch (e) {
    warning = '近期事件與支撐壓力沒有更新（' + e.message + '）';
  }
  if (!m.supports.length) m.supports = sw.supports;
  if (!m.resistances.length) m.resistances = sw.resistances;
  if (m.funding8h == null) { m.funding8h = prev.funding8h != null ? prev.funding8h : 0.01; warning += (warning ? '；' : '') + '資金費率抓不到，沿用舊值'; }
  if (m.dvol == null) m.dvol = prev.dvol || null;

  const hist = (prev.history || []).filter(h => h.date !== today_());
  hist.push({ date: today_(), price: m.price, rv14: m.rv14, dvol: m.dvol, funding8h: m.funding8h });
  m.history = hist.slice(-20);   // 單一屬性上限約 9KB；畫面與解說都沒用到，只留最近 20 筆
  return { market: m, warning: warning };
}

function researchWithClaude_(m) {
  const facts = { today: today_(), price: m.price, rv14: m.rv14, rv30: m.rv30, dvol: m.dvol, funding8h: m.funding8h, range14d: m.range14d, ema200: m.ema200, adx: m.adx };
  const prompt = '今天是 ' + today_() + '。以下是剛從交易所抓到的 BTC 數據：' + JSON.stringify(facts) + '\n'
    + '請用網路搜尋查：\n'
    + '1) 今天起 30 天內可能影響 BTC 的重大事件（FOMC、CPI、非農、大型 BTC 選擇權到期、重大監管消息），標 impact 為 high 或 medium；\n'
    + '2) 目前市場關注的 BTC 支撐與壓力價位（各 3～5 個）；\n'
    + '3) 若上面的 funding8h 或 dvol 是 null，查最新的 BTC 永續資金費率（每 8 小時 %，例如 0.01）與 Deribit DVOL。\n'
    + '查完之後，一定要呼叫 report 工具回報結果（價位只填數字，例如 80500）。';
  const report = {
    name: 'report',
    description: '回報查到的 BTC 近期事件、支撐壓力價位與摘要。查完後呼叫一次。',
    input_schema: {
      type: 'object',
      properties: {
        events: { type: 'array', items: { type: 'object', properties: {
          date: { type: 'string', description: 'YYYY-MM-DD' }, name: { type: 'string', description: '繁體中文事件名稱' },
          impact: { type: 'string', enum: ['high', 'medium'] } }, required: ['date', 'name', 'impact'] } },
        supports: { type: 'array', items: { type: 'number' }, description: '支撐價位，純數字' },
        resistances: { type: 'array', items: { type: 'number' }, description: '壓力價位，純數字' },
        funding8h: { type: ['number', 'null'], description: '每 8 小時資金費率 %，例如 0.01；不知道填 null' },
        dvol: { type: ['number', 'null'], description: 'Deribit DVOL；不知道填 null' },
        summary: { type: 'string', description: '2～3 句白話繁體中文（台灣用語），說明現在適不適合開 BTC 做多網格，不要用術語' },
        sources: { type: 'array', items: { type: 'object', properties: { title: { type: 'string' }, url: { type: 'string' } } } }
      },
      required: ['events', 'supports', 'resistances', 'summary']
    }
  };
  const j = claudeCall_(prompt, { maxTokens: 2000, tools: [{ type: 'web_search_20250305', name: 'web_search', max_uses: 4 }, report] });
  const call = (j.content || []).filter(b => b.type === 'tool_use' && b.name === 'report').pop();
  if (call && call.input) return call.input;
  const loose = parseJsonLoose_(textOf_(j));
  if (loose) return loose;
  throw new Error('Claude 沒有回報結構化結果');
}


  return { getMarket: apiGetMarket, updateMarket: apiUpdateMarket, ask: apiAskClaude };
})();
/** 研究室「BTC 網格體檢台」：讀快取的市場數據（不花錢） */
function api_gridGetMarket() { return GRID_.getMarket(); }
/** 更新市場數據（交易所數據＋Claude 上網查事件與支撐壓力，約 1～2 分鐘；有冷卻與每日上限） */
function api_gridUpdateMarket() { return GRID_.updateMarket(); }
/** 請 Claude 用白話解釋頁面算好的數字（提示詞固定在伺服器端） */
function api_gridAsk(data) { return GRID_.ask('', data); }

// ───────────────────────── 淨資產快照（資產總覽的走勢圖） ─────────────────────────
// 每天（時間觸發器）或手動記一筆：每個帳戶一天一列，同一天再記會覆蓋。
// 金額以 USD 存，另存當時匯率，畫圖時換成任何顯示幣別都是「當時的價值」。
const SNAP_SHEET = '淨資產快照';
const SNAP_COLS = ['日期', '帳戶', '淨資產 TWD', '總資產 TWD', '負債 TWD', '淨資產 USD', '總資產 USD', '負債 USD',
  'USD→TWD', 'USD→CNY', 'USD→HKD', 'USD→JPY', '價格與匯率變動', '類別 USD', '明細', '記錄時間', '來源'];
const SNAP_CCYS = ['USD', 'TWD', 'CNY', 'HKD'];
function snapSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SNAP_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SNAP_SHEET);
    sh.getRange(1, 1, 1, SNAP_COLS.length).setValues([SNAP_COLS]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function snapRows_() {
  const sh = ss_().getSheetByName(SNAP_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  return sh.getRange(2, 1, sh.getLastRow() - 1, SNAP_COLS.length).getValues().map(r => {
    const j = v => { try { return JSON.parse(v || 'null'); } catch (e) { return null; } };
    return { d: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : str_(r[0]), acct: str_(r[1]),
      net: num_(r[5]), tot: num_(r[6]), liab: num_(r[7]), fx: { USD: 1, TWD: num_(r[8]), CNY: num_(r[9]), HKD: num_(r[10]), JPY: num_(r[11]) },
      pe: j(r[12]), cats: mergeEtfCat_(j(r[13]) || {}), det: j(r[14]) || [], at: ms_(r[15]), src: str_(r[16]) };
  }).filter(x => x.d && x.acct && x.net !== null);
}
/** 給網頁的走勢資料（不含明細，避免太大） */
function readSnaps_() {
  try { return snapRows_().map(x => ({ d: x.d, acct: x.acct, net: x.net, tot: x.tot, liab: x.liab, fx: x.fx, pe: x.pe, cats: x.cats, src: x.src })).sort((a, b) => a.d < b.d ? -1 : 1); }
  catch (e) { console.warn('snaps', e); return []; }
}
/**
 * 持倉（v3.49 統一算法，和網頁相同）：持倉＝基準持倉量（沒填＝0）＋基準時間之後的所有真實交易（沒有基準時間＝全部交易都算）。
 * 有真實交易但沒有持倉列的資產也算。回傳 { 資產: 數量 }；holdBreak_ 另外回傳基準與之後買賣。
 */
function holdBreak_(acct, hold, real) {
  const out = {};
  const add = (asset, h) => { if (out[asset]) return; const legacy = h && str_(h.mode) === '真實交易';
    out[asset] = { base: legacy ? 0 : (h ? num_(h.qty) || 0 : 0), t0: legacy || !h || !(h.time instanceof Date) ? null : h.time.getTime(), buy: 0, sell: 0 }; };
  hold.filter(h => str_(h.acct) === acct && str_(h.asset)).forEach(h => add(str_(h.asset), h));
  real.filter(t => str_(t.acct) === acct && str_(t.asset)).forEach(t => add(str_(t.asset), null));
  real.forEach(t => {
    if (str_(t.acct) !== acct) return;
    const o = out[str_(t.asset)]; if (!o) return;
    if (o.t0 !== null && !(t.time instanceof Date && t.time.getTime() > o.t0)) return;
    if (str_(t.side) === '買') o.buy += num_(t.qty) || 0; else o.sell += num_(t.qty) || 0;
  });
  return out;
}
function holdingsEst_(acct) {
  const br = holdBreak_(acct, readT_('HOLD'), readT_('REAL')), out = {};
  Object.keys(br).forEach(k => out[k] = br[k].base + br[k].buy - br[k].sell);
  const cs = custSums_(acct); Object.keys(cs).forEach(k => out[k] = cs[k]);
  return out;
}
/** 保管處設成「各處加總」的資產：{ 資產: 加總數量 } */
function custSums_(acct, st) {
  const c = ((st || readSettings_()).custody || {})[acct] || {}, ids = toSet_((c.list || []).map(x => x.id)), out = {};
  Object.keys(c.sum || {}).forEach(a => { if (!c.sum[a]) return; const al = (c.alloc || {})[a] || {}; out[a] = Object.keys(al).reduce((t, id) => t + (ids[id] ? num_(al[id]) || 0 : 0), 0); });
  return out;
}
/** 一次性：舊版「跟隨真實交易」的持倉列改成「基準 0、沒有基準時間」（算法相同） */
function unifyHoldings_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('HOLD_UNIFY_1')) return;
  const rows = readT_('HOLD');
  let n = 0;
  rows.forEach(r => { if (str_(r.mode) === '真實交易') { r.qty = ''; r.time = ''; r.mode = '手動'; n++; } });
  if (n) writeT_('HOLD', rows);
  props.setProperty('HOLD_UNIFY_1', new Date().toISOString() + ' ' + n);
}
/**
 * 一次性（v3.87）：台股從「張」改成以「股」計（1 張 = 1000 股）。
 * 對象：數量單位是「張」，或代碼是 GOOGLEFINANCE("TPE:xxxx")*1000 這種乘以張數的運算式的資產。
 * 會改：資產設定（代碼改成 TPE:xxxx、單位「股」、數量小數位 0、價格小數位 2、手動價格 ÷1000）、
 *       持倉基準量 ×1000、真實交易與掛單成交（數量 ×1000、價格 ÷1000，金額不變）、
 *       掛單（價格 ÷1000、數量 ×1000）、淨資產快照明細（數量 ×1000、單價 ÷1000，市值不變），並清掉這些資產的歷史價格快取。
 * 改之前把受影響的列備份到隱藏工作表「_備份_張改股」。做過一次就不再做（指令碼屬性 LOT_TO_SHARE_1）。
 */
/** 舊快照的類別明細裡有 ETF：併進股票（v3.106 起 ETF 不再是獨立類別） */
function mergeEtfCat_(c) {
  if (!c || c.ETF === undefined) return c;
  const o = Object.assign({}, c); o['股票'] = (Number(o['股票']) || 0) + (Number(o.ETF) || 0); delete o.ETF; return o;
}
/** 追蹤金、銀、鉑、鈀現貨的 ETF（GLD、IAU、SLV、00635U、2840、518880…）：歸「貴金屬」而不是股票 */
const METAL_ETF = ['GLD', 'IAU', 'IAUM', 'GLDM', 'SGOL', 'AAAU', 'BAR', 'OUNZ', 'PHYS', 'SLV', 'SIVR', 'PSLV', 'PPLT', 'PALL', 'GLTR', '00635U', '2840', '518880', '159934'];
function isMetalEtf_(name, gf) {
  const t = String(gf || '').replace(/^.*GOOGLEFINANCE\("([^"]+)"\).*$/i, '$1').split(':').pop().toUpperCase().replace(/\.(HK|TW|SS|SZ)$/, '');
  const n = String(name || '').toUpperCase().replace(/\.(HK|TW|SS|SZ)$/, '');
  return METAL_ETF.indexOf(n) >= 0 || METAL_ETF.indexOf(t) >= 0 || /黃金|黄金|白銀|白银/.test(String(name || '')) && /ETF|基金/i.test(String(name || ''));
}
/** 一次性：資產工作表裡類別寫成 ETF 的改成「股票」，其中追蹤貴金屬的（GLD 等）改成「貴金屬」；
 *  第一版（ETF_TO_STOCK_1）已經把 GLD 等改成股票的，也一併改回貴金屬 */
function etfToStock_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ETF_TO_STOCK_2')) return 0;
  const sh = ss_().getSheetByName(SH.ASSET);
  const col = KEYS.ASSET.indexOf('cat') + 1, cName = KEYS.ASSET.indexOf('name'), cGf = KEYS.ASSET.indexOf('gf');
  if (col < 1) return 0;
  let n = 0;
  if (sh && sh.getLastRow() > 1) {
    const all = sh.getRange(2, 1, sh.getLastRow() - 1, KEYS.ASSET.length).getValues();
    const rg = sh.getRange(2, col, all.length, 1), v = rg.getValues();
    v.forEach((r, i) => {
      const c = String(r[0]).trim(), metal = isMetalEtf_(all[i][cName], all[i][cGf]);
      if (c.toUpperCase() === 'ETF') { r[0] = metal ? '貴金屬' : '股票'; n++; }
      else if (c === '股票' && metal) { r[0] = '貴金屬'; n++; }
    });
    if (n) rg.setValues(v);
  }
  props.setProperty('ETF_TO_STOCK_2', String(Date.now()));
  return n;
}
function lotToShares_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('LOT_TO_SHARE_1')) return '';
  const lock = LockService.getDocumentLock(); lock.waitLock(30000);
  try {
    if (props.getProperty('LOT_TO_SHARE_1')) return '';
    const assets = readAssetRows_();
    const tgt = {};
    assets.forEach(a => {
      const m = /^GOOGLEFINANCE\("((?:TPE|TWO):[0-9A-Z]{4,6})"\)\s*\*\s*(\d+)$/i.exec(str_(a.gf).replace(/^=+/, ''));
      if (m || a.unit === '張') tgt[a.name] = { k: m ? +m[2] : 1000, gf: m ? m[1].toUpperCase() : a.gf };
    });
    const names = Object.keys(tgt);
    if (!names.length) { props.setProperty('LOT_TO_SHARE_1', new Date().toISOString() + ' 沒有以張計的資產'); return ''; }
    const ss = ss_(), log = [];
    const hold = readT_('HOLD'), real = readT_('REAL'), logs = readT_('LOG'), orders = readOrders_();
    const mine = r => !!tgt[str_(r.asset)];
    // 備份
    const bk = ss.getSheetByName('_備份_張改股') || ss.insertSheet('_備份_張改股');
    try { bk.hideSheet(); } catch (e) { /* 無所謂 */ }
    const snapSh = ss.getSheetByName(SNAP_SHEET);
    const snapVals = snapSh && snapSh.getLastRow() > 1 ? snapSh.getRange(2, 15, snapSh.getLastRow() - 1, 1).getValues() : [];
    const dump = { at: new Date().toISOString(), assets: assets.filter(a => tgt[a.name]), hold: hold.filter(mine), real: real.filter(mine), log: logs.filter(mine), orders: orders.filter(mine), snapDetail: snapVals.map(r => r[0]) };
    const txt = JSON.stringify(dump), parts = [];
    for (let i = 0; i < txt.length; i += 45000) parts.push(["'" + txt.slice(i, i + 45000)]);
    bk.getRange(bk.getLastRow() + 1, 1, parts.length, 1).setValues(parts);
    const k = n => tgt[n].k;
    // 資產設定
    writeAssets_(assets.map(a => {
      const o = Object.assign({}, a, { gfPrice: '' });
      if (tgt[a.name]) { o.gf = tgt[a.name].gf; o.unit = '股'; o.qd = 0; o.pd = 2; if (num_(a.manual) > 0) o.manual = round_(a.manual / k(a.name), 4); log.push(a.name + '：代碼 ' + o.gf + '，以股計'); }
      return o;
    }));
    // 持倉基準量
    let n = 0;
    hold.forEach(h => { if (mine(h) && num_(h.qty) !== null) { h.qty = round_(num_(h.qty) * k(str_(h.asset)), 4); n++; } });
    if (n) writeT_('HOLD', hold);
    // 真實交易、掛單成交：數量 ×k、價格 ÷k（金額不變）
    const conv = (rows, t) => { let c = 0; rows.forEach(r => { if (!mine(r)) return; const f = k(str_(r.asset)); if (num_(r.qty) !== null) r.qty = round_(num_(r.qty) * f, 4); if (num_(r.price) !== null) r.price = round_(num_(r.price) / f, 6); c++; }); if (c) writeT_(t, rows); return c; };
    const nr = conv(real, 'REAL'), nl = conv(logs, 'LOG');
    // 掛單
    let no = 0;
    orders.forEach(o => { if (!mine(o)) return; const f = k(o.asset); o.price = round_((num_(o.price) || 0) / f, 6); o.base = round_((num_(o.base) || 0) * f, 4); o.adj = round_((num_(o.adj) || 0) * f, 4); no++; });
    if (no) writeOrders_(orders);
    // 淨資產快照明細 [名稱, 數量, 單價(USD)]
    let ns = 0;
    if (snapVals.length) {
      const out = snapVals.map(r => {
        let d; try { d = JSON.parse(r[0] || '[]'); } catch (e) { return [r[0]]; }
        let ch = false;
        (Array.isArray(d) ? d : []).forEach(x => { if (Array.isArray(x) && tgt[x[0]]) { const f = k(x[0]); x[1] = round_(x[1] * f, 4); x[2] = round_(x[2] / f, 10); ch = true; } });
        if (ch) ns++;
        return [ch ? JSON.stringify(d) : r[0]];
      });
      if (ns) snapSh.getRange(2, 15, out.length, 1).setValues(out);
    }
    // 歷史價格快取：這些資產重新抓（之後就是每股價格）
    const ph = ss.getSheetByName(PH_SHEET);
    if (ph && ph.getLastRow() > 1) {
      const v = ph.getRange(2, 1, ph.getLastRow() - 1, 5).getValues(), keep = v.filter(r => !tgt[str_(r[0])]);
      if (keep.length !== v.length) { ph.getRange(2, 1, v.length, 5).clearContent(); if (keep.length) ph.getRange(2, 1, keep.length, 5).setValues(keep); }
    }
    SpreadsheetApp.flush();
    const msg = log.join('；') + `｜持倉 ${n}、真實交易 ${nr}、掛單成交 ${nl}、掛單 ${no}、快照 ${ns} 筆已換算`;
    props.setProperty('LOT_TO_SHARE_1', new Date().toISOString() + ' ' + msg);
    console.log('張改股：' + msg);
    return msg;
  } finally { lock.releaseLock(); }
}
/** 記錄快照。acct 空白＝所有帳戶。回傳記錄結果文字 */
function snapshotAll_(src, acct) {
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const fx = fxLatest_();
  if (!fx || !fx.TWD) throw new Error('抓不到匯率，這次沒有記錄');
  const rate = c => c === 'USD' ? 1 : fx[c];
  const assets = {}; readAssets_().forEach(a => assets[a.name] = a);
  const accts = acct ? [acct] : readSettings_().accounts;
  const old = snapRows_();
  const log = [];
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const sh = snapSheet_();
    accts.forEach(ac => {
      const est = holdingsEst_(ac);
      let tot = 0, liab = 0, missing = [];
      const cats = {}, det = [];
      Object.keys(est).forEach(n => {
        const q = est[n], a = assets[n];
        if (!q || !a) return;
        if (!(a.price > 0) || !(rate(a.ccy) > 0)) { missing.push(n); return; }
        const unit = a.price / rate(a.ccy), v = q * unit, cat = a.cat || '股票';
        det.push([n, round_(q, 8), round_(unit, 8)]);
        if (cat === '負債') liab += v; else tot += v;
        cats[cat] = round_((cats[cat] || 0) + v, 2);
      });
      if (!det.length) return;
      // 和上一個點比：只因價格與匯率造成的變動（數量用上一個點的數量）
      const prev = old.filter(x => x.acct === ac && x.d < today).sort((x, y) => x.d < y.d ? 1 : -1)[0];
      let pe = null;
      if (prev) {
        const pm = {}; prev.det.forEach(r => pm[r[0]] = r);
        pe = {};
        SNAP_CCYS.forEach(c => {
          let e = 0;
          det.forEach(r => {
            const p0 = pm[r[0]]; if (!p0) return;
            const sign = (assets[r[0]].cat === '負債') ? -1 : 1;
            e += sign * p0[1] * (r[2] * rate(c) - p0[2] * (prev.fx[c] || rate(c)));
          });
          pe[c] = round_(e, 2);
        });
      }
      const row = [today, ac, round_((tot - liab) * fx.TWD, 0), round_(tot * fx.TWD, 0), round_(liab * fx.TWD, 0), round_(tot - liab, 2), round_(tot, 2), round_(liab, 2),
        fx.TWD, fx.CNY, fx.HKD, fx.JPY || '', pe ? JSON.stringify(pe) : '', JSON.stringify(cats), JSON.stringify(det), new Date(), src];
      // 同一天同一帳戶：覆蓋
      let r0 = -1;
      if (sh.getLastRow() > 1) {
        const keys = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
        keys.forEach((k, i) => { const d = k[0] instanceof Date ? Utilities.formatDate(k[0], tz, 'yyyy-MM-dd') : str_(k[0]); if (d === today && str_(k[1]) === ac) r0 = i + 2; });
      }
      if (r0 < 0) r0 = sh.getLastRow() + 1;
      sh.getRange(r0, 1, 1, 1).setNumberFormat('@');
      sh.getRange(r0, 1, 1, SNAP_COLS.length).setValues([row]);
      log.push(ac + '：淨資產 NT$' + Math.round((tot - liab) * fx.TWD).toLocaleString('en-US') + (missing.length ? '（沒有價格、未計入：' + missing.join('、') + '）' : ''));
    });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return log.length ? today + ' 已記錄\n' + log.join('\n') : '沒有任何帳戶有持倉，這次沒有記錄';
}
/** 每日時間觸發器呼叫（載入器的 dailySnapshot） */
function dailySnapshot() {
  const t0 = Date.now();
  let m = '', err = null;
  try { m = snapshotAll_('自動'); } catch (e) { err = e; m = '快照失敗：' + e.message; }
  try { const a = calAiAuto_(t0); if (a) m += '\n' + a; } catch (e) { console.warn('calAi auto', e); }
  console.log(m);
  if (err) throw err;
  return m;
}
/** 網頁上的「立即記錄」 */
function api_snapshotNow(acct) {
  snapshotAll_('手動', acct || '');
  return api_load();
}

// ───────────────────────── 匯率（美元／人民幣／台幣） ─────────────────────────
// 來源：fawazahmed0 currency-api（免金鑰，每日匯率，2024-03 起有歷史資料）；
// 備援網址 currency-api.pages.dev。歷史匯率存在「匯率」工作表，抓過就不再抓。
const CCYS = ['USD', 'CNY', 'TWD', 'HKD', 'JPY'];
const FX_SHEET = '匯率';
const FX_FIRST = '2024-03-06';
// 2024-03 以前沒有每日匯率，用年平均（近似值；1 USD = ?）
const FX_OLD = {
  2013: { CNY: 6.15, TWD: 29.8, HKD: 7.76, JPY: 97.6 }, 2014: { CNY: 6.16, TWD: 30.4, HKD: 7.75, JPY: 105.9 }, 2015: { CNY: 6.23, TWD: 31.8, HKD: 7.75, JPY: 121.0 },
  2016: { CNY: 6.64, TWD: 32.3, HKD: 7.76, JPY: 108.8 }, 2017: { CNY: 6.76, TWD: 30.4, HKD: 7.79, JPY: 112.2 }, 2018: { CNY: 6.62, TWD: 30.2, HKD: 7.84, JPY: 110.4 },
  2019: { CNY: 6.91, TWD: 30.9, HKD: 7.84, JPY: 109.0 }, 2020: { CNY: 6.90, TWD: 29.5, HKD: 7.76, JPY: 106.8 }, 2021: { CNY: 6.45, TWD: 28.0, HKD: 7.77, JPY: 109.8 },
  2022: { CNY: 6.73, TWD: 29.8, HKD: 7.83, JPY: 131.5 }, 2023: { CNY: 7.08, TWD: 31.2, HKD: 7.83, JPY: 140.5 }, 2024: { CNY: 7.19, TWD: 31.4, HKD: 7.82, JPY: 151.4 }
};
function normCcy_(c) { c = str_(c).toUpperCase(); if (c === 'RMB') c = 'CNY'; if (c === 'NTD') c = 'TWD'; return CCYS.indexOf(c) >= 0 ? c : 'USD'; }
function fxUrls_(d) {
  return ['https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@' + d + '/v1/currencies/usd.min.json',
    'https://' + d + '.currency-api.pages.dev/v1/currencies/usd.min.json'];
}
function fxParse_(res) {
  try {
    if (res.getResponseCode() !== 200) return null;
    const j = JSON.parse(res.getContentText());
    const u = j && j.usd;
    if (!u || !(u.cny > 0) || !(u.twd > 0) || !(u.hkd > 0)) return null;
    const o = { CNY: u.cny, TWD: u.twd, HKD: u.hkd, date: str_(j.date) };
    if (u.jpy > 0) o.JPY = u.jpy;
    return o;
  } catch (e) { return null; }
}
/** 一次抓多個日期（含 'latest'），先主網址、失敗的再用備援 */
function fxFetchMany_(dates) {
  const out = {};
  if (!dates.length) return out;
  [0, 1].forEach(k => {
    const need = dates.filter(d => !out[d]);
    if (!need.length) return;
    let res = [];
    try { res = UrlFetchApp.fetchAll(need.map(d => ({ url: fxUrls_(d)[k], muteHttpExceptions: true }))); } catch (e) { console.warn('fx fetch', e); return; }
    need.forEach((d, i) => { const r = res[i] && fxParse_(res[i]); if (r) out[d] = r; });
  });
  return out;
}
/**
 * 最新匯率（1 USD = ?）：先用 Yahoo 即時匯率（交易時段約每分鐘變動），抓不到再用 currency-api 的每日匯率。
 * 快取 10 分鐘；「更新現價」會清掉快取一起重抓。
 */
function fxLatest_() {
  const cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  const hit = cache.get('fx:latest');
  if (hit) { try { const h = JSON.parse(hit); if (h && h.HKD && h.JPY) return h; } catch (e) { /* 重抓 */ } }
  let r = fxYahoo_();
  if (!r) { r = fxFetchMany_(['latest']).latest; if (r) { r.source = 'currency-api（每日）'; r.at = Date.now(); } }
  if (r) { cache.put('fx:latest', JSON.stringify(r), 600); props.setProperty('fxLast', JSON.stringify(r)); return r; }
  try { const last = JSON.parse(props.getProperty('fxLast') || 'null'); if (last) { last.stale = true; return last; } } catch (e) { /* 無 */ }
  return null;
}
const FX_SANE = { CNY: [5, 9], TWD: [24, 40], HKD: [7.6, 8], JPY: [70, 250] };
function fxYahoo_() {
  const keys = ['CNY', 'TWD', 'HKD', 'JPY'], out = {};
  let res = [];
  try {
    res = UrlFetchApp.fetchAll(keys.map(k => ({ url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(k + '=X') + '?range=1d&interval=1d',
      muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' } })));
  } catch (e) { console.warn('fx yahoo', e); return null; }
  let t = 0;
  keys.forEach((k, i) => {
    try {
      const r = res[i]; if (!r || r.getResponseCode() !== 200) return;
      const m = JSON.parse(r.getContentText()).chart.result[0].meta, v = +m.regularMarketPrice;
      if (v >= FX_SANE[k][0] && v <= FX_SANE[k][1]) { out[k] = v; if (m.regularMarketTime) t = Math.max(t, m.regularMarketTime * 1000); }
    } catch (e) { /* 這個幣別略過 */ }
  });
  if (!(out.CNY && out.TWD && out.HKD)) return null;
  if (!out.JPY) { try { const d = fxFetchMany_(['latest']).latest; if (d && d.JPY) out.JPY = d.JPY; } catch (e) { /* 沒有日圓也可以 */ } }
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  out.date = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  out.source = 'Yahoo（即時）';
  out.at = Date.now();
  if (t) out.quoteAt = t;
  return out;
}
/** 取得這些日期（yyyy-MM-dd）的匯率；沒抓過的會去抓（一次最多 25 個）並存到「匯率」工作表 */
function fxHist_(dates) {
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const ss = ss_();
  let sh = ss.getSheetByName(FX_SHEET);
  const have = {};
  if (sh && sh.getLastRow() > 1) {
    const nc = Math.min(5, sh.getMaxColumns());
    sh.getRange(2, 1, sh.getLastRow() - 1, nc).getValues().forEach(r => {
      const d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : str_(r[0]);
      if (d && num_(r[1]) > 0 && num_(r[2]) > 0 && num_(r[4]) > 0) have[d] = { CNY: num_(r[1]), TWD: num_(r[2]), HKD: num_(r[4]) };
    });
  }
  const key = d => d < FX_FIRST ? FX_FIRST : d;
  const want = [];
  dates.forEach(d => { if (d < FX_FIRST) return; const k = key(d); if (k < today && !have[k] && want.indexOf(k) < 0) want.push(k); });
  const got = fxFetchMany_(want.slice(0, 25));
  const rows = Object.keys(got).map(d => [d, got[d].CNY, got[d].TWD, got[d].date || d, got[d].HKD]);
  if (rows.length) {
    if (!sh) {
      sh = ss.insertSheet(FX_SHEET);
      sh.getRange(1, 1, 1, 5).setValues([['日期', 'USD→CNY', 'USD→TWD', '資料日期', 'USD→HKD']]).setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    if (sh.getMaxColumns() < 5) sh.insertColumnsAfter(sh.getMaxColumns(), 5 - sh.getMaxColumns());
    if (!str_(sh.getRange(1, 5).getValue())) sh.getRange(1, 5).setValue('USD→HKD').setFontWeight('bold').setBackground('#22313f').setFontColor('#ffffff');
    const r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(r0, 4, rows.length, 1).setNumberFormat('@');
    sh.getRange(r0, 1, rows.length, 5).setValues(rows);
    rows.forEach(r => have[r[0]] = { CNY: r[1], TWD: r[2], HKD: r[4] });
  }
  const out = {};
  dates.forEach(d => {
    if (d < FX_FIRST) { const y = +d.slice(0, 4), r = FX_OLD[y] || FX_OLD[y < 2013 ? 2013 : 2024]; out[d] = Object.assign({ approx: true }, r); return; }
    const k = key(d); if (have[k]) out[d] = have[k];
  });
  return out;
}
function fxForLoad_(trades) {
  try {
    const latest = fxLatest_();
    const ds = [];
    trades.forEach(t => { if (t.d && ds.indexOf(t.d) < 0) ds.push(t.d); });
    let hist = {};
    try { hist = fxHist_(ds); } catch (e) { console.warn('fx hist', e); }
    return { latest: latest, hist: hist };
  } catch (e) { console.warn('fx', e); return { latest: null, hist: {} }; }
}


// ───────────────────────── 手機離線版（PWA）同步 API ─────────────────────────
// 前端放在 GitHub Pages，用 POST 呼叫這裡；每個請求都要帶同步金鑰（存在指令碼屬性 SYNC_KEY）。
// 寫入是一批「操作」：依序套用、每個操作有唯一 ID，重送不會重複執行。
function syncMutations_() {
  return { api_setStatus, api_recordFills, api_updateOrder, api_addOrder, api_deleteOrders, api_duplicate, api_addOrders,
    api_saveTrade, api_deleteTrade, api_saveReal, api_deleteReal, api_confirmReal, api_importReal, api_saveDone, api_deleteDone,
    api_saveHolding, api_deleteHolding, api_saveSettings, api_saveNotes, api_saveInflow, api_saveCashflow, api_saveGifts, api_setAvatar, api_saveCustody, api_saveReminders, api_saveLabTool, api_deleteLabTool, api_addAccount, api_setManualPrice };
}
function syncCalls_() {
  return { api_load, api_refreshPrices, api_saveAi, api_aiList, api_aiDelete, api_aiStep, api_renameAccount, api_deleteAccount,
    api_docAdd, api_docGet, api_docDelete, api_saveAssets, api_addAccount, api_setPassword, api_priceHistory, api_dividends, api_refHistory, api_fxHistory, api_fetchLogos, api_addPortfolioItem, api_updateAssetInfo, api_snapshotNow, api_calendar, api_calAiStep, api_calAiSetAuto, api_pageAi, api_pageAiNews, api_gridGetMarket, api_gridUpdateMarket, api_gridAsk, api_labGet, api_labSet };
}
function safeEq_(a, b) {
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  let req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return out({ ok: false, error: '請求格式錯誤' }); }
  const key = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  if (!key) return out({ ok: false, auth: true, error: '還沒啟用手機離線版：請在 Apps Script 執行 syncSetup' });
  if (!req.key || !safeEq_(String(req.key), key)) { Utilities.sleep(1000); return out({ ok: false, auth: true, error: '同步金鑰不正確' }); }
  try {
    if (Array.isArray(req.ops)) return out(syncOps_(req.ops));
    if (req.call) {
      const f = syncCalls_()[req.call];
      if (!f) throw new Error('不支援的功能 ' + req.call);
      return out({ ok: true, result: f.apply(null, Array.isArray(req.args) ? req.args : []) });
    }
    return out({ ok: true, result: api_load() });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}
const SYNC_SHEET = '_同步紀錄';
/** 暫時性的錯誤（鎖、服務忙碌、逾時）不算處理過，前端會再送 */
function syncTransient_(msg) { return /lock|timed? ?out|timeout|service.*(unavailable|failed|error)|internal error|try again|too many|exceeded maximum/i.test(msg); }
function syncOps_(ops) {
  const ss = ss_();
  let sh = ss.getSheetByName(SYNC_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SYNC_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['操作 ID', '時間', '結果']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    try { sh.hideSheet(); } catch (x) { /* 隱藏失敗沒關係 */ }
  }
  const seen = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => seen[str_(r[0])] = 1);
  const fns = syncMutations_(), results = [], log = [];
  BATCH_ = true;
  try {
    for (let i = 0; i < Math.min(ops.length, 100); i++) {
      const op = ops[i] || {};
      const id = str_(op.id);
      if (!id) continue;
      if (seen[id]) { results.push({ id: id, ok: true, dup: true }); continue; }
      const f = fns[op.fn];
      if (!f) { results.push({ id: id, ok: false, error: '不支援的操作 ' + op.fn }); log.push([id, new Date(), 'err']); continue; }
      try {
        f.apply(null, Array.isArray(op.args) ? op.args : []);
        results.push({ id: id, ok: true }); log.push([id, new Date(), 'ok']); seen[id] = 1;
      } catch (err) {
        const msg = String(err && err.message || err);
        if (syncTransient_(msg)) { results.push({ id: id, ok: false, retry: true, error: msg }); break; }   // 保持順序：後面的下次再送
        results.push({ id: id, ok: false, error: msg }); log.push([id, new Date(), 'err: ' + msg.slice(0, 200)]); seen[id] = 1;
      }
    }
  } finally { BATCH_ = false; }
  if (log.length) {
    sh.getRange(sh.getLastRow() + 1, 1, log.length, 3).setValues(log);
    const extra = sh.getLastRow() - 1 - 3000;   // 只留最近 3000 筆
    if (extra > 0) sh.deleteRows(2, extra);
  }
  return { ok: true, results: results, state: api_load() };
}
/** 在編輯器執行（或從選單）：產生同步金鑰並顯示設定步驟。已經有金鑰就顯示現有的。 */
function syncSetup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('SYNC_KEY');
  const isNew = !key;
  if (!key) { key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); props.setProperty('SYNC_KEY', key); }
  const msg = (isNew ? '已產生同步金鑰。' : '目前的同步金鑰：') + '\n\n' + key + '\n\n' +
    '接下來：\n1. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「任何人」→ 部署，複製網址（/exec 結尾）。\n' +
    '2. 打開手機離線版（GitHub Pages 網址），貼上這個網址和金鑰。\n\n' +
    '金鑰等於這份資料的鑰匙，不要分享。要換金鑰請執行 syncResetKey。\n' +
    '提醒：啟用後，原本的網頁介面網址要在後面加上 ?k=金鑰 才能開。';
  console.log(msg);
  try { SpreadsheetApp.getUi().alert('手機離線版設定', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* 從編輯器執行時沒有對話框 */ }
  return msg;
}
/** 換一把新的同步金鑰（舊金鑰立刻失效，各裝置要重新輸入） */
function syncResetKey() {
  PropertiesService.getScriptProperties().deleteProperty('SYNC_KEY');
  return syncSetup();
}

// ───────────────────────── 歷史價格（真實交易紀錄的圖表用） ─────────────────────────
const PH_SHEET = '歷史價格';
const PH_FROM = '2013-01-01';
/** 回傳 { asset, ccy, source, points: [[yyyy-MM-dd, price], ...]（每週）, updated } */
function api_priceHistory(asset, force) {
  const a = readAssetRows_().find(x => x.name === asset);
  if (!a) throw new Error('找不到資產 ' + asset);
  return phGet_(a, asset, force);
}
/** 研究室「資產相關性」的參考標的（不在帳戶裡也能查；只開放這張清單，避免被拿去查任意網址） */
const PH_REF = {
  SPY: { gf: 'NYSEARCA:SPY', ccy: 'USD', label: '標普 500' },
  QQQ: { gf: 'NASDAQ:QQQ', ccy: 'USD', label: '那斯達克 100' },
  '0050': { gf: 'TPE:0050', ccy: 'TWD', label: '台灣 50' },
  VT: { gf: 'NYSEARCA:VT', ccy: 'USD', label: '全球股市' },
  TLT: { gf: 'NASDAQ:TLT', ccy: 'USD', label: '美國長期公債' },
  '2800': { gf: 'HKG:2800', ccy: 'HKD', label: '恆生指數（盈富基金）' }
};
function api_refHistory(sym, force) {
  const r = PH_REF[str_(sym)];
  if (!r) throw new Error('不支援的參考標的 ' + sym);
  const out = phGet_({ name: str_(sym), gf: r.gf, cg: '', ccy: r.ccy }, '參考:' + str_(sym), force);
  out.label = r.label; out.ccy = r.ccy;
  return out;
}
/** 抓（或讀快取）一個資產的每週歷史價格；key 是快取工作表裡的名稱 */
/**
 * 歷史價格實際的報價幣別（各來源不一定和資產設定的計價幣別相同，例如易方达沪深300 用港股 2827 的走勢）。
 * 研究室換算成同一個基準幣別時用這個。從來源字串推（快取工作表裡只存來源）。
 */
function phQccy_(src, a) {
  src = str_(src);
  let m = /^Yahoo Finance（([^，）]+)/.exec(src);
  if (m) { const y = m[1]; if (/\.TWO?$/.test(y)) return 'TWD'; if (/\.HK$/.test(y)) return 'HKD'; if (/\.(SS|SZ)$/.test(y)) return 'CNY'; if (/\.T$/.test(y)) return 'JPY';
    m = /-([A-Z]{3})$/.exec(y); if (m) return normCcy_(m[1]); m = /^([A-Z]{3})TWD=X$/.exec(y); if (m) return 'TWD'; return 'USD'; }
  if (/^Kraken/.test(src)) return 'USD';
  m = /^騰訊財經（(us|hk|sh|sz)/.exec(src); if (m) return { us: 'USD', hk: 'HKD', sh: 'CNY', sz: 'CNY' }[m[1]];
  if (/^FinMind/.test(src)) return 'TWD';
  return a ? normCcy_(a.ccy) : 'USD';
}
function phGet_(a, asset, force, custom) {
  const q = r => { if (r && !r.qccy) r.qccy = custom ? 'TWD' : phQccy_(r.source, a); return r; };
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const ss = ss_();
  let sh = ss.getSheetByName(PH_SHEET);
  const cached = phRead_(sh, asset, tz);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  if (cached && !force && cached.points.length && daysBetween_(cached.updated, today) < 7) return q(cached);
  let res = null;
  const tries = [];
  // 依序試：Yahoo（已含分割調整）→ 加密貨幣：Kraken、CoinGecko → 股票：騰訊財經（美股、港股、A 股）、FinMind（台股）→ 黃金：PAXG、GLD → GOOGLEFINANCE
  const thin = () => !res || res.points.length < 10;
  const tryP = (tag, fn) => { try { const r = fn(); tries.push(tag + ':' + (r ? r.points.length : '略過')); if (r && r.points.length && (!res || r.points.length > res.points.length)) res = r; } catch (e) { tries.push(tag + ':' + e.message); } };
  const metal = metalCode_(a), crypto = !metal && (a.cg || !a.gf || /^CURRENCY:/i.test(a.gf));
  if (custom) custom(tryP); else if (!noPx_(a)) {
  tryP('yahoo', () => phYahoo_(a));
  if (thin() && crypto) tryP('kraken', () => phKraken_(a));
  if (thin() && crypto && a.cg) tryP('cg', () => phCoinGecko_(a));
  if (thin() && crypto && a.cg) tryP('paprika', () => phPaprika_(a));
  if (thin() && crypto) tryP('mexc', () => phMexc_(a));
  if (thin() && metal === 'XAU') tryP('paxg', () => phKraken_(a, 'PAXG'));
  if (thin() && !crypto) { const tc = phTencentCode_(a); if (tc) tryP('tencent', () => phTencent_(a, tc)); }
  if (thin() && !crypto) { const tw = phTwCode_(a); if (tw) tryP('finmind', () => phFinMind_(a, tw)); }
  if (thin() && (a.gf || /^[A-Z]{2,6}$/.test(a.name))) tryP('gf', () => phGoogleFinance_(a, sh));
  }
  console.log('priceHistory ' + asset + ' ' + tries.join(' | '));
  if (!res || !res.points.length) {
    if (cached && cached.points.length) return q(cached);
    return { asset: asset, ccy: a.ccy, source: '', points: [], updated: today, note: !custom && noPx_(a) ? '這個資產設定為不抓價格' : '抓不到歷史價格（' + tries.join('；') + '）' };
  }
  // 只留 2013 年以後（老牌股票的 range=max 會有幾十年，工作表會變得很大、讀寫很慢）
  res.points = res.points.filter(p => String(p[0]) >= PH_FROM);
  // 存進工作表（整個資產重寫）。研究室會連續抓很多資產：上鎖避免同時改寫互相蓋掉；存檔失敗也照樣回傳資料
  try {
    const lock = LockService.getDocumentLock(); lock.waitLock(30000);
    try {
      sh = ss.getSheetByName(PH_SHEET);
      if (!sh) { sh = ss.insertSheet(PH_SHEET); sh.getRange(1, 1, 1, 5).setValues([['資產', '日期', '價格', '來源', '更新日']]).setFontWeight('bold'); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) { /* 無 */ } }
      const keep = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().filter(r => str_(r[0]) !== asset && (r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : str_(r[1])) >= PH_FROM) : [];
      const rows = keep.concat(res.points.map(p => [asset, p[0], p[1], res.source, today]));
      sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 5).clearContent();
      if (rows.length) { if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows()); sh.getRange(2, 2, rows.length, 1).setNumberFormat('@'); sh.getRange(2, 1, rows.length, 5).setValues(rows); }
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
  } catch (e) { console.warn('priceHistory 快取寫入失敗 ' + asset + '：' + e.message); }
  return q({ asset: asset, ccy: a.ccy, source: res.source, points: res.points, updated: today });
}
/**
 * 研究室「資產相關性」換算基準幣別用的每週匯率：1 單位外幣＝多少台幣。
 * 來源：Yahoo（USDTWD=X 等）→ FinMind 台灣銀行牌告（即期買賣中價，沒有即期就用現金中價）。快取在「歷史價格」工作表（匯率:USD）。
 */
function api_fxHistory(ccy, force) {
  ccy = str_(ccy).toUpperCase();
  if (['USD', 'CNY', 'HKD', 'JPY'].indexOf(ccy) < 0) throw new Error('不支援的幣別 ' + ccy);
  const out = phGet_({ name: ccy, gf: '', cg: '', ccy: 'TWD' }, '匯率:' + ccy, force, tryP => {
    tryP('yahoo', () => phYahoo_({ name: ccy, gf: '', cg: '', ccy: 'TWD' }, ccy + 'TWD=X'));
    tryP('finmind', () => phFinMindFx_(ccy));
  });
  out.ccy = ccy; out.qccy = 'TWD';
  return out;
}
function phFinMindFx_(ccy) {
  const res = UrlFetchApp.fetch('https://api.finmindtrade.com/api/v4/data?dataset=TaiwanExchangeRate&data_id=' + encodeURIComponent(ccy) + '&start_date=' + PH_FROM, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!j || j.status !== 200 || !Array.isArray(j.data) || !j.data.length) throw new Error(String((j && j.msg) || '無資料').slice(0, 80));
  const mid = r => +r.spot_buy > 0 && +r.spot_sell > 0 ? (+r.spot_buy + +r.spot_sell) / 2 : +r.cash_buy > 0 && +r.cash_sell > 0 ? (+r.cash_buy + +r.cash_sell) / 2 : 0;
  return { source: 'FinMind（台灣銀行牌告 ' + ccy + '/TWD，每週）', points: phWeekly_(j.data.map(r => [String(r.date).slice(0, 10), mid(r)])) };
}
function daysBetween_(d1, d2) { return Math.round((new Date(d2) - new Date(d1)) / 864e5); }
function phRead_(sh, asset, tz) {
  if (!sh || sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().filter(r => str_(r[0]) === asset);
  if (!rows.length) return null;
  const f = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : str_(v);
  const points = rows.map(r => [f(r[1]), num_(r[2])]).filter(p => p[0] && p[1] > 0).sort((x, y) => x[0] < y[0] ? -1 : 1);
  return { asset: asset, ccy: '', source: str_(rows[0][3]), points: points, updated: f(rows[0][4]) };
}
/** 把每日或任意間隔的資料壓成每週一點（取該週最後一筆），並去掉無效值 */
function phWeekly_(pairs) {
  const out = [], seen = {};
  pairs.forEach(p => {
    if (!(p[1] > 0)) return;
    const d = new Date(p[0]); const wk = Math.floor((d.getTime() + 3 * 864e5) / (7 * 864e5));
    seen[wk] = p;
  });
  Object.keys(seen).sort((x, y) => x - y).forEach(k => out.push([seen[k][0], round_(seen[k][1], 6)]));
  return out;
}
function phYahooSymbol_(a) {
  const gf = String(a.gf || '');
  const m = /([A-Z]{2,8}):([A-Za-z0-9.\-]+)/.exec(gf);
  if (m) {
    const ex = m[1], t = m[2];
    if (ex === 'TPE') return t + '.TW';
    if (ex === 'TWO') return t + '.TWO';
    if (ex === 'HKG') return ('0000' + t).slice(-4) + '.HK';
    if (ex === 'SHA') return t + '.SS';
    if (ex === 'SHE') return t + '.SZ';
    if (ex === 'TYO') return t + '.T';
    if (ex === 'CURRENCY' && METAL_YAHOO[t.slice(0, 3).toUpperCase()]) return METAL_YAHOO[t.slice(0, 3).toUpperCase()];
    if (ex === 'CURRENCY') return t.length === 6 ? t.slice(0, 3) + '-' + t.slice(3) : null;
    return t;
  }
  const t = phTicker_(a);
  if (/^\d{4,5}$/.test(t)) return a.ccy === 'TWD' ? t + '.TW' : ('0000' + t).slice(-4) + '.HK';   // 沒寫交易所的數字代碼
  if (a.cg || !gf) return /^[A-Za-z0-9]{2,10}$/.test(a.name) ? a.name.toUpperCase() + '-' + a.ccy : null;   // 加密貨幣
  return null;
}
function phYahoo_(a, symOverride) {
  const sym = symOverride || phYahooSymbol_(a);
  if (!sym) return null;
  const mult = (/\)\s*\*\s*(\d+(?:\.\d+)?)/.exec(String(a.gf || '')) || [0, 1])[1] * 1 || 1;
  const hosts = ['query1.finance.yahoo.com', 'query2.finance.yahoo.com'];
  let res = null, code = 0;
  // 共用 IP 常被 Yahoo 限流（429）：兩個主機各試一次，都被擋就停一下再試一輪
  const p1 = Math.floor(new Date(PH_FROM + 'T00:00:00Z').getTime() / 1000), p2 = Math.floor(Date.now() / 1000) + 86400;
  for (let round = 0; round < 2 && code !== 200; round++) {
    if (round) Utilities.sleep(2000);
    for (let i = 0; i < hosts.length; i++) {
      const url = 'https://' + hosts[i] + '/v8/finance/chart/' + encodeURIComponent(sym) + '?period1=' + p1 + '&period2=' + p2 + '&interval=1wk';
      res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' } });
      code = res.getResponseCode();
      if (code === 200) break;
    }
    if (code !== 429) break;
  }
  if (code !== 200) throw new Error('HTTP ' + code + '（' + sym + '）');
  const j = JSON.parse(res.getContentText());
  const r = j && j.chart && j.chart.result && j.chart.result[0];
  if (!r || !r.timestamp) throw new Error('無資料');
  const close = r.indicators.quote[0].close;
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const pairs = r.timestamp.map((t, i) => [Utilities.formatDate(new Date(t * 1000), tz, 'yyyy-MM-dd'), close[i] * mult]);
  const quoteCcy = r.meta && r.meta.currency ? String(r.meta.currency).toUpperCase() : a.ccy;
  if (quoteCcy !== a.ccy && !(quoteCcy === 'TWD' && a.ccy === 'TWD')) {
    // 報價幣別和資產設定不同（例如 Yahoo 的 ADA-USD 但資產設 TWD）→ 用最新匯率換
    const fx = fxLatest_();
    const rate = c => c === 'USD' ? 1 : fx && fx[c];
    if (fx && rate(quoteCcy) && rate(a.ccy)) pairs.forEach(p => { p[1] = p[1] / rate(quoteCcy) * rate(a.ccy); });
  }
  return { source: 'Yahoo Finance（' + sym + '，每週）', points: phWeekly_(pairs) };
}
/** Kraken 公開 OHLC：每週一點，最多 720 點（約 14 年），不用金鑰 */
function phKraken_(a, baseOverride) {
  const base = baseOverride || (a.name.toUpperCase() === 'BTC' ? 'XBT' : a.name.toUpperCase());
  if (!/^[A-Z0-9]{2,10}$/.test(base)) return null;
  const quote = a.ccy === 'USD' ? 'USD' : 'USD';   // Kraken 以美元報價，其他幣別用匯率換
  const url = 'https://api.kraken.com/0/public/OHLC?pair=' + base + quote + '&interval=10080';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!j || (j.error && j.error.length)) throw new Error((j && j.error && j.error[0]) || '無資料');
  const key = Object.keys(j.result || {}).filter(k => k !== 'last')[0];
  if (!key) throw new Error('無資料');
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const pairs = j.result[key].map(r => [Utilities.formatDate(new Date(r[0] * 1000), tz, 'yyyy-MM-dd'), +r[4]]);
  if (a.ccy !== 'USD') { const fx = fxLatest_(); if (fx && fx[a.ccy]) pairs.forEach(p => { p[1] = p[1] * fx[a.ccy]; }); }
  return { source: 'Kraken（' + base + '/USD，每週' + (baseOverride === 'PAXG' ? '；PAXG 代幣追蹤金價' : '') + '）', points: phWeekly_(pairs) };
}
function phCoinGecko_(a) {
  const url = 'https://api.coingecko.com/api/v3/coins/' + encodeURIComponent(a.cg) + '/market_chart?vs_currency=' + a.ccy.toLowerCase() + '&days=365&interval=daily';
  let res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() === 429) { Utilities.sleep(2500); res = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); }
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!j || !j.prices) throw new Error('無資料');
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  return { source: 'CoinGecko（最近一年，每週）', points: phWeekly_(j.prices.map(p => [Utilities.formatDate(new Date(p[0]), tz, 'yyyy-MM-dd'), p[1]])) };
}
/** CoinPaprika 歷史（免金鑰：最近一年、每日）；代碼用「代號-CoinGecko ID」 */
function phPaprika_(a) {
  if (!/^[A-Za-z0-9]{2,10}$/.test(a.name) || !/^[a-z0-9-]+$/.test(a.cg || '')) return null;
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const start = Utilities.formatDate(new Date(Date.now() - 360 * 864e5), 'UTC', 'yyyy-MM-dd');
  const url = 'https://api.coinpaprika.com/v1/tickers/' + encodeURIComponent(a.name.toLowerCase() + '-' + a.cg) + '/historical?start=' + start + '&interval=1d&quote=usd';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!Array.isArray(j) || !j.length) throw new Error('無資料');
  const pairs = j.map(r => [Utilities.formatDate(new Date(r.timestamp), tz, 'yyyy-MM-dd'), +r.price]);
  if (a.ccy !== 'USD') { const fx = fxLatest_(); if (fx && fx[a.ccy]) pairs.forEach(p => { p[1] = p[1] * fx[a.ccy]; }); }
  return { source: 'CoinPaprika（最近一年，每週）', points: phWeekly_(pairs) };
}
/** MEXC 週 K（對 USDT，當美元），給 Kraken／CoinGecko 沒有的小幣 */
function phMexc_(a) {
  const base = String(a.name || '').toUpperCase();
  if (!/^[A-Z0-9]{2,10}$/.test(base)) return null;
  const res = UrlFetchApp.fetch('https://api.mexc.com/api/v3/klines?symbol=' + base + 'USDT&interval=1W&limit=1000', { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!Array.isArray(j) || !j.length) throw new Error('無資料');
  const tz = ss_().getSpreadsheetTimeZone() || 'Asia/Taipei';
  const pairs = j.map(r => [Utilities.formatDate(new Date(+r[0]), tz, 'yyyy-MM-dd'), +r[4]]);
  if (a.ccy !== 'USD') { const fx = fxLatest_(); if (fx && fx[a.ccy]) pairs.forEach(p => { p[1] = p[1] * fx[a.ccy]; }); }
  return { source: 'MEXC（' + base + '/USDT，每週）', points: phWeekly_(pairs) };
}
/** 取出代碼：GOOGLEFINANCE("X") 運算式取第一個 X，否則就是代碼欄本身 */
function phTicker_(a) {
  const gf = String(a.gf || '');
  const m = /GOOGLEFINANCE\("([^"]+)"\)/i.exec(gf);
  return m ? m[1] : (isGfExpr_(gf) ? '' : gf);
}
function phMult_(a) { return (/\)\s*\*\s*(\d+(?:\.\d+)?)/.exec(String(a.gf || '')) || [0, 1])[1] * 1 || 1; }
/** 騰訊財經的代碼：美股 usAAPL.OQ、港股 hk00700、A 股 sh600519；台股不在這裡 */
function phTencentCode_(a) {
  const t = phTicker_(a), m = /^([A-Za-z]+):([A-Za-z0-9.\-]+)$/.exec(t);
  if (metalCode_(a) === 'XAU') return 'usGLD.AM';   // 金價：用 GLD（實物黃金 ETF）的走勢代替
  if (m) {
    const ex = m[1].toUpperCase(), s = m[2].toUpperCase();
    if (ex === 'HKG') return 'hk' + ('00000' + s).slice(-5);
    if (ex === 'SHA') return 'sh' + s;
    if (ex === 'SHE') return 'sz' + s;
    if (ex === 'NASDAQ') return 'us' + s + '.OQ';
    if (ex === 'NYSE') return 'us' + s + '.N';
    if (/^(NYSEARCA|NYSEAMERICAN|NYSEMKT|AMEX)$/.test(ex)) return 'us' + s + '.AM';
    if (/^(BATS|CBOE)$/.test(ex)) return 'us' + s;
    return null;
  }
  if (/^\d{4,5}$/.test(t)) return a.ccy === 'TWD' ? null : 'hk' + ('00000' + t).slice(-5);   // 沒寫交易所的數字代碼：台幣當台股，其他當港股
  if (/^[A-Z][A-Z.]{0,6}$/.test(t)) return 'us' + t;
  return null;
}
function phTencent_(a, code) {
  const today = Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd');
  const get = c => {
    const res = UrlFetchApp.fetch('https://web.ifzq.gtimg.cn/appstock/app/fqkline/get?param=' + encodeURIComponent(c) + ',week,' + PH_FROM + ',' + today + ',800,qfq', { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
    if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
    const j = JSON.parse(res.getContentText()), d = j && j.data && j.data[c];
    if (!d || typeof d !== 'object') return { rows: [], d: null };
    const k = Object.keys(d).find(x => /week$/i.test(x) && Array.isArray(d[x]) && d[x].length);
    return { rows: k ? d[k] : [], d: d };
  };
  let got = get(code), used = code;
  // 美股沒帶交易所後綴時，回應的 qt 會告訴我們完整代碼（例如 AAPL.OQ）
  if (!got.rows.length && /^us/.test(code)) {
    const base = code.replace(/\.(OQ|N|AM)$/, ''), q = base === code ? got : get(base), full = q.d && q.d.qt && Array.isArray(q.d.qt[base]) ? String(q.d.qt[base][2] || '') : '';
    if (/\./.test(full) && 'us' + full !== code) { used = 'us' + full; got = get(used); }
  }
  if (!got.rows.length) throw new Error('無資料（' + code + '）');
  const mult = metalCode_(a) ? 1 : phMult_(a);
  const pairs = phSplitAdj_(phWeekly_(got.rows.map(r => [String(r[0]).slice(0, 10), +r[2] * mult])));
  return { source: '騰訊財經（' + used + (metalCode_(a) ? '，用 GLD 走勢代替金價' : '') + '，每週）', points: pairs };
}
/** 台股代碼：TPE:2330、TWO:6488，或台幣計價的 4～6 位數字代碼 */
function phTwCode_(a) {
  const t = phTicker_(a), m = /^(TPE|TWO):([0-9A-Z]{4,6})$/i.exec(t);
  if (m) return m[2].toUpperCase();
  return a.ccy === 'TWD' && /^\d{4,6}[A-Z]?$/.test(t) ? t : null;
}
/** FinMind 公開資料（台股每日收盤，不用金鑰，有每小時次數上限） */
function phFinMind_(a, id) {
  const res = UrlFetchApp.fetch('https://api.finmindtrade.com/api/v4/data?dataset=TaiwanStockPrice&data_id=' + encodeURIComponent(id) + '&start_date=' + PH_FROM, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  if (!j || j.status !== 200 || !Array.isArray(j.data)) throw new Error(String((j && j.msg) || '無資料').slice(0, 80));
  if (!j.data.length) throw new Error('無資料（' + id + '）');
  const mult = phMult_(a);
  const pairs = phSplitAdj_(phWeekly_(j.data.map(r => [String(r.date).slice(0, 10), +r.close * mult])));
  return { source: 'FinMind（台股 ' + id + '，每週）', points: pairs };
}
/**
 * 沒做分割調整的報價（騰訊、FinMind）：一週內價格剛好變成約 1/k 或 k 倍（k＝2、3、4、5、10、20…）視為股票分割／合併，
 * 把之前的價格等比例調整，避免算出一週 −90% 這種假報酬。
 */
function phSplitAdj_(pts) {
  const K = [2, 3, 4, 5, 6, 8, 10, 15, 20, 25, 30, 40, 50];
  const out = pts.map(p => [p[0], p[1]]);
  let f = 1;
  for (let i = pts.length - 1; i >= 1; i--) {
    const r = pts[i - 1][1] / pts[i][1];
    if (r > 1.7) { const k = K.find(k => Math.abs(r / k - 1) < 0.15); if (k) f /= k; }
    else if (r < 1 / 1.7) { const k = K.find(k => Math.abs(1 / r / k - 1) < 0.15); if (k) f *= k; }
    out[i - 1][1] = round_(pts[i - 1][1] * f, 6);
  }
  return out;
}
/** 用 GOOGLEFINANCE 的歷史報價（在隱藏工作表暫時放一個公式） */
function phGoogleFinance_(a, sh) {
  const gf = String(a.gf || '');
  const mm = /GOOGLEFINANCE\("([^"]+)"\)\s*(?:\*\s*(\d+(?:\.\d+)?))?/.exec(gf);
  const ticker = mm ? mm[1] : (gf && !isGfExpr_(gf) ? gf : 'CURRENCY:' + a.name.toUpperCase() + a.ccy);
  const mult = mm && mm[2] ? +mm[2] : 1;
  const ss = ss_();
  const lock = LockService.getDocumentLock(); lock.waitLock(60000);
  const tmp = ss.insertSheet('_ph_' + Date.now() + '_' + Math.floor(Math.random() * 1e4));
  try {
    tmp.getRange('A1').setFormula('=IFERROR(GOOGLEFINANCE("' + ticker + '","price",DATE(2013,1,1),TODAY(),"WEEKLY"),"")');
    SpreadsheetApp.flush();
    let n = 0;
    for (let i = 0; i < 8 && n < 3; i++) { Utilities.sleep(1500); SpreadsheetApp.flush(); n = tmp.getLastRow(); }
    if (n < 3) throw new Error('GOOGLEFINANCE 沒有歷史資料');
    const v = tmp.getRange(2, 1, n - 1, 2).getValues();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
    const pairs = v.filter(r => r[0] instanceof Date && num_(r[1]) > 0).map(r => [Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), num_(r[1]) * mult]);
    return { source: 'GOOGLEFINANCE（' + ticker + '，每週）', points: phWeekly_(pairs) };
  } finally { try { ss.deleteSheet(tmp); } catch (e) { /* 已經刪掉 */ } lock.releaseLock(); }
}

// ───────────────────────── 小工具 ─────────────────────────
function ss_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('找不到試算表：這份 Apps Script 必須從試算表的「擴充功能 → Apps Script」建立。');
  return ss;
}
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('找不到工作表「' + name + '」，請先執行 setup');
  return s;
}
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v === null || v === undefined || v === '' || v instanceof Date) return null;
  const n = parseFloat(String(v).replace(/[,$\s]/g, ''));
  return isFinite(n) ? n : null;
}
function ms_(v) { return v instanceof Date ? v.getTime() : (typeof v === 'number' && v > 1e11 ? v : null); }
function cell_(v) { return v === null || v === undefined || (typeof v === 'number' && !isFinite(v)) ? '' : v; }
function intOr_(v, d) { const n = parseInt(v, 10); return isNaN(n) ? d : n; }
function round_(v, d) { const m = Math.pow(10, d); return Math.round(v * m) / m; }
function toSet_(arr) { const s = {}; (arr || []).forEach(x => s[x] = 1); return s; }
function nextIds_(prefix, existing, n) {
  let max = 0;
  const re = new RegExp('^' + prefix + '(\\d+)$');
  (existing || []).forEach(x => { const m = re.exec(String(x)); if (m) max = Math.max(max, parseInt(m[1], 10)); });
  const out = [];
  for (let i = 0; i < n; i++) out.push(prefix + String(++max).padStart(4, '0'));
  return out;
}
function assignIds_(orders, prefix) {
  const seen = {}, need = [];
  orders.forEach(o => { if (o.id && !seen[o.id]) seen[o.id] = 1; else need.push(o); });
  const ids = nextIds_(prefix, Object.keys(seen), need.length);
  need.forEach((o, i) => o.id = ids[i]);
}

// ── 匯出（由 build 產生）──
const __EXPORTS = { __CORE_EXPORTS__: true, api_saveInflow: api_saveInflow, api_saveCashflow: api_saveCashflow, api_dividends: api_dividends, api_docAdd: api_docAdd, api_docGet: api_docGet, api_docDelete: api_docDelete, api_saveReminders: api_saveReminders, cleanReminders_: cleanReminders_, api_saveCustody: api_saveCustody, cleanCustody_: cleanCustody_, api_labGet: api_labGet, api_labSet: api_labSet, api_refHistory: api_refHistory, api_fxHistory: api_fxHistory, phGet_: phGet_, phQccy_: phQccy_, api_gridGetMarket: api_gridGetMarket, api_gridUpdateMarket: api_gridUpdateMarket, api_gridAsk: api_gridAsk, api_saveLabTool: api_saveLabTool, api_deleteLabTool: api_deleteLabTool, readLab_: readLab_, holdBreak_: holdBreak_, api_pageAi: api_pageAi, api_pageAiNews: api_pageAiNews, api_setAvatar: api_setAvatar, api_saveGifts: api_saveGifts, api_calAiStep: api_calAiStep, api_calAiSetAuto: api_calAiSetAuto, calAiAuto_: calAiAuto_, calAiRun_: calAiRun_, calAiRead_: calAiRead_, calAiPlan_: calAiPlan_, calSym_: calSym_, api_calendar: api_calendar, dailySnapshot: dailySnapshot, api_snapshotNow: api_snapshotNow, snapshotAll_: snapshotAll_, holdingsEst_: holdingsEst_, readSnaps_: readSnaps_, api_updateAssetInfo: api_updateAssetInfo, renameAsset_: renameAsset_, metalPrices_: metalPrices_, metalCode_: metalCode_, api_addPortfolioItem: api_addPortfolioItem, api_setManualPrice: api_setManualPrice, importPortfolio: importPortfolio, normCat_: normCat_, dateStr_: dateStr_, assetName_: assetName_, todayStr_: todayStr_, CATS: CATS, APP_VER: APP_VER, aiCfg_: aiCfg_, aiContext_: aiContext_, aiNeedKey_: aiNeedKey_, aiSheet_: aiSheet_, altPrices_: altPrices_, api_addAccount: api_addAccount, api_addOrder: api_addOrder, api_addOrders: api_addOrders, api_aiDelete: api_aiDelete, api_aiList: api_aiList, api_aiStep: api_aiStep, api_confirmReal: api_confirmReal, api_deleteAccount: api_deleteAccount, api_deleteDone: api_deleteDone, api_deleteHolding: api_deleteHolding, api_deleteOrders: api_deleteOrders, api_deleteReal: api_deleteReal, api_deleteTrade: api_deleteTrade, api_duplicate: api_duplicate, api_fetchLogos: api_fetchLogos, api_importReal: api_importReal, api_load: api_load, api_priceHistory: api_priceHistory, api_recordFills: api_recordFills, api_refreshPrices: api_refreshPrices, api_renameAccount: api_renameAccount, api_saveAi: api_saveAi, api_saveAssets: api_saveAssets, api_saveDone: api_saveDone, api_saveHolding: api_saveHolding, api_saveNotes: api_saveNotes, api_saveReal: api_saveReal, api_saveSettings: api_saveSettings, api_saveTrade: api_saveTrade, api_setPassword: api_setPassword, api_setStatus: api_setStatus, api_setup: api_setup, api_updateOrder: api_updateOrder, assignIds_: assignIds_, cell_: cell_, cgCacheKey_: cgCacheKey_, cgPrices_: cgPrices_, cid_: cid_, claude_: claude_, cleanAcct_: cleanAcct_, daysBetween_: daysBetween_, doGet: doGet, doPost: doPost, doSetup_: doSetup_, ensureTable_: ensureTable_, fetchFavicon_: fetchFavicon_, fixImportNotes_: fixImportNotes_, fixRealKinds_: fixRealKinds_, fxFetchMany_: fxFetchMany_, fxForLoad_: fxForLoad_, fxHist_: fxHist_, fxLatest_: fxLatest_, fxParse_: fxParse_, fxUrls_: fxUrls_, ghFetch_: ghFetch_, guessKind_: guessKind_, intOr_: intOr_, isGfExpr_: isGfExpr_, isReady_: isReady_, logoDomain_: logoDomain_, ms_: ms_, mutate_: mutate_, nextIds_: nextIds_, normCcy_: normCcy_, num_: num_, onOpen: onOpen, phCoinGecko_: phCoinGecko_, phGoogleFinance_: phGoogleFinance_, phKraken_: phKraken_, phRead_: phRead_, phWeekly_: phWeekly_, phYahooSymbol_: phYahooSymbol_, phYahoo_: phYahoo_, pwHash_: pwHash_, readAssetRows_: readAssetRows_, readAssets_: readAssets_, readOrders_: readOrders_, readSettings_: readSettings_, readT_: readT_, readV1_: readV1_, realKind_: realKind_, round_: round_, rpc: rpc, safeEq_: safeEq_, seed_: seed_, setup: setup, sheet_: sheet_, showWebAppLink: showWebAppLink, ss_: ss_, str_: str_, syncCalls_: syncCalls_, syncMutations_: syncMutations_, syncOps_: syncOps_, syncResetKey: syncResetKey, syncSetup: syncSetup, syncTransient_: syncTransient_, thinkingFor_: thinkingFor_, toSet_: toSet_, uiHtml_: uiHtml_, uiInject_: uiInject_, uiSourceToggle: uiSourceToggle, uiSource_: uiSource_, updateFromGitHub: updateFromGitHub, writeAssets_: writeAssets_, writeOrders_: writeOrders_, writeSettings_: writeSettings_, writeT_: writeT_ };
return __EXPORTS;
