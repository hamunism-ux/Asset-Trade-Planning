# 研究室工具：BTC 網格體檢台

替派網（Pionex）**BTC 做多網格**（合約或現貨）打分、找建議設定、用情境表與 1,000 條隨機走勢模擬到投資期限為止的賺賠與爆倉機率、判斷「現在適不適合開」，最後請 Claude 用白話解釋。所有數字由程式計算；AI 只負責上網查近期大事與支撐壓力，以及把結果講成白話。

v3.66 起從獨立 App（`hamunism-ux/btc-grid-checkup` ＋ 另一個 Apps Script）搬進「資產紀錄與交易規劃 → 研究室」，之後只在這裡維護。

## 檔案
| 路徑 | 說明 |
|---|---|
| `src/Index.html` | **唯一的頁面原始碼**（畫面＋計算引擎 ENGINE）。要改就改這個 |
| `scripts/build.py` | 由 `src/Index.html` 產生 `index.html`（研究室版只換三處：後端呼叫改請外層 App 代為呼叫、連結開新分頁、錯誤訊息）。`--check` 檢查是否最新 |
| `index.html` | build 產生，研究室打開的就是它，不要手改 |
| `scripts/make_engine.py` | 把 ENGINE 原樣抽出成 `port/btc-grid-engine.js`（改了計算後重跑：`python3 lab/btc-grid/scripts/make_engine.py lab/btc-grid/port/btc-grid-engine.js`） |
| `port/` | 計算引擎模組、`engine-demo.js`（`node engine-demo.js`）、市場數據格式範例 `market.sample.json`，用來比對數字 |
| `src/icon.svg` | 原 App 圖示 |

**外觀**：v3.68 起配合主 App（IBM Plex Sans、深色主要按鈕、方角細框卡片、藍色強調色、固定淺色），寫在 `src/Index.html` 樣式最後的「研究室版」區塊，只覆寫樣式，計算與文字不變；在研究室裡不加外框，看起來就是 App 的一頁。

**後端**在主程式 `gas/core.js` 的「研究室：BTC 網格體檢台的後端」區塊（`GRID_`，對外是 `api_gridGetMarket`、`api_gridUpdateMarket`、`api_gridAsk`），邏輯照搬原本的 Code.gs，差別：
- API Key 用主 App「設定 → AI 診斷」的 Key；不需要通行碼（由 App 的 Google 登入／同步金鑰保護）。
- 指令碼屬性加前綴：`GRID_MARKET_JSON`、`GRID_MARKET_AT`、`GRIDCNT_<種類>_<日期>`；可選 `GRID_MODEL`（預設 claude-sonnet-5-5）。
- 每日上限照舊（更新市場數據 6 次、解釋 30 次、兩次更新至少隔 30 分鐘，失敗退還次數）。
- `history` 只留 20 筆（原本 90 筆會超過單一屬性約 9 KB 的上限）。

頁面在研究室的 iframe 裡執行，用 `postMessage({ type: 'alp:rpc', fn, args })` 請外層 App 呼叫後端（電腦版走 google.script.run，手機版走同步金鑰），只允許上面三個功能。參數與投資期限存在瀏覽器（`btc-grid-*` 鍵）。

## 已定案（不要重新討論，詳細見原交接文件 v1）
- 只做 BTC、只做「做多」網格（合約或現貨）；前提固定為「投資期限內先震盪、之後上漲，到期至少回到開單價」，第 1 步選期限，情境與模擬只算到期限為止。
- 所有數字由程式計算；AI 給的價位只收現價 0.6～1.6 倍內；解說提示詞寫死在伺服器端。
- 市場數據「需要時才更新」（按鈕觸發），**不要每天自動排程**。
- 滿分做不到時誠實標示（「目前能爭取最高分的建議設定值」）。
- 隨機模擬用固定亂數種子（情境表 1,000 條、種子 11；建議設定 400 條、種子 7），結果可重現。
- 介面文字繁體中文、台灣用語、白話（σ、DVOL、ADX、蒙地卡羅都不出現）；頁首「使用前請記得」三句固定。

## 改版步驟
改 `src/Index.html`（或 `gas/core.js` 的後端）→ `python3 lab/btc-grid/scripts/build.py` →（計算有改）重跑 make_engine.py 並用 `port/engine-demo.js` 比對 → 照主 App 的發佈流程 commit、push。
