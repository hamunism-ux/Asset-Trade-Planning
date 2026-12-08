# 研究室工具：MSTR 分析

「資產紀錄與交易規劃 → 研究室」裡的內建工具。三個互動元件放在同一頁（`index.html`），由 GitHub Pages 提供：
1. **飛輪**：mNAV 大於 1／小於 1 時，增發買幣對老股東是賺是賠（附滑桿）。
2. **槓桿試算器**：比特幣價格 × mNAV → MSTR 理論股價、每股淨值、財務槓桿、放大倍數。
   - 參數由 `build.py` 依最新一週資料自動填入（持幣、現金、債務＋優先股、股數、比特幣價格；基準 mNAV＝實際股價 ÷ 每股淨值）。
   - 在研究室裡打開時，會收到 App 的唯讀資料：有 BTC 與 MSTR 現價就加「即時價格」並以它為基準，情境按鈕改成相對即時價格；有 MSTR 持股就顯示「你的 N 股在這個情境約多少」。
0. **我的 MSTR**（頁首第一段）：在研究室裡打開時，App 會傳目前帳戶的 MSTR 持股與真實交易紀錄（價格依交易當天匯率換成美元）。顯示持有、平均成本（平均成本法）、未實現／已實現損益；報酬三層拆解（比特幣漲跌 × 每股含幣量 × 溢價，依買入金額加權）；「同一天同金額改買比特幣」的比較；買入／賣出時的平均 mNAV；透視後的比特幣曝險與 MSTR 占總資產比例；交易明細（當時 mNAV、比特幣價格、至今漲跌）。2024/8 拆股前、用拆股前價格記的交易會自動換算。歷史走勢圖上也會標出你的買賣點。
3. **歷史走勢與 mNAV**：每週收盤（2020-08 起），滑過看數值、拖曳比較區間；窄畫面自動改用較窄的座標。

## 檔案
| 路徑 | 說明 |
|---|---|
| `templates/01-flywheel.tpl.html` | 元件 1 模板（文字寫原則；「參考」一行的 mNAV 高點與最新值由 build.py 從資料算出） |
| `templates/02-leverage-calculator.tpl.html` | 元件 2 模板（`__CFG__` 等由 build.py 填入） |
| `templates/03-history-explorer.tpl.html` | 元件 3 模板（`__DATA__` 等由 build.py 填入） |
| `widgets/04-my-position.fragment.html` | 元件「我的 MSTR」（手寫，資料全部來自 App 傳入與每週資料） |
| `widgets/*.fragment.html`（其餘）、`index.html` | build.py 產生，不要手改（頁首的「看 MSTR 的幾個原則」在 build.py 的 `PRINCIPLES`） |
| `data/mstr_weekly.json`、`.csv` | 每週資料：`date, mstr_close, btc_close, mnav_ev, btc_held, basic_shares_m, debt_plus_pref_b, cash_b` |
| `shared/theme-shim.css` | 元件用的 CSS 變數（index.html 再覆寫成 App 的配色與字體） |
| `scripts/build.py` | `--fetch` 從三個公開 GitHub 資料集抓資料、算 mNAV；不加參數只重新組裝 |

## 更新資料（自動）
- **每天自動**：`.github/workflows/mstr-data.yml` 每天 01:37 UTC（台北 09:37）跑 `build.py --fetch`，有新資料才提交並要求 GitHub Pages 重新部署。也可以在 GitHub 的 Actions 頁按「Run workflow」手動跑。
- 每週資料（持幣、股數、債務、優先股、現金）之後，若比特幣與 MSTR 每日收盤有更新的日子，會補一個「最新交易日」的點（持幣等沿用最後一週）。
- 在研究室裡打開時，圖表再加上 App 的即時價格當作「今天」的點（標「即時」），試算器也以即時價格為基準。
- 文字只寫原則；會變的數字（試算器的基準與假設、飛輪的 mNAV 參考、「MSTR 高點至今」「近一年」的區間）都由 build.py 從資料算出。
- 手動：`cd lab/mstr && python3 scripts/build.py --fetch`（需要 git 與網路，只用 Python 標準函式庫）。改了模板後跑 `python3 scripts/build.py`。
- 本機要改 lab/mstr 前先 `git pull --rebase`，避免和每天的自動提交衝突（衝突時重跑 build.py 即可）。

## 已定案的口徑（來自交接文件 v1，不重新討論）
- 歷史圖的 mNAV 用 Strategy 官方 enterprise 口徑：（市值＋債務＋優先股－現金）÷ 持幣價值。
- 試算器用股權淨值口徑：（持幣價值＋現金－優先債權）÷ 股數。
- 放大倍數用複利比：ln(1＋MSTR 報酬) ÷ ln(1＋BTC 報酬)；區間長條圖用對數刻度（上限 ±12 倍）。
- 資料用每週收盤；2024 年起用每日收盤校正 MSTR 週收盤。

## 資料來源
`rcaljouw/btc-price-history`（比特幣每日收盤）、`kimchioppa/mstr-price-paths`（每週持幣、股數、債務、優先股、現金）、`r12922076/mstr-premium-monitor`（MSTR 每日收盤，2024 起）。三個資料集的授權條款尚未確認。

只說明機制，不構成投資建議。
