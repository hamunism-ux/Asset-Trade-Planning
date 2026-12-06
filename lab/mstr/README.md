# 研究室工具：MSTR 分析

「資產紀錄與交易規劃 → 研究室」裡的內建工具。三個互動元件放在同一頁（`index.html`），由 GitHub Pages 提供：
1. **飛輪**：mNAV 大於 1／小於 1 時，增發買幣對老股東是賺是賠（附滑桿）。
2. **槓桿試算器**：比特幣價格 × mNAV → MSTR 理論股價、每股淨值、財務槓桿、放大倍數。
   - 參數由 `build.py` 依最新一週資料自動填入（持幣、現金、債務＋優先股、股數、比特幣價格；基準 mNAV＝實際股價 ÷ 每股淨值）。
   - 在研究室裡打開時，會收到 App 的唯讀資料：有 BTC 與 MSTR 現價就加「即時價格」並以它為基準，情境按鈕改成相對即時價格；有 MSTR 持股就顯示「你的 N 股在這個情境約多少」。
3. **歷史走勢與 mNAV**：每週收盤（2020-08 起），滑過看數值、拖曳比較區間；窄畫面自動改用較窄的座標。

## 檔案
| 路徑 | 說明 |
|---|---|
| `widgets/01-flywheel.fragment.html` | 元件 1（手寫；文案裡的「每月約 1.1 億美元」「近期約 0.7–1.0x」要手動更新） |
| `templates/02-leverage-calculator.tpl.html` | 元件 2 模板（`__CFG__` 等由 build.py 填入） |
| `templates/03-history-explorer.tpl.html` | 元件 3 模板（`__DATA__` 等由 build.py 填入） |
| `widgets/02-*.fragment.html`、`widgets/03-*.fragment.html`、`index.html` | build.py 產生，不要手改 |
| `data/mstr_weekly.json`、`.csv` | 每週資料：`date, mstr_close, btc_close, mnav_ev, btc_held, basic_shares_m, debt_plus_pref_b, cash_b` |
| `shared/theme-shim.css` | 元件用的 CSS 變數（index.html 再覆寫成 App 的配色與字體） |
| `scripts/build.py` | `--fetch` 從三個公開 GitHub 資料集抓資料、算 mNAV；不加參數只重新組裝 |

## 更新資料
`cd lab/mstr && python3 scripts/build.py --fetch`（需要 git 與網路，只用 Python 標準函式庫），然後 commit、push。改了模板或片段後跑 `python3 scripts/build.py`。

## 已定案的口徑（來自交接文件 v1，不重新討論）
- 歷史圖的 mNAV 用 Strategy 官方 enterprise 口徑：（市值＋債務＋優先股－現金）÷ 持幣價值。
- 試算器用股權淨值口徑：（持幣價值＋現金－優先債權）÷ 股數。
- 放大倍數用複利比：ln(1＋MSTR 報酬) ÷ ln(1＋BTC 報酬)；區間長條圖用對數刻度（上限 ±12 倍）。
- 資料用每週收盤；2024 年起用每日收盤校正 MSTR 週收盤。

## 資料來源
`rcaljouw/btc-price-history`（比特幣每日收盤）、`kimchioppa/mstr-price-paths`（每週持幣、股數、債務、優先股、現金）、`r12922076/mstr-premium-monitor`（MSTR 每日收盤，2024 起）。三個資料集的授權條款尚未確認。

只說明機制，不構成投資建議。
