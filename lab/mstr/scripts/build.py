#!/usr/bin/env python3
"""MSTR 分析元件：資料更新＋組裝。

用法（在 lab/mstr/ 目錄下執行）：
  python3 scripts/build.py              # 只用現有 data/mstr_weekly.json 重新組裝頁面
  python3 scripts/build.py --fetch      # 先從三個公開 GitHub 資料集抓最新資料，再組裝
  python3 scripts/build.py --fetch --src /tmp/mstr-src   # 指定資料集 clone 位置

產出：
  data/mstr_weekly.json / .csv                   每週資料
  widgets/02-leverage-calculator.fragment.html   參數填入最新一週後的槓桿試算器
  widgets/03-history-explorer.fragment.html      注入資料後的歷史走勢元件
  index.html                                     研究室裡打開的頁面（三個元件放在同一頁）
只用 Python 標準函式庫；--fetch 需要 git 與網路。
"""
import argparse, csv, datetime as dt, json, os, subprocess, sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOURCES = {
    "btc": "https://github.com/rcaljouw/btc-price-history.git",          # data/btc-usd-daily.csv：比特幣每日收盤
    "weekly": "https://github.com/kimchioppa/mstr-price-paths.git",       # data/weekly.csv：持幣量、股數、債務、優先股、現金
    "daily": "https://github.com/r12922076/mstr-premium-monitor.git",     # data/raw/mstr_price.csv：MSTR 每日收盤（2024 起）
}


def clone(src):
    os.makedirs(src, exist_ok=True)
    for name, url in SOURCES.items():
        d = os.path.join(src, name)
        if os.path.isdir(os.path.join(d, ".git")):
            subprocess.run(["git", "-C", d, "fetch", "-q", "--depth", "1", "origin"], check=True)
            subprocess.run(["git", "-C", d, "reset", "-q", "--hard", "FETCH_HEAD"], check=True)  # 上游會強制推送，不能用 pull
        else:
            subprocess.run(["git", "clone", "-q", "--depth", "1", url, d], check=True)


def fetch(src):
    clone(src)
    W = list(csv.DictReader(open(os.path.join(src, "weekly/data/weekly.csv"))))
    D = {r["date"]: float(r["mstr_close"]) for r in csv.DictReader(open(os.path.join(src, "daily/data/raw/mstr_price.csv")))}
    B = {r["date"]: float(r["close"]) for r in csv.DictReader(open(os.path.join(src, "btc/data/btc-usd-daily.csv")))}
    out = []
    for r in W:
        d = dt.date.fromisoformat(r["date"])
        m = float(r["mstr"])
        # 2024 起改用每日收盤校正（weekly.csv 的週收盤偶爾取到週一價，誤差可達 15%）
        if d >= dt.date(2024, 1, 2):
            for i in range(5):
                k = (d - dt.timedelta(days=i)).isoformat()
                if k in D:
                    m = D[k]
                    break
        b = B.get(r["date"]) or float(r["btc"])
        held = float(r["btc_held"]); sh = float(r["basic_shares_m"]) * 1e6
        debt = float(r["debt_b"] or 0) * 1e9; pref = float(r["pref_b"] or 0) * 1e9; cash = float(r["cash_b"] or 0) * 1e9
        mnav = (m * sh + debt + pref - cash) / (held * b)   # Strategy 官方口徑（enterprise mNAV）
        out.append([r["date"], round(m, 2), round(b), round(mnav, 3), round(held), round(sh / 1e6, 1),
                    round((debt + pref) / 1e9, 2), round(cash / 1e9, 2)])
    # 每週資料之後，比特幣與 MSTR 每日收盤若有更新的日子，補一個「最新」點（持幣、股數、債務、現金沿用最後一週）
    last = out[-1]
    both = sorted(k for k in D if k in B and k > last[0])
    if both:
        k = both[-1]; m = D[k]; b = B[k]
        held = last[4]; sh = last[5] * 1e6; senior = last[6] * 1e9; cash = last[7] * 1e9
        mnav = (m * sh + senior - cash) / (held * b)
        out.append([k, round(m, 2), round(b), round(mnav, 3), held, last[5], last[6], last[7]])
    return out


def save(series):
    json.dump(series, open(os.path.join(HERE, "data/mstr_weekly.json"), "w"), separators=(",", ":"))
    with open(os.path.join(HERE, "data/mstr_weekly.csv"), "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["date", "mstr_close", "btc_close", "mnav_ev", "btc_held", "basic_shares_m", "debt_plus_pref_b", "cash_b"])
        w.writerows(series)


def num(x, big=100):
    if x >= big:
        return "%d" % round(x)
    s = "%.1f" % x
    return s.rstrip("0").rstrip(".")


def compact(series):
    d0 = dt.date.fromisoformat(series[0][0])
    rows = []
    for d, m, b, mn, h, sh, *_ in series:
        off = (dt.date.fromisoformat(d) - d0).days
        rows.append("[%d,%s,%d,%.2f,%s,%s]" % (off, num(m), round(b / 10) * 10, mn, num(h / 1000, 10**9), num(sh, 10**9)))
    return "[" + ",".join(rows) + "]", d0


def page(title, body, last):
    return ("<!DOCTYPE html>\n<html lang=\"zh-Hant\" data-mode=\"light\">\n<head>\n<meta charset=\"utf-8\">\n"
            "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n"
            "<meta name=\"referrer\" content=\"no-referrer\">\n"
            f"<title>{title}</title>\n<link rel=\"stylesheet\" href=\"shared/theme-shim.css\">\n"
            # 配合「資產紀錄與交易規劃」的配色與字體（放在研究室的 iframe 裡）
            "<style>:root{--font-sans:\"IBM Plex Sans\",\"PingFang TC\",\"Noto Sans TC\",\"Microsoft JhengHei\",system-ui,-apple-system,\"Segoe UI\",sans-serif;"
            "--text-primary:#17212b;--text-secondary:#4b5866;--text-muted:#8a95a1;--text-accent:#2f6aa3;--bg-neutral:#f2f4f6;--border:#e3e7ec;--border-strong:#d3d9e0;--border-stronger:#9aa5b1}"
            "body{margin:0;padding:18px 22px 40px;max-width:820px;margin-inline:auto;background:#fff}"
            "nav.mx{display:flex;gap:6px;flex-wrap:wrap;margin:0 0 6px}nav.mx a{font:13px var(--font-sans);color:var(--text-secondary);text-decoration:none;padding:4px 10px;border:1px solid var(--border);border-radius:999px}"
            "nav.mx a:hover{color:var(--text-primary);border-color:var(--border-stronger)}"
            "p.asof{font:12px/1.6 var(--font-sans);color:var(--text-muted);margin:0 0 4px}"
            "h1{font:600 18px var(--font-sans);color:var(--text-primary);margin:30px 0 4px;scroll-margin-top:10px}"
            "p.lead{font:13.5px/1.6 var(--font-sans);color:var(--text-secondary);margin:0 0 8px}"
            ".pr{font:13px/1.7 var(--font-sans);color:var(--text-secondary);border:1px solid var(--border);border-radius:12px;padding:12px 16px;margin:10px 0 0}"
            ".pr>b{color:var(--text-primary);font-weight:600;font-size:14px}.pr ol{margin:6px 0 0;padding-left:20px}.pr li{margin:3px 0}.pr li b{color:var(--text-primary);font-weight:600}"
            "@media (max-width:560px){body{padding:14px 14px 32px}h1{font-size:17px;margin-top:26px}}</style>\n"
            f"</head>\n<body>\n{body}\n</body>\n</html>\n")


PRINCIPLES = """<div class="pr"><b>看 MSTR 的幾個原則</b><ol>
<li><b>三層放大</b>：MSTR 的漲跌 ≈ 比特幣 × 財務槓桿 × 溢價（mNAV）變化。三者同方向時放大，方向相反時互相抵消，而且三層都是雙向的。</li>
<li><b>mNAV 決定增發是加分還是減分</b>：大於 1 時增發買幣會提高每股含幣量；小於 1 時同樣的動作會稀釋老股東。</li>
<li><b>槓桿跟著幣價變</b>：負債和優先股金額固定，比特幣越便宜，槓桿越高、波動越大；比特幣越貴，槓桿反而越低。</li>
<li><b>固定支出不會跟著變少</b>：利息與優先股股息要用美元付，幣價低、折價時壓力最大，可能被迫增發或賣幣。</li>
<li><b>長期看每股含幣量</b>：總持幣量一直增加不代表股東變好，要看每一股背後的比特幣有沒有變多。</li>
</ol></div>"""


def fmt_b(x):
    return f"{x:.0f}" if x >= 10 else f"{x:.1f}"


def assemble():
    series = json.load(open(os.path.join(HERE, "data/mstr_weekly.json")))
    arr, d0 = compact(series)
    last = dt.date.fromisoformat(series[-1][0])
    yago = last - dt.timedelta(days=364)
    peak = max(series, key=lambda r: r[1])                 # MSTR 收盤最高的那週
    top = max(series[20:], key=lambda r: r[3])             # mNAV 最高（略過 2020 年軟體本業佔比大的時期）
    tpl = open(os.path.join(HERE, "templates/03-history-explorer.tpl.html"), encoding="utf-8").read()
    frag3 = (tpl.replace("__DATA__", arr)
                .replace("__D0__", f"{d0.year},{d0.month - 1},{d0.day}")
                .replace("__RANGE__", f"{d0.year}/{d0.month}–{last.year}/{last.month}/{last.day}")
                .replace("__LAST__", last.isoformat()).replace("__YAGO__", yago.isoformat())
                .replace("__PEAK__", peak[0])
                .replace("__LATEST__", json.dumps({"held": series[-1][4], "shares": round(series[-1][5] * 1e6), "senior": round(series[-1][6] * 1e9), "cash": round(series[-1][7] * 1e9)}, separators=(",", ":"))))
    open(os.path.join(HERE, "widgets/03-history-explorer.fragment.html"), "w", encoding="utf-8").write(frag3)

    # 飛輪：參考數字由資料算出（不寫死日期與數值）
    tpl1 = open(os.path.join(HERE, "templates/01-flywheel.tpl.html"), encoding="utf-8").read()
    ymd = lambda r: dt.date.fromisoformat(r[0])
    ref = (f"參考（官方口徑）：近年高點 {top[3]:.2f}x（{ymd(top).year}/{ymd(top).month}），"
           f"最新 {series[-1][3]:.2f}x（{last.year}/{last.month}/{last.day}）")
    open(os.path.join(HERE, "widgets/01-flywheel.fragment.html"), "w", encoding="utf-8").write(tpl1.replace("__MNAV_REF__", ref))

    # 槓桿試算器：參數用最新一週（持幣、現金、債務＋優先股、股數、比特幣價格），基準 mNAV＝實際股價 ÷ 每股淨值
    d, m, b, mn, held, sh, senior, cash = series[-1]
    cfg = {"btc": held, "cash": round(cash * 1e9), "senior": round(senior * 1e9), "shares": round(sh * 1e6), "p0": round(b / 100) * 100}
    navp = (cfg["btc"] * cfg["p0"] + cfg["cash"] - cfg["senior"]) / cfg["shares"]
    cfg["m0"] = round(m / navp, 2) if navp > 0 else 1.0
    p0, m0 = cfg["p0"], cfg["m0"]
    r = lambda x: int(round(x / 1000) * 1000)
    # 情境按鈕：k＝比特幣相對基準的倍數（收到 App 的即時價格時，網頁會改成相對即時價格）
    presets = [(f"{last.month}/{last.day} 收盤", p0, m0, None), ("反彈 +50%", r(p0 * 1.5), 1.3, 1.5), ("回到牛市（×2）", r(p0 * 2), 1.8, 2), ("再跌 25%", r(p0 * 0.75), 0.8, 0.75)]
    note = (f"以 {last.year}/{last.month}/{last.day} 為基準（比特幣 {b:,.0f} 美元、MSTR 約 {m:.0f} 美元）。"
            f"假設：{held:,.0f} 顆幣、約 {fmt_b(cash * 10)} 億美元現金、約 {fmt_b(senior * 10)} 億美元債務與優先股、約 {sh / 100:.2f} 億股。")
    tpl2 = open(os.path.join(HERE, "templates/02-leverage-calculator.tpl.html"), encoding="utf-8").read()
    frag2 = (tpl2.replace("__CFG__", json.dumps(cfg, separators=(",", ":")))
                 .replace("__P0R__", str(p0)).replace("__M0R__", f"{m0:.2f}")
                 .replace("__PRESETS__", "\n".join(f'<button data-preset="{p},{q:.2f}"' + (f' data-k="{k},{q:.2f}"' if k else '') + f'>{t}</button>' for t, p, q, k in presets))
                 .replace("__NOTE__", note))
    open(os.path.join(HERE, "widgets/02-leverage-calculator.fragment.html"), "w", encoding="utf-8").write(frag2)

    widgets = [
        ("04-my-position", "我的 MSTR：持股與交易評估", "用目前帳戶的 MSTR 持股與真實交易紀錄：成本、報酬從哪裡來、和直接買比特幣比較。", "我的 MSTR"),
        ("01-flywheel", "MSTR 飛輪：順風與逆風", "mNAV 大於 1 和小於 1 時，增發買幣分別對股東是賺還是賠。", "飛輪"),
        ("02-leverage-calculator", "MSTR 槓桿試算器", "調整比特幣價格與 mNAV，看 MSTR 理論股價怎麼被放大。", "槓桿試算"),
        ("03-history-explorer", "MSTR 歷史走勢與 mNAV", "滑過看每週數值，按住拖曳比較一段期間的漲跌拆解。", "歷史走勢"),
    ]
    blocks = [f"<nav class=\"mx\">" + "".join(f"<a href=\"#{k}\">{s}</a>" for k, _, _, s in widgets) + "</nav>",
              f"<p class=\"asof\">資料截至 {last.year}/{last.month}/{last.day}（每週收盤，最後一點是最新交易日；每天自動更新）。只說明機制，不構成投資建議。</p>",
              PRINCIPLES]
    for key, title, lead, _ in widgets:
        frag = open(os.path.join(HERE, f"widgets/{key}.fragment.html"), encoding="utf-8").read()
        blocks.append(f"<section id=\"{key}\">\n<h1>{title}</h1>\n<p class=\"lead\">{lead}</p>\n{frag}</section>")
    open(os.path.join(HERE, "index.html"), "w", encoding="utf-8").write(page("MSTR 分析", "\n".join(blocks), last))
    print(f"組裝完成：{len(series)} 週資料，{series[0][0]} → {series[-1][0]}；試算器基準 BTC {p0}、mNAV {m0}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--fetch", action="store_true", help="從公開資料集重新抓資料")
    ap.add_argument("--src", default=os.path.join(HERE, ".mstr-src"), help="資料集 clone 位置")
    a = ap.parse_args()
    if a.fetch:
        s = fetch(a.src)
        save(s)
        print(f"資料更新：最新一週 {s[-1][0]}，MSTR {s[-1][1]}，BTC {s[-1][2]}，mNAV {s[-1][3]}")
    assemble()
