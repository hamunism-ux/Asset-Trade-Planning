#!/usr/bin/env python3
"""BTC 網格體檢台（研究室版）：由 src/Index.html 產生 lab/btc-grid/index.html。

    python3 lab/btc-grid/scripts/build.py          產生
    python3 lab/btc-grid/scripts/build.py --check  只檢查 index.html 是不是最新

src/Index.html 是唯一的頁面原始碼（畫面＋計算引擎）。研究室版只改三處：
  1. 呼叫後端：原本 google.script.run（自己的 Apps Script）→ 改成請外層的「資產紀錄與交易規劃」代為呼叫
     （postMessage：alp:rpc → api_gridGetMarket／api_gridUpdateMarket／api_gridAsk），不需要網址或通行碼
  2. <base target="_top"> → _blank：資料來源等連結開新分頁，不會把整個 App 換掉
  3. 不是從研究室打開時的錯誤訊息
計算引擎一個字都不動，數字和原本的頁面完全一樣（另有 make_engine.py 產生的 port/btc-grid-engine.js 可比對）。
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
SRC = HERE / "src" / "Index.html"
OUT = HERE / "index.html"

BRIDGE = '''  function gs(fn, ...args) {
    // 研究室版：請外層的「資產紀錄與交易規劃」代為呼叫它的後端（Apps Script），不需要網址或通行碼
    const MAP = { apiGetMarket: "api_gridGetMarket", apiUpdateMarket: "api_gridUpdateMarket", apiAskClaude: "api_gridAsk" };
    return new Promise((resolve, reject) => {
      if (window.parent === window || !MAP[fn]) return reject(new Error("not_apps_script"));
      const id = "g" + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
      const send = fn === "apiAskClaude" ? [args[1]] : [];          // 原本第一個參數是通行碼，研究室版不需要
      const t = setTimeout(() => { delete GS_WAIT[id]; reject(new Error("timeout")); }, 6 * 60 * 1000);
      GS_WAIT[id] = { resolve: v => { clearTimeout(t); resolve(v); }, reject: e => { clearTimeout(t); reject(e); } };
      window.parent.postMessage({ type: "alp:rpc", id: id, fn: MAP[fn], args: send }, "*");
    });
  }
  const GS_WAIT = {};
  window.addEventListener("message", e => {
    const d = e.data;
    if (e.source !== window.parent || !d || d.type !== "alp:rpc:res" || !GS_WAIT[d.id]) return;
    const w = GS_WAIT[d.id]; delete GS_WAIT[d.id];
    if (d.ok) w.resolve(d.result); else w.reject(new Error(d.error || "server_error"));
  });'''

OLD_GS = '''  function gs(fn, ...args) {
    return new Promise((resolve, reject) => {
      if (!window.google || !google.script || !google.script.run) return reject(new Error("not_apps_script"));
      google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[fn](...args);
    });
  }'''

REPL = [
    ('<base target="_top">', '<base target="_blank">'),
    (OLD_GS, BRIDGE),
    ('"目前無法調用：這個頁面要從 Apps Script 的網址開啟。"', '"目前無法調用：請從「資產紀錄與交易規劃 → 研究室」打開這個工具。"'),
]


def build():
    s = SRC.read_text(encoding="utf-8")
    for a, b in REPL:
        if s.count(a) != 1:
            sys.exit("build: src/Index.html 找不到要替換的片段（或不只一處）：" + a[:60])
        s = s.replace(a, b)
    return s


if __name__ == "__main__":
    out = build()
    cur = OUT.read_text(encoding="utf-8") if OUT.exists() else None
    if "--check" in sys.argv:
        if cur != out:
            sys.exit("lab/btc-grid/index.html 需要重新 build")
        print("OK lab/btc-grid/index.html")
    else:
        if cur != out:
            OUT.write_text(out, encoding="utf-8")
        print("lab/btc-grid/index.html " + ("已更新" if cur != out else "沒有變更"))
