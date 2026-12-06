#!/usr/bin/env python3
"""Cut the calculation engine out of Index.html into a stand-alone JS module.

    python3 make_engine.py <output.js>

The ENGINE block is copied verbatim from Index.html (so the numbers stay identical
to the page). analyze() below repeats, without any DOM, what the page's run()
does: read the inputs the same way, score, search the best settings, judge the
market, build the what-if table and run the random simulations.
"""
import re, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent

HEADER = """/*
 * btc-grid-engine.js — BTC 網格體檢台的計算引擎（不含畫面）
 *
 * 由 make_engine.py 從 Index.html 產生：ENGINE 區塊與頁面一字不差，數字和頁面一致。
 * 不要手改 ENGINE 區塊；要改計算就改 Index.html，再重新產生這個檔。
 *
 * 用法
 *   瀏覽器：<script src="btc-grid-engine.js"></script> → window.BtcGridEngine
 *   Node／打包工具：const E = require("./btc-grid-engine.js")
 *
 *   const r = E.analyze({ form, market, planDays: 90 });
 *   form   ＝頁面 3-2 的輸入（見 analyze() 的註解）
 *   market ＝Apps Script apiGetMarket 回傳的 market 物件（格式見 market.sample.json）
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.BtcGridEngine = api;
})(typeof self !== "undefined" ? self : this, function () {
"use strict";

// ===== ENGINE（原樣取自 Index.html）=====
"""

ANALYZE = r"""
// ===== analyze()：頁面 run() 的無畫面版本 =====
const HZ_ALL = [30, 90, 180, 360, 730, 1460];                    // 情境測算的期限（天）
const MC_PER_DAY = { 30: 6, 90: 3, 180: 2, 360: 1, 730: 0.5, 1460: 0.5 }; // 隨機模擬每天走幾步
const EXAMPLE = { mode: "futures", low: 80000, high: 126000, levels: 181, type: "geo", invest: 20000, lev: 3, extra: 11200, entry: 103821.3, qty: "", liqo: "", feePct: 0.02 };

const numOr = (v, d) => { const x = parseFloat(v); return isFinite(x) ? x : d; };

// 頁面 fillMarket()：市場數據 → 現價、預期晃動程度（年化 %，取到小數一位）、資金費率（%／8 小時）
function marketInputs(market) {
  if (!market) return { price: null, volPct: null, r8Pct: null };
  return { price: market.price || null, volPct: +ENGINE.expectedVol(market).toFixed(1), r8Pct: market.funding8h ?? null };
}

// 頁面 collect()：表單 → 引擎參數 p 與市場情境 c
// form：{ mode: "futures"|"spot", low, high, levels, type: "geo"|"arith", invest, lev, extra, entry（空＝還沒開，用現價）,
//         qty（單網格 BTC，空＝自動）, liqo（派網顯示的強平價，空＝自動）, feePct（%，合約 0.02、現貨 0.05） }
// inputs：{ price, volPct, r8Pct }（不給就用 marketInputs(market)）
function normalize(form, inputs, now) {
  const p = {
    low: numOr(form.low, null), high: numOr(form.high, null), levels: numOr(form.levels, null), type: form.type === "arith" ? "arith" : "geo",
    invest: numOr(form.invest, null), lev: numOr(form.lev, null), extra: numOr(form.extra, 0) || 0, entry: numOr(form.entry, null),
    qty: numOr(form.qty, 0) || 0, liqOverride: numOr(form.liqo, 0) || 0, fee: numOr(form.feePct, 0.02) / 100, mmr: 0.005
  };
  p.spot = form.mode === "spot";
  if (p.spot) { p.lev = 1; p.extra = 0; p.mmr = 0; }
  p.feeFut = p.spot ? p.fee * 0.4 : p.fee; p.feeSpot = p.spot ? p.fee : p.fee * 2.5;
  const c = { price: numOr(inputs.price, null), volA: numOr(inputs.volPct, null), r8: numOr(inputs.r8Pct, 0) / 100, drift: 0, H: 30, now: now || Date.now(), spot: p.spot };
  p.isNew = !(p.entry > 0);
  if (p.isNew) p.entry = c.price;
  return { p, c };
}

// 頁面 scenarioRows()：情境測算的列（目標價）
function scenarioRows(M, c, market) {
  const P0 = c.price, p = M.p, rows = [];
  const add = (key, name, PT, base = false) => { if (PT > 0) rows.push({ key, name, PT, base }); };
  add("brk-up", "突破上限 10%", p.high * 1.1);
  add("top", "碰到上限（天）", p.high);
  if (!p.isNew && Math.abs(p.entry / P0 - 1) > 0.03) add("entry", "回到開單價", p.entry, true);
  add("u20", "漲 20%", P0 * 1.2);
  add("u10", "漲 10%", P0 * 1.1);
  add("flat", p.isNew ? "不漲不跌（＝開單價）" : "不漲不跌", P0, true);
  add("d10", "跌 10%", P0 * 0.9);
  add("d20", "跌 20%", P0 * 0.8);
  add("bottom", "碰到下限（地）", p.low);
  add("brk-dn", "跌破下限 10%", p.low * 0.9);
  if (market && market.ytdLow > 0 && market.ytdLow < P0) add("ytd", "跌回今年低點", market.ytdLow);
  rows.sort((a, b) => b.PT - a.PT);
  const generic = k => /^[ud]\d/.test(k);
  const out = [];
  for (const r of rows) {
    const i = out.findIndex(o => Math.abs(o.PT / r.PT - 1) < 0.015);
    if (i < 0) out.push(r);
    else if (generic(out[i].key) && !generic(r.key)) out[i] = r;
  }
  return out;
}

// 頁面 winOf()：一般情況與運氣差時，網格 vs 同本金全買現貨
function winOf(m, s50, s10) {
  const close = (a, b) => Math.abs(a - b) <= Math.max(100, 0.1 * Math.max(Math.abs(a), Math.abs(b)));
  const midGrid = !close(m.p50, s50) && m.p50 > s50, midSpot = !close(m.p50, s50) && s50 > m.p50;
  const lowGrid = !close(m.p10, s10) && m.p10 > s10, lowSpot = !close(m.p10, s10) && s10 > m.p10;
  if (midGrid && !lowSpot) return "grid";
  if (midGrid && lowSpot) return "trade";
  if (midSpot || lowSpot) return "spot";
  return lowGrid ? "grid" : "tie";
}
// 頁面 compareSpot()：同一批隨機走勢下，握現貨的結果與「漲跌主宰程度」
function compareSpot(mc, cap, P0) {
  const fee = 0.001; // 現貨買＋賣各 0.05%
  const spot = mc.paths.map(o => cap * (o.PT / P0 - 1) - cap * fee);
  const s = spot.slice().sort((a, b) => a - b);
  const q = f => s[Math.min(s.length - 1, Math.floor(f * s.length))];
  let beat = 0, at = 0, ag = 0, af = 0;
  mc.paths.forEach((o, i) => {
    if (o.total > spot[i]) beat++;
    at += Math.abs(o.total - o.inc + o.fund); ag += Math.abs(o.inc); af += Math.abs(o.fund);
  });
  return { sp: spot.filter(v => v > 0).length / s.length, s50: q(0.5), s10: q(0.1), s90: q(0.9), beat: beat / s.length,
    share: at / ((at + ag + af) || 1), win: winOf(mc, q(0.5), q(0.1)) };
}
// 頁面 renderMC()：前提（到期 ≥ 開單價）成立／不成立時的中間值
function premiseSplit(mc, entry) {
  const ok = mc.paths.filter(o => o.PT >= entry).map(o => o.total).sort((a, b) => a - b);
  const no = mc.paths.filter(o => o.PT < entry).map(o => o.total).sort((a, b) => a - b);
  return { premShare: ok.length / mc.paths.length, premOk: ok.length ? ok[Math.floor(ok.length / 2)] : null, premNo: no.length ? no[Math.floor(no.length / 2)] : null };
}

/**
 * 一次算完頁面上所有數字（不碰畫面）。
 * @param {object}  o.form      3-2 的輸入（見 normalize）；不給就用 EXAMPLE
 * @param {object}  o.market    市場數據（可為 null；那就要給 o.inputs）
 * @param {number}  o.planDays  投資期限 30/90/180/360/730/1460，預設 30
 * @param {object}  o.inputs    手動覆寫 { price, volPct, r8Pct }
 * @param {boolean} o.simulate  要不要跑隨機模擬（1,000 條 × 每個期限），預設 true；在手機上會花 1～3 秒
 * @param {number}  o.now       現在時間（毫秒），預設 Date.now()；影響「近期大事」那一項
 */
function analyze(o) {
  o = o || {};
  const market = o.market || null, m = market || {};
  const planH = HZ_ALL.includes(+o.planDays) ? +o.planDays : 30;
  const inputs = { ...marketInputs(market), ...(o.inputs || {}) };
  const { p, c } = normalize(o.form || EXAMPLE, inputs, o.now);
  if (!(c.price > 0) || !(c.volA > 0)) return { ok: false, error: "缺少現價或價格晃動程度（market 或 inputs）" };
  if (!(p.low > 0 && p.high > p.low && p.levels >= 3 && p.invest > 0 && p.lev >= 1)) return { ok: false, error: "網格參數不完整或不合理" };

  const M = ENGINE.makeModel(p);
  const sc = ENGINE.score(M, m, { ...c, Hplan: planH });
  const best = ENGINE.optimize(m, { ...c, Hplan: planH }, { ...p });
  const reg = market ? ENGINE.regime(m, c, best) : null;
  const sd = c.volA / 100 / Math.sqrt(365), P0 = c.price, cap = p.invest + p.extra;
  const HZ = HZ_ALL.filter(h => h <= planH);

  const scenarios = scenarioRows(M, c, market).map(r => ({
    ...r, byDays: HZ.map(h => { const x = ENGINE.pathRun(M, P0, r.PT, h, sd, c.r8); return { days: h, ...x }; })
  }));

  let simulation = null, bestSim = null;
  if (o.simulate !== false) {
    simulation = HZ.map(h => {
      const mc = ENGINE.monteCarlo(M, P0, h, sd, c.r8, 0, 1000, MC_PER_DAY[h], 11);
      const { paths, totals, ...summary } = mc;
      return { days: h, ...summary, ...premiseSplit(mc, p.entry), vsSpot: compareSpot(mc, cap, P0) };
    });
    const bmc = ENGINE.monteCarlo(best.M, P0, planH, sd, c.r8, 0, 400, MC_PER_DAY[planH] || 1, 7);
    const C = best.p.invest, spot = bmc.paths.map(x => C * (x.PT / P0 - 1) - C * 0.001).sort((a, b) => a - b);
    bestSim = { days: planH, pProfit: bmc.pProfit, p50: bmc.p50, p10: bmc.p10, pLiq: bmc.pLiq, spotP50: spot[Math.floor(spot.length / 2)] };
  }

  const plainParts = parts => parts.map(d => ({ key: d.key, name: d.name, score: d.s, max: d.max, facts: d.facts }));
  return {
    ok: true, planDays: planH, horizons: HZ,
    used: { price: P0, volPct: c.volA, r8Pct: c.r8 * 100, spot: p.spot },
    params: p,
    model: { qtyPerGrid: M.q, intervals: M.k, liqPrice: sc.liq, incomeDay: M.incomeDay(P0, sd), fundDay: M.fundDay(P0, c.r8), arbsDay: M.arbsDay(P0, sd) },
    score: { total: sc.total, parts: plainParts(sc.parts) },
    best: best && { params: best.p, score: best.sc.total, parts: plainParts(best.sc.parts), liqPrice: best.sc.liq,
      netDay: best.M.incomeDay(P0, sd) - best.M.fundDay(P0, c.r8), reachedFull: best.sc.total >= 99.5, sim: bestSim },
    market: reg && { verdict: reg.verdict, score: reg.score, signals: reg.sig },
    scenarios, simulation, capital: cap
  };
}

return { ...ENGINE, ENGINE, analyze, normalize, marketInputs, scenarioRows, compareSpot, winOf, premiseSplit, HZ_ALL, MC_PER_DAY, EXAMPLE };
});
"""


def main(out):
    src = (HERE.parent / "src" / "Index.html").read_text(encoding="utf8")   # 研究室版：原始碼在 lab/btc-grid/src/
    m = re.search(r"^const ENGINE = \(\(\) => \{\n.*?^\}\)\(\);\n", src, re.S | re.M)
    if not m:
        sys.exit("make_engine: ENGINE block not found in Index.html")
    Path(out).write_text(HEADER + m.group(0) + ANALYZE, encoding="utf8")
    print("wrote", out)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
