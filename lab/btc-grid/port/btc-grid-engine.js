/*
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
const ENGINE = (() => {
  const Y = 365;
  const clamp = (x, a, b) => Math.max(a, Math.min(b, x));
  const lerp = (x, x0, x1, y0, y1) => y0 + (y1 - y0) * clamp((x - x0) / (x1 - x0), 0, 1);

  // Pionex "網格個數" = number of price levels; intervals = levels - 1 (verified against a live bot).
  function buildGrid(p) {
    const n = Math.max(2, Math.round(p.levels));
    const k = n - 1;
    const lv = new Array(n);
    for (let i = 0; i < n; i++) {
      lv[i] = p.type === "arith"
        ? p.low + (p.high - p.low) * i / k
        : p.low * Math.pow(p.high / p.low, i / k);
    }
    return { lv, k };
  }

  // Quantity per grid. Calibrated: Pionex sizes q ≈ investment × leverage × QK / Σ(buy levels).
  const QK = 0.95;
  function qtyPerGrid(p, g) {
    if (p.qty > 0) return p.qty;
    let s = 0;
    for (let i = 0; i < g.k; i++) s += g.lv[i];
    return p.invest * p.lev * QK / s;
  }

  function makeModel(p) {
    const g = buildGrid(p);
    const q = qtyPerGrid(p, g);
    const lv = g.lv, k = g.k;
    // number of sell levels strictly above price x (levels 1..k)
    function nAbove(x) {
      if (x < lv[0]) return k;
      if (x >= lv[k]) return 0;
      let lo = 0, hi = k; // find first index with lv[i] > x
      while (lo < hi) { const m = (lo + hi) >> 1; if (lv[m] > x) hi = m; else lo = m + 1; }
      return k - lo + 1 - (lo === 0 ? 1 : 0);
    }
    const pos = x => q * nAbove(x);
    // F(x) = ∫_{lv[0]}^{x} pos(t) dt ; pos is a step function
    const cum = new Array(k + 1); cum[0] = 0;
    for (let i = 1; i <= k; i++) cum[i] = cum[i - 1] + q * (k - i + 1) * (lv[i] - lv[i - 1]);
    function F(x) {
      if (x <= lv[0]) return -q * k * (lv[0] - x);
      if (x >= lv[k]) return cum[k];
      let lo = 0, hi = k;
      while (lo < hi) { const m = (lo + hi) >> 1; if (lv[m] > x) hi = m; else lo = m + 1; }
      const i = lo; // lv[i-1] <= x < lv[i]
      return cum[i - 1] + q * (k - i + 1) * (x - lv[i - 1]);
    }
    // log-spacing at price x
    function deltaAt(x) {
      if (p.type === "arith") return Math.log(1 + (p.high - p.low) / k / x);
      return Math.log(p.high / p.low) / k;
    }
    // net profit of one completed buy→sell cycle at price x
    function profitPerArb(x) {
      const r = Math.exp(deltaAt(x)) - 1;
      return q * x * (r - p.fee * (2 + r));
    }
    // fee paid on one completed buy→sell cycle
    function feePerArb(x) {
      const r = Math.exp(deltaAt(x)) - 1;
      return q * x * p.fee * (2 + r);
    }
    const inRange = x => x >= lv[0] && x <= lv[k];
    // expected grid income per day at price x given daily vol sd
    function incomeDay(x, sd) {
      if (!inRange(x)) return 0;
      const d = deltaAt(x);
      return (sd * sd) / (2 * d * d) * profitPerArb(x);
    }
    const arbsDay = (x, sd) => inRange(x) ? (sd * sd) / (2 * deltaAt(x) ** 2) : 0;
    const fundDay = (x, r8) => p.spot ? 0 : r8 * 3 * pos(x) * x; // spot grids hold real BTC: no funding
    const equity = x => p.invest + p.extra + F(x) - F(p.entry);
    const maint = x => p.spot ? -Infinity : p.mmr * pos(x) * x; // spot grids cannot be liquidated

    function liqPrice() {
      if (p.spot) return 0;
      if (p.liqOverride > 0) return p.liqOverride;
      let x = p.entry;
      if (equity(x) <= maint(x)) return x;
      let prev = x;
      while (x > 1) {
        prev = x; x *= 0.995;
        if (equity(x) <= maint(x)) {
          let a = x, b = prev;
          for (let j = 0; j < 40; j++) { const m = (a + b) / 2; if (equity(m) <= maint(m)) a = m; else b = m; }
          return (a + b) / 2;
        }
      }
      return 0;
    }
    return { p, g, q, lv, k, pos, F, deltaAt, profitPerArb, feePerArb, incomeDay, arbsDay, fundDay, equity, maint, liqPrice, inRange, nAbove };
  }

  // Expected annual vol (%) from market snapshot
  function expectedVol(m) {
    const parts = [];
    if (m.rv14 > 0) parts.push([m.rv14, 0.45]);
    if (m.rv30 > 0) parts.push([m.rv30, 0.25]);
    if (m.dvol > 0) parts.push([Math.max(5, m.dvol - 8), 0.30]); // DVOL historically overstates realized by ~8–10 pts
    if (!parts.length) return 30;
    const w = parts.reduce((s, a) => s + a[1], 0);
    return parts.reduce((s, a) => s + a[0] * a[1], 0) / w;
  }

  // Path along a log-linear route; returns totals over H days
  function pathRun(M, P0, PT, H, sd, r8, steps = 200) {
    const openFee = M.p.isNew ? M.pos(P0) * P0 * 0.0005 : 0; // taker fee on the starting position of a new bot
    let inc = 0, fund = 0, fee = 0, liq = false, liqAt = null;
    const dt = H / steps;
    for (let i = 0; i < steps; i++) {
      const x = P0 * Math.exp(Math.log(PT / P0) * (i + 0.5) / steps);
      inc += M.incomeDay(x, sd) * dt;
      fee += M.arbsDay(x, sd) * M.feePerArb(x) * dt;
      fund += M.fundDay(x, r8) * dt;
      const xe = P0 * Math.exp(Math.log(PT / P0) * (i + 1) / steps);
      if (!liq && M.equity(xe) + inc - fund <= M.maint(xe)) { liq = true; liqAt = xe; break; }
    }
    const capital = M.p.invest + M.p.extra;
    const gross = inc + fee;
    fee += openFee;
    if (liq) return { PT, inc, gross, fee, fund, trend: -capital - inc + fund, total: -capital, ret: -1, liq, liqAt };
    const trend = M.F(PT) - M.F(P0);
    const total = inc - openFee - fund + trend;
    return { PT, inc, gross, fee, fund, trend, total, ret: total / capital, liq };
  }

  // seeded RNG
  function rng(seed) {
    let s = seed >>> 0;
    return () => { s += 0x6D2B79F5; let t = s; t = Math.imul(t ^ t >>> 15, t | 1); t ^= t + Math.imul(t ^ t >>> 7, t | 61); return ((t ^ t >>> 14) >>> 0) / 4294967296; };
  }
  function gauss(r) { let u = 0, v = 0; while (u === 0) u = r(); while (v === 0) v = r(); return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v); }
  // Student-t(4) scaled to unit variance: fat tails like BTC
  function tdraw(r) { const z = gauss(r); let c = 0; for (let i = 0; i < 4; i++) { const g = gauss(r); c += g * g; } return z / Math.sqrt(c / 4) / Math.SQRT2; }

  function monteCarlo(M, P0, H, sdDay, r8, driftH = 0, nPaths = 2000, perDay = 6, seed = 7) {
    const r = rng(seed);
    const n = Math.max(1, Math.round(H * perDay));
    const dt = 1 / perDay;
    const sdStep = sdDay * Math.sqrt(dt);
    const mu = Math.log(1 + driftH) / n - 0.5 * sdStep * sdStep;
    const capital = M.p.invest + M.p.extra;
    const lo = M.lv[0], hi = M.lv[M.k];
    const res = [];
    let nLiq = 0, nBelow = 0, nAbove = 0, nProfit = 0, inRangeSum = 0;
    for (let pth = 0; pth < nPaths; pth++) {
      let x = P0, inc = 0, fund = 0, liq = false, below = false, above = false, inR = 0;
      for (let i = 0; i < n; i++) {
        const ret = mu + sdStep * tdraw(r);
        const x2 = x * Math.exp(ret);
        const mid = Math.sqrt(x * x2);
        if (M.inRange(x) && M.inRange(x2)) {
          const d = M.deltaAt(mid);
          inc += (ret * ret) / (2 * d * d) * M.profitPerArb(mid);
          inR++;
        }
        fund += M.fundDay(mid, r8) * dt;
        x = x2;
        if (x < lo) below = true;
        if (x > hi) above = true;
        if (M.equity(x) + inc - fund <= M.maint(x)) { liq = true; break; }
      }
      inRangeSum += inR / n;
      let total;
      if (liq) { total = -capital; nLiq++; }
      else total = inc - fund + (M.F(x) - M.F(P0)) - (M.p.isNew ? M.pos(P0) * P0 * 0.0005 : 0);
      if (below) nBelow++;
      if (above) nAbove++;
      if (total > 0) nProfit++;
      res.push({ total, inc: liq ? 0 : inc, fund, PT: x });
    }
    const tot = res.map(o => o.total).sort((a, b) => a - b);
    const q = f => tot[Math.min(tot.length - 1, Math.floor(f * tot.length))];
    const med = a => { const s = a.slice().sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; };
    return {
      capital, totals: tot,
      pProfit: nProfit / nPaths, pLiq: nLiq / nPaths, pBelow: nBelow / nPaths, pAbove: nAbove / nPaths,
      inRange: inRangeSum / nPaths,
      p10: q(0.10), p50: q(0.5), p90: q(0.9), mean: tot.reduce((s, v) => s + v, 0) / tot.length,
      incMed: med(res.map(o => o.inc)), fundMed: med(res.map(o => o.fund)), paths: res
    };
  }

  // ---------- Scoring ----------
  function score(M, m, ctx) {
    const P = ctx.price, sdA = ctx.volA / 100, sd = sdA / Math.sqrt(Y);
    const s30 = sdA * Math.sqrt(Math.max(30, ctx.Hplan || 30) / Y); // spread over the planned holding period
    const p = M.p;
    const out = [];

    // 1. spacing & fees (15)
    const step = Math.exp(M.deltaAt(clamp(P, M.lv[0], M.lv[M.k]))) - 1;
    const feeRatio = 2 * p.fee / step;
    const A = M.arbsDay(clamp(P, M.lv[0], M.lv[M.k]), sd);
    const feeS = feeRatio <= 0.15 ? 1 : lerp(feeRatio, 0.15, 0.6, 1, 0);
    const fillS = A >= 6 ? 1 : A >= 1 ? 0.2 + 0.8 * (A - 1) / 5 : 0.2 * A;
    out.push({ key: "spacing", name: "格距與手續費", max: 15, s: 15 * Math.min(feeS, fillS),
      facts: { step, feeRatio, arbs: A, fee: p.fee } });

    // 2. liquidation safety (15)
    const liq = M.liqPrice();
    const stress = Math.min(m.ytdLow > 0 ? m.ytdLow : Infinity, P * Math.exp(-3 * s30));
    const xr = liq / stress;
    const liqS = xr <= 0.85 ? 1 : xr <= 1 ? lerp(xr, 0.85, 1, 1, 0.4) : lerp(xr, 1, 1.15, 0.4, 0);
    out.push({ key: "liq", name: "強平安全", max: 15, s: 15 * liqS, facts: { liq, stress, dist: 1 - liq / P } });

    // 3. range fit (25)
    let d = Math.log(P / p.low) / s30, u = Math.log(p.high / P) / s30;
    let rangeS;
    if (P < p.low || P > p.high) rangeS = 0;
    else {
      const fd = d < 0.25 ? 0.05 : d < 1 ? lerp(d, 0.25, 1, 0.05, 1) : d <= 2 ? 1 : Math.max(0.6, 1 - (d - 2) * 0.2);
      const fu = u < 0.25 ? 0.05 : u < 1 ? lerp(u, 0.25, 1, 0.05, 1) : u <= 2.5 ? 1 : Math.max(0.5, 1 - (u - 2.5) * 0.15);
      rangeS = fd * fu;
    }
    out.push({ key: "range", name: "區間與行情匹配", max: 25, s: 25 * rangeS, facts: { d, u, s30, outside: P < p.low ? "below" : P > p.high ? "above" : null } });

    // 4. capital concentration (25)
    const W = Math.log(p.high / p.low), Wstar = 2.5 * s30, rho = W / Wstar;
    const concS = rho >= 0.7 && rho <= 1.4 ? 1 : rho > 1.4 ? Math.pow(1.4 / rho, 2) : Math.pow(rho / 0.7, 1.5);
    out.push({ key: "conc", name: "資金集中度", max: 25, s: 25 * concS, facts: { W, Wstar, rho } });

    // 5. funding vs volatility (20)
    const xP = clamp(P, M.lv[0] * 1.000001, M.lv[M.k] * 0.999999);
    const fDay = M.fundDay(P, ctx.r8);
    const ppa = M.profitPerArb(xP);
    const dd = M.deltaAt(xP);
    let sdBe = 0;
    if (fDay > 0 && ppa > 0) sdBe = Math.sqrt(fDay * 2 * dd * dd / ppa);
    else if (fDay > 0) sdBe = Infinity;
    const ratio = sdBe === 0 ? 9 : sd / sdBe;
    const fundS = ratio >= 1.6 ? 1 : ratio >= 1 ? lerp(ratio, 1, 1.6, 0.35, 1) : lerp(ratio, 0.7, 1, 0, 0.35);
    out.push({ key: "fund", name: "資金費與波動", max: 20, s: 20 * fundS,
      facts: { fDay, incDay: M.incomeDay(P, sd), beVolA: sdBe * Math.sqrt(Y) * 100, ratio } });

    const total = out.reduce((s, o) => s + o.s, 0);
    return { total, parts: out, liq };
  }

  // ---------- Best configuration search ----------
  function optimize(m, ctx, base) {
    const P = ctx.price, sdA = ctx.volA / 100, s30 = sdA * Math.sqrt(Math.max(30, ctx.Hplan || 30) / Y);
    let best = null;
    const round = (x, s) => Math.round(x / s) * s;
    for (const kd of [0.9, 1.1, 1.3, 1.5, 1.7]) {
      for (const ku of [1.0, 1.2, 1.4, 1.7, 2.0, 2.4]) {
        const low = round(P * Math.exp(-kd * s30), 500);
        const high = round(P * Math.exp(ku * s30), 500);
        for (const step of [0.0022, 0.0026, 0.003, 0.0035, 0.0042, 0.005, 0.006, 0.008]) {
          const levels = Math.max(5, Math.round(Math.log(high / low) / Math.log(1 + step)) + 1);
          // futures grids at 1–6x, plus a spot grid (no leverage, no funding, higher fee)
          for (let lev = 0; lev <= 6; lev++) {
            const spot = lev === 0;
            const p = { ...base, low, high, levels, type: "geo", lev: spot ? 1 : lev, extra: 0, entry: P, qty: 0, liqOverride: 0,
              spot, fee: spot ? (base.feeSpot ?? 0.0005) : (base.feeFut ?? base.fee), mmr: spot ? 0 : 0.005 };
            const M = makeModel(p);
            const sc = score(M, m, ctx);
            // tie-break: higher expected net income per day per capital
            const sd = sdA / Math.sqrt(Y);
            const net = (M.incomeDay(P, sd) - M.fundDay(P, ctx.r8)) / p.invest;
            const key = sc.total + net * 50;
            if (!best || key > best.key) best = { key, p, sc, M, net };
          }
        }
      }
    }
    return best;
  }

  // ---------- Market regime ----------
  function regime(m, ctx, best) {
    const sig = [];
    const lin = (x, x0, x1, y0, y1) => y0 + (y1 - y0) * Math.max(0, Math.min(1, (x - x0) / (x1 - x0)));
    const add = (pts, max, d) => sig.push({ pts, max, d, lvl: pts / max >= 0.75 ? "good" : pts / max >= 0.4 ? "warn" : "bad" });
    const v = ctx.volA;
    add(v >= 35 ? 30 : v >= 22 ? lin(v, 22, 35, 12, 30) : lin(v, 12, 22, 0, 12), 30,
      v >= 32 ? "價格晃動夠大，網格常成交。" : v >= 22 ? "價格晃動偏小，網格賺得比較少。" : "價格幾乎不動，網格賺不到錢。");
    const r8p = ctx.r8 * 100;
    if (ctx.spot) add(25, 25, "你用現貨網格，不用付資金費。");
    else add(r8p <= 0.003 ? 25 : r8p <= 0.012 ? lin(r8p, 0.003, 0.012, 25, 10) : lin(r8p, 0.012, 0.03, 10, 0), 25,
      r8p < 0 ? "資金費是負的，做多反而收錢。" : r8p <= 0.005 ? "資金費低，做多成本小。" : r8p <= 0.012 ? "資金費中等，會吃掉一部分網格收入。" : "資金費偏高，做多的人太多，成本高。");
    const now = ctx.now || Date.now();
    const soon = (m.events || []).filter(e => {
      const t = Date.parse(e.date); return e.impact === "high" && t >= now - 864e5 && t - now <= 5 * 864e5;
    });
    const nearest = soon.length ? Math.min(...soon.map(e => (Date.parse(e.date) - now) / 864e5)) : 99;
    add(!soon.length ? 15 : nearest <= 2 ? 3 : 8, 15,
      soon.length ? soon.map(e => `${e.date.slice(5).replace("-", "/")} ${e.name}`).join("、") + "，前後容易大漲大跌。" : "未來 5 天沒有大事件。");
    let down = false;
    if (m.adx > 0) {
      down = m.adx > 25 && m.ema200 > 0 && ctx.price < m.ema200;
      add(down ? 0 : m.adx <= 20 ? 20 : m.adx <= 30 ? lin(m.adx, 20, 30, 20, 8) : lin(m.adx, 30, 45, 8, 0), 20,
        down ? "正在下跌趨勢中，做多網格會越買越虧。" : m.adx > 25 ? "行情偏單邊，網格效率會下降。" : "價格在區間內來回震盪，適合網格。");
    }
    const rg = m.range14d;
    if (rg && rg.high > rg.low) {
      const pos = Math.max(0, Math.min(1, (ctx.price - rg.low) / (rg.high - rg.low)));
      add(10 * (1 - pos), 10, pos <= 0.33 ? "價格在近兩週區間的下緣，開單價相對低。" : pos <= 0.66 ? "價格在近兩週區間的中間，開單價普通。" : "價格在近兩週區間的上緣，開單價偏高。");
    }
    const score = Math.round(sig.reduce((s, x) => s + x.pts, 0) / sig.reduce((s, x) => s + x.max, 0) * 100);
    let verdict = score >= 75 ? "go" : score >= 50 ? "caution" : "wait";
    if (down) verdict = "wait";
    if (best) {
      const sd = ctx.volA / 100 / Math.sqrt(Y);
      const net = best.M.incomeDay(ctx.price, sd) - best.M.fundDay(ctx.price, ctx.r8);
      if (net <= 0) verdict = "wait";
      sig.push(net > 0 ? { lvl: "good", d: `用建議設定，每天預估淨賺約 ${net.toFixed(0)} U。` }
        : { lvl: "bad", d: "現在用什麼設定，網格收入都抵不過資金費。" });
    }
    return { verdict, sig, score };
  }

  return { buildGrid, makeModel, expectedVol, pathRun, monteCarlo, score, optimize, regime, Y };
})();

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
