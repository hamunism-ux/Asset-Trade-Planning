// 用法：node engine-demo.js   （同資料夾要有 btc-grid-engine.js 和 market.sample.json）
// 示範：拿一份市場數據和一組網格參數，算出頁面上的主要數字。
const E = require("./btc-grid-engine.js");
const market = require("./market.sample.json");

const form = { mode: "futures", low: 72000, high: 95000, levels: 60, type: "geo", invest: 10000, lev: 2, extra: 0, entry: "", qty: "", liqo: "", feePct: 0.02 };
const r = E.analyze({ form, market, planDays: 90, now: Date.parse("2026-10-23T09:00:00Z") });
if (!r.ok) { console.error(r.error); process.exit(1); }

const f0 = x => Math.round(x).toLocaleString("en-US");
console.log(`市場適合度 ${r.market.score} 分（${r.market.verdict}）`);
r.market.signals.forEach(s => console.log("  -", s.d));
console.log(`你的設定體檢 ${r.score.total.toFixed(0)} 分；每格 ${r.model.qtyPerGrid.toFixed(5)} BTC；強平約 ${f0(r.model.liqPrice)}`);
r.score.parts.forEach(d => console.log(`  ${d.name} ${d.score.toFixed(0)}/${d.max}`));
const b = r.best;
console.log(`建議設定（${r.planDays} 天）：${b.params.spot ? "現貨網格" : "合約 " + b.params.lev + " 倍"} ${f0(b.params.low)}–${f0(b.params.high)}，${b.params.levels} 格，${b.score.toFixed(0)} 分，每天淨賺 ${b.netDay.toFixed(1)} U`);
console.log("情境（總賺賠 U）：");
r.scenarios.forEach(s => console.log(`  ${s.name.padEnd(12)} ${f0(s.PT).padStart(8)}  ` + s.byDays.map(x => `${x.days}天 ${x.liq ? "爆倉" : f0(x.total)}`).join("  ")));
console.log("隨機模擬：");
r.simulation.forEach(s => console.log(`  ${s.days} 天：賺錢機率 ${(s.pProfit * 100).toFixed(0)}%，一般 ${f0(s.p50)} U，運氣差 ${f0(s.p10)} U，爆倉 ${(s.pLiq * 100).toFixed(1)}%，比現貨：${s.vsSpot.win}`));
