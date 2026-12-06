#!/usr/bin/env node
/**
 * 一個來源、兩個版本：
 *   gas/App.html（Apps Script 電腦版讀這個）→ 產生 index.html（GitHub Pages 手機／離線版）
 * 並更新 sw.js 的快取名稱與 version.json（手機版用來判斷有沒有新版）。
 *
 * 用法：node tools/build.js          產生檔案
 *       node tools/build.js --check  只檢查 index.html／sw.js／version.json 是不是最新（不一致就結束碼 1）
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const rd = f => fs.readFileSync(path.join(ROOT, f), 'utf8');
const check = process.argv.includes('--check');

const PWA_HEAD = [
  '<meta name="theme-color" content="#17212b">',
  '<meta name="apple-mobile-web-app-capable" content="yes">',
  '<meta name="mobile-web-app-capable" content="yes">',
  '<meta name="apple-mobile-web-app-status-bar-style" content="default">',
  '<meta name="apple-mobile-web-app-title" content="資產與交易">',
  '<meta name="referrer" content="no-referrer">',
  '<link rel="manifest" href="manifest.webmanifest">',
  '<link rel="icon" href="icon-192.png">',
  '<link rel="apple-touch-icon" href="icon-180.png">'
].join('\n');

const app = rd('gas/App.html');
const BASE = '<base target="_top">';
if (app.indexOf(BASE) < 0) throw new Error('gas/App.html 找不到 ' + BASE);
const uiVer = (/const APP_UI_VER = '([^']+)'/.exec(app) || [])[1];
const coreVer = (/const APP_VER = '([^']+)'/.exec(rd('gas/core.js')) || [])[1];
if (!uiVer || !coreVer) throw new Error('找不到版本號');
if (uiVer !== coreVer) console.warn(`⚠ 介面 v${uiVer} 與伺服器 v${coreVer} 不同`);

const index = app.replace(BASE, PWA_HEAD);
const hash = crypto.createHash('sha256').update(index).digest('hex').slice(0, 8);
const sw = rd('sw.js').replace(/const SHELL = 'ladder-shell-[0-9a-f]*';/, `const SHELL = 'ladder-shell-${hash}';`);
const ver = JSON.stringify({ ver: uiVer, core: coreVer, shell: hash }) + '\n';

const out = { 'index.html': index, 'sw.js': sw, 'version.json': ver };
let stale = [];
Object.keys(out).forEach(f => {
  const p = path.join(ROOT, f);
  const cur = fs.existsSync(p) ? fs.readFileSync(p, 'utf8') : null;
  if (cur === out[f]) return;
  stale.push(f);
  if (!check) fs.writeFileSync(p, out[f]);
});
if (check) {
  if (stale.length) { console.error('需要重新 build：' + stale.join('、')); process.exit(1); }
  console.log(`OK v${uiVer}（${hash}）`);
} else console.log(`v${uiVer} shell ${hash}` + (stale.length ? '　已更新：' + stale.join('、') : '　（沒有變更）'));
