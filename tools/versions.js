#!/usr/bin/env node
/**
 * 版本紀錄（CHANGELOG.md）與「某一版是哪個提交」
 *
 *   node tools/versions.js          檢查 CHANGELOG.md 有沒有目前版本（APP_VER）的那一行，沒有就結束碼 1。
 *   node tools/versions.js v3.75    印出 v3.75 那一版最後一個提交的 hash（回溯時用）。
 *   node tools/versions.js --list   列出所有版本、日期與提交。
 *   node tools/versions.js --init   依 git 歷史重新產生整份 CHANGELOG.md（只在第一次或要重整時用；之後每版手動在最上面加一行）。
 *
 * 不用 git 標籤：版本號本來就寫在每個提交訊息的開頭，從 git log 就能找到任何一版（這個環境也不能推送標籤）。
 *
 * 版本的認定：提交訊息以「vX.Y：」開頭（第一個提交是「…手機離線版 v3.0（PWA 前端）」）。
 * 每天的資料更新（MSTR 分析：資料更新）和 README 的提交不算；其他沒有版本號的小修正附在前一版。
 */
const { execSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const git = cmd => execSync('git ' + cmd, { cwd: ROOT, encoding: 'utf8' });
const LOG = path.join(ROOT, 'CHANGELOG.md');

function versions() {
  const lines = git('log --reverse --date=short --format=%H%x1f%ad%x1f%s').split('\n').filter(Boolean);
  const out = [];
  lines.forEach(l => {
    const [h, d, s] = l.split('\x1f');
    const m = /^v(\d+(?:\.\d+)+)：\s*(.*)$/.exec(s) || /離線版 v(3\.0)（(.*)）$/.exec(s);
    if (m) {
      const v = 'v' + m[1];
      let cur = out.length && out[out.length - 1].ver === v ? out[out.length - 1] : null;
      if (!cur) { cur = { ver: v, date: d, parts: [], extras: [], last: h }; out.push(cur); }
      cur.parts.push(v === 'v3.0' && !/^v/.test(s) ? '手機離線版（' + m[2].trim() + '）' : m[2].trim()); cur.last = h;
      return;
    }
    if (/資料更新|^README|^版本紀錄/.test(s) || !out.length) return;
    out[out.length - 1].extras.push(s.trim());
  });
  return out;
}

const cell = t => t.replace(/\s+/g, ' ').trim();
const line = v => `- **${v.ver}**（${v.date}）：${cell(v.parts.filter(p => !/^伺服器版本號同步$/.test(p)).join('；'))}` +
  (v.extras.length ? `（另：${cell(v.extras.join('；'))}）` : '');

const HEAD = `# 版本紀錄

每一版都是 git 裡的一個提交（完整的快照），提交訊息以「vX.Y：」開頭，所以任何一版都找得回來。
想回到某一版，跟 Claude 說「回到 v3.75」或「把 v3.77 的改動拿掉」就可以，做法見 README 的「版本與回溯」。

- 介面與伺服器程式都能回去的範圍：**v3.8（2026-11-01）以後**。v3.7 只有介面；v3.0～v3.6 只有手機版前端；更早的 v1、v2 不在 git 裡。
- 試算表裡的資料不跟著版本走：回到舊版程式不會改動或刪除資料。

`;

function main() {
  const vs = versions();
  if (process.argv.includes('--init')) {
    fs.writeFileSync(LOG, HEAD + vs.slice().reverse().map(line).join('\n') + '\n');
    console.log('CHANGELOG.md：' + vs.length + ' 個版本');
  }
  const want = process.argv.slice(2).find(a => /^v\d/.test(a));
  if (want) {
    const v = vs.find(x => x.ver === want);
    if (!v) { console.error('找不到 ' + want + '（可以回到的版本：' + vs[0].ver + '～' + vs[vs.length - 1].ver + '）'); process.exit(1); }
    console.log(v.last); return;
  }
  if (process.argv.includes('--list')) { vs.forEach(v => console.log(v.ver.padEnd(8), v.date, v.last.slice(0, 7), v.parts[0].slice(0, 40))); return; }
  const core = fs.readFileSync(path.join(ROOT, 'gas/core.js'), 'utf8');
  const cur = 'v' + ((/const APP_VER = '([^']+)'/.exec(core) || [])[1] || '?');
  const text = fs.existsSync(LOG) ? fs.readFileSync(LOG, 'utf8') : '';
  if (!text.includes(`- **${cur}**（`)) { console.error(`CHANGELOG.md 沒有 ${cur} 那一行：請在版本清單最上面補上`); process.exit(1); }
  console.log(`CHANGELOG.md 有 ${cur}`);
}
main();
