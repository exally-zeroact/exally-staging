/* insref-webkit.mjs ･･･ ★行の 挿入・削除で 式が 追うか を 本物の ブラウザ（WebKit）で★（2026-12-21 INS-REF-1a・紙 sadame_exally_insref_shiken §3）
 *
 *  ★見る 物★ 本物の book.html を WebKit で 開き、★右クリックの メニュー★ から 押す：
 *    ⑴ A6=7・B1 =A6*2（14）・Sheet2!A1 =Sheet1!A6 → 3行目で［行の挿入］⇒ B1 =A7*2 で 14 のまま・Sheet2 も 追う
 *    ⑵ そのまま .xlsx に 保存して 開き直す ⇒ B1 の 式 A7*2・A7 = 7
 *    ⑶ 3行目で［行の削除］⇒ B1 =A6*2 に 戻り 14／Ctrl+Z で =A7*2 に 戻る
 *    ⑷ 広い 板（A1048576 と XFD1 に 字）で［行の削除］⇒ 固まらず 20秒 以内に 終わり、下の 式が 追う
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ・保存は 手元の 落とし物）
 *  ★走らせ方★ node tests/insref-webkit.mjs（CI の webkit の 脚が tests/run.js の 名簿から 拾う）
 *  ★物差しの 自己確認★ node tests/insref-webkit.mjs --self-test ＝ book.html の 写しで 行の挿入の 試しを 外すと 赤
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));
const SELF = process.argv.includes('--self-test');

let pass = 0, fail = 0; const 赤の名 = [], 緑の名 = [];
const T = (n, ok, m) => {
  if (ok) { pass++; 緑の名.push(n); console.log('  ok   ' + n); }
  else { fail++; 赤の名.push(n); console.log('  NG   ' + n + (m ? '\n       ' + m : '')); }
};

/* 配る 物＝repo そのまま。--self-test の 時だけ book.html を 壊した 写しに 差し替える */
const 壊し = (s) => s.replace("var 直し = _挿入の試し(true, true, selR1, selR2-selR1+1, null); if (!直し) return false;", "var 直し = {一覧:[], 板たち:[activeSheet], 書く:function(){}};");
let 差し替え = null;
if (SELF) {
  const 元 = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
  差し替え = 壊し(元);
  if (差し替え === 元) { console.log('  ★★壊せない（字が 見つからない）★★'); process.exit(1); }
}

function 立てる(root) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const 名 = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (差し替え && 名 === 'book.html') { r.setHeader('content-type', 型['.html']); return r.end(差し替え); }
    const f = path.join(root, 名);
    if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({
    url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close(),
  })));
}

/* 画面の 中の 値を 読む（板・番地） */
const 読む = (page, 板, a) => page.evaluate(([板, a]) => {
  const m = /^([A-Z]+)(\d+)$/.exec(a); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; c--; const r = +m[2] - 1;
  const x = sheets[板].data[r + ',' + c];
  let 値 = null; try { 値 = hf.getCellValue({ sheet: _hfSid(板), row: r, col: c }); } catch (e) { 値 = 'ERR'; }
  return { f: x ? x.f : undefined, v: x ? x.v : undefined, 値 };
}, [板, a]);

/* 右クリックで メニューを 出して 名前で 押す（行 r＝0 から・A 列） */
async function メニューで押す(page, r, 名) {
  const 箱 = await page.evaluate(([r]) => {
    switchSheet(0); scrollTop = 0; scrollLeft = 0; render();
    const cv = document.getElementById('grid-canvas') || document.querySelector('canvas');
    const b = cv.getBoundingClientRect();
    return { x: b.left + HDR_W + COL_W / 2, y: b.top + HDR_H + ROW_H * r + ROW_H / 2 };
  }, [r]);
  await page.mouse.click(箱.x, 箱.y);
  await page.mouse.click(箱.x, 箱.y, { button: 'right' });
  await page.waitForTimeout(300);
  const 選び = await page.evaluate(() => [selR1, selR2]);
  if (選び[0] !== r || 選び[1] !== r) return '選びが ' + JSON.stringify(選び);
  /* 釦の 字は「印 名」（book.html の メニュー描き＝v.印 + ' ' + v.名）＝印の 後ろの 名で 完全に 合わせる */
  const 釦 = page.locator('#ctx-menu').getByText(new RegExp('^\\S+\\s' + 名 + '$')).first();
  if (!(await 釦.count())) return 'メニューに「' + 名 + '」が 無い';
  await 釦.click();
  await page.waitForTimeout(500);
  return '';
}

const wk = await borrow('insref', 'webkit');
const browser = await launch('insref', wk, {}, 'webkit');
const 配信 = await 立てる(ROOT);
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-insref-'));

async function 開く() {
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
  });
  await page.waitForFunction(() => typeof hf !== 'undefined' && hf && Array.isArray(window.sheets) && sheets.length > 0, null, { timeout: 120000 });
  const 無い = await page.evaluate(() => ['ctxInsertRow', 'ctxDeleteRow', 'setCell', 'saveXlsx', 'doUndo', 'addSheet', 'switchSheet'].filter((n) => typeof window[n] !== 'function'));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  return page;
}

try {
  /* ⑴〜⑶ */
  {
    const page = await 開く();
    try {
      await page.evaluate(() => {
        while (sheets.length < 2) addSheet();
        switchSheet(0);
        setCell(5, 0, '7', true); setCell(0, 1, '=A6*2', true);
        switchSheet(1); setCell(0, 0, '=' + sheets[0].name + '!A6', true);
        switchSheet(0); render();
      });
      const 前 = await 読む(page, 0, 'B1');
      if (前.値 !== 14) { console.log('  ★★支度で B1 が 14 に ならない＝空振り★★ ' + JSON.stringify(前)); process.exit(8); }

      const e1 = await メニューで押す(page, 2, '行の挿入');
      T('⑴ メニューの［行の挿入］が 押せた', !e1, e1);
      const b1 = await 読む(page, 0, 'B1'), a7 = await 読む(page, 0, 'A7'), s2 = await 読む(page, 1, 'A1');
      T('⑴ B1 の 式が =A7*2', b1.f === '=A7*2', JSON.stringify(b1));
      T('⑴ B1 の 値が 14 の まま', b1.値 === 14, JSON.stringify(b1));
      T('⑴ A7 = 7（下へ 動いた）', a7.値 === 7, JSON.stringify(a7));
      T('⑴ 他の 板の 式も 追う（Sheet2!A1 → A7・値 7）', /!A7$/.test(String(s2.f)) && s2.値 === 7, JSON.stringify(s2));

      /* ⑵ 保存して 開き直す */
      const 落とし物 = page.waitForEvent('download', { timeout: 60000 }).catch(() => null);
      await page.evaluate(() => { saveXlsx(); });
      const dl = await 落とし物;
      T('⑵ .xlsx が 出た', !!dl);
      if (dl) {
        const 出た = path.join(落とし先, 'insref.xlsx');
        await dl.saveAs(出た);
        const wb = XLSX.read(fs.readFileSync(出た), { type: 'buffer', cellFormula: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        T('⑵ 開き直した B1 の 式 A7*2', ws.B1 && String(ws.B1.f).replace(/^=/, '') === 'A7*2', JSON.stringify(ws.B1));
        T('⑵ 開き直した A7 = 7', ws.A7 && Number(ws.A7.v) === 7, JSON.stringify(ws.A7));
      }

      /* ⑶ 削除と 取り消し */
      const e3 = await メニューで押す(page, 2, '行の削除');
      T('⑶ メニューの［行の削除］が 押せた', !e3, e3);
      const b1d = await 読む(page, 0, 'B1');
      T('⑶ 削除で B1 =A6*2・14', b1d.f === '=A6*2' && b1d.値 === 14, JSON.stringify(b1d));
      await page.evaluate(() => { switchSheet(0); doUndo(); });
      await page.waitForTimeout(400);
      const b1u = await 読む(page, 0, 'B1'), s2u = await 読む(page, 1, 'A1');
      T('⑶ 取り消しで B1 =A7*2・14', b1u.f === '=A7*2' && b1u.値 === 14, JSON.stringify(b1u));
      T('⑶ 取り消しで Sheet2!A1 も A7・7', /!A7$/.test(String(s2u.f)) && s2u.値 === 7, JSON.stringify(s2u));
    } finally { await page.close().catch(() => {}); }
  }

  /* ⑷ 広い 板 */
  {
    const page = await 開く();
    try {
      await page.evaluate(() => {
        switchSheet(0);
        setCell(ROWS - 1, 0, 'end', true); setCell(0, COLS - 1, 'right', true);
        setCell(8, 0, '4', true); setCell(1, 1, '=A9+1', true);
        render();
      });
      const t = Date.now();
      const e4 = await Promise.race([
        メニューで押す(page, 4, '行の削除'),
        new Promise((x) => setTimeout(() => x('20秒で 終わらない（固まった）'), 20000)),
      ]);
      const 秒 = (Date.now() - t) / 1000;
      T('⑷ 広い 板で［行の削除］が 終わる（' + 秒.toFixed(1) + '秒）', !e4, e4);
      if (!e4) {
        const b2 = await 読む(page, 0, 'B2');
        T('⑷ 下の 式が 追う（B2 =A8+1・5）', b2.f === '=A8+1' && b2.値 === 5, JSON.stringify(b2));
      }
    } finally { await page.close().catch(() => {}); }
  }
} finally {
  await browser.close().catch(() => {});
  配信.閉じる();
}
console.log('');
console.log('insref-webkit' + (SELF ? '（--self-test 壊した 写し）' : '') + ': ' + pass + ' 緑 / ' + fail + ' 赤');
if (SELF) {
  /* 壊した 写しでは 赤が 出る はず＝出れば 物差しは 効いている */
  /* ★メニューは 押せて（壊したのは 試しだけ）、式が 追わない 所で 赤＝物差しが 効く。メニューが 押せない 赤では 効いたと 言わない★ */
  const 効く = 緑の名.includes('⑴ メニューの［行の挿入］が 押せた') && 赤の名.includes('⑴ B1 の 式が =A7*2');
  console.log(効く ? '  ok   試しを 外すと ⑴ の 式で 赤 -> 物差しは 効く' : '  NG   試しを 外しても ⑴ の 式が 赤に ならない（か メニューが 押せない）');
  process.exit(効く ? 0 : 1);
}
process.exit(fail ? 1 : 0);
