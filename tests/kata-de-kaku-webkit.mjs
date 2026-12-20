/* kata-de-kaku-webkit.mjs ･･･ ★開いた .xlsx に 打った 日付・1,234 が Excel と 同じ 数で 書かれるか★（2026-12-20 c0h-D・紙 sadame_exally_c0h_D_v7＋v7.1）
 *  ★前★ 標準の マスに 2026/8/1・1,234 と 打って 保存すると 字で 書かれ、Excel の SUM が 黙って 飛ばした
 *  ★見る 物★ 本物の book.html を WebKit で：マスの 入れ物で 打つ → 書き出す → SheetJS で 読み直す
 *    ⑴ general.xlsx の A1 2026/8/1・A2 1,234・空き A14 2026/8/1（画面が 自動で yyyy/m/d）＝数・帯に 句 無し
 *    ⑵ fmts.xlsx の A1（#,##0）1,234 ＝字＋帯に「1か所は 数・日付に 直せず」（黄）
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ・保存は 手元の 落とし物）
 *  ★走らせ方★ node tests/kata-de-kaku-webkit.mjs（CI の webkit の 脚が tests/run.js の 名簿から 拾う）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));

let pass = 0, fail = 0;
const T = (n, ok, m) => {
  if (ok) { pass++; console.log('  ok   ' + n); }
  else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + m : '')); }
};

function 立てる(root) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const f = path.join(root, decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, ''));
    if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({
    url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close(),
  })));
}

const FX = path.join(ROOT, 'tests/fixtures/kata-de-kaku');
/* ★人が マスを 押すのと 同じ（onMD＝commitEdit してから sel）★＝Enter の 後は 次の マスで 編集が 開いた まま（editingCell）。
   selR1 を 替えるだけでは 2打ち目から その 開いた マスに 入る（12-20 CI 実測＝A14 の 日付が A3 に 入った） */
const 選ぶ = (page, r, c) => page.evaluate(([r, c]) => { commitEdit(); sel(r, c, r, c); }, [r, c]);

const 道 = [
  { 名: '⑴ 標準の マス（general）', 材料: 'general.xlsx', 打つ: [[0, 0, '2026/8/1'], [1, 0, '1,234'], [13, 0, '2026/8/1']],
    見る: (ws, 帯) => {
      T('⑴ A1 2026/8/1 ＝ 数 46235', ws.A1 && ws.A1.t === 'n' && ws.A1.v === 46235, JSON.stringify(ws.A1));
      T('⑴ A2 1,234 ＝ 数 1234（#,##0）', ws.A2 && ws.A2.t === 'n' && ws.A2.v === 1234 && ws.A2.z === '#,##0', JSON.stringify(ws.A2));
      T('⑴ 空き A14 ＝ 数 46235（日付の 形）', ws.A14 && ws.A14.t === 'n' && ws.A14.v === 46235 && XLSX.SSF.is_date(ws.A14.z), 'A14=' + JSON.stringify(ws.A14) + ' ref=' + ws['!ref'] + ' A列=' + JSON.stringify(Object.keys(ws).filter((k) => /^A\d+$/.test(k)).map((k) => k + ':' + ws[k].t + ':' + ws[k].v)));
      T('⑴ 帯に 句 無し', !/直せず 字で 書きました/.test(帯), 帯.slice(0, 200));
    } },
  { 名: '⑵ #,##0 の マス（fmts）', 材料: 'fmts.xlsx', 打つ: [[0, 0, '1,234']],
    見る: (ws, 帯) => {
      T('⑵ A1 ＝ 字の まま', ws.A1 && ws.A1.t === 's' && ws.A1.v === '1,234', JSON.stringify(ws.A1));
      T('⑵ 帯で 言う', /1か所は 数・日付に 直せず 字で 書きました/.test(帯), 帯.slice(0, 200));
    } },
];

const wk = await borrow('kata-de-kaku', 'webkit');
const browser = await launch('kata-de-kaku', wk, {}, 'webkit');
const 配信 = await 立てる(ROOT);
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-katadekaku-'));
try {
  for (const 一 of 道) {
    const 材料 = path.join(FX, 一.材料);
    if (!fs.existsSync(材料)) { T(一.名 + '：材料', false, '無い ' + 材料); continue; }
    const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
    try {
      page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
      await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
      await page.evaluate(() => {
        document.body.classList.remove('exally-locked');
        const ov = document.getElementById('loginOv');
        if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
      });
      await page.setInputFiles('#bookFileInput', 材料);
      await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
      await page.waitForTimeout(600);
      const 無い = await page.evaluate(() => ['setCell', '_打つ', 'saveOpenedBook', 'updateBar', 'render'].filter((n) => typeof window[n] !== 'function'));
      if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
      console.log('      ══ ' + 一.名 + ' ══');
      for (const [r, c, v] of 一.打つ) {
        await 選ぶ(page, r, c);
        await page.focus('#cell-input');
        await page.keyboard.type(v);
        await page.keyboard.press('Enter');
        await page.waitForTimeout(200);
      }
      const 落とし物 = page.waitForEvent('download', { timeout: 120000 }).catch(() => null);
      await page.evaluate(() => { window.saveOpenedBook(); });
      await page.waitForTimeout(1200);
      const 窓 = await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); });
      if (窓) await page.click('#diffGo');
      const dl = await 落とし物;
      await page.waitForTimeout(500);
      const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
      console.log('        落とし物 ' + (dl ? '来た' : '来ない') + ' ／ 帯 ' + JSON.stringify(帯.slice(0, 160)));
      T(一.名 + '：書き出せる', !!dl, 帯.slice(0, 160));
      if (!dl) continue;
      const 出た = path.join(落とし先, '出-' + pass + '-' + fail + '.xlsx');
      await dl.saveAs(出た);
      const wb = XLSX.read(fs.readFileSync(出た), { type: 'buffer', cellNF: true });
      一.見る(wb.Sheets[wb.SheetNames[0]], 帯);
    } finally {
      await page.close().catch(() => {});
    }
  }
} finally {
  await browser.close().catch(() => {});
  配信.閉じる();
}
console.log('');
console.log('kata-de-kaku-webkit: ' + pass + ' 緑 / ' + fail + ' 赤');
process.exit(fail ? 1 : 0);
