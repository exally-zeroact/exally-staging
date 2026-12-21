/* xlsx-akimasu-ni-utsu-webkit.mjs ･･･ ★開いた .xlsx の ファイルに 無い マスに 打って 書き出せるか★（2026-12-20 c0g v5.1 T8・紙 sadame_exally_c0g_v5_2026-12-20）
 *
 *  ★前★ 開いた .xlsx で <c> の 無い マスに 打つと lib/xlsx-edit.js setCell が 投げ ★本 全部が 出なかった★（本番も）
 *  ★直し★ 客が 打った 箱（book.html _打つ）が その まま 在る マスだけ <c> を 足す。他の 道（貼る・挿入 等）で 無い マスに
 *          入った 物は 今まで 通り 声を 出して 止める（黙って ずれた 書式・式で 書かない）
 *  ★見る 物★ 本物の book.html を WebKit で：
 *    ⑴ マスの 入れ物（cell-input）で 打つ ⑵ 数式の 帯で Enter ⑶ 自前キーボードの ✓（fkbCommit）
 *       ⇒ 書き出せる・打った 値が 入る・元から 在った マスは 変わらない
 *    ⑷ 打つ 道で ない（setCell を 直に＝貼る 等と 同じ 道） ⑸ 打った 後に 左へ 列を 挿入（箱が 動く・行は 開いた 式が 動くので 断られる）
 *       ⇒ 落とし物 無し・帯に「まだ 書き出せない 物」
 *  ★材料★ tests/fixtures/book-open-sample.xlsx（1〜7行・A〜E 列）＝G2（行は 在り マスが 無い）／A9（行ごと 無い）
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ・保存は 手元の 落とし物）
 *  ★走らせ方★ node tests/xlsx-akimasu-ni-utsu-webkit.mjs（CI の webkit の 脚が tests/run.js の 名簿から 拾う）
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

const 材料 = path.join(ROOT, 'tests/fixtures/book-open-sample.xlsx');
function 値を並べる(道) {
  const wb = XLSX.read(fs.readFileSync(道), { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const 出 = {};
  Object.keys(ws).forEach((a1) => { if (a1.charAt(0) !== '!') 出[a1] = ws[a1] && ws[a1].v !== undefined ? String(ws[a1].v) : ''; });
  return 出;
}
const 元 = 値を並べる(材料);
for (const a of ['G2', 'A9']) if (元[a] !== undefined) { console.log('  ★★' + a + ' が 在る＝空振り★★'); process.exit(8); }

/* 選ぶ（book.html の 上の 段の 変数） */
const 選ぶ = (page, r, c) => page.evaluate(([r, c]) => { selR1 = selR2 = r; selC1 = selC2 = c; updateBar(); render(); }, [r, c]);

const 道 = [
  { 名: '⑴ マスの 入れ物で 打つ（G2）', 番地: 'G2', 値: '41', 出る: true, 手: async (page) => {
    await 選ぶ(page, 1, 6);
    await page.focus('#cell-input');
    await page.keyboard.type('41');
    await page.keyboard.press('Enter');
  } },
  { 名: '⑵ 数式の 帯で Enter（A9）', 番地: 'A9', 値: '42', 出る: true, 手: async (page) => {
    await 選ぶ(page, 8, 0);
    await page.click('#formula-input');
    await page.keyboard.type('42');
    await page.keyboard.press('Enter');
  } },
  { 名: '⑶ 自前キーボードの ✓（fkbCommit・G2）', 番地: 'G2', 値: '43', 出る: true, 手: async (page) => {
    await 選ぶ(page, 1, 6);
    await page.evaluate(() => { document.getElementById('formula-input').value = '43'; fkbCommit(); });
  } },
  { 名: '⑷ 打つ 道で ない（貼る 等と 同じ setCell 直・G2）', 番地: 'G2', 出る: false, 手: async (page) => {
    await 選ぶ(page, 1, 6);
    await page.evaluate(() => { setCell(1, 6, '44'); });
  } },
  /* ★INS-REF-1a★ 行の 挿入は D2〜D7 の 開いた 式を 動かす＝断られる（INS-REF-3 まで）。式の 動かない F 列に 列を 挿入して 箱を 動かす */
  { 名: '⑸ 打った 後に 左へ 列を 挿入（箱が H2 へ 動く）', 番地: 'H2', 出る: false, 手: async (page) => {
    await 選ぶ(page, 1, 6);
    await page.focus('#cell-input');
    await page.keyboard.type('45');
    await page.keyboard.press('Enter');
    await 選ぶ(page, 1, 5);
    await page.evaluate(() => { ctxInsertCol(); });
  } },
];

const wk = await borrow('xlsx-akimasu-ni-utsu', 'webkit');
const browser = await launch('xlsx-akimasu-ni-utsu', wk, {}, 'webkit');
const 配信 = await 立てる(ROOT);
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-xakimasu-'));

try {
  for (const 一 of 道) {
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
      const 無い = await page.evaluate(() => ['setCell', '_打つ', 'fkbCommit', 'ctxInsertCol', 'saveOpenedBook'].filter((n) => typeof window[n] !== 'function'));
      if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }

      console.log('      ══ ' + 一.名 + ' ══');
      await 一.手(page);
      await page.waitForTimeout(800);
      const 画面 = await page.evaluate(([a]) => {
        const m = /^([A-Z]+)(\d+)$/.exec(a); const c = m[1].charCodeAt(0) - 65, r = +m[2] - 1;
        const x = sheets[activeSheet].data[r + ',' + c]; return x ? String(x.v) : '';
      }, [一.番地]);
      if (!画面) { T(一.名 + '：画面に 入った', false, 一.番地 + ' 空＝空振り'); continue; }

      const 落とし物 = page.waitForEvent('download', { timeout: 一.出る ? 120000 : 15000 }).catch(() => null);
      await page.evaluate(() => { window.saveOpenedBook(); });
      await page.waitForTimeout(1200);
      const 窓 = await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); });
      if (窓) await page.click('#diffGo');
      const dl = await 落とし物;
      await page.waitForTimeout(500);
      const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
      console.log('        落とし物 ' + (dl ? '来た' : '来ない') + ' ／ 帯 ' + JSON.stringify(帯.slice(0, 140)));

      if (一.出る) {
        T(一.名 + '：書き出せる', !!dl, '帯 ' + JSON.stringify(帯.slice(0, 160)));
        if (!dl) continue;
        const 出た = path.join(落とし先, '出-' + pass + '-' + fail + '.xlsx');
        await dl.saveAs(出た);
        const 後 = 値を並べる(出た);
        T(一.名 + '：' + 一.番地 + ' ＝ ' + 一.値, String(後[一.番地]) === String(Number(一.値)), JSON.stringify(後[一.番地]));
        const 壊れた = Object.keys(元).filter((k) => String(元[k]) !== String(後[k] === undefined ? '' : 後[k]));
        T(一.名 + '：元から 在った マスは 変わらない', 壊れた.length === 0, 壊れた.slice(0, 8).join(' / '));
      } else {
        T(一.名 + '：落とし物 無し', !dl);
        T(一.名 + '：帯で 言う（まだ 書き出せない 物）', /まだ 書き出せない 物/.test(帯), JSON.stringify(帯.slice(0, 200)));
      }
    } finally {
      await page.close().catch(() => {});
    }
  }
} finally {
  await browser.close().catch(() => {});
  配信.閉じる();
}
console.log('');
console.log('xlsx-akimasu-ni-utsu: ' + pass + ' 緑 / ' + fail + ' 赤');
process.exit(fail ? 1 : 0);
