/* ★★帯の 下書きが 控えに 入って 打った 値が 黙って 落ちる★★（2026-12-20 c0g v5.2 を 先に 本番へ・紙 sadame_exally_c0g_v5 §v5.2）
 *  開いた .xlsx の 最初の 1打ちを 数式の 帯で 打つと、setCell の 中の _人の操作の前 が 控えを 取り直す 時に
 *  帯の 下書き（d）が 残って いて、空の マスでは 下書きが「元の 値」に 入り「変える所はありません」で 書き出しから 落ちた。
 *  ★材料★ tests/fixtures/book-open-sample.xlsx の 明細!B7（ファイルに 在る 空の マス）
 *  ⑴ 帯で 打って Enter ⑵ マスの 入れ物で 打つ（比べ＝前から 通る）⑶ 帯で 打って 2打ち目（控えは 取り直さない＝前から 通る）
 *  走らせ方: node tests/obi-shitagaki-hozon-webkit.mjs（CI の WebKit 脚・tests/run.js の 名簿）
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
{ const 素 = XLSX.read(fs.readFileSync(材料), { type: 'buffer', sheetStubs: true }); const b7 = 素.Sheets[素.SheetNames[0]].B7;
  if (!b7 || b7.t !== 'z' || 元['B7'] !== undefined) { console.log('  ★★B7 が 空で 在る マスで ない＝空振り★★ ' + JSON.stringify(b7)); process.exit(8); } }

/* 選ぶ（book.html の 上の 段の 変数） */
const 選ぶ = (page, r, c) => page.evaluate(([r, c]) => { selR1 = selR2 = r; selC1 = selC2 = c; updateBar(); render(); }, [r, c]);

const 道 = [
  { 名: '⑴ 帯で 打って Enter（B7・最初の 1打ち）', 番地: 'B7', 値: '42', 出る: true, 手: async (page) => {
    await 選ぶ(page, 6, 1);
    await page.click('#formula-input');
    await page.keyboard.type('42');
    await page.keyboard.press('Enter');
  } },
  { 名: '⑵ マスの 入れ物で 打つ（B7）', 番地: 'B7', 値: '41', 出る: true, 手: async (page) => {
    await 選ぶ(page, 6, 1);
    await page.focus('#cell-input');
    await page.keyboard.type('41');
    await page.keyboard.press('Enter');
  } },
  { 名: '⑶ 入れ物で C7 の 後に 帯で B7', 番地: 'B7', 値: '43', 他: { C7: '7' }, 出る: true, 手: async (page) => {
    await 選ぶ(page, 6, 2);
    await page.focus('#cell-input');
    await page.keyboard.type('7');
    await page.keyboard.press('Enter');
    await 選ぶ(page, 6, 1);
    await page.click('#formula-input');
    await page.keyboard.type('43');
    await page.keyboard.press('Enter');
  } },
];

const wk = await borrow('obi-shitagaki-hozon', 'webkit');
const browser = await launch('obi-shitagaki-hozon', wk, {}, 'webkit');
const 配信 = await 立てる(ROOT);
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-obishita-'));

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
      const 無い = await page.evaluate(() => ['setCell', 'fkbCommit', 'saveOpenedBook'].filter((n) => typeof window[n] !== 'function'));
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
        const 他 = 一.他 || {};
        Object.keys(他).forEach((a) => T(一.名 + '：' + a + ' ＝ ' + 他[a], String(後[a]) === String(Number(他[a])), JSON.stringify(後[a])));
        const 壊れた = Object.keys(元).filter((k) => !(k in 他) && String(元[k]) !== String(後[k] === undefined ? '' : 後[k]));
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
console.log('obi-shitagaki-hozon: ' + pass + ' 緑 / ' + fail + ' 赤');
process.exit(fail ? 1 : 0);
