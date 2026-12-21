/* rels-order-webkit.mjs ･･･ ★openpyxl の 本（rels の Target が Id より 先）を 開くと 飾り・隠れ行・表の 式が 画面に 出て、直して 書き出せる★（2026-12-22 RELS-ORDER・紙 sadame_exally_rels_order_v2）
 *  ★材料★ tests/fixtures/rels-order/（openpyxl 3.1.5 が 書いた 本・mk.py）
 *  ★見る 物★ 本物の book.html を WebKit で：
 *    ①op3-kazari：B1 の 塗りが 画面の 点で 黄（実Excel＝65535）
 *    ②op3-zero-height：行の 番号 3・4・9・13・14 と 列 B が 描かれず、1・5・6 と A・C は 描かれる（実Excel＝隠れた 行 3・4・9・13から 下・B列）
 *    ③op3-hyou：E2（=SUM(Uri[kin])）に 6 ⇒ 本物の 鍵で B3 に 10 ⇒ 15 ⇒ 書き出した 本の B3 は 10・E2 の <v> は 15
 *  ★向き先★ 倉庫に 触らない
 *  ★--self-test★ 1か所ずつ 壊して どれも 赤か（窓・描く 所では なく 直した 2か所）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs'; import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const ZipSurgeon = require_(path.join(ROOT, 'lib/zip-surgeon.js'));
const 自己 = process.argv.includes('--self-test');
const 材 = (n) => path.join(ROOT, 'tests/fixtures/rels-order', n + '.xlsx');
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-ro-'));

const 壊す = [
  ['板の 道を Id が 先の 札だけ 読む（前の 形）', 'lib/xlsx-edit.js', 'if (a && b && a[1] === id) return b[1];', 'if (a && b && a.index < b.index && a[1] === id) return b[1];'],
  ['表の 板の 道を Id が 先の 札だけ 読む（前の 形）', 'lib/table-refs.js', 'if (a && b && !Object.prototype.hasOwnProperty.call(relTarget, a[1]))', 'if (a && b && a.index < b.index && !Object.prototype.hasOwnProperty.call(relTarget, a[1]))'],
];

function 立てる(換え) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8', '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const u = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (換え[u] !== undefined) { r.setHeader('content-type', 型[path.extname(u).toLowerCase()]); return r.end(換え[u]); }
    const f = path.join(ROOT, u);
    if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({ url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close() })));
}
async function マス(bytes, a) {
  const t = await ZipSurgeon.read(new Uint8Array(bytes)).text('xl/worksheets/sheet1.xml');
  return (t.match(new RegExp('<c r="' + a + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')) || [''])[0];
}
async function 走らせる(browser, 換え, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => { if (ok) { pass++; if (!名) console.log('  ok   ' + n); } else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); } };
  const 配信 = await 立てる(換え);
  const 開く = async (道) => {
    const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
    page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
    await page.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
    await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
    await page.evaluate(() => { document.body.classList.remove('exally-locked'); const ov = document.getElementById('loginOv'); if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; } });
    await page.setInputFiles('#bookFileInput', 道);
    await page.waitForFunction(() => window.BookOpen && BookOpen.isOpened && BookOpen.isOpened() && (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
    await page.waitForTimeout(600);
    const 無い = await page.evaluate(() => ['saveOpenedBook', 'updateBar', 'render', '_renderPass', 'colX', 'rowY', 'cW', 'rH', 'xToC', 'yToR'].filter((n) => typeof window[n] !== 'function'));
    if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
    await page.evaluate(() => BookOpen.c0i守りを待つ());
    return page;
  };
  const 打つ = async (page, r, c, 字) => {
    await page.evaluate(([r, c]) => { selR1 = selR2 = r; selC1 = selC2 = c; updateBar(); render(); }, [r, c]);
    await page.focus('#cell-input');
    await page.evaluate(() => { document.getElementById('cell-input').value = ''; });
    await page.keyboard.type(字); await page.keyboard.press('Enter'); await page.waitForTimeout(250);
  };
  /* 窓か ファイルか 断りの 帯の 早い 方まで 待つ */
  const 書き出す = async (page) => {
    await page.evaluate(() => { const t = document.getElementById('toast'); if (t) t.textContent = ''; });
    const 落 = page.waitForEvent('download', { timeout: 60000 }).catch(() => null);
    await page.evaluate(() => { window.saveOpenedBook(); });
    const 何 = await Promise.race([落.then((d) => (d ? 'ファイル' : '無し')),
      page.waitForFunction(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); }, null, { timeout: 60000 }).then(() => '窓', () => '無し'),
      page.waitForFunction(() => { const t = document.getElementById('toast'); return !!t && /書き出しませんでした/.test(t.textContent || ''); }, null, { timeout: 60000 }).then(() => '断り', () => '無し')]);
    const 窓 = 何 === '窓' ? await page.evaluate(() => String(document.getElementById('diffOverlay').textContent || '')) : '';
    let 本 = null;
    if (何 === '窓') { await page.click('#diffGo'); }
    if (何 === '窓' || 何 === 'ファイル') { const d = await 落; if (d) { const 道 = path.join(落とし先, 'o' + Date.now() + '.xlsx'); await d.saveAs(道); 本 = fs.readFileSync(道); } await page.waitForTimeout(600); }
    const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '') : ''; });
    return { 何, 窓, 本, 帯 };
  };
  /* 描かれた 字＝行の 番号・列の 字・マスごと（render() の fillText を 覗く） */
  const 描いた字 = (page) => page.evaluate(() => {
    const 出 = { 行: [], 列: [], マス: {} }, 型 = CanvasRenderingContext2D.prototype, 元 = 型.fillText;
    selR1 = selR2 = 6; selC1 = selC2 = 6; scrollLeft = 0; scrollTop = 0;
    型.fillText = function (t, x, y) {
      if (this.canvas === ctx.canvas) {
        const m = this.getTransform(), d = m.a || 1, X = (m.a * x + m.e) / d, Y = (m.d * y + m.f) / d;
        if (Y < HDR_H) 出.列.push(String(t)); else if (X < HDR_W) 出.行.push(String(t));
        else { const k = yToR(Y) + ',' + xToC(X); 出.マス[k] = (出.マス[k] || '') + String(t); }
      }
      return 元.apply(this, arguments);
    };
    try { _renderPass(); } finally { 型.fillText = 元; }
    return 出;
  });
  try {
    let page = await 開く(材('op3-kazari'));
    try {
      const 色 = await page.evaluate(() => {
        selR1 = selR2 = 6; selC1 = selC2 = 6; _renderPass();
        const 倍 = ctx.canvas.width / (ctx.canvas.clientWidth || ctx.canvas.width);
        return Array.from(ctx.getImageData(Math.round((colX(1) + 5) * 倍), Math.round((rowY(0) + 5) * 倍), 1, 1).data).slice(0, 3);
      });
      T('① B1 の 塗りが 黄', String(色) === '255,255,0', 色);
    } finally { await page.close().catch(() => {}); }

    page = await 開く(材('op3-zero-height'));
    try {
      const 字 = await 描いた字(page);
      T('② 行 3・4・9・13・14 の 番号が 無く 1・5・6 は 在る', ['1', '5', '6'].every((x) => 字.行.includes(x)) && !['3', '4', '9', '13', '14'].some((x) => 字.行.includes(x)), 字.行.join(' '));
      T('② 列 B が 無く A・C は 在る', 字.列.includes('A') && 字.列.includes('C') && !字.列.includes('B'), 字.列.join(' '));
    } finally { await page.close().catch(() => {}); }

    page = await 開く(材('op3-hyou'));
    try {
      const 待つ = (v) => page.waitForFunction((v) => { const o = sheets[0].data['1,4']; return !!o && String(o.d) === v; }, v, { timeout: 15000 }).catch(() => {});
      await 待つ('6');
      const 前 = await 描いた字(page);
      T('③ 開くと E2 に 6', 前.マス['1,4'] === '6', JSON.stringify(前.マス));
      await 打つ(page, 2, 1, '10'); await 待つ('15');
      const 後 = await 描いた字(page);
      T('③ B3 に 10 で E2 に 15', 後.マス['1,4'] === '15', JSON.stringify(後.マス));
      const r = await 書き出す(page);
      T('③ 出た 本の B3 は 10', !!r.本 && /<v>10<\/v>/.test(await マス(r.本, 'B3')), r.何 + ' ' + r.帯);
      T('③ 出た 本の E2 は 式の まま <v>15</v>', !!r.本 && /<f>SUM\(Uri\[kin\]\)<\/f><v>15<\/v>/.test(await マス(r.本, 'E2')), r.本 ? await マス(r.本, 'E2') : r.何);
    } finally { await page.close().catch(() => {}); }
  } finally { 配信.閉じる(); }
  return { pass, fail };
}

const wk = await borrow('rels-order', 'webkit');
const browser = await launch('rels-order', wk, {}, 'webkit');
let 終 = 0;
try {
  if (!自己) {
    console.log('[rels-order-webkit] ★openpyxl の 本の 飾り・隠れ行・表の 式が 画面に 出て 書き出せる★');
    const { pass, fail } = await 走らせる(browser, {}, '');
    console.log('\nrels-order-webkit: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail || pass !== 7 ? 1 : 0;
  } else {
    console.log('[rels-order-webkit --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, ファイル, a, b] of 壊す) {
      const 本 = fs.readFileSync(path.join(ROOT, ファイル), 'utf8').split('\r\n').join('\n');
      if (本.split(a).length !== 2) { console.log('  ★★測れません★★ 壊す 所が 無い／2つ 在る：' + 名); process.exit(8); }
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, { [ファイル]: 本.split(a).join(b) }, 名);
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nrels-order-webkit --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally { await browser.close().catch(() => {}); fs.rmSync(落とし先, { recursive: true, force: true }); }
process.exit(終);
