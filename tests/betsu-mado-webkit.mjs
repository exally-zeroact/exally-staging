/* betsu-mado-webkit.mjs ･･･ ★Exally で コピーした 印の 付いた 物を、写しの 無い 窓では 字で 貼らずに 断るか★
 *  （2026-12-21 KIERU-2b-2x-b1H R・紙 sadame_exally_kieru2b2x_b1H v2 ＋ _b1H_shiken）
 *  ★なぜ★ この後の W で コピーが OS へ 画面の字を 書く。別の 窓が それを 字で 貼ると 1,234,567円 が 字の まま（SUM が 拾わない）・式が 値に なる＝黙って 違う 値
 *  ★直し★ 印（application/x-exally-clip）が 在れば：写しが 在る＝ctxPaste（Ctrl+V と 同じ）／無い＝何も 書かずに 断る（自分の 窓番＝切り取りの 文・他＝別の 窓の 文）
 *  ★貼る 試し★ 合成の paste（clipboardData を getData だけの 物で 渡す）を #cell-input に 投げる。印を 運ぶ 所は W の 試験（2つの ページ）で 見る
 *  ★向き先★ 倉庫に 触らない（外への 通信は 全部 止める・ログインの 幕を 外すだけ）
 *  ★--self-test★ 配る book.html を 1か所ずつ 壊し、どれも 赤に なるか
 *  ★走らせ方★ node tests/betsu-mado-webkit.mjs [--self-test] [--chromium]（CI の webkit の 脚が tests/run.js の 名簿から 拾う・手元では 回さない＝規則10）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const 自己 = process.argv.includes('--self-test');
const 種 = process.argv.includes('--chromium') ? 'chromium' : 'webkit';
const BOOK = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');

const 別の窓の文 = 'Exally の 別の 窓（か 開き直す 前）で コピーした 物は ここへは 貼れません。元の 窓で 貼るか、もう一度 コピーして 下さい（何も 書いていません）';
const 切り取りの文 = 'この 切り取りは もう 使えません。もう一度 コピーして 下さい（何も 書いていません）';

const 壊す = [
  ['P1 印を 見ない', [["    if(_印){\n      e.preventDefault();", "    if(false){\n      e.preventDefault();"]]],
  ['P2 写しが 在っても 断る', [["      if(copyBuffer){ ctxPaste(); return; }\n", ""]]],
  ['P3 自分の 窓番を 見ない', [["if(_印.split(';')[2]===_窓番) notify(", "if(false) notify("]]],
];

function 立てる(本) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const u = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (u === 'book.html') { r.setHeader('content-type', 型['.html']); return r.end(本); }
    const f = path.join(ROOT, u);
    if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({
    url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close(),
  })));
}

async function 開く(browser, 配信) {
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
  await page.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
    window.__知らせ = [];
    const o = window.notify;
    window.notify = function (t) { window.__知らせ.push(String(t)); try { return o.apply(this, arguments); } catch (e) {} };
  });
  await page.waitForTimeout(400);
  const 無い = await page.evaluate(() => ['ctxCopy', 'ctxPaste', 'setCell', 'getCell', 'sel', 'notify'].filter((n) => typeof window[n] !== 'function')
    .concat(document.getElementById('cell-input') ? [] : ['#cell-input']));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  return page;
}

/* 1回 貼って、前後の 板・戻しの 数・知らせ・止めたか を 返す（印 null＝印なし・'@自分'＝この 窓の 窓番） */
function 貼る(page, 印, 字, 前に) {
  return page.evaluate(({ 印, 字, 前に }) => {
    /* eslint-disable no-undef */
    sheets[activeSheet].data = {}; copyBuffer = null; editingCell = null; window.__知らせ = [];
    if (前に === '写し') { setCell(0, 0, '7'); sel(0, 0, 0, 0); ctxCopy(); sel(2, 0, 2, 0); }
    else sel(0, 0, 0, 0);
    if (前に === '編集') editingCell = { r: 0, c: 0 };
    const m = 印 === '@自分' ? 'v1;c;' + _窓番 : 印;
    const 前の板 = JSON.stringify(sheets[activeSheet].data), 前の戻し = undoStack.length;
    const ev = new Event('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(ev, 'clipboardData', { value: { getData: (t) => (t === 'application/x-exally-clip' ? (m || '') : (t === 'text/plain' || t === 'text') ? 字 : '') } });
    document.getElementById('cell-input').dispatchEvent(ev);
    const 後 = { 止めた: ev.defaultPrevented, 変わらず: JSON.stringify(sheets[activeSheet].data) === 前の板 && undoStack.length === 前の戻し,
      A1: String((getCell(0, 0) || {}).v ?? ''), B1: String((getCell(0, 1) || {}).v ?? ''), A3: String((getCell(2, 0) || {}).v ?? ''),
      知らせ: window.__知らせ.slice() };
    editingCell = null;
    return 後;
  }, { 印, 字, 前に });
}

async function 走らせる(browser, 本) {
  const 配信 = await 立てる(本);
  let pass = 0, fail = 0;
  const 見る = (名, ok, 中) => { if (ok) pass++; else { fail++; console.log('    NG ' + 名 + ' ' + JSON.stringify(中)); } };
  try {
    const page = await 開く(browser, 配信);
    for (const 印 of ['v1;-;deadbeef', 'v1;c;deadbeef', 'zz']) {
      const r = await 貼る(page, 印, '1\t2', null);
      見る('R1 別の 窓の 印 ' + 印 + ' は 書かずに 断る', r.止めた && r.変わらず && r.知らせ.length === 1 && r.知らせ[0] === 別の窓の文, r);
    }
    { const r = await 貼る(page, null, '1\t2', null);
      見る('R2 印なしは 今まで 通り 1・2', r.止めた && r.A1 === '1' && r.B1 === '2' && r.知らせ.length === 0, r); }
    { const r = await 貼る(page, 'v1;-;deadbeef', '1\t2', '編集');
      見る('R3 編集中は 断らない（編集欄へ）', !r.止めた && r.知らせ.length === 0 && r.A1 === '', r); }
    { const r = await 貼る(page, 'v1;-;deadbeef', 'zzz', '写し');
      見る('R4 写しが 在れば ctxPaste（A3 は 7・zzz は 入らない）', r.止めた && r.A3 === '7' && r.知らせ.length === 0, r); }
    { const r = await 貼る(page, '@自分', '1\t2', null);
      見る('R5 自分の 窓番で 写しが 無い＝切り取りの 文', r.止めた && r.変わらず && r.知らせ.length === 1 && r.知らせ[0] === 切り取りの文, r); }
    await page.close();
  } finally { 配信.閉じる(); }
  return { pass, fail };
}

function 換える(元, 換え, 名) {
  let s = 元;
  for (const [a, b] of 換え) {
    const i = s.indexOf(a);
    if (i < 0 || s.indexOf(a, i + 1) >= 0) { console.log('  ★★測れません★★ 壊す 所が 無い／2つ 在る：' + 名 + ' ／ ' + a); process.exit(8); }
    s = s.slice(0, i) + b + s.slice(i + a.length);
  }
  return s;
}

const bt = await borrow('betsu-mado', 種);
const browser = await launch('betsu-mado', bt, {}, 種);
let 終 = 0;
try {
  if (!自己) {
    console.log('[betsu-mado ' + 種 + '] ★印の 付いた 貼りは 写しが 在れば ctxPaste・無ければ 書かずに 断る★');
    const { pass, fail } = await 走らせる(browser, BOOK);
    console.log('\nbetsu-mado: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail || pass !== 7 ? 1 : 0;
  } else {
    console.log('[betsu-mado --self-test ' + 種 + '] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, 換え] of 壊す) {
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, 換える(BOOK, 換え, 名));
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nbetsu-mado --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally {
  await browser.close().catch(() => {});
}
process.exit(終);
