/* clip-os-write.mjs ･･･ ★Exally で 写すと OS の クリップボードに 実Excel と 同じ 画面の字（＋この 窓の 印）が 書かれるか★
 *  （2026-12-21 KIERU-2b-2x-b1H W・紙 sadame_exally_kieru2b2x_b1H v2 §2 ＋ _b1H_shiken「seat#63 W test plan」）
 *  ★なぜ★ 前は 写しても OS に 何も 書かなかった＝Excel・LINE・メールには 前の 古い 字が 貼られ、別の Exally の 窓も 古い 字を 黙って 貼った
 *  ★真値★ 実Excel 16 の COM（A1 1234.4 #,##0"円"・B1 '007・A2 =A1*2・B2 46377 yyyy/m/d → '1,234円\t007\r\n2468.8\t2026/12/21\r\n'）
 *  ★chromium★（同じ 箱の 2つの ページ・クリップボードの 許し）本物の Ctrl+C／X／V で：
 *    W8 A の 写し＝COM の 字・B（写し 無し）の Ctrl+V は 0 書き＋別の 窓の 文／同じ 窓の Ctrl+V は 中の 貼り
 *    W1b 標準の 負の 数・結合の 子／W2 Ctrl+X は 1回だけ 書く・印 v1;c／W3 欄・頁の 字を 選んだ C・X は ブラウザ（板は 触らない）
 *    W4 字を 作れない＝前の 字の まま／W4b 書けない＝writeText に 落とさない（0回）／W5 AI の 答えの［コピー］は 印なし＝B へ 字で 貼れる
 *  ★webkit★ 同じ 窓の 写し・切り取り・貼りの 結果が 今まで 通り・落ちない（PW の WebKit は copy の 中身を 渡さない）
 *  ★向き先★ 倉庫に 触らない（外への 通信は 全部 止める・ログインの 幕を 外すだけ）
 *  ★--self-test★ 配る book.html を 1か所ずつ 壊し、どれも 赤に なるか（chromium）
 *  ★走らせ方★ node tests/clip-os-write.mjs [--self-test] [--chromium]（CI の webkit の 脚が tests/run.js の 名簿から 拾う・手元では 回さない＝規則10）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const 自己 = process.argv.includes('--self-test');
const 種 = process.argv.includes('--chromium') ? 'chromium' : 'webkit';
const BOOK = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');

const 別の窓の文 = 'Exally の 別の 窓（か 開き直す 前）で コピーした 物は ここへは 貼れません。元の 窓で 貼るか、もう一度 コピーして 下さい（何も 書いていません）';
const COMの字 = '1,234円\t007\r\n2468.8\t2026/12/21\r\n';

const 壊す = [
  ['S1 印を 書かない', [["cd.setData('application/x-exally-clip', 物.印); ", '']]],
  ['S2 書けない 時 writeText に 落とす', [["try { document.execCommand('copy'); } catch(_e){} finally", "try { document.execCommand('copy'); } catch(_e){ try { navigator.clipboard.writeText(字); } catch(_e3){} } finally"]]],
  ['S3 C の 欄の 返りを 外す', [['      if(_欄で選んでいるか()) return;   /* ★KIERU-2b-2x-b1H★ 欄の', '      /* ★KIERU-2b-2x-b1H★ 欄の']]],
  ['S4 切り取りが 2回 書く', [['var 字=ctxCopy({書かない:1});', 'var 字=ctxCopy();']]],
  ['S5 X の 頁の 選びの 返りを 外す', [["      if(window.getSelection && window.getSelection().toString()) return;   /* ★KIERU-2b-2x-b1H★ C と 同じ", '      /* C と 同じ']]],
  ['S6 標準の 負の 数の 決まりを 外す', [["    if(標準 && isFinite(n) && n<0) s='-'+fmtForDisplay(-n, '');\n    else s=", '    s=']]],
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

let 落ちた = 0;
async function 開く(ctx, 配信) {
  const page = await ctx.newPage({ viewport: { width: 1280, height: 900 } });
  page.on('pageerror', (e) => { 落ちた++; console.log('      [落ちた] ' + String(e.message).slice(0, 200)); });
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
  const 無い = await page.evaluate(() => ['ctxCopy', 'ctxCut', 'ctxPaste', 'setCell', '字で写す', 'すべて再計算', 'getCell', 'sel', 'notify', 'copyText', 'OSへ書く', '_ensureXlsx']
    .filter((n) => typeof window[n] !== 'function')
    .concat(document.getElementById('cell-input') ? [] : ['#cell-input']).concat(window.ClipText ? [] : ['ClipText']));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  return page;
}

/* 板を 空に して 置く（物＝'COM'・'負'・'結合'・'空'） */
function 置く(page, 物) {
  return page.evaluate(async (物) => {
    /* eslint-disable no-undef */
    const 板 = sheets[activeSheet];
    板.data = {}; copyBuffer = null; editingCell = null; window.__知らせ = [];
    if (物 === 'COM') {
      /* 開いた .xlsx の 形（書式は 実Excel の 台 SSF で 出る）。新しい 本は #,##0"円" を 知らず 画面も 1234.4＝写しも 画面と 同じ（別の 件） */
      if (!window.__開いた) { await _ensureXlsx(); window.__開いた = BookOpen.isOpened; BookOpen.isOpened = () => true; }
      板.data['0,0'] = { v: 1234.4, numFmt: '#,##0"円"' };
      字で写す(0, 1, '007');
      板.data['1,1'] = { v: 46377, numFmt: 'yyyy/m/d' };
      setCell(1, 0, '=A1*2');
    } else if (物 === '負') {
      setCell(0, 0, String(-1 / 3)); setCell(0, 1, '-12345678901234');
    } else if (物 === '結合') {
      板.data['0,0'] = { v: 'm' }; 板.data['0,1'] = { v: 'x', merged: { r: 0, c: 0 } };
    }
    すべて再計算(); render();
    return true;
  }, 物);
}
async function 選んで押す(page, r1, c1, r2, c2, 鍵) {
  await page.bringToFront();
  await page.evaluate(({ r1, c1, r2, c2 }) => { sel(r1, c1, r2, c2); render(); document.getElementById('cell-input').focus(); }, { r1, c1, r2, c2 });
  await page.keyboard.press(鍵);
  await page.waitForTimeout(150);
}
const 読む = async (page) => { await page.bringToFront(); return page.evaluate(() => navigator.clipboard.readText()); };
const 書く = async (page, s) => { await page.bringToFront(); return page.evaluate((s) => navigator.clipboard.writeText(s), s); };
const 板の字 = (page) => page.evaluate(() => JSON.stringify(sheets[activeSheet].data));
const 値 = (page, r, c) => page.evaluate(({ r, c }) => String((getCell(r, c) || {}).v ?? ''), { r, c });

async function chromium回し(browser, 配信, 見る) {
  const ctx = await browser.newContext();
  await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: 配信.url });
  const A = await 開く(ctx, 配信), B = await 開く(ctx, 配信);
  /* 写した 回数と 印を 数える（泡の 段＝うちの 捕まえる 段の 後） */
  await A.evaluate(() => {
    window.__写し = [];
    window.addEventListener('copy', (e) => { let m = ''; try { m = e.clipboardData.getData('application/x-exally-clip'); } catch (_e) {} window.__写し.push(m); });
  });

  /* W8 本物の Ctrl+C＝COM の 字 */
  await 置く(A, 'COM');
  await 書く(A, '前の字');
  await 選んで押す(A, 0, 0, 1, 1, 'Control+C');
  { const t = await 読む(A); 見る('W8 A1:B2 の Ctrl+C＝実Excel の 字', t === COMの字, t); }
  /* W8 B（写し 無し）の Ctrl+V＝0 書き＋別の 窓の 文 */
  await 置く(B, '空');
  { const 前 = await 板の字(B);
    await 選んで押す(B, 0, 0, 0, 0, 'Control+V');
    const r = await B.evaluate(() => ({ 知らせ: window.__知らせ.slice(), 戻し: undoStack.length }));
    const 後 = await 板の字(B);
    見る('W8 B の Ctrl+V は 書かずに 別の 窓の 文', 後 === 前 && r.知らせ.length === 1 && r.知らせ[0] === 別の窓の文, { 後, r }); }
  /* 同じ 窓の Ctrl+V＝中の 貼り（C1 へ・D1 は 007） */
  { await 選んで押す(A, 0, 2, 0, 2, 'Control+V');
    const d1 = await 値(A, 0, 3);
    見る('W8 同じ 窓の Ctrl+V は 中の 貼り（D1＝007）', d1 === '007', d1); }

  /* W1b 標準の 負の 数・結合の 子 */
  await 置く(A, '負');
  await 選んで押す(A, 0, 0, 0, 1, 'Control+C');
  { const t = await 読む(A); 見る('W1b 標準の 負の 数＝-0.333333333・-1.23457E+13', t === '-0.333333333\t-1.23457E+13\r\n', t); }
  await 置く(A, '結合');
  await 選んで押す(A, 0, 0, 0, 1, 'Control+C');
  { const t = await 読む(A); 見る('W1b 結合の 子は 空', t === 'm\t\r\n', t); }

  /* W2 Ctrl+X＝1回だけ 書く・印 v1;c */
  await 置く(A, 'COM');
  await A.evaluate(() => { window.__写し = []; });
  await 選んで押す(A, 0, 0, 0, 0, 'Control+X');
  { const w = await A.evaluate(() => window.__写し.slice());
    見る('W2 Ctrl+X は 1回 書く・印 v1;c;窓番', w.length === 1 && /^v1;c;[0-9a-f]{8}$/.test(w[0]), w); }
  { await A.evaluate(() => { window.__写し = []; });
    await 選んで押す(A, 0, 0, 0, 0, 'Control+C');
    const w = await A.evaluate(() => window.__写し.slice());
    見る('W2 Ctrl+C は 1回 書く・印 v1;-;窓番', w.length === 1 && /^v1;-;[0-9a-f]{8}$/.test(w[0]), w); }

  /* W3 欄の 字を 選んだ C・X は ブラウザ（getSelection が 空＝Firefox の 形） */
  await 置く(A, 'COM');
  await 書く(A, '前の字');
  { await A.bringToFront();
    await A.evaluate(() => {
      window.__元の選び = window.getSelection;
      window.getSelection = function () { return { toString: () => '', isCollapsed: true, rangeCount: 0 }; };
      const i = document.createElement('input'); i.id = '__欄'; i.value = 'abc'; document.body.appendChild(i);
      i.focus(); i.setSelectionRange(0, 2);
    });
    await A.keyboard.press('Control+C'); await A.waitForTimeout(150);
    const t = await 読む(A); const cb = await A.evaluate(() => copyBuffer === null);
    見る('W3 欄で 選んだ Ctrl+C は ブラウザ（ab・写し 無し）', t === 'ab' && cb, { t, cb }); }
  { await A.bringToFront();
    await A.evaluate(() => { const i = document.getElementById('__欄'); i.focus(); i.setSelectionRange(0, 2); });
    await A.keyboard.press('Control+X'); await A.waitForTimeout(150);
    const r = await A.evaluate(() => ({ cb: copyBuffer === null, v: document.getElementById('__欄').value }));
    見る('W3 欄で 選んだ Ctrl+X は ブラウザ（欄は c・写し 無し）', r.cb && r.v === 'c', r); }
  /* W3 頁の 字を 選んだ Ctrl+X は 板を 切り取らない */
  { await A.bringToFront();
    await A.evaluate(() => {
      window.getSelection = window.__元の選び;
      document.getElementById('__欄').remove();
      const d = document.createElement('div'); d.id = '__字'; d.textContent = '頁の字'; d.style.userSelect = 'text'; document.body.appendChild(d);   /* 本体は user-select:none＝選べる 所（AI の 答え 等）と 同じ 形 */
      if (document.activeElement) document.activeElement.blur();   /* 頁の 字を 指で 選んだ 形（欄から 外れる） */
      const g = window.getSelection(); g.removeAllRanges(); const rg = document.createRange(); rg.selectNodeContents(d); g.addRange(rg);
    });
    await A.keyboard.press('Control+X'); await A.waitForTimeout(150);
    const cb = await A.evaluate(() => { const x = copyBuffer === null; window.getSelection().removeAllRanges(); document.getElementById('__字').remove(); return x; });
    見る('W3 頁の 字を 選んだ Ctrl+X は 板を 切り取らない', cb, cb); }

  /* W4 字を 作れない＝前の 字の まま（中の 写しは 今まで 通り） */
  await 置く(A, 'COM');
  await 書く(A, '前の字');
  { await A.evaluate(() => { window.__元の作る = ClipText.作る; ClipText.作る = () => { throw new Error('わざと'); }; });
    await 選んで押す(A, 0, 0, 0, 0, 'Control+C');
    const t = await 読む(A); const cb = await A.evaluate(() => { ClipText.作る = window.__元の作る; return copyBuffer !== null; });
    見る('W4 字を 作れない 時は 前の 字の まま・中の 写しは 在る', t === '前の字' && cb, { t, cb }); }
  /* W4b 書けない（execCommand が 投げる）＝writeText に 落とさない */
  { await A.evaluate(() => {
      window.__元のexec = document.execCommand; window.__元のwt = navigator.clipboard.writeText;
      window.__wt = 0;
      document.execCommand = function () { throw new Error('わざと'); };
      navigator.clipboard.writeText = function () { window.__wt++; return Promise.resolve(); };
    });
    await 選んで押す(A, 0, 0, 0, 0, 'Control+C');
    const n = await A.evaluate(() => { const n = window.__wt; document.execCommand = window.__元のexec; navigator.clipboard.writeText = window.__元のwt; return n; });
    見る('W4b 書けない 時 writeText に 落とさない（0回）', n === 0, n); }

  /* W5 AI の 答えの［コピー］（copyText）＝印なし＝B へ 字で 貼れる */
  { await A.bringToFront();
    await A.evaluate(async () => { const b = document.createElement('button'); b.textContent = 'コピー'; document.body.appendChild(b); copyText(b, 'hello'); await new Promise((x) => setTimeout(x, 300)); b.remove(); });
    await 置く(B, '空');
    await 選んで押す(B, 0, 0, 0, 0, 'Control+V');
    const a1 = await 値(B, 0, 0); const n = await B.evaluate(() => window.__知らせ.length);
    見る('W5 copyText の 字は B に 貼れる（A1＝hello）', a1 === 'hello' && n === 0, { a1, n }); }

  await ctx.close();
}

async function webkit回し(browser, 配信, 見る) {
  const ctx = await browser.newContext();
  const A = await 開く(ctx, 配信);
  await 置く(A, 'COM');
  await 選んで押す(A, 0, 0, 1, 1, 'Control+C');
  await 選んで押す(A, 0, 2, 0, 2, 'Control+V');
  { const r = [await 値(A, 0, 2), await 値(A, 0, 3)];
    見る('WK 写して 貼る（C1＝1234.4・D1＝007）', r[0] === '1234.4' && r[1] === '007', r); }
  await 置く(A, 'COM');
  await 選んで押す(A, 0, 1, 0, 1, 'Control+X');
  await 選んで押す(A, 3, 1, 3, 1, 'Control+V');
  { const r = [await 値(A, 0, 1), await 値(A, 3, 1)];
    見る('WK 切り取って 貼る（B1 空・B4＝007）', r[0] === '' && r[1] === '007', r); }
  await ctx.close();
}

async function 走らせる(browser, 本) {
  const 配信 = await 立てる(本);
  let pass = 0, fail = 0; 落ちた = 0;
  const 見る = (名, ok, 中) => { if (ok) pass++; else { fail++; console.log('    NG ' + 名 + ' ' + JSON.stringify(中)); } };
  try {
    if (種 === 'chromium') await chromium回し(browser, 配信, 見る); else await webkit回し(browser, 配信, 見る);
    見る('落ちない（pageerror 0）', 落ちた === 0, 落ちた);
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

const 数 = 種 === 'chromium' ? 14 : 3;
const bt = await borrow('clip-os-write', 種);
const browser = await launch('clip-os-write', bt, {}, 種);
let 終 = 0;
try {
  if (!自己) {
    console.log('[clip-os-write ' + 種 + '] ★写すと OS に 実Excel と 同じ 字＋印・1回だけ・欄は ブラウザ・書けない 時は 何も 書かない★');
    const { pass, fail } = await 走らせる(browser, BOOK);
    console.log('\nclip-os-write: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail || pass !== 数 ? 1 : 0;
  } else {
    if (種 !== 'chromium') { console.log('[clip-os-write --self-test] chromium だけ（--chromium を 付ける）'); process.exit(2); }
    console.log('[clip-os-write --self-test ' + 種 + '] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, 換え] of 壊す) {
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, 換える(BOOK, 換え, 名));
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nclip-os-write --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally {
  await browser.close().catch(() => {});
}
process.exit(終);
