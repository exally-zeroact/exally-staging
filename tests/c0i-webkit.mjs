/* c0i-webkit.mjs ･･･ ★開いた .xlsx の ファイルに 式の 無かった 所に 打った 式が <f> で 書かれ、開き直すと 式で 戻るか★（2026-12-22 c0i・紙 sadame_exally_c0i_c_v12 T3）
 *  ★材料★ tests/fixtures/c0i/t3.xlsx（実Excel が 作った・作り直し＝tests/fixtures/c0i/mk-t3.ps1）
 *    Sheet1 A1:A3=1,2,3 B1:B3=4,5,6 C1 =SUM(A1:A3)（ファイルの 式） D1='x' ／ S2 A1=7
 *  ★見る 物★ 本物の book.html を WebKit で・本物の 鍵で マスの 入れ物に 打つ：
 *    E1 =SUM(A1:A3)（空）・D1 =A1*2（値の 上）・E2 =S2!A1+1 ⇒ <f> で 書く
 *    E3 =XLOOKUP(2,A1:A3,B1:B3)・E4 =SUM(A1:A2*B1:B2) ⇒ 書かない（W の 外・範囲が 演算子の 下）＝窓の ①の5 に 2個・ファイルは 答え
 *    打った 後に 全部 計算し直し＋シートを 行き来（t7-2）⇒ 窓 ⇒ 書き出す ⇒ 知らせ「5 個は 式のまま」・「1個の 式は 書けませんでした」
 *    c0i-2：開いて すぐ 書き出す（守り表を 待たない）＝空の 答えの 式も 書ける／書けない 式だけ＝窓 無し・元の バイト
 *    ⇒ 借り物（SheetJS）で f と 値 ⇒ C1 の <c> は 1バイトも 変わらない ⇒ 画面で 開き直すと 式で 戻る
 *  ★向き先★ 倉庫に 触らない
 *  ★--self-test★ 書き手・帯・知らせを 1か所ずつ 壊し（5本）どれも 赤か
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs'; import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require_(path.join(ROOT, 'lib/zip-surgeon.js'));
const 自己 = process.argv.includes('--self-test');
const 材料 = path.join(ROOT, 'tests/fixtures/c0i/t3.xlsx');
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-c0i-'));

/* ★打つ 物★（列 E＝4・D＝3） */
const 打つ = [
  { 番地: 'E1', r: 0, c: 4, 字: '=SUM(A1:A3)', 書く: true, v: 6, f: 'SUM(A1:A3)' },
  { 番地: 'D1', r: 0, c: 3, 字: '=A1*2', 書く: true, v: 2, f: 'A1*2' },
  { 番地: 'E2', r: 1, c: 4, 字: '=S2!A1+1', 書く: true, v: 8, f: "'S2'!A1+1" }   /* 書き手は シート名を 引用符で 書く（Excel も 同じに 読む） */,
  { 番地: 'E3', r: 2, c: 4, 字: '=XLOOKUP(2,A1:A3,B1:B3)', 書く: false, v: 5 },
  { 番地: 'E4', r: 3, c: 4, 字: '=SUM(A1:A2*B1:B2)', 書く: false, v: 14 },
  /* ★c0i-2★ 答えが 空・誤り ⇒ <f>／読み込まない 名前の 式を 値の 上に ⇒ ファイルの 6 が 残り 数えて 言う */
  { 番地: 'E5', r: 4, c: 4, 字: '=""', 書く: true, xml: '<c r="E5" t="str"><f>&quot;&quot;</f><v></v></c>', f: '""' },
  { 番地: 'E6', r: 5, c: 4, 字: '=1/0', 書く: true, xml: '<c r="E6" t="e"><f>1/0</f><v>#DIV/0!</v></c>', f: '1/0' },
  { 番地: 'B3', r: 2, c: 1, 字: '=IFERROR(A1*TaxRate,"")', 書く: false, 書けない: true, v: 6 },
];
const 書く数 = 打つ.filter((x) => x.書く).length;

const 壊す = [
  ['印を 見ない（書き手が 式を 書かない）', 'js/book-open.js', [["if (!opened.c0i守り || !root.XlsxEdit || root.XlsxEdit.c0i !== 2) return null;", 'return null;']]],
  ['帯が 書く 式も 数える', 'lib/hairanai.js', [["if (typeof 変わったマス.c0iで書くか === 'function' && 変わったマス.c0iで書くか(s5, k)) return;", '']]],
  ['c0i-2 書ける 物も 落とす（今日の 穴）', 'js/book-open.js', [['if (落ちる新式を書けるか(sh, k)) out[k] = 答え;', 'if (false) out[k] = 答え;']]],
  ['c0i-2 書けない 式を 言わない', 'js/book-open.js', [['else if (集め) (集め.書けない新式', 'else if (false) (集め.書けない新式']]],
  ['知らせに 書いた 数を 出さない', 'js/book-open.js', [["if (式書数) 句.push(式書数 + ' 個は 式のまま 書きました');", '']]],
];

function 立てる(root, 換え) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const u = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (換え[u] !== undefined) { r.setHeader('content-type', 型[path.extname(u).toLowerCase()]); return r.end(換え[u]); }
    const f = path.join(root, u);
    if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end('no'); }
    r.setHeader('content-type', 型[path.extname(f).toLowerCase()] || 'application/octet-stream');
    fs.createReadStream(f).pipe(r);
  });
  return new Promise((x) => s.listen(0, '127.0.0.1', () => x({
    url: 'http://127.0.0.1:' + s.address().port, 閉じる: () => s.close(),
  })));
}

async function 開く(page, 配信, 本の道, すぐ) {
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
  });
  await page.setInputFiles('#bookFileInput', 本の道);
  await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && Object.keys(s.data).length > 0), null, { timeout: 120000 });
  if (すぐ) return;
  await page.waitForTimeout(600);
  const 無い = await page.evaluate(() => ['setCell', 'saveOpenedBook', 'updateBar', 'render', 'すべて再計算'].filter((n) => typeof window[n] !== 'function')
    .concat(window.BookOpen && typeof window.BookOpen.c0i守りを待つ === 'function' ? [] : ['BookOpen.c0i守りを待つ']));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  const 名 = await page.evaluate(() => sheets.map((s) => s.name));
  if (名.join('|') !== 'Sheet1|S2') { console.log('  ★★材料の シート名が 違う★★ ' + JSON.stringify(名)); process.exit(8); }
  await page.evaluate(() => BookOpen.c0i守りを待つ());
  await page.evaluate(() => { activeSheet = 0; render(); });
}

const 画面の物 = (page, r, c) => page.evaluate(([r, c]) => { const o = sheets[0].data[r + ',' + c]; return o ? { v: o.v, f: o.f, d: o.d } : null; }, [r, c]);
async function C1の字(bytes, 番地 = 'C1') {
  const z = ZipSurgeon.read(new Uint8Array(bytes));
  const t = await z.text('xl/worksheets/sheet1.xml');
  return (t.match(new RegExp('<c r="' + 番地 + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')) || [''])[0];
}

/* ★本物の 鍵で 打つ★（値の 上は 入れ物を 空けてから） */
async function 鍵で打つ(page, 一) {
  await page.evaluate(([r, c]) => { selR1 = selR2 = r; selC1 = selC2 = c; updateBar(); render(); }, [一.r, 一.c]);
  await page.focus('#cell-input');
  await page.evaluate(() => { const i = document.getElementById('cell-input'); i.value = ''; });
  await page.keyboard.type(一.字);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(250);
}
const 窓が在る = () => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); };

async function 走らせる(browser, 換え, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? '\n       ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(ROOT, 換え);
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
  await page.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
  try {
    await 開く(page, 配信, 材料);
    for (const 一 of 打つ) await 鍵で打つ(page, 一);
    /* ★計算し直し＋シートを 行き来★（式の控え が 取り直されても ファイルの式 は 変わらない＝t7-2） */
    await page.evaluate(() => { すべて再計算(); activeSheet = 1; render(); });
    await page.waitForTimeout(300);
    await page.evaluate(() => { activeSheet = 0; render(); すべて再計算(); });
    await page.waitForTimeout(600);
    for (const 一 of 打つ) {
      const o = await 画面の物(page, 一.r, 一.c);
      T('画面 ' + 一.番地 + ' ＝ 式 ' + 一.字, !!o && o.f === 一.字, JSON.stringify(o));
    }

    /* ★窓★ ①の5 は 書かない 2個 だけ */
    const 落とし物 = page.waitForEvent('download', { timeout: 120000 }).catch(() => null);
    await page.evaluate(() => { window.saveOpenedBook(); });
    await page.waitForFunction(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); }, null, { timeout: 60000 }).catch(() => {});
    const 窓 = await page.evaluate(() => { const o = document.getElementById('diffOverlay'); return o ? String(o.textContent || '') : ''; });
    const 行 = (窓.match(/式（答えの 値で 入ります[^）]*） (\d+)個（([^）]*)）/) || []);
    T('窓 ①の5 ＝ 2個（Sheet1!E3／Sheet1!E4）', 行[1] === '2' && 行[2] === 'Sheet1!E3／Sheet1!E4', JSON.stringify(行[0] || 窓.slice(0, 300)));
    const 行7 = (窓.match(/式（書けません・ファイルは 前の 値か 空きの まま） (\d+)個（([^）]*)）/) || []);
    T('窓 ①の7 ＝ 1個（Sheet1!B3）', 行7[1] === '1' && 行7[2] === 'Sheet1!B3', JSON.stringify(行7[0] || 窓.slice(0, 300)));
    if (await page.evaluate(() => { const go = document.getElementById('diffGo'); return !!(go && go.offsetWidth > 0); })) await page.click('#diffGo');
    const dl = await 落とし物;
    await page.waitForTimeout(800);
    const 帯 = await page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
    T('書き出せる', !!dl, '帯 ' + JSON.stringify(帯.slice(0, 200)));
    if (!dl) return { pass, fail };
    T('知らせ「' + 書く数 + ' 個は 式のまま 書きました」', 帯.includes(書く数 + ' 個は 式のまま 書きました'), JSON.stringify(帯.slice(0, 300)));
    T('知らせ「1個の 式は 書けませんでした」', 帯.includes('1個の 式は 書けませんでした（ファイルは 前の 値か 空きの まま）'), JSON.stringify(帯.slice(0, 400)));
    const 出た = path.join(落とし先, '出-' + (名 ? 名.slice(0, 4) : 'main') + '-' + Date.now() + '.xlsx');
    await dl.saveAs(出た);

    /* ★借り物で 読む★ */
    const 出 = fs.readFileSync(出た);
    const wb = XLSX.read(出, { type: 'buffer', cellFormula: true });
    const ws = wb.Sheets.Sheet1;
    for (const 一 of 打つ.filter((x) => x.xml)) {
      const x = await C1の字(出, 一.番地);
      T('出た 本 ' + 一.番地 + ' の 字', x === 一.xml, x);
    }
    for (const 一 of 打つ.filter((x) => !x.xml)) {
      const c = ws[一.番地];
      const ok = !!c && c.t === 'n' && c.v === 一.v && (一.書く ? c.f === 一.f : !c.f);
      T('出た 本 ' + 一.番地 + ' ＝ ' + 一.v + (一.書く ? '・式 ' + 一.f : '・式 無し'), ok, JSON.stringify(c ? { t: c.t, v: c.v, f: c.f } : null));
    }
    const 前C1 = await C1の字(fs.readFileSync(材料)), 後C1 = await C1の字(出);
    T('ファイルの 式 C1 は 1バイトも 変わらない', !!前C1 && 前C1 === 後C1, JSON.stringify([前C1, 後C1]));

    /* ★画面で 開き直す★ */
    const p2 = await browser.newPage({ viewport: { width: 1280, height: 900 } });
    p2.on('pageerror', (e) => console.log('      [落ちた2] ' + String(e.message).slice(0, 200)));
    await p2.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
    try {
      await 開く(p2, 配信, 出た);
      for (const 一 of 打つ.filter((x) => x.書く)) {
        const o = await 画面の物(p2, 一.r, 一.c);
        T('開き直し ' + 一.番地 + ' ＝ 式 =' + 一.f, !!o && o.f === '=' + 一.f, JSON.stringify(o));
      }
    } finally { await p2.close().catch(() => {}); }

    /* ★c0i-2★ 開いて すぐ 打って 書き出す（守り表を 待たずに 押す）：書ける 1つ／書けない 1つだけ */
    for (const 番 of ['E5', 'B3']) {
      const 一 = 打つ.find((x) => x.番地 === 番);
      const p3 = await browser.newPage({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
      await p3.route('**/*', (rt) => (rt.request().url().startsWith(配信.url) ? rt.continue() : rt.abort()));
      try {
        await 開く(p3, 配信, 材料, true);
        await p3.evaluate(() => { activeSheet = 0; render(); });
        await 鍵で打つ(p3, 一);
        const 落 = p3.waitForEvent('download', { timeout: 60000 }).catch(() => null);
        await p3.evaluate(() => { window.saveOpenedBook(); });
        const 出窓 = await Promise.race([p3.waitForFunction(窓が在る, null, { timeout: 60000 }).then(() => true, () => false), 落.then(() => false)]);
        T('すぐ 書き出す ' + 番 + '：窓は ' + (一.書く ? '出る' : '出ない'), 出窓 === 一.書く, String(出窓));
        if (出窓) await p3.click('#diffGo');
        const d3 = await 落;
        await p3.waitForTimeout(600);
        T('すぐ 書き出す ' + 番 + '：書き出せる', !!d3);
        if (!d3) continue;
        const 道3 = path.join(落とし先, 'すぐ-' + 番 + '-' + Date.now() + '.xlsx');
        await d3.saveAs(道3);
        const 出3 = fs.readFileSync(道3);
        if (一.書く) { const x = await C1の字(出3, 番); T('すぐ 書き出す ' + 番 + '：<f>', x === 一.xml, x); }
        else {
          T('すぐ 書き出す ' + 番 + '：元の バイトの まま', Buffer.compare(出3, fs.readFileSync(材料)) === 0, 出3.length);
          const 帯3 = await p3.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '') : ''; });
          T('すぐ 書き出す ' + 番 + '：言葉', 帯3.includes('変える 値は ありません') && 帯3.includes('1個の 式は 書けませんでした'), JSON.stringify(帯3.slice(0, 300)));
        }
      } finally { await p3.close().catch(() => {}); }
    }
  } finally { await page.close().catch(() => {}); 配信.閉じる(); }
  return { pass, fail };
}

const wk = await borrow('c0i', 'webkit');
const browser = await launch('c0i', wk, {}, 'webkit');
let 終 = 0;
try {
  if (!自己) {
    console.log('[c0i-webkit] ★開いた .xlsx に 打った 式が <f> で 書かれ、開き直すと 式で 戻るか★');
    const { pass, fail } = await 走らせる(browser, {}, '');
    console.log('\nc0i-webkit: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail ? 1 : 0;
  } else {
    console.log('[c0i-webkit --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, ファイル, 換え] of 壊す) {
      let 本 = fs.readFileSync(path.join(ROOT, ファイル), 'utf8');
      for (const [a, b] of 換え) {
        const i = 本.indexOf(a);
        if (i < 0 || 本.indexOf(a, i + 1) >= 0) { console.log('  ★★測れません★★ 壊す 所が 無い／2つ 在る：' + 名 + ' ／ ' + a); process.exit(8); }
        本 = 本.slice(0, i) + b + 本.slice(i + a.length);
      }
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, { [ファイル]: 本 }, 名);
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nc0i-webkit --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally { await browser.close().catch(() => {}); fs.rmSync(落とし先, { recursive: true, force: true }); }
process.exit(終);
