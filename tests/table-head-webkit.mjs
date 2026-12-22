/* table-head-webkit.mjs ･･･ ★開いた .xlsx の 表の 見出し・集計に 打った 書けない 値を 窓と 帯で 言い、ずれた 表は 書き出さない★（2026-12-22 TABLE-HEAD-A T6・紙 sadame_exally_tablehead_a_v4）
 *  ★材料★ tests/fixtures/c0i/hyou.xlsx（実Excel が 作った・表 A1:C5・見出し name/kin/memo・集計 A5=札 B5=sum C5=無し・E1=1）
 *  ★見る 物★ 本物の book.html を WebKit で・本物の 鍵で 打つ：
 *    ①C1 に name（他の 列の 名）・E1 に 77 ⇒ 窓に「表の 見出し・集計の 行（訳） 1個（Sheet1!C1）」⇒ 書き出す ⇒ 帯「1か所は 表の 見出し」⇒ 出た 本の C1 は 元の バイト・E1 は 77
 *    ②（集計の 式を 外した 写しで。式が 在ると INS-REF-1a が 挿入を 先に 断り、表は ずれない）行を 表の 上に 入れて 書き出す ⇒ 窓は 出ず 帯「行か 列が ずれて います」・ファイルは 出ない ⇒ ↩で 戻す ⇒ 書き出せる
 *    ③表の 部品を 読めない 本で E1 を 直す ⇒ 窓に「表を 読めません」
 *    ⑤見出しの 名に 使える 字の 数（TABLE-HEAD-B2-1）が node と 同じ 7483
 *    ⑥（TABLE-HEAD-B2-2）B1 に kin2 ⇒ 窓に 表の 行は 出ず、出た 本の 列の 名と 集計の 式が kin2
 *  ★向き先★ 倉庫に 触らない
 *  ★--self-test★ 1か所ずつ 壊して どれも 赤か
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs'; import os from 'node:os';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const ZipSurgeon = require_(path.join(ROOT, 'lib/zip-surgeon.js'));
const 自己 = process.argv.includes('--self-test');
const 材料 = path.join(ROOT, 'tests/fixtures/c0i/hyou.xlsx');
const 落とし先 = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-th-'));

const 壊す = [
  ['表の 見出しの 門を 外す', 'js/book-open.js', 'if (!表に書けないか(sh, k, 値)) out[k] = 値;', 'if (true) out[k] = 値;'],
  ['窓で 書けない 数を 言わない', 'lib/hairanai.js', 'if (表数) 中身.push(', 'if (false) 中身.push('],
  ['ずれを 窓の 前にも 保存でも 断らない', 'js/book-open.js', "if (!出.length) return '';\n    return '表（'", "return '';\n    return '表（'"],
  ['集計の 札を 直さない', 'lib/xlsx-edit.js', "if (札 !== null) 属 +=", "if (false) 属 +="],
  ['見出しの 名を 替えない', 'lib/xlsx-edit.js', '&& 改名できる(表)', '&& false'],
  ['読めない 表を 窓で 言わない', 'book.html', "if (表行) 書式行 = 表行 + (書式行 ? '\\n' + 書式行 : '');", ''],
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
async function 読めない本() {
  const z = ZipSurgeon.read(new Uint8Array(fs.readFileSync(材料))), p = 'xl/worksheets/_rels/sheet1.xml.rels', t = await z.text(p);
  if (t.split('tables/table1.xml').length !== 2) { console.log('  ★★測れません★★ 材料の rels'); process.exit(8); }
  z.replaceText(p, t.replace('tables/table1.xml', 'tables/table9.xml'));
  const o = await z.build(), 道 = path.join(落とし先, 'yomenai.xlsx'); fs.writeFileSync(道, Buffer.from(o.bytes || o)); return 道;
}

/* ②の 材料＝B5 の 集計の 式と totalsRowFunction を 外した 写し（値 6 は 残す）＝開いた 式が 無いので 行を 入れられる */
async function 式の無い本() {
  const z = ZipSurgeon.read(new Uint8Array(fs.readFileSync(材料)));
  for (const [p, a] of [['xl/worksheets/sheet1.xml', '<f>SUBTOTAL(109,T1_[kin])</f>'], ['xl/tables/table1.xml', ' totalsRowFunction="sum"']]) {
    const t = await z.text(p);
    if (t.split(a).length !== 2) { console.log('  ★★測れません★★ 材料の ' + p); process.exit(8); }
    z.replaceText(p, t.split(a).join(''));
  }
  const o = await z.build(), 道 = path.join(落とし先, 'shikinashi.xlsx'); fs.writeFileSync(道, Buffer.from(o.bytes || o)); return 道;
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
    const 無い = await page.evaluate(() => ['ctxInsertRow', 'doUndo', 'saveOpenedBook', 'updateBar', 'render'].filter((n) => typeof window[n] !== 'function'));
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
  try {
    const 元 = fs.readFileSync(材料);
    let page = await 開く(材料);
    try {
      await 打つ(page, 0, 2, 'name'); await 打つ(page, 0, 4, '77');
      const r = await 書き出す(page);
      T('① 窓に 表の 見出しの 行 1個（Sheet1!C1）', /表の 見出し・集計の 行（書けません[^）]*） 1個（Sheet1!C1）/.test(r.窓), r.何 + ' ' + r.窓.slice(0, 300));
      T('① 帯に 1か所は 表の 見出し', r.帯.includes('1か所は 表の 見出し・集計の 行なので 書けません'), r.帯);
      T('① 出た 本の C1 は 元の バイト', !!r.本 && await マス(r.本, 'C1') === await マス(元, 'C1') && (await マス(元, 'C1')) !== '', r.本 && await マス(r.本, 'C1'));
      T('① 出た 本の E1 は 77', !!r.本 && /<v>77<\/v>/.test(await マス(r.本, 'E1')), r.本 && await マス(r.本, 'E1'));
    } finally { await page.close().catch(() => {}); }

    page = await 開く(await 式の無い本());
    try {
      await 打つ(page, 0, 4, '77');
      await page.evaluate(() => { selR1 = selR2 = 0; selC1 = selC2 = 4; updateBar(); ctxInsertRow(); });
      await page.waitForTimeout(400);
      T('② 行が 入った（見出しが 2行目へ）', await page.evaluate(() => { const o = sheets[0].data['1,0']; return !!o && o.v === 'name'; }), await page.evaluate(() => '帯：' + String((document.getElementById('toast') || {}).textContent || '')));
      const r = await 書き出す(page);
      T('② 窓も ファイルも 出ず 断る', r.何 === '断り' && !r.本 && /表（Sheet1!A1:C5）の 行か 列が ずれて います/.test(r.帯), r.何 + ' ' + r.帯);
      await page.evaluate(() => { doUndo(); }); await page.waitForTimeout(400);
      const r2 = await 書き出す(page);
      T('② ↩で 戻すと 書き出せる・E1 は 77', !!r2.本 && /<v>77<\/v>/.test(await マス(r2.本, 'E1')), r2.何 + ' ' + r2.帯);
    } finally { await page.close().catch(() => {}); }

    page = await 開く(await 読めない本());
    try {
      await 打つ(page, 0, 4, '77');
      const r = await 書き出す(page);
      T('③ 窓に 表を 読めません', r.何 === '窓' && r.窓.includes('板Sheet1 の 表を 読めません'), r.何 + ' ' + r.窓.slice(0, 300) + r.帯);
    } finally { await page.close().catch(() => {}); }
    /* ④ TABLE-HEAD-B1：集計の 行の 札に 打った 字は 書けて 表の 部品の 札も 変わる */
    page = await 開く(材料);
    try {
      await 打つ(page, 4, 0, 'goukei');
      const r = await 書き出す(page);
      T('④ 集計の 札に 打った 字は 窓でも 帯でも 書けないと 言わない', !!r.本 && !/表の 見出し・集計の 行/.test(r.窓 + r.帯), r.何 + ' ' + r.窓.slice(0, 200) + r.帯);
      const 表 = r.本 ? await ZipSurgeon.read(new Uint8Array(r.本)).text('xl/tables/table1.xml') : '';
      T('④ 出た 本の 表の 札は goukei', /name="name" totalsRowLabel="goukei"\/>/.test(表) && /t="s"/.test(await マス(r.本 || 元, 'A5')) && await マス(r.本 || 元, 'A5') !== await マス(元, 'A5'), 表.slice(-500));
      /* ⑤ TABLE-HEAD-B2-1：見出しの 名に 使える 字の 数が node（実Excel と 比べた 物）と 同じ */
      const 字数 = await page.evaluate(() => { let n = 0; for (let i = 0; i < 65536; i++) { const c = String.fromCharCode(i); if ([c, 'あ' + c, 'ｱ' + c].some((s) => XlsxEdit.列名の鍵(s) !== null)) n++; } return n; });
      T('⑤ 見出しの 名に 使える 字は 7483', 字数 === 7483, 字数);
    } finally { await page.close().catch(() => {}); }
    /* ⑥ TABLE-HEAD-B2-2：見出しに 打った 字は 書けて、列の 名と 式も 替わる */
    page = await 開く(材料);
    try {
      await 打つ(page, 0, 1, 'kin2');
      const r = await 書き出す(page);
      T('⑥ 見出しに 打った 字は 窓でも 帯でも 書けないと 言わない', !!r.本 && !/表の 見出し・集計の 行/.test(r.窓 + r.帯), r.何 + ' ' + r.窓.slice(0, 200) + r.帯);
      const 表 = r.本 ? await ZipSurgeon.read(new Uint8Array(r.本)).text('xl/tables/table1.xml') : '';
      T('⑥ 出た 本の 列の 名と 集計の 式が kin2', /name="kin2" totalsRowFunction="sum"/.test(表) && /<f>SUBTOTAL\(109,T1_\[kin2\]\)<\/f>/.test(await マス(r.本 || 元, 'B5')), await マス(r.本 || 元, 'B5'));
    } finally { await page.close().catch(() => {}); }
  } finally { 配信.閉じる(); }
  return { pass, fail };
}

const wk = await borrow('table-head', 'webkit');
const browser = await launch('table-head', wk, {}, 'webkit');
let 終 = 0;
try {
  if (!自己) {
    console.log('[table-head-webkit] ★表の 見出し・集計に 書けない 値を 言い、ずれた 表は 書き出さない★');
    const { pass, fail } = await 走らせる(browser, {}, '');
    console.log('\ntable-head-webkit: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail || pass !== 13 ? 1 : 0;
  } else {
    console.log('[table-head-webkit --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 壊す.length + '本）');
    let 素通し = 0;
    for (const [名, ファイル, a, b] of 壊す) {
      const 本 = fs.readFileSync(path.join(ROOT, ファイル), 'utf8').split('\r\n').join('\n');
      if (本.split(a).length !== 2) { console.log('  ★★測れません★★ 壊す 所が 無い／2つ 在る：' + 名); process.exit(8); }
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, { [ファイル]: 本.split(a).join(b) }, 名);
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\ntable-head-webkit --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally { await browser.close().catch(() => {}); fs.rmSync(落とし先, { recursive: true, force: true }); }
process.exit(終);
