/* hyou-midashi-ikkatsu-webkit.mjs ･･･ ★一括の口（置換・AIの表・Webの表）で 見出しが 替わっても 列名と 全板の 式が 付いてくる（β2e・本物の WebKit）★ 設計 exally-hyou-dougu/sekkei-2e-3.md
 *  期待値＝実 Excel 16.0 COM（com-midashi-e2-out.txt S1-S12・com-midashi-e3-out.txt T1-T6・e3b T7-T10）
 *  走らせ方 node tests/hyou-midashi-ikkatsu-webkit.mjs */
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

const ws = XLSX.utils.aoa_to_sheet([['a', 'b', 'c', 'd'], [21, 22, 23, ''], [31, 32, 33, ''], [41, 42, 43, '']]);
ws['!ref'] = 'A1:D4';
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, 'あ');
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), 'い');
const 本 = path.join(os.tmpdir(), 'exally-hyou-midashi-ikkatsu.xlsx');
fs.writeFileSync(本, XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' }));

console.log('[一括の口の 見出し] ★置換・AIの表・Webの表で 列名と 式が 付いてくるか（β2e）★');
const wk = await borrow('hyou-midashi-ikkatsu', 'webkit');
const browser = await launch('hyou-midashi-ikkatsu', wk, {}, 'webkit');
const 配信 = await 立てる(ROOT);
const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
page.on('pageerror', (e) => console.log('      [落ちた] ' + String(e.message).slice(0, 200)));
try {
  await page.goto(配信.url + '/book.html', { waitUntil: 'load', timeout: 120000 });
  await page.evaluate(() => {
    document.body.classList.remove('exally-locked');
    const ov = document.getElementById('loginOv');
    if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
  });
  await page.setInputFiles('#bookFileInput', 本);
  await page.waitForFunction(() => {
    const ss = window.sheets || [];
    return ss.length >= 2 && ss.some((s) => s && s.data && Object.keys(s.data).length > 0) && typeof window.setCell === 'function' && typeof window.replaceAll === 'function';
  }, null, { timeout: 120000 });
  await page.waitForTimeout(900);
  await page.evaluate(() => { window.__知らせ = []; const o = window.notify; window.notify = function (t) { window.__知らせ.push(String(t)); try { return o.apply(this, arguments); } catch (e) {} }; });
  const 読む = (i, r, c) => page.evaluate(([i, r, c]) => {
    const v = window.hf.getCellValue({ sheet: window._hfSid(i), row: r, col: c });
    return (v && typeof v === 'object') ? 'ERR:' + (v.value || v.type || JSON.stringify(v)) : String(v);
  }, [i, r, c]);
  const 字 = (i, r, c) => page.evaluate(([i, r, c]) => { const d = window.sheets[i].data[r + ',' + c]; return d ? String(d.f) : ''; }, [i, r, c]);
  const 列名 = () => page.evaluate(() => (window.sheets[0].tables[0].列名 || []).join(','));
  const 見出し = () => page.evaluate(() => [0, 1, 2, 3].map((c) => { const d = window.sheets[0].data['0,' + c]; return d ? String(d.f) : ''; }).join(','));
  const 知らせ = () => page.evaluate(() => window.__知らせ.join(' / '));
  const 様子 = async () => [await 列名(), await 見出し(), await 字(0, 0, 4), await 字(0, 1, 3), await 字(1, 0, 0), await 読む(0, 0, 4), await 読む(1, 0, 0), await 知らせ()].join(' | ');
  /* 板0 に 表 Hyo（A1:D4・a,b,c,d）・D2 =[@b]*1・E1 =SUM(Hyo[b])／板1 A1 =SUM(Hyo[b])（実測の 板と 同じ） */
  const 置く = async (E1) => {
    await page.evaluate((E1) => {
      window.switchSheet(0);
      const s = window.sheets[0];
      for (const k of Object.keys(s.data)) { const [r, c] = k.split(',').map(Number); if (r > 3 || c > 3) delete s.data[k]; }
      ['a', 'b', 'c', 'd'].forEach((x, c) => window.setCell(0, c, x, true));
      for (let r = 1; r <= 3; r++) for (let c = 0; c <= 2; c++) window.setCell(r, c, (r + 1) * 10 + (c + 1), true);
      s.tables = [{ 名: 'Hyo', r1: 0, c1: 0, r2: 3, c2: 3, 見出し行: true, 列名: ['a', 'b', 'c', 'd'], 集計行: false }];
      window.setCell(1, 3, '=[@b]*1', true);
      window.setCell(0, 4, E1 || '=SUM(Hyo[b])', true);
      window.switchSheet(1);
      window.setCell(0, 0, '=SUM(Hyo[b])', true);
      window.switchSheet(0);
      window._表の式を流し直す();
      window.undoStack.length = 0; window.redoStack.length = 0; window.__知らせ.length = 0;
    }, E1);
    await page.waitForTimeout(400);
  };
  const 置換 = async (what, to, whole) => {
    await page.evaluate(([what, to, whole]) => {
      window.switchSheet(0);
      document.getElementById('findWhat').value = what; document.getElementById('findTo').value = to;
      document.getElementById('findCase').checked = false; document.getElementById('findWhole').checked = !!whole;
      window.replaceAll();
    }, [what, to, whole]);
    await page.waitForTimeout(500);
  };
  const 字の知らせ = () => page.evaluate(() => (document.getElementById('findMsg') || {}).textContent || '');
  const 戻す = async () => { await page.evaluate(() => window.doUndo()); await page.waitForTimeout(400); };
  const 進む = async () => { await page.evaluate(() => window.doRedo()); await page.waitForTimeout(400); };
  const 初め = 'a,b,c,d | a,b,c,d | =SUM(Hyo[b]) | =[@b]*1 | =SUM(Hyo[b]) | 96 | 96 | ';

  await 置く();
  T('前提：E1＝96・別の板 96', (await 様子()) === 初め, await 様子());

  /* S1 置換 b→a（丸ごと）＝a2・同じ板の式も 別の板も */
  await 置換('b', 'a', true);
  const S1 = 'a,a2,c,d | a,a2,c,d | =SUM(Hyo[a2]) | =[@a2]*1 | =SUM(Hyo[a2]) | 96 | 96 | ';
  T('S1★置換 b→a 丸ごと＝列名 a2・E1/D2/別の板 も a2・96★', (await 様子()) === S1, await 様子());
  await 戻す();
  T('S1★Z で 全部 戻る・知らせ 0★', (await 様子()) === 初め, await 様子());
  await 進む();
  T('S1★Y で また a2★', (await 様子()) === S1, await 様子());
  await 戻す();
  T('S1★Z→Y→Z でも 全部 戻る★', (await 様子()) === 初め, await 様子());

  /* S2 置換 b→空 */
  await 置く(); await 置換('b', '', true);
  T('S2★置換 b→空＝列1★', (await 様子()) === 'a,列1,c,d | a,列1,c,d | =SUM(Hyo[列1]) | =[@列1]*1 | =SUM(Hyo[列1]) | 96 | 96 | ', await 様子());

  /* T1（S3）部分 b→bx＝改名の後の 式は 引き直すと 壊れる＝書かない・数を出す */
  await 置く(); await 置換('b', 'bx', false);
  T('T1★部分 b→bx＝bx・E1/D2 は Hyo[bx]（bxx に しない）★', (await 様子()) === 'a,bx,c,d | a,bx,c,d | =SUM(Hyo[bx]) | =[@bx]*1 | =SUM(Hyo[bx]) | 96 | 96 | ', await 様子());
  T('T1★「2か所は 式が壊れるので」を 出す★', /2か所は 式が壊れるので/.test(await 字の知らせ()), await 字の知らせ());

  /* T3 E1 に "b" を 足した 式＝壊れる＝"b" も 替えない */
  await 置く('=SUM(Hyo[b])&"b"'); await 置換('b', 'bx', false);
  T('T3★E1 =SUM(Hyo[bx])&"b"★', (await 字(0, 0, 4)) === '=SUM(Hyo[bx])&"b"', await 字(0, 0, 4));
  /* T4 部分 b→a＝壊れない＝書く */
  await 置く('=SUM(Hyo[b])&"b"'); await 置換('b', 'a', false);
  T('T4★E1 =SUM(Hyo[a2])&"a"・列名 a2★', (await 字(0, 0, 4)) === '=SUM(Hyo[a2])&"a"' && (await 列名()) === 'a,a2,c,d', (await 字(0, 0, 4)) + ' ' + (await 列名()));
  /* T7 改名と関係なく 壊す置換＝書かない・控え 0 */
  await 置く(); await 置換('Hyo[b]', 'Hyo[q]', false);
  T('T7★Hyo[b]→Hyo[q] は 書かない・控え 0・知らせ★', (await 字(0, 0, 4)) === '=SUM(Hyo[b])' && (await page.evaluate(() => window.undoStack.length)) === 0 && /置き換えていません（1か所）/.test(await 字の知らせ()),
    [await 字(0, 0, 4), await page.evaluate(() => window.undoStack.length), await 字の知らせ()].join(' | '));

  /* P／S4 AIの表 b,a,c を A1 へ＝b,a,c（式は 列に付く＝B 列は a） */
  await 置く();
  await page.evaluate(() => { window.switchSheet(0); window.sel(0, 0, 0, 0); window._AIの表たち = [[['b', 'a', 'c']]]; window.AIの表をシートに入れる(0); });
  await page.waitForTimeout(500);
  await page.evaluate(() => { window.__知らせ.length = 0; });   /* 「1行 × 3列 入れました」は 数えない（見るのは 取り消しの 知らせ） */
  const P = 'b,a,c,d | b,a,c,d | =SUM(Hyo[a]) | =[@a]*1 | =SUM(Hyo[a]) | 96 | 96 | ';
  T('S4★AIの表 b,a,c＝列名 b,a,c・式は B 列（a）・96★', (await 様子()) === P, await 様子());
  await 戻す();
  T('S4★Z 1回で 全部 戻る★', (await 様子()) === 初め, await 様子());
  await 進む(); await 戻す();
  T('S4★Y→Z でも 戻る★', (await 様子()) === 初め, await 様子());

  /* S6 Webの表 z,z,z＝z,z2,z3 */
  await 置く();
  await page.evaluate(() => { window.switchSheet(0); window.sel(0, 0, 0, 0); window._表を入れる([['z', 'z', 'z']], 'テスト'); });
  await page.waitForTimeout(500);
  T('S6★Webの表 z,z,z＝z,z2,z3・E1 Hyo[z2]・96★', (await 列名()) === 'z,z2,z3,d' && (await 見出し()) === 'z,z2,z3,d' && (await 字(1, 0, 0)) === '=SUM(Hyo[z2])' && (await 読む(1, 0, 0)) === '96', await 様子());
  /* 戻す前に 別の板の式を 直したら そこは 戻さず 数を出す */
  await page.evaluate(() => { const y = window.sheets[1].data['0,0']; y.f = y.v = '=SUM(Hyo[z])'; window.__知らせ.length = 0; });
  await 戻す();
  T('S6★Z＝この板は 戻る・直した 別の板は そのまま・「1 か所は」★', (await 列名()) === 'a,b,c,d' && (await 字(0, 0, 4)) === '=SUM(Hyo[b])' && (await 字(1, 0, 0)) === '=SUM(Hyo[z])' && /1 か所は/.test(await 知らせ()), await 様子());

  /* S8 1マス A1=c＝c,b,c2（右の c も 直す）・Z で 知らせ 0 */
  await 置く();
  await page.evaluate(() => { window.switchSheet(0); window.setCell(0, 0, 'c'); }); await page.waitForTimeout(400);
  T('S8★A1=c＝c,b,c2,d・C1 の字も c2★', (await 列名()) === 'c,b,c2,d' && (await 見出し()) === 'c,b,c2,d', await 様子());
  await 戻す();
  T('S8★Z＝a,b,c,d・知らせ 0★', (await 様子()) === 初め, await 様子());
  /* 止めB B1=a＝a2（打ったマス自身も 直る）→ Z＝b・嘘の 知らせ 0 */
  await 置く();
  await page.evaluate(() => { window.switchSheet(0); window.setCell(0, 1, 'a'); }); await page.waitForTimeout(400);
  T('B★B1=a＝a2★', (await 列名()) === 'a,a2,c,d' && (await 見出し()) === 'a,a2,c,d' && (await 字(1, 0, 0)) === '=SUM(Hyo[a2])', await 様子());
  await 戻す();
  T('B★Z＝b・「戻していません」の 知らせ 0★', (await 様子()) === 初め, await 様子());

  /* 止め1 触っていない 見出しの 式は 字で 潰さない */
  await 置く();
  await page.evaluate(() => { window.switchSheet(0); window.setCell(0, 2, '="q"', true); window.__知らせ.length = 0; window.setCell(0, 3, 'x'); }); await page.waitForTimeout(400);
  T('止め1★D1=x を 打っても C1 の 式 ="q" は そのまま・列名 a,b,c,x★', (await 字(0, 0, 2)) === '="q"' && (await 列名()) === 'a,b,c,x', [await 字(0, 0, 2), await 列名()].join(' | '));
} finally {
  await page.close().catch(() => {});
  await browser.close().catch(() => {});
  配信.閉じる();
}
console.log('\nhyou-midashi-ikkatsu: ' + pass + ' 緑 / ' + fail + ' 赤');
process.exit(fail ? 1 : 0);
