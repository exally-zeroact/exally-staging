/* kiritori-webkit.mjs ･･･ ★切り取り→貼り付けが 実Excel の「動かす」に なるか／動かせない 時は 何も 書かずに 断るか★
 *  （2026-12-21 CUT-1・紙 sadame_exally_cut1 v5.1 ＋ _buhin ＋ _shiken v5）
 *  ★前（本番も）★ 切り取った 時に 元を 消し、貼ると 式を 全部 ずらした（B1 =A1 を D5 へ → =C5・Excel は =A1）
 *  ★直し★ 切り取りは 印だけ（元は 残る）。貼る 時に 同じ シートの 中で 動かす。他に 付いて 動く 物が 在れば 断る（CUT-2）
 *  ★材料★ 試験の 中で SheetJS と ZipSurgeon で 作る（名前つき・きれい・開いた 式・extLst・x14 だけ・D5 に 式）
 *  ★向き先★ 倉庫に 触らない（ログインの 幕を 外すだけ）
 *  ★--self-test★ 配る book.html・js/book-open.js を 1か所ずつ 壊し（紙の B2〜B21 のうち 画面の 物）、どれも 赤に なるか
 *  ★走らせ方★ node tests/kiritori-webkit.mjs [--self-test]（CI の webkit の 脚が tests/run.js の 名簿から 拾う・手元では 回さない＝規則10）
 */
import path from 'node:path'; import http from 'node:http'; import fs from 'node:fs';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { borrow, launch } from '../scripts/_borrow-playwright.mjs';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const XLSX = require_(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZS = require_(path.join(ROOT, 'lib/zip-surgeon.js'));
const 自己 = process.argv.includes('--self-test');
/* ★--part=i/N★（CI-WARI 2026-12-21）壊しを i 番目の 組だけ 回す（k % N === i-1）。CI の WebKit の 脚に 割る 為（1本で 25分 だった）。名簿に 1/N〜N/N が 全部 在るかは tests/shard-cover.test.mjs */
const 部a = process.argv.find((x) => /^--part=/.test(x));
const 部 = 部a ? (/^--part=(\d+)\/(\d+)$/.exec(部a) || []).slice(1).map(Number) : null;
if (部a && !(部 && 部.length === 2 && 部[0] >= 1 && 部[0] <= 部[1])) { console.log('★--part の 形が 違う★ ' + 部a); process.exit(2); }
function 部の壊し(全) { return 部 ? 全.filter((_, k) => k % 部[1] === 部[0] - 1) : 全; }
const BOOK = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
const OPEN = fs.readFileSync(path.join(ROOT, 'js/book-open.js'), 'utf8');

/* ★壊す 一覧★（[名, 本の 換え, book-open の 換え]・1本ずつ 単独で 赤に なる 事） */
const 壊す = [
  ['B2 切った 時に 消す', [["控え:_切り取りの範囲の字(板, copyBuffer.r1,copyBuffer.c1,copyBuffer.r2,copyBuffer.c2)}});", "控え:_切り取りの範囲の字(板, copyBuffer.r1,copyBuffer.c1,copyBuffer.r2,copyBuffer.c2)}}); ctxDelete();"]], []],
  ['B3 外の 式を 見ない', [["if(変わるか(式, 同)){", "if(false){"]], []],
  ['B4 2回 貼る', [["  切.済み=true;\n  sel(先0.r1", "  sel(先0.r1"]], []],
  ['B5 マスごとの 控え', [["setCell(tr,tc,字,true);", "setCell(tr,tc,字);"], ["setCell(r3,c3,'',true);", "setCell(r3,c3,'');"], ["  _pushRowColUndo();\n  try{", "  try{"]], []],
  ['B7 書式を 動かさない', [["      書式を合わせる(tr,tc,元の箱);\n", ""]], []],
  ['B8 死んだ 印を 見ない', [["if(sheets.indexOf(切.板)<0 || undoStack.length!==切.番 || undoStack[undoStack.length-1]!==切.頂 ||\n     _切り取りの範囲の字(切.板, b.r1,b.c1,b.r2,b.c2)!==切.控え){", "if(false){"]], []],
  ['B9 今の マスを 読む', [["var 元の箱=写し[sr+','+sc];", "var 元の箱=sh.data[sr+','+sc];"]], []],
  ['B10 部品の 印を 見ない', [["if(_部品の本===sheets){", "if(false){"]], []],
  ['B11 開いた 式を 見ない', [["if(typeof cell.f==='string' && cell.f.charAt(0)==='=') return cell.f;", ""]], []],
  ['B12 シート名の 無い 名前を 見ない', [["var 参=String(名ら[ni].参照先||'');", "var 参=String(名ら[ni].参照先||''); if(参.indexOf('!')<0) continue;"]], []],
  ['B15 失敗で 戻さない', [["if(控) _rowcolを戻す(控);", ""]], []],
  ['B16 開く 前に 印を 消す', [["  _読み直した回数 = 0;\n  return _ensureXlsx()", "  _読み直した回数 = 0; _部品の本 = null;\n  return _ensureXlsx()"]], []],
  ['B17 前置きの 無い 網', [], [["<(\\w+:)?(conditionalFormatting", "<(conditionalFormatting"]]],
  ['B18 離れた 印を 付けない', [["else copyBuffer.切り取り.離れた = true;", ""]], []],
  ['B18b 離れた 後も 動かす', [["  if(切.離れた){ copyBuffer=null;", "  if(false){ copyBuffer=null;"]], []],
  ['B18c 離れたら 生きた 切り取りも 捨てる', [["else copyBuffer.切り取り.離れた = true;", "else copyBuffer = null;"]], []],
  ['B19 シート名を 切った 時に 読む', [["{切り取り:{板:板, 番:", "{切り取り:{板:板, 名:板.name, 番:"], ["var 元シート名=sh.name;", "var 元シート名=切.名;"]], []],
  ['B21 元を data から 直に 消す', [["setCell(r3,c3,'',true);", "delete sh.data[r3+','+c3];"]], []],
];

/* ★材料★ */
function 本を作る(行たち, 名前) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(行たち);
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  if (名前) wb.Workbook = { Names: [{ Name: 'nm', Ref: 'Sheet1!$A$1' }] };
  return new Uint8Array(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
}
async function 板に足す(bytes, 字) {
  const z = ZS.read(bytes);
  const x = await z.text('xl/worksheets/sheet1.xml');
  if (x.indexOf('</worksheet>') < 0) throw new Error('worksheet の 終わりが 無い');
  z.replaceText('xl/worksheets/sheet1.xml', x.replace('</worksheet>', 字 + '</worksheet>'));
  return (await z.build()).bytes;
}
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const きれい = () => 本を作る([[5, 'x']]);
const 材料 = {
  名前つき: 本を作る([[5, 'x']], true),
  きれい: きれい(),
  開いた式: 本を作る([[5, { t: 'n', f: 'A1', v: 5 }]]),
  D5に式: 本を作る([[5, 'x'], [], [], [], [null, null, null, { t: 'n', f: 'X9*2', v: 0 }]]),
  extLst: await 板に足す(きれい(), '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="' + X14 + '"><x14:conditionalFormattings></x14:conditionalFormattings></ext></extLst>'),
  x14だけ: await 板に足す(きれい(), '<x14:sparklineGroups xmlns:x14="' + X14 + '"></x14:sparklineGroups>'),
};

function 立てる(本, 開く字) {
  const 型 = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
    '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };
  const s = http.createServer((q, r) => {
    const u = decodeURIComponent(String(q.url).split('?')[0]).replace(/^\/+/, '');
    if (u === 'book.html') { r.setHeader('content-type', 型['.html']); return r.end(本); }
    if (u === 'js/book-open.js') { r.setHeader('content-type', 型['.js']); return r.end(開く字); }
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
    window.__止めた = null;
    window.addEventListener('keydown', (e) => { window.__止めた = e.defaultPrevented; });
  });
  await page.waitForTimeout(400);
  const 無い = await page.evaluate(() => ['ctxCut', 'ctxPaste', '_切り取りを貼る', '_打つ', 'addSheet', 'switchSheet', 'applyMergeCells', 'クリップから貼る', 'colX', 'rowY', 'cW', 'rH'].filter((n) => typeof window[n] !== 'function'));
  if (無い.length) { console.log('  ★★測れません★★ 無い ' + 無い.join(' / ')); process.exit(8); }
  return page;
}

function 道具(page, T) {
  const 位置 = (r, c) => page.evaluate(([r, c]) => {
    const b = document.getElementById('grid-canvas').getBoundingClientRect();
    return { x: b.left + colX(c) + cW(c) / 2, y: b.top + rowY(r) + rH(r) / 2 };
  }, [r, c]);
  const 押す = async (r, c) => {
    /* ★CI の 遅い 機械では 本を 開いた 直後の 1回目が 外れる 事が ある（12-21 P7）＝待って 押し直す・3回 外れたら 赤★ */
    let s = null;
    for (let k = 0; k < 3; k++) {
      const p = await 位置(r, c); await page.mouse.click(p.x, p.y); await page.waitForTimeout(120 + k * 400);
      s = await page.evaluate(() => [selR1, selC1]);
      if (s[0] === r && s[1] === c) return;
    }
    const 上 = await page.evaluate(([r, c]) => { const b = document.getElementById('grid-canvas').getBoundingClientRect();
      const e = document.elementFromPoint(b.left + colX(c) + cW(c) / 2, b.top + rowY(r) + rH(r) / 2);
      return e ? e.tagName + '#' + e.id + '.' + String(e.className).slice(0, 60) : 'なし'; }, [r, c]);
    T('押した マス ' + r + ',' + c, false, '選ばれたのは ' + s + ' ／ 上に 在る 物 ' + 上);
  };
  /* ★置く★＝選びを 直に 置く（クリックを 見ない 場面だけ。CI の WebKit で 開いた 直後の クリックが 外れる＝12-21 P7） */
  const 置く = (r, c) => page.evaluate(([r, c]) => { sel(r, c, r, c); render(); }, [r, c]);
  const 選ぶ = async (r1, c1, r2, c2) => { await 押す(r1, c1); await page.evaluate(([r2, c2]) => { selR2 = r2; selC2 = c2; render(); }, [r2, c2]); };
  const 鍵 = async (k) => { await page.keyboard.press(k); await page.waitForTimeout(200); };
  /* ★打つ 道の 口（_打つ）で 入れる★＝客が 打つのと 同じ 所を 通る */
  const 入れる = (r, c, v) => page.evaluate(([r, c, v]) => { _打つ(r, c, v); render(); }, [r, c, v]);
  const 物 = (k) => page.evaluate((k) => { const o = sheets[activeSheet].data[k]; return o ? { v: o.v, f: o.f, d: o.d, bold: o.bold, numFmt: o.numFmt } : null; }, k);
  const 字 = (k) => page.evaluate((k) => 編集の字(sheets[activeSheet].data[k]), k);
  const 見た目 = (k) => page.evaluate((k) => { const o = sheets[activeSheet].data[k]; return o ? String(o.d ?? o.v ?? '') : ''; }, k);
  /* ★全部の 板の 中身（空の 箱は 数えない）★＝「何も 変わっていない」を 比べる */
  const 盤 = () => page.evaluate(() => JSON.stringify(sheets.map((s) => Object.keys(s.data).sort().filter((k) => 編集の字(s.data[k]) !== '' || s.data[k].bold || s.data[k].numFmt)
    .map((k) => k + '=' + 編集の字(s.data[k]) + (s.data[k].bold ? '|B' : '') + (s.data[k].numFmt ? '|' + s.data[k].numFmt : '')))));
  const 帯 = () => page.evaluate(() => { const t = document.getElementById('toast'); return t ? String(t.textContent || '').trim() : ''; });
  const 帯を消す = () => page.evaluate(() => { const t = document.getElementById('toast'); if (t) t.textContent = ''; });
  /* ★断る★＝切って 貼って 盤が 1つも 変わらず 帯が「何も 書いていません」 */
  const 断る = async (名, 先r, 先c) => {
    const 前 = await 盤(); await 帯を消す();
    await 押す(先r, 先c); await 鍵('Control+v');
    const 後 = await 盤(), 言 = await 帯();
    T(名 + ' 何も 変わらない', 前 === 後, 後);
    T(名 + ' 帯で 言う', 言.indexOf('何も 書いていません') >= 0, 言);
  };
  return { 押す, 置く, 選ぶ, 鍵, 入れる, 物, 字, 見た目, 盤, 帯, 帯を消す, 断る };
}

async function 本を開く(page, bytes, 名) {
  await page.setInputFiles('#bookFileInput', { name: 名 || 'a.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) });
  await page.waitForFunction(() => (window.sheets || []).some((s) => s && s.data && s.data['0,0']), null, { timeout: 120000 });
  await page.waitForTimeout(600);
}

/* ★場面★ 1つずつ 新しい 頁で（前の 場面の 物が 断る 訳に ならない様に） */
const 場面 = [
  ['S1 動かす・2回目は 何も しない・Z と Y は 1歩', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 1, '=A1');
    await d.押す(0, 1); await d.鍵('Control+x');
    T('S1 切っても B1 は =A1（E12）', await d.字('0,1') === '=A1', JSON.stringify(await d.物('0,1')));
    await d.押す(4, 3); await d.鍵('Control+v');
    T('S1 D5 ＝ =A1', await d.字('4,3') === '=A1', JSON.stringify(await d.物('4,3')));
    T('S1 D5 の 値 5', await d.見た目('4,3') === '5', JSON.stringify(await d.物('4,3')));
    T('S1 B1 空', await d.字('0,1') === '', JSON.stringify(await d.物('0,1')));
    /* B21＝空けた B1 は 計算でも 空・打った 所に 控える */
    await d.入れる(0, 7, '=B1&"x"'); await page.waitForTimeout(300);
    T('S1 計算の B1 は 空（H1 ＝ x）', await d.見た目('0,7') === 'x', JSON.stringify(await d.物('0,7')));
    T('S1 打った 所に B1', await page.evaluate(() => !!_editedCells[sheets[activeSheet].name + '|0,1']), '');
    const 前 = await d.盤(); await d.帯を消す();
    await d.押す(4, 5); await d.鍵('Control+v');
    T('S1 2回目 Ctrl+V は 既定を 止める', await page.evaluate(() => window.__止めた === true), '');
    T('S1 2回目 何も 変わらない', 前 === await d.盤(), '');
    T('S1 2回目 帯は 黙る', await d.帯() === '', await d.帯());
  }],
  ['S1z 取り消し・やり直し', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 1, '=A1');
    await d.押す(0, 1); await d.鍵('Control+x'); await d.押す(4, 3); await d.鍵('Control+v');
    await d.鍵('Control+z');
    T('S1z Z で B1 ＝ =A1', await d.字('0,1') === '=A1', JSON.stringify(await d.物('0,1')));
    T('S1z Z で D5 空', await d.字('4,3') === '', JSON.stringify(await d.物('4,3')));
    await d.鍵('Control+y');
    T('S1z Y で D5 ＝ =A1', await d.字('4,3') === '=A1', JSON.stringify(await d.物('4,3')));
    T('S1z Y で B1 空', await d.字('0,1') === '', JSON.stringify(await d.物('0,1')));
  }],
  ['S2 塊の 中の 参照は 付いて 来る・書式も 動く', async (page, d, T) => {
    await d.入れる(0, 0, '1'); await d.入れる(0, 1, '=A1');
    await page.evaluate(() => { const c = sheets[activeSheet].data['0,0']; c.bold = true; c.numFmt = '0.00'; });
    await d.選ぶ(0, 0, 0, 1); await d.鍵('Control+x'); await d.押す(4, 0); await d.鍵('Control+v');
    T('S2 B5 ＝ =A5', await d.字('4,1') === '=A5', JSON.stringify(await d.物('4,1')));
    T('S2 A5 ＝ 1', await d.字('4,0') === '1', JSON.stringify(await d.物('4,0')));
    const a5 = await d.物('4,0') || {}, a1 = await d.物('0,0') || {};
    T('S2 A5 太字・0.00', a5.bold === true && a5.numFmt === '0.00', JSON.stringify(a5));
    T('S2 A1 書式なし・空', !a1.bold && !a1.numFmt && await d.字('0,0') === '', JSON.stringify(a1));
  }],
  ['S3 重なっても 写しから 読む', async (page, d, T) => {
    await d.入れる(0, 0, '1'); await d.入れる(1, 0, '2'); await d.入れる(2, 0, '3');
    await d.選ぶ(0, 0, 2, 0); await d.鍵('Control+x'); await d.押す(1, 0); await d.鍵('Control+v');
    T('S3 A2:A4 ＝ 1,2,3', [await d.字('1,0'), await d.字('2,0'), await d.字('3,0')].join() === '1,2,3', '');
    T('S3 A1 空', await d.字('0,0') === '', '');
  }],
  ['S4 写しは 今まで 通り ずれる・箱の 切り取りは 写し', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 1, '=A1');
    await d.押す(0, 1); await d.鍵('Control+c'); await d.押す(4, 3); await d.鍵('Control+v');
    T('S4 写し D5 ＝ =C5', await d.字('4,3') === '=C5', JSON.stringify(await d.物('4,3')));
    await d.押す(0, 1); await d.鍵('Control+x');
    await d.押す(6, 3); await page.evaluate(() => { クリップから貼る(0); });
    await page.waitForTimeout(200);
    T('S4 箱から D7 ＝ =C7（写し）', await d.字('6,3') === '=C7', JSON.stringify(await d.物('6,3')));
    T('S4 箱から 貼っても B1 残る', await d.字('0,1') === '=A1', '');
  }],
  ['R1 別の シート', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.押す(0, 0); await d.鍵('Control+x');
    await page.evaluate(() => addSheet()); await page.waitForTimeout(300);
    await d.断る('R1', 0, 0);
  }],
  ['R2 外の 式が 指す', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 2, '=A1');
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R2', 3, 3);
  }],
  ['R3 別の シートの 式が 指す', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { addSheet(); _打つ(0, 0, '=Sheet1!A1'); switchSheet(0); }); await page.waitForTimeout(300);
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R3', 3, 3);
  }],
  ['R4 名前（シート名つき）', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await page.evaluate(() => 名前の箱.足す('nm', 'Sheet1!$A$1', null));
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R4', 3, 3);
  }],
  ['R5 名前（シート名なし）', async (page, d, T) => {
    /* ★名は 番地の 形に しない（nm2＝NM列2行 は 名前の箱 も 実Excel も 断る＝名前が 入らず 試験が 空振りした・12-21）★ */
    await d.入れる(0, 0, '5'); T('R5 名前が 入った', await page.evaluate(() => 名前の箱.足す('nmb', '$A$1', null).ok === true), '');
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R5', 3, 3);
  }],
  ['R6 条件付き書式', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { _cfRules().push({ 範囲: { r1: 0, c1: 1, r2: 0, c2: 1 }, 種類: '式', 演算: '', 値1: '=$A$1>3', 値2: '', 書式: { bg: '#FFC7CE' } }); render(); });
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R6', 3, 3);
  }],
  ['R7 表', async (page, d, T) => {
    await d.入れる(0, 0, 'a'); await d.入れる(0, 1, 'b'); await d.入れる(1, 0, '1'); await d.入れる(1, 1, '2');
    await page.evaluate(() => { 表の箱().push({ 名: 'T1', r1: 0, c1: 0, r2: 1, c2: 1, 見出し行: true, 列名: ['a', 'b'], 集計行: false }); render(); });
    await d.押す(1, 0); await d.鍵('Control+x'); await d.断る('R7', 5, 5);
  }],
  ['R8 守った 先', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { sheets[activeSheet].data['0,0'].locked = false; sheets[activeSheet].protect = {}; });
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R8', 3, 3);
  }],
  ['R9 守った 元', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { sheets[activeSheet].data['3,3'] = { v: '', f: '', d: '', locked: false }; sheets[activeSheet].protect = {}; });
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R9', 3, 3);
  }],
  ['R10 結合に かかる 先', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await d.選ぶ(4, 0, 4, 1); await page.evaluate(() => applyMergeCells()); await page.waitForTimeout(200);
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R10', 4, 0);
  }],
  ['R11 切った 後に 直す（死んだ 印）', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.押す(0, 0); await d.鍵('Control+x');
    await page.evaluate(() => { setCell(2, 2, '9'); render(); });
    await d.断る('R11', 3, 3);
  }],
  ['R12 Esc の 後は 何も しない', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.押す(0, 0); await d.鍵('Control+x'); await d.鍵('Escape');
    const 前 = await d.盤(); await d.押す(3, 3); await d.鍵('Control+v');
    T('R12 何も 変わらない', 前 === await d.盤(), '');
  }],
  ['R13 窓を 離れたら 次の 貼り付けは 断る（生きた 切り取り）・済みは 捨てる', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 1, '7');
    await d.押す(0, 1); await d.鍵('Control+x');
    await page.evaluate(() => window.dispatchEvent(new Event('blur')));
    T('R13 生きた 切り取りは 印だけ（捨てない）', await page.evaluate(() => !!(copyBuffer && copyBuffer.切り取り && copyBuffer.切り取り.離れた)), '');
    await d.断る('R13', 3, 3);
    T('R13 Ctrl+V を 止めた（OS の 古い 字を 貼らない・S-A）', await page.evaluate(() => window.__止めた === true), '');
    T('R13 断った 後は 捨てる', await page.evaluate(() => copyBuffer === null), '');
    T('R13 B1 は 残る', await d.字('0,1') === '7', '');
    T('R13 D4 は 空', await d.字('3,3') === '', '');
    await d.押す(0, 0); await d.鍵('Control+x'); await d.押す(5, 5); await d.鍵('Control+v');
    await page.evaluate(() => window.dispatchEvent(new Event('blur')));
    T('R13 済みも 捨てる', await page.evaluate(() => copyBuffer === null), '');
  }],
  ['R14 切った 後に シート名を 変える', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { addSheet(); _打つ(0, 0, '=NewName!A1'); switchSheet(0); }); await page.waitForTimeout(300);
    await d.押す(0, 0); await d.鍵('Control+x');
    await page.evaluate(() => { sheets[0].name = 'NewName'; });
    await d.断る('R14', 3, 3);
  }],
  ['R15 3D の 式', async (page, d, T) => {
    await d.入れる(0, 0, '5');
    await page.evaluate(() => { addSheet(); switchSheet(0); _打つ(0, 2, '=SUM(Sheet1:Sheet2!A1)'); }); await page.waitForTimeout(300);
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('R15', 3, 3);
  }],
  ['R16 列全体の 式を 動かす', async (page, d, T) => {
    await d.入れる(0, 0, '5'); await d.入れる(0, 1, '=SUM(A:A)');
    await d.選ぶ(0, 0, 0, 1); await d.鍵('Control+x'); await d.断る('R16', 4, 0);
  }],
  ['R17 書く 途中で 落ちたら 戻す', async (page, d, T) => {
    await d.入れる(0, 0, '1'); await d.入れる(1, 0, '2');
    await d.選ぶ(0, 0, 1, 0); await d.鍵('Control+x');
    const 前 = await d.盤(), 前数 = await page.evaluate(() => undoStack.length);
    await page.evaluate(() => { const 元 = window.setCell; let n = 0; window.__元 = 元; window.setCell = function () { if (++n === 2) throw new Error('試し'); return 元.apply(this, arguments); }; });
    await d.押す(5, 3); await d.鍵('Control+v');
    await page.evaluate(() => { window.setCell = window.__元; });
    T('R17 本は 同じ', 前 === await d.盤(), await d.盤());
    T('R17 控えの 数 同じ', 前数 === await page.evaluate(() => undoStack.length), '');
  }],
];
/* ★開いた 本の 場面★（部品の 印・ファイルの 式） */
const 本の場面 = [
  ['P1 名前つきの 本は 断る', async (page, d, T) => { await 本を開く(page, 材料.名前つき); await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('P1', 3, 3); }],
  ['P2 きれいな 本は 動く', async (page, d, T) => {
    await 本を開く(page, 材料.きれい); await d.押す(0, 0); await d.鍵('Control+x'); await d.押す(2, 2); await d.鍵('Control+v');
    T('P2 C3 ＝ 5', await d.字('2,2') === '5', JSON.stringify(await d.物('2,2')));
    T('P2 A1 空', await d.字('0,0') === '', JSON.stringify(await d.物('0,0')));
    /* ★B21★ 開いた 本の A1 は 打っていない＝空けた 印は setCell を 通った 時だけ 付く（付かないと 保存で 前の 値が 戻る）。S1 の 確かめは B1 を 打った 時に 印が 付くので 空振りだった（12-21） */
    T('P2 空けた A1 に 打った 印（B21）', await page.evaluate(() => !!_editedCells[sheets[activeSheet].name + '|0,0']), '');
  }],
  ['P3 extLst の 本は 断る', async (page, d, T) => { await 本を開く(page, 材料.extLst); await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('P3', 3, 3); }],
  ['P4 x14 だけの 本は 断る', async (page, d, T) => { await 本を開く(page, 材料.x14だけ); await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('P4', 3, 3); }],
  ['P5 開く のが 落ちても 前の 本の 印の まま', async (page, d, T) => {
    await 本を開く(page, 材料.名前つき);
    await page.setInputFiles('#bookFileInput', { name: 'bad.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('hello') });
    await page.waitForTimeout(1500);
    await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('P5', 3, 3);
  }],
  ['P6 開いた 式が 指す', async (page, d, T) => { await 本を開く(page, 材料.開いた式); await d.押す(0, 0); await d.鍵('Control+x'); await d.断る('P6', 3, 3); }],
  ['P7 先に ファイルの 式', async (page, d, T) => { await 本を開く(page, 材料.D5に式); await d.置く(0, 1); await d.鍵('Control+x'); await d.断る('P7', 4, 3); }],
];

async function 走らせる(browser, 本, 開く字, 名) {
  let pass = 0, fail = 0;
  const T = (n, ok, m) => {
    if (ok) { pass++; if (!名) console.log('  ok   ' + n); }
    else { fail++; console.log('  NG   ' + n + (m ? ' ／ ' + String(m).slice(0, 300) : '')); }
  };
  const 配信 = await 立てる(本, 開く字);
  try {
    for (const [題, 走] of 場面.concat(本の場面)) {
      const page = await 開く(browser, 配信);
      try { await 走(page, 道具(page, T), T); }
      catch (e) { T(題 + ' 落ちた', false, e && e.message); }
      finally { await page.close().catch(() => {}); }
    }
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

const wk = await borrow('kiritori', 'webkit');
const browser = await launch('kiritori', wk, {}, 'webkit');
let 終 = 0;
try {
  if (!自己) {
    console.log('[kiritori] ★切り取り→貼り付けは 動かす／動かせない 時は 何も 書かずに 断る★');
    const { pass, fail } = await 走らせる(browser, BOOK, OPEN, '');
    console.log('\nkiritori: ' + pass + ' ok / ' + fail + ' NG');
    終 = fail || !pass ? 1 : 0;
  } else {
    const 回す壊し = 部の壊し(壊す);
    if (!回す壊し.length) { console.log('★--part ' + 部.join('/') + ' に 壊しが 0本＝空振り★'); process.exit(1); }
    console.log('[kiritori --self-test] ★1か所ずつ 壊して どれも 赤か★（' + 回す壊し.length + '本' + (部 ? '・part ' + 部.join('/') + '／全 ' + 壊す.length + '本' : '') + '）');
    let 素通し = 0;
    for (const [名, 本換え, 開換え] of 回す壊し) {
      const 本 = 換える(BOOK, 本換え, 名), 開 = 換える(OPEN, 開換え, 名);
      console.log('  ── 壊す：' + 名);
      const { fail } = await 走らせる(browser, 本, 開, 名);
      console.log('     → ' + (fail ? '赤 ' + fail + '（正しい）' : '★緑＝素通し★'));
      if (!fail) 素通し++;
    }
    console.log('\nkiritori --self-test: ' + (素通し ? '★素通し ' + 素通し + '本★' : '全部 赤（正しい）'));
    終 = 素通し ? 1 : 0;
  }
} finally {
  await browser.close().catch(() => {});
}
process.exit(終);
