/* ayamari-teisuu-hozon.test.mjs — ★誤りの 定数（#N/A を 値で 持つ マス）を Excel の 誤りとして 保存する★（2026-12-17 b1-hozon）
 *
 * ★前に 起きて いた 事（テスト線 9b04cbe3 で 読んだ）★
 *   js/book-open.js changedCells は '#' で 始まる 値を 1つも 書かなかった
 *   ⇒ 並べ替えで #N/A が 動いた 先に ★元の 行の 値が 黙って 残り 同じ 金額が 2行★・#N/A は 消える。
 *   lib/grid-xlsx.js gridToBook は '#N/A' を 字（t:'s'）で 書いた ⇒ 開き直すと 字＝合計に 入らない。
 * ★答え（Excel）★ 値で 貼った #N/A は 保存しても 誤り（t:'e'）。'#N/A を 字で 持つ マス（d字）は 字。
 *   #SPILL! #GETTING_DATA #NA は Excel でも 打つと 字（errlit.ps1 で 測った）。
 *
 * 使い方: node tests/ayamari-teisuu-hozon.test.mjs [--self-test]
 *   --self-test ＝ 決めを 1つずつ 戻した 写しで 赤に なるかを 見る
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const XlsbEdit = require(path.join(ROOT, 'lib/xlsb-edit.js'));
const XlsbJitai = require(path.join(ROOT, 'lib/xlsb-jitai.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));
const TypedValue = require(path.join(ROOT, 'lib/typed-value.js'));

/* ★壊し方を 渡せる 読み込み★（--self-test で 決めを 戻す） */
function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js', 壊し.xlsxEdit))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
    return m.exports;
  })();
  const GridXlsx = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/grid-xlsx.js', 壊し.grid))(m, (p) => p.includes('typed-value') ? TypedValue : (壊し.gridNoAT && p.includes('ayamari') ? null : AT), {});
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, GridXlsx, BookOpen: box.__BookOpen };
}

const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
function 本を作る() {   /* A1 #N/A（値で 貼った 誤り）・A2 5・A3 7 */
  const ws = { '!ref': 'A1:A3', A1: { t: 'e', v: 42, w: '#N/A' }, A2: { t: 'n', v: 5 }, A3: { t: 'n', v: 7 } };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'S');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}
const 読み戻す = (bytes) => XLSX.read(bytes, { type: 'array' }).Sheets.S;

async function 試す(壊し) {
  const { XlsxEdit, GridXlsx, BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };

  await T('一覧＝Excel の 7つ・小文字も 誤り・#GETTING_DATA #SPILL! #NA は 字', () => {
    eq(AT.字('#n/a'), '#N/A', '小文字'); eq(AT.番号('#DIV/0!'), 7, '番号');
    for (const s of ['#GETTING_DATA', '#SPILL!', '#NA', '#N/A ', ' #N/A', '#CALC!']) eq(AT.誤りの定数か(s), false, s);
    eq(AT.マスか({ v: '#N/A', d字: true }), false, 'd字'); eq(AT.マスか({ v: '', f: '=NA()', d: '#N/A' }), false, '式');
    eq(AT.マスか({ v: '#N/A', _溢れ元: '0,0' }), false, '溢れ先');
  });

  await T('新しい 本：#N/A は t:e で 書き 読み戻しても 誤り・d字 と 一覧外は 字', () => {
    const g = [{ name: 'S', data: { '0,0': { v: '#N/A', f: '', d: '#N/A' }, '1,0': { v: '#n/a' }, '2,0': { v: '#N/A', d: '#N/A', d字: true }, '3,0': { v: '#SPILL!' }, '4,0': { v: '#GETTING_DATA' } } }];
    const book = GridXlsx.gridToBook(g);
    const IO = (() => { const m = { exports: {} }; new Function('module', 'require', 'self', fs.readFileSync(path.join(ROOT, 'lib/xlsx-io.js'), 'utf8'))(m, () => XLSX, { XLSX }); return m.exports; })();
    const ws = XLSX.read(IO.writeBook(book), { type: 'array' }).Sheets[XLSX.read(IO.writeBook(book), { type: 'array' }).SheetNames[0]];
    eq(ws.A1.t, 'e', 'A1 型'); eq(ws.A1.v, 42, 'A1 番号');
    eq(ws.A2.t, 'e', 'A2 小文字の 型');
    eq(ws.A3.t, 's', 'A3 d字は 字'); eq(ws.A4.t, 's', 'A4 #SPILL! は 字'); eq(ws.A5.t, 's', 'A5 #GETTING_DATA は 字');
  });

  await T('XlsxEdit：t:e は <v>#N/A</v>（字）で 書く＝読み戻すと 誤り 42', async () => {
    const b = await XlsxEdit.open(本を作る());
    await XlsxEdit.setValues(b, 'S', { A2: { v: '#N/A', t: 'e' } });
    const ws = 読み戻す(await XlsxEdit.save(b).then((r) => r.bytes || r));
    eq(ws.A2.t, 'e', '型'); eq(ws.A2.v, 42, '番号');
  });

  await T('★本命★ 開いた 本で #N/A と 5 が 入れ替わって 保存 ⇒ A1 5・A2 #N/A（前は A2 に 5 が 残り 5 が 2行）', async () => {
    BookOpen.reset();
    const r = await BookOpen.openFile(fakeFile('x.xlsx', 本を作る()));
    const d = r.sheets[0].data;
    /* 並べ替えの 後の 形（b1-keisan の 後は 開いた #N/A が この 形） */
    d['0,0'] = Object.assign({}, d['1,0']);
    d['1,0'] = { v: '#N/A', f: '', d: '#N/A' };
    const res = await BookOpen.saveOpened(r.sheets);
    const ws = 読み戻す(res.bytes || res);
    eq(ws.A1.v, 5, 'A1'); eq(ws.A2.t, 'e', 'A2 型'); eq(ws.A2.v, 42, 'A2 番号'); eq(ws.A3.v, 7, 'A3');
  });

  await T('★本前 止め★ 開いた 一覧外の 誤り（#GETTING_DATA）と 5 が 入れ替わって 保存 ⇒ A1 5・A2 #GETTING_DATA（前は A2 に 5 が 残り 5 が 2行）', async () => {
    const ws0 = { '!ref': 'A1:A3', A1: { t: 'e', v: 43, w: '#GETTING_DATA' }, A2: { t: 'n', v: 5 }, A3: { t: 'n', v: 7 } };
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws0, 'S');
    BookOpen.reset();
    const r = await BookOpen.openFile(fakeFile('x.xlsx', new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))));
    const d = r.sheets[0].data;
    const o0 = d['0,0'], o1 = d['1,0'];
    d['0,0'] = o1; d['1,0'] = o0;   /* 並べ替え＝マスを 丸ごと 入れ替える（book.html と 同じ） */
    const res = await BookOpen.saveOpened(r.sheets);
    const ws = 読み戻す(res.bytes || res);
    eq(ws.A1.v, 5, 'A1'); eq(ws.A2.t, 'e', 'A2 型'); eq(ws.A2.w, '#GETTING_DATA', 'A2 字'); eq(ws.A3.v, 7, 'A3');
  });

  await T('一覧外：別の # に 変わった 開いた 時の 誤りは 書かない・字の #GETTING_DATA は 字で 書く（12-18 c2・Excel でも 字）', async () => {
    BookOpen.reset();
    const r = await BookOpen.openFile(fakeFile('x.xlsx', 本を作る()));
    const d = r.sheets[0].data;
    d['1,0'] = { v: '#GETTING_DATA', d: '#GETTING_DATA', d字: true };
    d['2,0'] = { v: '#SPILL!', d: '#SPILL!', d字: true, _元の誤り: '#GETTING_DATA' };
    eq(Object.keys(BookOpen.changedCells(r.sheets[0])).join(' '), '1,0', JSON.stringify(BookOpen.changedCells(r.sheets[0])));
    const cv = BookOpen.collectValues(r.sheets[0]);
    eq(cv.A2.t, 's', 'A2 字の #GETTING_DATA は 字（c2）'); eq(cv.A2.v, '#GETTING_DATA', 'A2');
  });

  await T('changedCells：式の 答えの #N/A は 書かない・d字 の #N/A と 打った #SPILL! は 字で 書く（12-18 c2・Excel でも 字）', async () => {
    BookOpen.reset();
    const r = await BookOpen.openFile(fakeFile('x.xlsx', 本を作る()));
    const d = r.sheets[0].data;
    d['1,0'] = { v: '', f: '=NA()', d: '#N/A' };
    d['2,0'] = { v: '#N/A', d: '#N/A', d字: true };
    d['3,0'] = { v: '#SPILL!' };
    const ch = BookOpen.changedCells(r.sheets[0]);
    eq(Object.keys(ch).sort().join(' '), '2,0 3,0', JSON.stringify(ch));
    const cv = BookOpen.collectValues(r.sheets[0]);
    eq(cv.A3.t, 's', 'A3 d字 #N/A は 字'); eq(cv.A3.v, '#N/A', 'A3'); eq(cv.A4.t, 's', 'A4 #SPILL! は 字'); eq(cv.A4.v, '#SPILL!', 'A4');
    eq(BookOpen.normForCompare('#n/a'), BookOpen.normForCompare('#N/A'), '小文字の 比べ');
  });

  await T('.xlsb は 誤りの 定数を 書けない ⇒ 窓の「入りません」に 数える（xlsx は 数えない）', () => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/hairanai.js', 壊し.hairanai))(m, () => AT, {});
    const H = m.exports;
    const 今 = [{ name: 'S', data: {} }];
    const 変わった = () => ({ '1,0': '#N/A', '2,0': 5, '3,0': '#GETTING_DATA' });
    const r = H.入らない物を数える(['S'], 今, {}, 'xlsb', 変わった);
    eq(r.件, 2, 'xlsb の 誤りの マス 2（一覧外 #GETTING_DATA も）');
    if (H.言葉(r).indexOf('#N/A') < 0) throw new Error('言葉に 出ない: ' + H.言葉(r));
    eq(H.入らない物を数える(['S'], 今, {}, 'xlsx', 変わった).件, 0, 'xlsx は 書ける');
  });

  return 失敗;
}

const 決め = [
  ['決め1 changedCells が 誤りの 定数を 通す', { bookOpen: ["if (AT && AT.マスか(sh.data[k])) now = AT.字(now);", 'if (false) {}'] }],
  ['本前止め 開く 時に 一覧外の 誤りを 覚える', { bookOpen: ['cell._元の誤り = 誤り字;', ''] }],
  ['本前止め changedCells が 一覧外の 元の 誤りを 通す', { bookOpen: ["else if (!(sh.data[k] && sh.data[k]._元の誤り === now)) return;", 'else return;'] }],
  ['本前止め collectValues が 一覧外を t:e で 書く', { bookOpen: ['(sh.data[k] && sh.data[k]._元の誤り === val ? val : null)', 'null'] }],
  ['本前止め .xlsb で 一覧外も 数える', { hairanai: ["|| (typeof v3 === 'string' && v3.charAt(0) === '#')", ''] }],
  ['決め2 collectValues が t:e で 書く', { bookOpen: ["誤り ? { v: 誤り, t: 'e' } : ", ''] }],
  ['決め2 XlsxEdit が t="e" を 書く', { xlsxEdit: ["} else if (spec.t === 'e') {", "} else if (false) {"] }],
  ['決め3 gridToBook が t:e で 書く', { grid: ["} else if (AyamariTeisuu && AyamariTeisuu.マスか(cell)) {", "} else if (false) {"] }],
  ['決め2 .xlsb で 書けない 数を 窓に 出す', { hairanai: ["if (形 === 'xlsb' && typeof 変わったマス === 'function' && AyamariTeisuu) {", 'if (false) {'] }],
];

if (process.argv.includes('--self-test')) {
  let 漏れ = 0;
  for (const [名, 壊し] of 決め) {
    console.log('\n[--self-test] ' + 名 + ' を 戻す');
    const 失敗 = await 試す(壊し);
    if (!失敗.length) { 漏れ++; console.log('  ★赤に ならない★ ' + 名); }
  }
  if (漏れ) { console.log('\n--self-test: 戻しても 緑 ' + 漏れ + '件'); process.exit(1); }
  console.log('\n--self-test: 決め ' + 決め.length + 'つ とも 戻すと 赤');
} else {
  const 失敗 = await 試す({});
  if (失敗.length) { console.log('\n赤 ' + 失敗.length); process.exit(1); }
  console.log('\n緑（ayamari-teisuu-hozon）');
}
