/* ji-no-masu-hozon.test.mjs — ★開いた 本の 字の マス（'001' '1,234' '=B2' '#abc' 等）は 動いても 字の まま 保存する★（2026-12-18 c2）
 *
 * ★前に 起きて いた 事（テスト線 c079244f で 読んだ・taiketsu が 測った）★
 *   js/book-open.js collectValues は Number('001') を 見て ★数の 1★ で 書いた。
 *   changedCells は normForCompare で '001' と 1、'001' と '1' を 同じと 見た ⇒ 入れ替わっても 書かず ★元の 物が 黙って 残った★。
 *   changedCells は 式で ない '#..'（打った '#abc'・字の '#N/A'）を 飛ばした ⇒ 並べ替えで 動いても ★元の 行の 値が 残った★。
 *   .xlsb は 数に 見える 字を 数で 書いた。lib/xlsx-edit.js は sharedStrings.xml が 無い 本に t="s" を 書いて ★壊れた ファイル★ を 作った。
 * ★答え（Excel・COM で 測った 12-18 scratchpad c1/truth.txt）★ 並べ替えと .Copy で 8種の 字は 全部 字の まま（IsText TRUE）。
 *   期待値は ★手で 書いた 字★（collectValues から 作らない）。
 *
 * 使い方: node tests/ji-no-masu-hozon.test.mjs [--self-test]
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
  const H = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/hairanai.js', 壊し.hairanai))(m, () => AT, {});
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, H, BookOpen: box.__BookOpen };
}

const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
/** 列 A に 字（t:'s'）と 数を 並べた 本。sst=false なら sharedStrings.xml を 持たない 本 */
function 本(cells, sst = true, bookType = 'xlsx') {
  const ws = { '!ref': 'A1:A' + cells.length };
  cells.forEach((v, i) => { ws['A' + (i + 1)] = typeof v === 'number' ? { t: 'n', v } : { t: 's', v }; });
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'S');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType, bookSST: sst }));
}
const 読み戻す = (bytes) => { const w = XLSX.read(bytes, { type: 'array' }); return w.Sheets[w.SheetNames[0]]; };
/** 並べ替え＝マスを 丸ごと 入れ替える（book.html の 画面の 並べ替えと 同じ形） */
function 入れ替える(d, a, b) { const x = d[a]; d[a] = d[b]; d[b] = x; }

async function 試す(壊し) {
  const { XlsxEdit, H, BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes, name = 'x.xlsx') => { BookOpen.reset(); return BookOpen.openFile(fakeFile(name, bytes)); };
  const 保存 = async (r) => { const res = await BookOpen.saveOpened(r.sheets); return res.bytes || res; };

  await T('T1 字の 001 と 5 が 入れ替わる ⇒ A1 数 5・A2 字 001（前は A2 が 数 1）', async () => {
    const r = await 開く(本(['001', 5, 7]));
    入れ替える(r.sheets[0].data, '0,0', '1,0');
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.t, 'n', 'A1 型'); eq(ws.A1.v, 5, 'A1');
    eq(ws.A2.t, 's', 'A2 型'); eq(ws.A2.v, '001', 'A2'); eq(ws.A3.v, 7, 'A3');
  });

  const 字たち = ['1,234', '=B2', '1e3', 'TRUE', '#abc', '#N/A', '2026/8/1', '１２３'];
  await T('T2 8種の 字が 数と 入れ替わる ⇒ 字は t:s の 同じ 字・数は 数', async () => {
    const 数たち = 字たち.map((_, i) => 100 + i);
    const r = await 開く(本(字たち.concat(数たち)));
    const d = r.sheets[0].data, n = 字たち.length;
    for (let i = 0; i < n; i++) 入れ替える(d, i + ',0', (i + n) + ',0');
    const ws = 読み戻す(await 保存(r));
    for (let i = 0; i < n; i++) {
      eq(ws['A' + (i + 1)].t, 'n', 'A' + (i + 1) + ' 型'); eq(ws['A' + (i + 1)].v, 100 + i, 'A' + (i + 1));
      eq(ws['A' + (i + 1 + n)].t, 's', 'A' + (i + 1 + n) + ' 型 ' + 字たち[i]); eq(ws['A' + (i + 1 + n)].v, 字たち[i], 'A' + (i + 1 + n));
    }
  });

  await T('T3 同じ 番地で 数 1 と 字 001 が 入れ替わる ⇒ 2つとも 変わった（窓の 数＝書いた 数）', async () => {
    const r = await 開く(本([1, '001']));
    入れ替える(r.sheets[0].data, '0,0', '1,0');
    const ch = BookOpen.changedCells(r.sheets[0]);
    eq(Object.keys(ch).sort().join(' '), '0,0 1,0', '変わった 番地');
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.t, 's', 'A1 型'); eq(ws.A1.v, '001', 'A1'); eq(ws.A2.t, 'n', 'A2 型'); eq(ws.A2.v, 1, 'A2');
  });

  await T('T4 触らない 本 ⇒ 変わった 0・出る バイト列は 元と 同じ', async () => {
    const b = 本(['001', 5, '#abc', '=B2', ' 12']);
    const r = await 開く(b);
    eq(Object.keys(BookOpen.changedCells(r.sheets[0])).length, 0, '変わった');
    const out = await 保存(r);
    eq(Buffer.compare(Buffer.from(out), Buffer.from(b)), 0, 'バイト列');
  });

  await T('T5 .xlsb：動いた 字 001 を 数 1 で 書かない・入りません に 1回だけ 数える・数は 書く', async () => {
    const r = await 開く(本(['001', 5, 7], true, 'xlsb'), 'x.xlsb');
    入れ替える(r.sheets[0].data, '0,0', '1,0');
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.v, 5, 'A1 数は 書く');
    if (ws.A2.t === 'n' && ws.A2.v === 1) throw new Error('A2 が 数 1 で 書かれた');
    const 数え = H.入らない物を数える(['S'], r.sheets, {}, 'xlsb', BookOpen.changedCells);
    eq(数え.件, 1, '入りません の 件（2重に 数えない）');
    if (H.言葉(数え).indexOf('元の 値が そのまま 残ります') < 0) throw new Error('元の 値が 残る と 言わない: ' + H.言葉(数え));
    eq(H.入らない物を数える(['S'], r.sheets, {}, 'xlsx', BookOpen.changedCells).件, 0, 'xlsx は 書ける');
  });

  await T('T7 字と 字の 入れ替わり（001⇔1・" 12"⇔12）⇒ 4つとも 書く・字の まま', async () => {
    const r = await 開く(本(['001', '1', ' 12', '12']));
    const d = r.sheets[0].data;
    入れ替える(d, '0,0', '1,0'); 入れ替える(d, '2,0', '3,0');
    eq(Object.keys(BookOpen.changedCells(r.sheets[0])).length, 4, '変わった 数');
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.v, '1', 'A1'); eq(ws.A2.v, '001', 'A2'); eq(ws.A3.v, '12', 'A3'); eq(ws.A4.v, ' 12', 'A4');
    for (const a of ['A1', 'A2', 'A3', 'A4']) eq(ws[a].t, 's', a + ' 型');
  });

  await T('T8 sharedStrings.xml の 無い 本に 字を 書く ⇒ 開き直せる・字の まま', async () => {
    const b = 本(['001', 5], false);
    const zip = ZipSurgeon.read(b);
    eq(zip.names().includes('xl/sharedStrings.xml'), false, '作り物に sharedStrings が 無い 事');
    const r = await 開く(b);
    入れ替える(r.sheets[0].data, '0,0', '1,0');
    const ws = 読み戻す(await 保存(r));
    if (!ws) throw new Error('開き直せない（板が 読めない）');
    eq(ws.A1.v, 5, 'A1'); eq(ws.A2.t, 's', 'A2 型'); eq(ws.A2.v, '001', 'A2');
  });

  await T('T9 一覧外の 誤り（#GETTING_DATA）は 触らねば 0・動けば b1 の 通り t:e', async () => {
    const ws0 = { '!ref': 'A1:A3', A1: { t: 'e', v: 43, w: '#GETTING_DATA' }, A2: { t: 's', v: '001' }, A3: { t: 'n', v: 7 } };
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws0, 'S');
    const r = await 開く(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true })));
    eq(Object.keys(BookOpen.changedCells(r.sheets[0])).length, 0, '触らない');
    入れ替える(r.sheets[0].data, '0,0', '1,0');
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.t, 's', 'A1 型'); eq(ws.A1.v, '001', 'A1'); eq(ws.A2.t, 'e', 'A2 型'); eq(ws.A2.w, '#GETTING_DATA', 'A2');
  });

  await T('T10 式の 答えの #REF! は 今まで 通り 書かない', async () => {
    const r = await 開く(本([5, 7]));
    r.sheets[0].data['0,0'] = { v: '', f: '=1/0+#REF!', d: '#REF!' };
    eq(Object.keys(BookOpen.changedCells(r.sheets[0])).length, 0, '式の 誤り');
  });

  await T('T11 最初の 操作の 前の 控えの 取り直し（book.html _人の操作の前）⇒ 並べ替え ⇒ 1打ち ⇒ 保存 でも 並べ替えが 残る', async () => {
    const r = await 開く(本(['001', 1, 7]));
    const sh = r.sheets[0];
    BookOpen.rebaseSheet(sh); BookOpen.rebaseSheet(sh, {});   /* loadSheetIntoEngine と _控えを取り直す の 2回 */
    eq(Object.keys(BookOpen.changedCells(sh)).length, 0, '取り直し 直後');
    入れ替える(sh.data, '0,0', '1,0');
    sh.data['2,0'] = { v: 9, f: '9', d: '9' };                 /* 打った（d字 は 付かない） */
    const ws = 読み戻す(await 保存(r));
    eq(ws.A1.t, 'n', 'A1 型'); eq(ws.A1.v, 1, 'A1');
    eq(ws.A2.t, 's', 'A2 型'); eq(ws.A2.v, '001', 'A2');
    eq(ws.A3.v, 9, 'A3');
  });

  await T('T12 字の 00123 を F2＋Enter で 何も 変えずに 確定（d字 が 消える）⇒ 変わった 0・バイト列 同じ（本番前 止め S1・前は 数 123 で 書いた）', async () => {
    const b = 本(['00123', 5]);
    const r = await 開く(b);
    const sh = r.sheets[0];
    BookOpen.rebaseSheet(sh); BookOpen.rebaseSheet(sh, {});
    sh.data['0,0'] = { v: '00123', f: '00123', d: '00123' };   /* book.html 11342 の 確定の 形（d字 無し） */
    eq(Object.keys(BookOpen.changedCells(sh)).length, 0, '変わった');
    const out = await 保存(r);
    eq(Buffer.compare(Buffer.from(out), Buffer.from(b)), 0, 'バイト列');
    sh.data['0,0'] = { v: '124', f: '124', d: '124' };         /* 違う 字を 打てば 今まで 通り 書く */
    eq(Object.keys(BookOpen.changedCells(sh)).join(' '), '0,0', '打ち直した');
  });

  return 失敗;
}

const 決め = [
  ['決め1 collectValues は 字の マスを 先に 見て t:s', { bookOpen: ["    if (字のマスか(sh.data[k])) {\n      return { v: String(val), t: 's' };", "    if (false) {\n      return { v: String(val), t: 's' };"] }],
  ['決め2 changedCells は 字が 絡むと 字の まま 比べる', { bookOpen: ['if (今字 || 前字) {', 'if (false) {'] }],
  ['決め3 前が 字の マスか を 見る', { bookOpen: ['前字 = !!控字[bk]', '前字 = false'] }],
  ['決め4 字の #.. を 飛ばさない', { bookOpen: ['if (今字) { 入れる(now); return; }', ''] }],
  ['決め5 開く 時に 字の 控えを 作る', { bookOpen: ["字の控え[nm + '|' + rc.r + ',' + rc.c] = true;", ''] }],
  ['決め6 取り直しで 字の 控えも 取り直す', { bookOpen: ["if (字のマスか(sh.data[k])) opened.字の控え[sh.name + '|' + k] = true;", 'if (false) {}'] }],
  ['決め7 開いた 時の 誤りは 字の マスで ない', { bookOpen: ["if (Object.prototype.hasOwnProperty.call(cell, '_元の誤り')) return false;", ''] }],
  ['決め8 .xlsb は 字の マスを 数で 書かない', { bookOpen: ["if (字のマスか(sh.data[k]) || (typeof val !== 'number' && (val === '' || isNaN(Number(val))))) { 飛ばした数++; return; }  // 数だけ扱う", "if (typeof val !== 'number' && (val === '' || isNaN(Number(val)))) { 飛ばした数++; return; }"] }],
  ['決め9 sharedStrings の 無い 本は inlineStr', { xlsxEdit: ["if (spec.t === 's' && !(book.sst && book.sst.xml)) {", 'if (false) {'] }],
  ['決め10 .xlsb の 字の マスを 入りません に 数える', { hairanai: ['if (字マス数) 中身.push', 'if (false) 中身.push'] }],
  ['決め12 前が 字で 全く 同じ 字は 変わっていない（S1）', { bookOpen: ["if (前字 && typeof now === 'string' && now === String(", "if (false && now === String("] }],
  ['決め11 字の マスは 誤りと 2重に 数えない（字か を 使う）', { hairanai: ['if ((字か2 && 字か2(d3[k])) ||', 'if (false ||'] }],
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
  console.log('\n緑（ji-no-masu-hozon）');
}
