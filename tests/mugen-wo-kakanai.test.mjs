/* mugen-wo-kakanai.test.mjs — ★開いた 本の 保存で 有限で ない 数（Infinity・-Infinity・NaN）を ファイルに 書かない★（2026-12-18 c0a v4）
 *
 * ★前に 起きて いた 事（テスト線 458029eb）★
 *   js/book-open.js collectValues は 字の 'Infinity' '1e400' を !isNaN(Number()) で 数に して <v>Infinity</v> を 書いた。
 *   ⇒ ★Excel が 開けない ファイル★（COM で 測った・scratchpad 879258140627/tk/o2.ps1。1e308 は 開ける）。
 *   （.xlsb の 側は 別の 件 c0a-xlsb＝ここでは 見ない）
 * ★決め（紙 sadame_exally_mugen_c0a_xlsx_2026-12-18.md）★
 *   字で Number() が 有限で ない 物 ⇒ 字の まま（Excel も 'Infinity' '1e400' は 字）。
 *   式の 数の 答え・数の マスで 有限で ない 物 ⇒ Excel の #NUM!（t:e）。答えが 字の 式（d字）は 字。
 *   期待値は ★手で 書いた★。
 *
 * 使い方: node tests/mugen-wo-kakanai.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const XlsbJitai = require(path.join(ROOT, 'lib/xlsb-jitai.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}) {
  const 読み込む = (file, 壊, req) => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む(file, 壊))(m, req, {});
    return m.exports;
  };
  const XlsxEdit = 読み込む('lib/xlsx-edit.js', 壊し.xlsxEdit, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p));
  const XlsbEdit = 読み込む('lib/xlsb-edit.js', 壊し.xlsbEdit, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p));
  const H = 読み込む('lib/hairanai.js', 壊し.hairanai, () => AT);
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, XlsbEdit, H, BookOpen: box.__BookOpen };
}

const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
function 本(cells, bookType = 'xlsx') {
  const ws = { '!ref': 'A1:A' + cells.length };
  cells.forEach((v, i) => { ws['A' + (i + 1)] = typeof v === 'number' ? { t: 'n', v } : { t: 's', v }; });
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'S');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType, bookSST: true }));
}
const 読み戻す = (bytes) => { const w = XLSX.read(bytes, { type: 'array' }); return w.Sheets[w.SheetNames[0]]; };
const 板の字 = async (bytes) => {
  const z = ZipSurgeon.read(bytes);
  const n = z.names().filter((x) => /^xl\/worksheets\/sheet\d+\.xml$/.test(x));
  let s = ''; for (const x of n) s += await z.text(x); return s;
};
const 打つ = (s) => ({ v: s, f: s, d: s });                         /* 打った 字（book.html の 確定の 形） */
const 式 = (v, d) => ({ v, f: '=A9*1E308', d });                    /* 式の 答え */

async function 試す(壊し) {
  const { XlsxEdit, XlsbEdit, H, BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (!Object.is(a, b)) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes, name = 'x.xlsx') => { BookOpen.reset(); return BookOpen.openFile(fakeFile(name, bytes)); };
  const 保存 = async (r) => { const res = await BookOpen.saveOpened(r.sheets); return res.bytes || res; };
  const 壊れ字 = (xml) => { const m = xml.match(/<v>-?(Infinity|NaN)<\/v>/); if (m) throw new Error('壊れた ファイル: ' + m[0]); };

  await T('M1 打った 字 Infinity・-Infinity・1e400・-1e400 ⇒ 字の まま t:s（前は <v>Infinity</v>）', async () => {
    const 字 = ['Infinity', '-Infinity', '1e400', '-1e400'];
    const r = await 開く(本([1, 2, 3, 4, 5]));
    字.forEach((s, i) => { r.sheets[0].data[i + ',0'] = 打つ(s); });
    const out = await 保存(r);
    壊れ字(await 板の字(out));
    const ws = 読み戻す(out);
    字.forEach((s, i) => { eq(ws['A' + (i + 1)].t, 's', 'A' + (i + 1) + ' 型'); eq(ws['A' + (i + 1)].v, s, 'A' + (i + 1)); });
    eq(ws.A5.v, 5, 'A5 触らない');
  });

  await T('M2 数の Infinity・-Infinity・NaN（値の マス）⇒ #NUM!（t:e）', async () => {
    const r = await 開く(本([1, 2, 3, 4]));
    [Infinity, -Infinity, NaN].forEach((v, i) => { r.sheets[0].data[i + ',0'] = { v, f: '', d: String(v) }; });
    const out = await 保存(r);
    壊れ字(await 板の字(out));
    const ws = 読み戻す(out);
    for (const a of ['A1', 'A2', 'A3']) { eq(ws[a].t, 'e', a + ' 型'); eq(ws[a].w, '#NUM!', a); }
    eq(ws.A4.v, 4, 'A4 触らない');
  });

  await T('M3 式の 数の 答え Infinity ⇒ #NUM!・式の 答え abc と 打った NaN ⇒ 字の まま', async () => {
    const r = await 開く(本([1, 2, 3]));
    const d = r.sheets[0].data;
    d['0,0'] = 式(Infinity, 'Infinity'); d['1,0'] = 式('abc', 'abc'); d['2,0'] = 打つ('NaN');
    const out = await 保存(r);
    壊れ字(await 板の字(out));
    const ws = 読み戻す(out);
    eq(ws.A1.t, 'e', 'A1 型'); eq(ws.A1.w, '#NUM!', 'A1');
    eq(ws.A2.t, 's', 'A2 型'); eq(ws.A2.v, 'abc', 'A2');
    eq(ws.A3.t, 's', 'A3 型'); eq(ws.A3.v, 'NaN', 'A3');
  });

  await T('M3c 答えが 字の 式（d字）の Infinity ⇒ 字の まま（元の 板と 足した 板）', async () => {
    const r = await 開く(本([1, 2]));
    r.sheets[0].data['0,0'] = Object.assign(式('Infinity', 'Infinity'), { d字: true });
    r.sheets.push({ name: 'N', data: { '0,0': Object.assign(式('Infinity', 'Infinity'), { d字: true }), '1,0': 打つ('-1e400'), '2,0': { v: NaN, f: '', d: 'NaN' } } });
    const out = await 保存(r);
    壊れ字(await 板の字(out));
    const w = XLSX.read(out, { type: 'array' });
    eq(w.Sheets.S.A1.t, 's', 'S!A1 型'); eq(w.Sheets.S.A1.v, 'Infinity', 'S!A1');
    eq(w.Sheets.N.A1.t, 's', 'N!A1 型'); eq(w.Sheets.N.A1.v, 'Infinity', 'N!A1');
    eq(w.Sheets.N.A2.t, 's', 'N!A2 型'); eq(w.Sheets.N.A2.v, '-1e400', 'N!A2');
    eq(w.Sheets.N.A3.t, 'e', 'N!A3 型'); eq(w.Sheets.N.A3.w, '#NUM!', 'N!A3');
  });

  await T('M4 有限の 数は 今まで 通り（5・0・1e308・字の 5・1e-307・9.99999999999999e307）', async () => {
    const vals = [打つ('5'), { v: 0, f: '', d: '0' }, 打つ('1e308'), 打つ('1e-307'), { v: 9.99999999999999e307, f: '', d: '' }];
    const r = await 開く(本([7, 7, 7, 7, 7]));
    vals.forEach((c, i) => { r.sheets[0].data[i + ',0'] = c; });
    const ws = 読み戻す(await 保存(r));
    const exp = [5, 0, 1e308, 1e-307, 9.99999999999999e307];
    exp.forEach((v, i) => { eq(ws['A' + (i + 1)].t, 'n', 'A' + (i + 1) + ' 型'); eq(ws['A' + (i + 1)].v, v, 'A' + (i + 1)); });
  });

  await T('M5 XlsxEdit 直に 数の Infinity を 渡しても #NUM!（最後の 守り・setValues と 板を足す）', async () => {
    const book = await XlsxEdit.open(本([1, 2]));
    await XlsxEdit.setValues(book, 'S', { A1: { v: Infinity, t: 'n' }, A2: { v: 'Infinity', t: 'n' } });
    XlsxEdit.板を足す(book, 'T', { A1: { v: -Infinity, t: 'n' }, A2: { v: 3, t: 'n' } });
    const sv = await XlsxEdit.save(book); const out = sv.bytes || sv;
    const xml = await 板の字(out);
    壊れ字(xml);
    const n = (xml.match(/t="e"><v>#NUM!<\/v>/g) || []).length;
    eq(n, 3, '#NUM! の 数');
    const w = XLSX.read(out, { type: 'array' });
    eq(w.Sheets.T.A2.v, 3, 'T!A2 有限は そのまま');
  });

  return 失敗;
}

const 決め = [
  ['決め1 数は 有限の 物だけ', { bookOpen: ["var num = typeof val === 'number' ? (isFinite(val) ? val : null)\n        : (val !== '' && isFinite(Number(val)) ? Number(val) : null);", "var num = typeof val === 'number' ? val : (val !== '' && !isNaN(Number(val)) ? Number(val) : null);"] }],
  ['決め2 式の 数の 答え・数の マスは #NUM!', { bookOpen: ["if ((式 && !c0.d字) || typeof val === 'number') 誤り = '#NUM!';", ''] }],
  ['決め3 式の 数の 答えだけ（d字 の 式は 字）', { bookOpen: ["if ((式 && !c0.d字) || typeof val === 'number')", "if (式 || typeof val === 'number')"] }],
  ['決め4 非有限か は ±Infinity だけ（NaN の 字は 字）', { bookOpen: ['return n === Infinity || n === -Infinity;', 'return !isFinite(n);'] }],
  ['決め5 setCell の 最後の 守り', { xlsxEdit: ['} else if (!isFinite(Number(spec.v))) {', '} else if (false) {'] }],
  ['決め6 板のxml の 最後の 守り', { xlsxEdit: ['} else if (!isFinite(Number(v))) {', '} else if (false) {'] }],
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
  console.log('\n緑（mugen-wo-kakanai）');
}
