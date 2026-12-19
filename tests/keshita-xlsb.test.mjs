/* keshita-xlsb.test.mjs — ★.xlsb で 消した マスは 消せない と 数えて 言う・窓は 空を （空） と 見せる★（2026-12-19 c0j-a2）
 *
 * ★前に 起きて いた 事（テスト線 40e82248 で 読んだ）★
 *   c0j-a で changedCells が 消した マスに '' を 返す。.xlsb の 保存（js/book-open.js saveXlsb）は '' を 飛ばす
 *   ＝★前の 値が ファイルに 黙って 残った★。書き出す 前の 窓は 「20 → 」と 後ろが 何も 出なかった。
 * ★決め（紙 sadame_exally_c0j_a2_xlsb_keshita）★ ファイルは 変えない（言うだけ）。lib/hairanai.js ①の4 で 数・どこ（板!A1）。
 *   _diffFmt は '' を （空） と 返す。期待は ★手で 書いた 値★。
 * 使い方: node tests/keshita-xlsb.test.mjs [--self-test]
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
const DiffPreview = require(path.join(ROOT, 'lib/diff-preview.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8').replace(/\r\n/g, '\n');   /* 行末を そろえて 壊す 所を 探す */
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js'))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
    return m.exports;
  })();
  const H = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/hairanai.js', 壊し.hairanai))(m, () => AT, {});
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js') + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  /* book.html の _diffFmt を そのまま 取り出す（fmtForDisplay・forDisplay は 無い＝String に 落ちる） */
  const html = 読む('book.html', 壊し.html);
  const m = html.match(/function _diffFmt\(v, cell\)\{[\s\S]*?\n\}\n/);
  if (!m) throw new Error('_diffFmt が 見つからない');
  const _diffFmt = new Function(m[0] + '; return _diffFmt;')();
  return { H, BookOpen: box.__BookOpen, _diffFmt };
}

const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
function 本(cells, bookType) {
  const ws = { '!ref': 'A1:B' + cells.length };
  cells.forEach((v, i) => { ws['A' + (i + 1)] = typeof v === 'number' ? { t: 'n', v } : { t: 's', v }; ws['B' + (i + 1)] = { t: 'n', v: i + 1 }; });
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'S');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType }));
}
const 読み戻す = (bytes) => { const w = XLSX.read(bytes, { type: 'array' }); return w.Sheets[w.SheetNames[0]]; };
const 空 = () => ({ v: '', f: '', d: '' });   /* ★book.html の Delete（setCell(r,c,'')）と 同じ 形★ */

async function 試す(壊し) {
  const { H, BookOpen, _diffFmt } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes, name) => { BookOpen.reset(); return BookOpen.openFile(fakeFile(name, bytes)); };
  const 保存 = async (r) => { const res = await BookOpen.saveOpened(r.sheets); return res.bytes || res; };
  const 消し = (出) => 出.中身.filter((x) => x.何.indexOf('消したマス') === 0);

  await T('K9 .xlsb で A2 を Delete ⇒ ①の4 数 1・どこ S!A2・言葉に 前の 値が 残る・ファイルの A2 は 20 の まま', async () => {
    const r = await 開く(本([10, 20, 30], 'xlsb'), 'x.xlsb');
    r.sheets[0].data['1,0'] = 空();
    const 出 = H.入らない物を数える(['S'], r.sheets, {}, 'xlsb', BookOpen.changedCells);
    const k = 消し(出);
    eq(k.length, 1, '①の4 の 行'); eq(k[0].数, 1, '数'); eq(k[0].どこ, 'S!A2', 'どこ');
    eq(出.件, 1, '件（字・誤りに 2重に 数えない）');
    if (H.言葉(出).indexOf('前の 値が 残ります') < 0) throw new Error('言葉に 無い: ' + H.言葉(出));
    eq(読み戻す(await 保存(r)).A2.v, 20, 'A2（.xlsb は 消せない＝前の 値）');
  });

  await T('K9a .xlsb で 字の マス A1 と B3 を Delete・鍵ごと 消した A3 ⇒ 数 3・どこ は 3つ（S!A1／S!B3／S!A3 の 順で 板の 中）', async () => {
    const r = await 開く(本(['abc', 20, 30], 'xlsb'), 'x.xlsb');
    const d = r.sheets[0].data;
    d['0,0'] = Object.assign(空(), { d字: true });   /* ★d字 が 残った 空でも 字に 数えない★ */
    d['2,1'] = 空(); delete d['2,0'];
    const 出 = H.入らない物を数える(['S'], r.sheets, {}, 'xlsb', BookOpen.changedCells);
    const k = 消し(出);
    eq(k.length, 1, '①の4 の 行'); eq(k[0].数, 3, '数');
    eq(k[0].どこ.split('／').sort().join(' '), 'S!A1 S!A3 S!B3', 'どこ');
    eq(出.件, 3, '件（字の マスに 数えない）');
  });

  await T('K9b .xlsx で A2 を Delete ⇒ ①の4 は 出ない（.xlsx は 消せる）', async () => {
    const r = await 開く(本([10, 20, 30], 'xlsx'), 'x.xlsx');
    r.sheets[0].data['1,0'] = 空();
    eq(消し(H.入らない物を数える(['S'], r.sheets, {}, 'xlsx', BookOpen.changedCells)).length, 0, '①の4');
  });

  await T('K9c 窓の 行 ⇒ 前 20・後 （空）（前は 後ろが 何も 出なかった）', async () => {
    const r = await 開く(本([10, 20, 30], 'xlsx'), 'x.xlsx');
    r.sheets[0].data['1,0'] = 空();
    const plan = DiffPreview.build({ sheets: r.sheets, changedCells: BookOpen.changedCells, base: BookOpen.current().base, edited: {}, format: _diffFmt });
    eq(plan.total, 1, '数'); const row = plan.sheets[0].rows[0];
    eq(row.addr, 'A2', '番地'); eq(row.before, '20', '前'); eq(row.after, '（空）', '後');
    eq(_diffFmt(null), '', 'null は 空の まま'); eq(_diffFmt(undefined), '', 'undefined は 空の まま'); eq(_diffFmt(0), '0', '0');
  });

  await T('K9d 足した 板の 消した マスは ①の4 に 数えない（元に 無い 板）', async () => {
    const r = await 開く(本([10, 20, 30], 'xlsb'), 'x.xlsb');
    const 足 = { name: 'N', data: { '0,0': 空() } };
    const 出 = H.入らない物を数える(['S'], r.sheets.concat([足]), {}, 'xlsb', (sh) => (sh.name === 'N' ? { '0,0': '' } : {}));
    eq(消し(出).length, 0, '①の4');
  });
  return 失敗;
}

const 決め = [
  ['決め1 .xlsb の 消した マスを 数えて 言う', { hairanai: ["if (消し数) 中身.push", "if (false) 中身.push"] }],
  ['決め2 消した マスは 字・誤りより 先に 見る', { hairanai: ["if (v3 === '') {", "if (false) {"] }],
  ['決め3 足した 板は 数えない', { hairanai: ["if (v3 === '') {\n            if (!元[s3.name]) return;", "if (v3 === '') {\n            if (false) return;"] }],
  ['決め4 窓は 空を （空） と 見せる', { html: ["if(v === '') return '（空）';", ''] }],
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
  console.log('\n緑（keshita-xlsb）');
}
