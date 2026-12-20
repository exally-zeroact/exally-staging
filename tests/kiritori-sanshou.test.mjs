// kiritori-sanshou.test.mjs ★切り取り→貼り付けの 参照の 動き★（CUT-1・2026-12-21）
//   正解は 実Excel 16.0 を COM で 押して 測った 行だけ（式をずらす の 出力を 正にしない）。
//   列全体・行全体・3D が 動く 時は 測っていない＝★できない（断る）★を 正にする。
//   --self-test：lib/cond-format.js の 写しを 1か所ずつ 壊して 赤に なるかを 数える（repo は 読むだけ）
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const 元の字 = fs.readFileSync(path.join(ROOT, 'lib/cond-format.js'), 'utf8');
const BOOK = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');

function 読む(字) {
  const ctx = { module: { exports: {} } };
  ctx.globalThis = ctx;
  vm.runInNewContext(字, ctx);
  return ctx.module.exports;
}
const 列 = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
function 箱(a) {
  let m;
  if ((m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a))) return { r1: +m[2], c1: 列(m[1]), r2: +(m[4] || m[2]), c2: 列(m[3] || m[1]) };
  if ((m = /^([A-Z]+):([A-Z]+)$/.exec(a))) return { r1: 1, r2: 1048576, c1: 列(m[1]), c2: 列(m[2]) };
  if ((m = /^(\d+):(\d+)$/.exec(a))) return { r1: +m[1], r2: +m[2], c1: 0, c2: 16383 };
  throw new Error('box ' + a);
}
function 先の箱(元, d) {
  const p = 箱(d);
  return { r1: p.r1, c1: p.c1, r2: p.r1 + (元.r2 - 元.r1), c2: p.c1 + (元.c2 - 元.c1) };
}
/* [名, 式, 元, 先, 正解]（正解 null＝できない＝断る） */
const 行 = [
  ['E1', '=A1', 'B1', 'D5', '=A1'], ['E2', '=A1', 'A1', 'A5', '=A5'], ['E3', '=A1', 'A1:B1', 'A5', '=A5'],
  ['E5', '=$A$1+A1', 'A1', 'A5', '=$A$5+A5'], ['E6', '=SUM(A1:A3)', 'A1', 'A9', '=SUM(A1:A3)'],
  ['E6b', '=SUM(A1:A3)', 'A1:A3', 'A9', '=SUM(A9:A11)'], ['E6c', '=SUM(A1:A3)', 'A3', 'A9', '=SUM(A1:A9)'],
  ['E7', '=A5', 'A1', 'A5', '=#REF!'], ['E8', '=A1+A3', 'A1:A3', 'A2', '=A2+A4'], ['E8s', '=SUM(A1:A3)', 'A1:A3', 'A2', '=SUM(A2:A4)'],
  ['E9', '=A1*2', 'A2', 'C9', '=A1*2'], ['E11', '=SUM(A:A)', 'A1', 'B5', '=SUM(A:A)'],
  ['R1', '=SUM(A1:A3)', 'A1', 'A9', '=SUM(A1:A3)'], ['R1b', '=SUM(A1:A3)', 'A1', 'C9', '=SUM(A1:A3)'],
  ['R2', '=SUM(A1:A3)', 'A3', 'A9', '=SUM(A1:A9)'], ['R3', '=SUM(A1:A3)', 'A3', 'B9', '=SUM(A1:A3)'],
  ['R4', '=SUM(A1:A3)', 'A2:A3', 'A9', '=SUM(A1:A10)'], ['R5', '=SUM(A1:A3)', 'A1:A2', 'A9', '=SUM(A1:A3)'],
  ['R5b', '=SUM(A2:A4)', 'A2', 'A9', '=SUM(A2:A4)'], ['R6', '=SUM(A1:B3)', 'A3:B3', 'A9', '=SUM(A1:B9)'],
  ['R6b', '=SUM(A1:B3)', 'A3', 'A9', '=SUM(A1:B3)'], ['R6c', '=SUM(A1:B3)', 'B1:B3', 'D1', '=SUM(A1:D3)'],
  ['R6d', '=SUM(A1:B3)', 'A1:A3', 'D1', '=SUM(A1:B3)'], ['R7', '=SUM(A1:A3)', 'A1:A4', 'C1', '=SUM(C1:C3)'],
  ['R8', '=SUM(A1:A3)', 'A3', 'A2', '=SUM(A1:A2)'], ['R9', '=A1:A3', 'A1:A3', 'C5', '=C5:C7'],
  ['R10', '=SUM(A1:A3)', 'A2', 'A9', '=SUM(A1:A3)'],
  ['D1', '=SUM(A5:A6)', 'A1', 'A5', '=SUM(A5:A6)'], ['D2', '=SUM(A5:A6)', 'A1:A2', 'A5', '=SUM(#REF!)'],
  ['D3', '=SUM(A4:A6)', 'A1', 'A5', '=SUM(A4:A6)'], ['D4', '=A5+$A$5', 'B1', 'A5', '=#REF!+#REF!'],
  ['W1', '=SUM(A:A)', 'A:A', 'C:C', null], ['W2', '=A1', 'A:A', 'C:C', '=C1'],
  ['W3a', '=SUM(1:1)', '1:1', '12:12', null], ['W3b', '=A1', '1:1', '12:12', '=A12'], ['W3c', '=SUM(1:2)', '2:2', '12:12', null],
  ['W4', '=SUM(A2:A3)', 'A3', 'A1', '=SUM(A2:A3)'], ['W5', '=SUM(A2:A4)', 'A4', 'A1', '=SUM(A2:A4)'],
  ['W6', "=Sheet1!A1+'Sheet1'!A2", 'A1:A2', 'C5', "=Sheet1!C5+'Sheet1'!C6"],
  ['W7', '=SUM(A1:A3,A2)', 'A2', 'C5', '=SUM(A1:A3,C5)'], ['W8', '=SUM(A1:A3)', 'A3', 'A3', '=SUM(A1:A3)'],
  ['T1', '=SUM(A2:A4)', 'A2', 'A1', '=SUM(A1:A4)'], ['T1b', '=SUM(A3:A5)', 'A3', 'A1', '=SUM(A1:A5)'],
  ['T2', '=SUM(A2:A4)', 'A2', 'C1', '=SUM(A2:A4)'], ['T3', '=SUM(B1:D1)', 'B1', 'A1', '=SUM(A1:D1)'],
  ['T3b', '=SUM(B1:D2)', 'B1:B2', 'A1', '=SUM(A1:D2)'], ['T4', '=SUM(A2:A4)', 'A2', 'A3', '=SUM(A3:A4)'],
  ['T5', '=SUM(A2:A4)', 'A4', 'A6', '=SUM(A2:A6)'], ['T7', '=SUM(B1:D1)', 'D1', 'G1', '=SUM(B1:G1)'],
  ['O1', '=A4', 'A1:A3', 'A2', '=#REF!'], ['O2', '=SUM(A3:A4)', 'A1:A3', 'A2', '=SUM(A4:A4)'],
  ['F1', '=A5', 'A1:B1', 'A5', '=#REF!'], ['F2', '=A6', 'A1:B1', 'A5', '=A6'],
  ['N1', '=Sheet1!$A$1', 'A1', 'A5', '=Sheet1!$A$5'], ['N1b', '=Sheet1!$A$1:$A$3', 'A1', 'A5', '=Sheet1!$A$1:$A$3'],
];
/* 測っていない形の 決め（紙 §1(1)）：他のシート名は そのまま・字・[@x]・名前は 触らない・3D は できない */
const 決め = [
  ['他シート', '=Sheet2!A1', 'A1', 'A5', '=Sheet2!A1'],
  ['字', '="A1"&A1', 'A1', 'A5', '="A1"&A5'],
  ['構造化', '=T1[@x]+A1', 'A1', 'A5', '=T1[@x]+A5'],
  ['関数名', '=LOG10(A1)', 'A1', 'A5', '=LOG10(A5)'],
  ['大小', '=sheet1!A1', 'A1', 'A5', '=sheet1!A5'],
  ['3D', '=SUM(Sheet1:Sheet3!A1)', 'A1', 'A5', null],
  ["3Dq", "=SUM('Sheet1:Sheet3'!A1)", 'A1', 'A5', null],
  ['3D外', '=SUM(Sheet1:Sheet3!Z9)', 'A1', 'A5', '=SUM(Sheet1:Sheet3!Z9)'],
  ['列外', '=SUM(C:C)', 'A1', 'A5', '=SUM(C:C)'],
  ['列当', '=SUM(A:A)', 'A1:B1', 'A5', null],
  ['ずれ0', '=A1', 'A1', 'A1', '=A1'],
];
function 走る(api) {
  let pass = 0, fail = 0; const NG = [];
  for (const [名, 式, 元s, 先s, 正] of 行.concat(決め)) {
    const 元 = 箱(元s), 先 = /:/.test(元s) && !/\d/.test(元s) || /^\d+:\d+$/.test(元s) ? 箱(先s) : 先の箱(元, 先s);
    const 動 = { 元, 先, 元シート名: 'Sheet1', 式は元シート: true };
    let 出;
    try { 出 = api.式をずらす(式, 先.r1 - 元.r1, 先.c1 - 元.c1, { 動かす: 動 }); } catch (e) { 出 = 'THROW ' + e.message; }
    const got = 動.できない ? null : 出;
    if (got === 正) pass++; else { fail++; NG.push(名 + ' ' + 式 + ' cut ' + 元s + '->' + 先s + ' got ' + JSON.stringify(got) + ' want ' + JSON.stringify(正)); }
  }
  /* 式は元シート false＝シート名の無い番地は 他の板の物 */
  const 動2 = { 元: 箱('A1'), 先: 箱('A5'), 元シート名: 'Sheet1', 式は元シート: false };
  const o2 = api.式をずらす('=A1+Sheet1!A1', 4, 0, { 動かす: 動2 });
  if (o2 === '=A1+Sheet1!A5' && !動2.できない) pass++; else { fail++; NG.push('他の板 got ' + o2); }
  /* 動かす が 無い時は 今まで通り ずらす（写す・埋める） */
  const o3 = api.式をずらす('=A1', 1, 1);
  if (o3 === '=B2') pass++; else { fail++; NG.push('写す got ' + o3); }
  return { pass, fail, NG };
}
/* V1b：見張る 置き場が 本当に 在るか（名前を 変えたら 赤） */
function 置き場(book) {
  const 要る = ['condFormats', 'validations', 'sparklines', 'allowEdit', 'objects', 'tables'];
  const m = /板の鍵の行き先\s*=\s*\{([\s\S]*?)\};/.exec(book);
  const NG = [];
  if (!m) NG.push('板の鍵の行き先 が無い');
  else for (const k of 要る) if (!new RegExp('\\b' + k + '\\s*:').test(m[1])) NG.push('板の鍵の行き先 に ' + k + ' が無い');
  if (!/var 名前の箱\s*=/.test(book)) NG.push('var 名前の箱 が無い');
  if (!/return\s*\{[^}]*全部:\s*全部/.test(fs.readFileSync(path.join(ROOT, 'lib/named-ranges.js'), 'utf8'))) NG.push('named-ranges.js 作る() が 全部 を返さない');
  return NG;
}

if (!SELF) {
  const r = 走る(読む(元の字));
  for (const x of r.NG) console.log('  NG   ' + x);
  const v1b = 置き場(BOOK);
  for (const x of v1b) console.log('  NG   V1b ' + x);
  console.log('kiritori-sanshou: ' + r.pass + ' ok / ' + (r.fail + v1b.length) + ' NG');
  process.exit(r.fail + v1b.length ? 1 : 0);
}
/* --self-test：壊して 赤に なるか */
const 壊し = [
  ['B1 全体を ずらす（前の形）', s => s.replace('var 動 = (opt && opt.動かす) || null;', 'var 動 = null;')],
  ['B6 端の決まり 無し', s => s.replace('if (!辺[k][1] || !中(辺[k][0], 元)) continue;', 'continue;')],
  ['B13 列全体を 断らない', s => s.replace("できない('列全体');", ';').replace("できない('行全体');", ';')],
  ['B14 #REF! を 端より 先', s => s.replace('    var 辺 = [', '    if (中(R, 先)) return \'#REF!\';\n    var 辺 = [')],
  ['B20 3D を 通す', s => s.replace("if (om && 三m) { できない('3D'); om = null; }", 'if (三m) om = null;')],
];
let 赤 = 0;
for (const [名, f] of 壊し) {
  const 字 = f(元の字);
  if (字 === 元の字) { console.log('  NG   壊せない ' + 名); continue; }
  let r; try { r = 走る(読む(字)); } catch (e) { r = { fail: 1 }; }
  if (r.fail) { 赤++; console.log('  ok   ' + 名 + ' -> 赤 ' + r.fail); } else console.log('  NG   ' + 名 + ' -> 緑のまま');
}
const 鍵壊し = 置き場(BOOK.replace('var 名前の箱', 'var 名前の箱X'));
if (鍵壊し.length) { 赤++; console.log('  ok   V1b 名前の箱 を 改名 -> 赤'); } else console.log('  NG   V1b 改名 -> 緑のまま');
console.log('kiritori-sanshou --self-test: ' + 赤 + '/' + (壊し.length + 1) + ' 赤');
process.exit(赤 === 壊し.length + 1 ? 0 : 1);
