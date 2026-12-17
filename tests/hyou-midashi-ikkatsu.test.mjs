/* hyou-midashi-ikkatsu.test.mjs — ★見出しの 名の決め（β2e・全口で共通）と 列名を まとめて 替える★（設計 exally-hyou-dougu/sekkei-2e-3.md）
 * 期待値は 実 Excel 16.0 COM の 実測（com-midashi-e-out.txt・com-midashi-e2-out.txt S1-S12）。1マス書くたびの 字の並び→名の並び で なぞる。
 * 使い方 node tests/hyou-midashi-ikkatsu.test.mjs [--self-test]（壊しても赤になるか） */
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const SRC = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
const TO = require(path.join(ROOT, 'lib', 'table-open.js'));
const SELF = process.argv.includes('--self-test');
let 赤 = 0;
const ok = (n, c, d) => { if (!c) { 赤++; console.log('  赤 ' + n + (d ? '  ' + d : '')); } else console.log('  ok ' + n); };
function grab(name, src) {
  const i = src.indexOf('function ' + name + '(');
  if (i < 0) throw new Error('無い: ' + name);
  let d = 0, j = src.indexOf('{', i);
  for (; j < src.length; j++) { if (src[j] === '{') d++; else if (src[j] === '}') { d--; if (!d) break; } }
  return src.slice(i, j + 1);
}
function 決め(src) { const ctx = {}; vm.runInNewContext(grab('_見出しの名を決める', src) + ';this.f=_見出しの名を決める;', ctx); return ctx.f; }

const 組 = [
  ['S1 置換 b→a（a,a）', ['a', 'a', 'c', 'd'], ['a', 'a2', 'c', 'd']],
  ['S2 置換 b→空', ['a', '', 'c', 'd'], ['a', '列1', 'c', 'd']],
  ['S3 部分 b→bx', ['a', 'bx', 'c', 'd'], ['a', 'bx', 'c', 'd']],
  ['S4 1つ目 A1=b', ['b', 'b', 'c', 'd'], ['b', 'b2', 'c', 'd']],
  ['S4 2つ目 B1=a', ['b', 'a', 'c', 'd'], ['b', 'a', 'c', 'd']],
  ['S6 2つ目 z,z', ['z', 'z', 'c', 'd'], ['z', 'z2', 'c', 'd']],
  ['S6 3つ目 z,z2,z', ['z', 'z2', 'z', 'd'], ['z', 'z2', 'z3', 'd']],
  ['S7/S8 A1=c（右の c が c2）', ['c', 'b', 'c', 'd'], ['c', 'b', 'c2', 'd']],
  ['S7 2つ目 B1=x', ['c', 'x', 'c2', 'd'], ['c', 'x', 'c2', 'd']],
  ['S9 c,c と 右に c2', ['c', 'c', 'c2', 'd'], ['c', 'c3', 'c2', 'd']],
  ['S10 空,空', ['', '', 'c', 'd'], ['列1', '列2', 'c', 'd']],
  ['S10 列1 が在る時に 列12 に しない', ['列1', '', 'c'], ['列1', '列2', 'c']],
  ['S11 B1=A（大小無視）', ['a', 'A', 'c', 'd'], ['a', 'A2', 'c', 'd']],
  ['S12 A1=A（大小だけ）', ['A', 'b', 'c', 'd'], ['A', 'b', 'c', 'd']],
  ['R p,q,c', ['p', 'q', 'c', 'd'], ['p', 'q', 'c', 'd']],
  ['右の 今の字も 避ける b,b,b2', ['b', 'b', 'b2'], ['b', 'b3', 'b2']],
];
const f = 決め(SRC);
for (const [n, 字, 期待] of 組) { const 出 = f(字); ok('名の決め ' + n, JSON.stringify(出) === JSON.stringify(期待), JSON.stringify(出)); }

/* 列名を まとめて 替える＝同時（入れ替え・3つ回し） */
const M = [
  ['入れ替え a↔b', '=Hyo[a]+Hyo[b]', { a: 'b', b: 'a' }, false, '=Hyo[b]+Hyo[a]'],
  ['3つ回し a→b→c→a', '=Hyo[a]&Hyo[b]&Hyo[c]', { a: 'b', b: 'c', c: 'a' }, false, '=Hyo[b]&Hyo[c]&Hyo[a]'],
  ['S8 a→c と c→c2 が 潰れない', '=SUM(Hyo[a])+SUM(Hyo[c])', { a: 'c', c: 'c2' }, false, '=SUM(Hyo[c])+SUM(Hyo[c2])'],
  ['[@] は 自分の表の中だけ', '=[@b]*1', { b: 'a2' }, true, '=[@a2]*1'],
  ['[@] 表の外は 触らない', '=[@b]*1', { b: 'a2' }, false, '=[@b]*1'],
  ['文字列の中は 触らない', '="Hyo[b]"&Hyo[b]', { b: 'q' }, false, '="Hyo[b]"&Hyo[q]'],
];
for (const [n, 式, 対, 自分, 期待] of M) { const 出 = TO.列名をまとめて替える(式, 'Hyo', 対, 自分); ok('まとめて替える ' + n, 出 === 期待, 出); }
ok('1組版（列名を替える）も 同じ', TO.列名を替える('=SUM(Hyo[b])', 'hyo', 'B', 'bb', false) === '=SUM(Hyo[bb])');

if (SELF) {
  /* 壊し：右の今の字を 避けない（S9 が c2 に なる）／左が勝たない */
  const 壊1 = 決め(SRC.replace("return !決めた[k] && !右[k];", "return !決めた[k];"));
  ok('(壊し) 右を 避けないと S9 が 赤', JSON.stringify(壊1(['c', 'c', 'c2', 'd'])) !== JSON.stringify(['c', 'c3', 'c2', 'd']));
  const 壊2 = 決め(SRC.replace("名 = '列' + n;", "名 = '列' + (n + 1);"));
  ok('(壊し) 列N を 1 から 数えないと S2 が 赤', JSON.stringify(壊2(['a', '', 'c'])) !== JSON.stringify(['a', '列1', 'c']));
}
console.log(赤 ? `\n${赤} 赤` : '\n全部 ok');
process.exit(赤 ? 1 : 0);
