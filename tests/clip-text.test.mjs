/* clip-text.test.mjs — ★写した時に OS へ 書く 字が 実Excel と 1字も 違わないか★（KIERU-2b-2x-b1・2026-12-21）
 *
 *  ★真値は 実Excel 16 の COM（Range.Copy の 後の text/plain）★＝紙 sadame_exally_kieru2b2x_b1 §1
 *  板は 下の 表（Excel に 入れた 物と 同じ 画面の 字）。隠した 行・列も Excel と 同じ 形で 置く。
 *
 *  使い方: node tests/clip-text.test.mjs
 *          node tests/clip-text.test.mjs --self-test   （lib を わざと 壊して 全部 赤に なるか）
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const LIB = process.env.EXALLY_CLIPTEXT_OVERRIDE || path.join(ROOT, 'lib/clip-text.js');
const ClipText = require(LIB);

const A = (s) => { const m = /^([A-Z]+)(\d+)$/.exec(s); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [Number(m[2]) - 1, c - 1]; };
/* 板＝{ 'A1': 画面の字 }・hiddenRows/hiddenCols は 1始まり/文字。UR/UC は 鍵の 最大（書式だけの マスも 鍵に 入れる＝Excel の UsedRange と 同じ） */
function 写す(板, 範囲, 隠し = {}) {
  const [a, b] = 範囲.split(':'); const [r1, c1] = A(a); const [r2, c2] = A(b || a);
  let UR = -1, UC = -1;
  for (const k of Object.keys(板)) { const [r, c] = A(k); UR = Math.max(UR, r); UC = Math.max(UC, c); }
  const hr = new Set((隠し.行 || []).map((n) => n - 1)), hc = new Set((隠し.列 || []).map((s) => A(s + '1')[1]));
  const 字 = (r, c) => { for (const k of Object.keys(板)) { const [rr, cc] = A(k); if (rr === r && cc === c) return 板[k]; } return ''; };
  return ClipText.作る({ r1, c1, r2, c2, UR, UC, 行が見えるか: (r) => !hr.has(r), 列が見えるか: (c) => !hc.has(c), 字 });
}

const 混ぜ = { A1: 'h1', B1: 'h2', A2: '2026/12/21', B2: '1234567', A3: '12.5%', B3: '34779.5', A4: 'a\tb', B4: 'x\ny',
  A5: '1.23457E+13', B5: '-5', A6: '#DIV/0!', B6: 'say "hi"', A7: '46377.5', B7: '0.3', A8: '', B8: 'last' };
const 二 = { B2: 'a', C3: 'b' };
const CASES = [
  ['混ぜ A1:B8（xlcopy.ps1 all）', 混ぜ, 'A1:B8', {}, 'h1\th2\r\n2026/12/21\t1234567\r\n12.5%\t34779.5\r\n"a\tb"\t"x\ny"\r\n1.23457E+13\t-5\r\n#DIV/0!\tsay "hi"\r\n46377.5\t0.3\r\n\tlast\r\n'],
  ['手で隠した 行3（manual-hidden-row3）', 混ぜ, 'A1:B5', { 行: [3] }, 'h1\th2\r\n2026/12/21\t1234567\r\n"a\tb"\t"x\ny"\r\n1.23457E+13\t-5\r\n'],
  ['隠した 列B（hidden-colB・使った列は A:B）', { A1: 'h1', B1: 'h2', A2: '2026/12/21', B2: '1234567' }, 'A1:C2', { 列: ['B'] }, 'h1\r\n2026/12/21\r\n'],
  ['絞り込み 行3（filtered）', { C1: 'h', C2: 'a', C3: 'b', C4: 'a' }, 'C1:C4', { 行: [3] }, 'h\r\na\r\na\r\n'],
  ['1マス（single）', { D1: 'only' }, 'D1', {}, 'only\r\n'],
  ['使った範囲の 外の 1マス（empty-single）', { D1: 'only' }, 'E1', {}, '\r\n'],
  ['" と タブ（fmts A6）', { A6: 'q"x\ty' }, 'A6', {}, '"q""x\ty"\r\n'],
  ['頭の 空白・" だけ（space-quote）', { F1: ' lead', F2: '"q' }, 'F1:F2', {}, ' lead\r\n"q\r\n'],
  ['\\r だけ（lone-cr）', { G1: 'r\rs' }, 'G1', {}, '"r\rs"\r\n'],
  ['始まりは 削らない（box A1:E6・使った B2:C3）', 二, 'A1:E6', {}, '\t\t\r\n\ta\t\r\n\t\tb\r\n'],
  ['全部 外（outside D5:E6）', 二, 'D5:E6', {}, '\r\n'],
  ['行は 中・列は 外（E2:F3）', 二, 'E2:F3', {}, '\r\n\r\n'],
  ['列は 中・行は 外（B5:C6）', 二, 'B5:C6', {}, '\t\r\n'],
  ['隠れた 行だけ（only-hidden-row）', 二, 'B2:C2', { 行: [2] }, '\r\n'],
  ['書式だけの マスが 使った範囲を 広げる（fmt-extends・E8）', { ...二, E8: '' }, 'A1:F9', {}, '\t\t\t\t\r\n\ta\t\t\t\r\n\t\tb\t\t\r\n' + '\t\t\t\t\r\n'.repeat(5)],
  ['列 まるごと（whole-colA）', { ...二, E8: '' }, 'A1:A1048576', {}, '\r\n'.repeat(8)],
  ['ゼロを 隠す 板・;;; の 7（zeros-hidden）', { A1: '', B1: '2', C1: '' }, 'A1:C1', {}, '\t2\t\r\n'],
];

let fail = 0;
for (const [name, 板, 範囲, 隠し, want] of CASES) {
  const got = 写す(板, 範囲, 隠し);
  if (got === want) console.log('  ok  ' + name);
  else { fail++; console.log('  ★NG★ ' + name + '\n      want ' + JSON.stringify(want) + '\n      got  ' + JSON.stringify(got)); }
}
console.log('\n[clip-text] ' + (CASES.length - fail) + '/' + CASES.length + ' 実Excel と 同じ');

if (process.argv.includes('--self-test')) {
  const { spawnSync } = await import('node:child_process');
  const os = await import('node:os');
  const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'exally-cliptext-'));
  const orig = fs.readFileSync(path.join(ROOT, 'lib/clip-text.js'), 'utf8');
  const BREAKS = [
    ['s1 包まない', (s) => s.replace("if (/[\\t\\r\\n]/.test(s)) return '\"' + s.replace(/\"/g, '\"\"') + '\"';", '')],
    ['s2 " を 重ねない', (s) => s.replace(".replace(/\"/g, '\"\"')", '')],
    ['s3 最後の 行に \\r\\n を 付けない', (s) => s.replace("return out.length ? out.join('') : '\\r\\n';", "return out.length ? out.join('').replace(/\\r\\n$/, '') : '\\r\\n';")],
    ['s4 始まりを 削る（空の 頭の 行を 落とす）', (s) => s.replace('if (!o.行が見えるか(r)) continue;', 'if (!o.行が見えるか(r)) continue; if (r === o.r1 && r < o.UR) { var 空 = true; for (var j = 0; j < cols.length; j++) if (o.字(r, cols[j]) !== "") 空 = false; if (空) continue; }')],
    ['s5 隠れた 行も 入れる', (s) => s.replace('if (!o.行が見えるか(r)) continue;', '')],
    ['s6 1行・1列を 残さない', (s) => s.replace('var r2 = Math.max(o.r1, Math.min(o.r2, o.UR));', 'var r2 = Math.min(o.r2, o.UR);')],
  ];
  let red = 0;
  for (const [name, brk] of BREAKS) {
    const bad = brk(orig);
    if (bad === orig) { console.log('  ★置換できず★  ' + name); continue; }
    const f = path.join(TMP, 'clip-text.js'); fs.writeFileSync(f, bad, 'utf8');
    const env = { ...process.env, EXALLY_CLIPTEXT_OVERRIDE: f };
    const isRed = spawnSync(process.execPath, [fileURLToPath(import.meta.url)], { encoding: 'utf8', env }).status !== 0;
    if (isRed) { red++; console.log('  赤くなった  ' + name); } else console.log('  ★素通り★  ' + name);
  }
  try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (e) { /* 消せなくても 数は 済んでいる */ }
  console.log('\n  ' + red + '/' + BREAKS.length + ' 通りで 赤くなった');
  process.exit(!fail && red === BREAKS.length ? 0 : 1);
}
process.exit(fail ? 1 : 0);
