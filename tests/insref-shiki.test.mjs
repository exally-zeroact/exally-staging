/* insref-shiki.test.mjs — ★行・列を 丸ごと 挿入／削除した時の 式の 書き換え（式をずらす の opt.挿入）★（INS-REF-1a0・2026-12-21）
 *
 *  真値 = tests/fixtures/insref-com-2026-12-21.out.txt（実Excel 16.0 を COM で 押して 読んだ 字・台本は 同じ名の .ps1.txt）
 *       ＋ tests/shiki-sashikomi.test.mjs の 実Excel 17通り（★そのファイルから 読む＝写さない★）
 *  ★期待の 字は 真値の ファイルから 読む★＝ここに 答えを 手で 書かない（式をずらす の 出力から 作らない）。
 *  ★E8 E9 は Excel が 形を 変える（A:XFD→$1:$1048576）＝うちは null（断る）が 正★
 *
 *  使い方: node tests/insref-shiki.test.mjs [--self-test]
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createRequire } from 'node:module';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');
const SELF = process.argv.includes('--self-test');
const require_ = createRequire(pathToFileURL(path.join(ROOT, 'package.json')));
const LIB = path.join(ROOT, 'lib/cond-format.js');
const OUT = fs.readFileSync(path.join(ROOT, 'tests/fixtures/insref-com-2026-12-21.out.txt'), 'utf8').split('\n');

/* ★押した 操作（台本 .ps1.txt の $IR3 等 と 同じ）★ 上＝0から */
const 操作 = {
  IR3: { 縦: true, 入れる: true, 上: 2, 幅: 1 }, IR35: { 縦: true, 入れる: true, 上: 2, 幅: 3 },
  DR3: { 縦: true, 入れる: false, 上: 2, 幅: 1 }, DR35: { 縦: true, 入れる: false, 上: 2, 幅: 3 },
  ICB: { 縦: false, 入れる: true, 上: 1, 幅: 1 }, DCB: { 縦: false, 入れる: false, 上: 1, 幅: 1 },
};
/* ★どの 行を どの 操作で 測ったか（台本の M 行と 同じ）★ S2＝Sheet2 の マス（式は板＝false） */
const ins1 = { I1: 'IR3', I2: 'IR3', I3: 'IR3', I4: 'IR3', I4b: 'IR3', I5: 'IR3', I6: 'IR3:S2', I7: 'IR3', I7b: 'IR3', I7c: 'IR3',
  I8: 'IR3:S2', I9: 'IR35', I10: 'IR3', I10b: 'IR3', I12: 'IR3', I13: 'IR3:S2', I14: 'IR3', I15: 'IR3',
  D1: 'DR3', D2: 'DR3', D3: 'DR3', D4: 'DR3', D5: 'DR3', D6: 'DR3', D7: 'DR35', D8: 'DR35', D9: 'DR3:S2', D10: 'DR3', D11: 'DR3', D13: 'DR3:S2' };
const ins2 = { I11: 'IR3', D12: 'DR3', C1: 'ICB', C2: 'ICB', C3: 'ICB', C4: 'ICB', C4b: 'ICB', C5: 'DCB', C6: 'DCB', C7: 'DCB', C8: 'DCB', C9: 'ICB' };
const ins3 = { E1: 'IR3', E2: 'IR35', E3: 'IR35', E4: 'DR3', E5: 'DR35', E6: 'DR35', E7: 'DR3', E8: 'ICB', E9: 'ICB', E10: 'IR3', E11: 'ICB' };
const ins7 = { K1: 'IR3', K2: 'DR3' };   /* ★Sheet1 の 式の 中の Sheet2! は 動かない★ */
const 形が変わる = { E8: 1, E9: 1 };

function 行たち() {
  const 出 = [];
  let 節 = 1;
  for (const l of OUT) {
    if (/^### ins3/.test(l)) 節 = 3; else if (/^### ins4/.test(l)) 節 = 4; else if (/^### ins7/.test(l)) 節 = 7;
    if (節 === 4) continue;
    let m;
    if (節 === 1 && (m = /^(\w+) (=.*?) @\S+ -> \S+ :: (=.*)$/.exec(l)) && ins2[m[1]]) {
      出.push({ 名: m[1], 式: m[2], 欲: m[3], 操: ins2[m[1]], 板名: 'Sheet1', 式は板: true });
    } else if (節 === 1 && (m = /^(\w+) (=.*?) :: (=.*)$/.exec(l)) && ins1[m[1]]) {
      const [操, 板] = ins1[m[1]].split(':');
      出.push({ 名: m[1], 式: m[2], 欲: m[3], 操, 板名: 'Sheet1', 式は板: 板 !== 'S2' });
    } else if (節 === 7 && (m = /^(\w+) (=.*?) :: (=.*)$/.exec(l)) && ins7[m[1]]) {
      出.push({ 名: m[1], 式: m[2], 欲: m[3], 操: ins7[m[1]], 板名: 'Sheet1', 式は板: true });
    } else if (節 === 3 && (m = /^(\w+) (=.*?) :: (=.*?) \(ok\)$/.exec(l)) && ins3[m[1]]) {
      出.push({ 名: m[1], 式: m[2], 欲: 形が変わる[m[1]] ? null : m[3], 操: ins3[m[1]], 板名: 'My Sheet', 式は板: false });
    }
  }
  /* ★shiki-sashikomi の 17通り（向き・どこ＝1から・消すか）★ */
  const st = fs.readFileSync(path.join(ROOT, 'tests/shiki-sashikomi.test.mjs'), 'utf8');
  const a = st.indexOf('const 実Excel = ['), b = st.indexOf('];', a);
  const 表 = Function('return ' + st.slice(a + 'const 実Excel = '.length, b + 1))();
  表.forEach(function (r, i) {
    出.push({ 名: 'G' + (i + 1), 式: r[0], 欲: r[4], 板名: 'Sheet1', 式は板: true,
      op: { 縦: r[1] === '行', 入れる: !r[3], 上: r[2] - 1, 幅: 1 } });
  });
  /* ★外の ファイルの 番地（[1]Sheet1!A6）は 動かさず、その 後の 自分の 番地は 追う★（本番前 taiketsu P2・2026-12-21）
     Excel の 決まり＝外の ブックの 番地は この ブックの 挿入で 変わらない・自分の 板の A6 は 3行目の 挿入で A7。COM の 真値ファイルに 外の 参照は 無い＝ここだけ 手で 書く */
  const 三行目 = { 縦: true, 入れる: true, 上: 2, 幅: 1 };
  [['X1', '=[1]Sheet1!A6+A6', '=[1]Sheet1!A6+A7'],
   ['X2', "='[Book.xlsx]Sheet1'!A6+A6", "='[Book.xlsx]Sheet1'!A6+A7"],
   ['X3', '=A6+[1]Sheet1!A6+A6', '=A7+[1]Sheet1!A6+A7'],
   ['X4', '=SUM([1]Sheet1!A6:A9,A6:A9)', '=SUM([1]Sheet1!A6:A9,A7:A10)'],
   ['X5', '=[1]Sheet1!A6+Sheet1!A6', '=[1]Sheet1!A6+Sheet1!A7']].forEach(function (x) {
    出.push({ 名: x[0], 式: x[1], 欲: x[2], 板名: 'Sheet1', 式は板: true, op: 三行目 });
  });
  return 出;
}

function 数える(libPath, 黙る) {
  const CF = require_(libPath);
  const 全 = 行たち();
  let 違い = [];
  for (const r of 全) {
    const op = Object.assign({}, r.op || 操作[r.操], { 板名: r.板名, 式は板: r.式は板 });
    let 得;
    try { 得 = CF.式をずらす(r.式, 0, 0, { 挿入: op }); } catch (e) { 得 = '★落ちた★ ' + e.message; }
    if (得 !== r.欲) 違い.push(r.名 + ' ' + r.式 + ' ... うち ' + JSON.stringify(得) + ' ／ 実Excel ' + JSON.stringify(r.欲));
  }
  if (!黙る) 違い.forEach(x => console.log('     ✗ ' + x));
  return { 数: 全.length, 違い: 違い.length };
}

console.log('\n[insref-shiki] ★行・列の 丸ごと 挿入／削除で 式が 実Excel と 同じに 書き換わるか★');
const 結果 = 数える(LIB, false);
let fail = 0;
/* ★行の 数が 減ったら 真値を 読み落としている★（I/D 30・ins2 12・E 11・K 2・17通り・外の 参照 X 5） */
if (結果.数 !== 77) { fail++; console.log('  ✗ 真値の 行数 ' + 結果.数 + '（77 の はず）'); }
if (結果.違い) fail++;
console.log((結果.違い ? '  ✗ ' : '  ✓ ') + 結果.数 + '通り中 違い ' + 結果.違い);

if (SELF) {
  console.log('[self-test] わざと壊して 赤くなるかを数える（★repo は読むだけ★）');
  const src = fs.readFileSync(LIB, 'utf8');
  const 壊し = [
    ['消しても #REF! に しない', "if (x < p + n) return '#REF!';", 'if (x < p + n) return p;'],
    ['範囲が 広がらない', 'b2 = b >= p ? Math.min(b + n, 挿.最後) : b;', 'b2 = a >= p ? Math.min(b + n, 挿.最後) : b;'],
    ['シート名を 見ない', 'return String(名).toLowerCase() === 挿.板名.toLowerCase();', 'return true;'],
    ['外の 番地の 後を ずらさない（P2）', 'if (直前は外 && 直前がシート) return false;', 'if (直前は外) return false;'],
    ['ずれ 0 で 早く 帰る', 'if (!行ずれ && !列ずれ && !挿) return src;', 'if (!行ずれ && !列ずれ) return src;'],
  ];
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'insref-'));
  壊し.forEach(function (k, i) {
    if (src.indexOf(k[1]) < 0) { fail++; console.log('  ✗ 壊す所が 見つからない: ' + k[0]); return; }
    const p = path.join(dir, 'cf' + i + '.js');
    fs.writeFileSync(p, src.replace(k[1], k[2]));
    const r = 数える(p, true);
    if (r.違い > 0) console.log('  ✓ 壊すと 赤: ' + k[0] + '（違い ' + r.違い + '）');
    else { fail++; console.log('  ✗ 壊しても 緑: ' + k[0]); }
  });
}
console.log(fail ? '\n[insref-shiki] 赤 ' + fail : '\n[insref-shiki] 緑');
process.exit(fail ? 1 : 0);
