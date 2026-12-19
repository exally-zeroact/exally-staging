/* xlsb-shiki-no-ue-oto.test.mjs — ★.xlsb の 式の マスに 打った 数は 書かずに 数えて 言う★（2026-12-20 c0j-c1）
 *
 * ★前に 起きて いた 事（テスト線 33ecbebe・Excel16 COM で 測った）★
 *   B1(=A1*2) に 5 を 打って 保存 ⇒ 答えの 欄だけ 5・式は 残る ⇒ Excel が 計算し直すと 20＝★打った 数が 黙って 消えた★。
 *   D1（答えが 字の 式・記録 8）に 7 ⇒ 帯が「Excel で 開くと 直ります」（嘘＝7 は 消える）。
 *   書かなかった マス（字・''）の 値で うちが 計算した 下の 答え（H1）が ファイルに 入っても 印が 立たない ⇒ 古い 答えの まま。
 * ★決め（紙 sadame_exally_c0j_c1_xlsb_shiki_no_ue_oto v1＋v2）★ 式の 記録は 触らない・数える・印の 門に 入れる・窓（hairanai ①の6）と 帯で 言う。
 *   期待は ★手で 書いた 値★（f1.xlsb は Excel が 作った 本：A1 10・B1 =A1*2・C1:C2 配列・D1 =TEXT・E1 =A1>5・G1 =SEQUENCE(2)・H1 =B1+1）。
 * 使い方: node tests/xlsb-shiki-no-ue-oto.test.mjs [--self-test]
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
const F1 = fs.readFileSync(path.join(ROOT, 'tests/fixtures/shiki-no-ue-f1.xlsb'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8').replace(/\r\n/g, '\n');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}, 印は失敗 = false) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js'))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
    return m.exports;
  })();
  const XlsbEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsb-edit.js', 壊し.edit))(m, require, {});
    return m.exports;
  })();
  if (印は失敗) XlsbEdit.全部計算の印を立てる = () => ({ ok: false });
  const H = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/hairanai.js', 壊し.hairanai))(m, () => AT, {});
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.book) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { H, B: box.__BookOpen };
}
const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
const 読み戻す = (bytes) => { const w = XLSX.read(bytes, { type: 'array', cellFormula: true }); return w.Sheets[w.SheetNames[0]]; };
/* ★画面の 形★ 打った 数＝{v, f:''}・うちの エンジンの 答え＝{f:'=..', d} */
const 打つ = (d, k, v) => { d[k] = Object.assign({}, d[k], { v, f: '', d: String(v) }); delete d[k].d字; };
const 答え = (d, k, s) => { d[k] = Object.assign({}, d[k], { d: String(s) }); };

async function 試す(壊し = {}) {
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const has = (arr, s, w) => { if (!arr.some((x) => x.indexOf(s) >= 0)) throw new Error(w + ' に「' + s + '」が 無い: ' + JSON.stringify(arr)); };
  const hasnt = (arr, s, w) => { if (arr.some((x) => x.indexOf(s) >= 0)) throw new Error(w + ' に「' + s + '」が 在る: ' + JSON.stringify(arr)); };
  const 開く = async (印は失敗) => { const o = 組む(壊し, 印は失敗); o.B.reset(); o.r = await o.B.openFile(fakeFile('f1.xlsb', F1)); o.d = o.r.sheets[0].data; return o; };
  const 保存 = async (o) => { const res = await o.B.saveOpened(o.r.sheets); return { res, s: 読み戻す(res.bytes), 言: o.B.保存の言葉(res, 1) }; };

  await T('K1 B1 に 5（H1 は うちで 6）⇒ B1 は 式 A1*2・答え 20 の まま・H1 6・式の上 1・印 立つ・句「式の マスなので」・書いた数 1（H1）', async () => {
    const o = await 開く(); 打つ(o.d, '0,1', 5); 答え(o.d, '0,7', 6);
    const { res, s, 言 } = await 保存(o);
    eq(s.B1.f, 'A1*2', 'B1 の 式'); eq(s.B1.v, 20, 'B1 の 答え'); eq(s.H1.v, 6, 'H1');
    eq(res.式の上数, 1, '式の上数'); eq(res.印, true, '印'); eq(res.書いた数, 1, '書いた数');
    has(言.句, '式の マスなので', '句'); eq(言.書けなかった, 1, '書けなかった');
  });
  await T('K2 D1（答えが 字・記録 8）に 7 ⇒ 触らない・式の上 1・触れなかった 0・「直ります」は 出ない', async () => {
    const o = await 開く(); 打つ(o.d, '0,3', 7); 答え(o.d, '0,7', 21);
    const { res, s, 言 } = await 保存(o);
    eq(s.D1.f, 'TEXT(A1,"0")', 'D1 の 式'); eq(res.式の上数, 1, '式の上数'); eq(res.触れなかった数, 0, '触れなかった');
    hasnt(言.句, '直ります', '句'); has(言.句, '式の マスなので', '句');
  });
  await T('K4 B1 に 前の 答えと 同じ 20 ⇒ 変わった 鍵に 入る・式の上 1・B1 は 式の まま', async () => {
    const o = await 開く(); 打つ(o.d, '0,1', 20);
    const { res, s } = await 保存(o);
    eq(Object.keys(o.B.changedCells(o.r.sheets[0])).join(' '), '0,1', '変わった 鍵');
    eq(s.B1.f, 'A1*2', 'B1 の 式'); eq(res.式の上数, 1, '式の上数');
  });
  await T("K8 B1 に '007（字）・H1 は うちで 8 ⇒ B1 触らない・飛ばした 1・印 立つ・式の上 0", async () => {
    const o = await 開く(); o.d['0,1'] = Object.assign({}, o.d['0,1'], { v: '007', f: '', d: '007', d字: true }); 答え(o.d, '0,7', 8);
    const { res, s } = await 保存(o);
    eq(s.B1.f, 'A1*2', 'B1 の 式'); eq(res.飛ばした数, 1, '飛ばした'); eq(res.式の上数, 0, '式の上'); eq(res.印, true, '印');
  });
  await T('K9 A1 を 3（B1 6・H1 7 は うちの 答え）⇒ 全部 書く・印 立たない・句 0（単体で 組んだ 時だけ＝画面の 道は D1/E1 が 触れなかった）', async () => {
    const o = await 開く(); 打つ(o.d, '0,0', 3); 答え(o.d, '0,1', 6); 答え(o.d, '0,7', 7);
    const { res, s, 言 } = await 保存(o);
    eq(s.A1.v, 3, 'A1'); eq(s.B1.v, 6, 'B1'); eq(s.B1.f, 'A1*2', 'B1 の 式'); eq(s.H1.v, 7, 'H1');
    eq(res.印, false, '印'); eq(言.句.length, 0, '句の 数'); eq(res.飛ばした数, 0, '飛ばした');
  });
  await T("K13b A2 を Delete（'' 飛ばし）＋ A1 3・印を 立てる 所が 失敗 ⇒ 「印を 立てられません...Ctrl+Alt+F9」の 句", async () => {
    const o = await 開く(true); 打つ(o.d, '0,0', 3); 答え(o.d, '0,1', 6); 答え(o.d, '0,7', 7);
    o.d['1,0'] = Object.assign({}, o.d['1,0'], { v: '', f: '', d: '' });
    const { res, 言 } = await 保存(o);
    eq(res.飛ばした数, 1, '飛ばした'); eq(res.印, false, '印'); has(言.句, '印を 立てられません', '句'); has(言.句, 'Ctrl+Alt+F9', '句');
  });
  await T('K18 B1 に 5 だけ（下の 答えは 変わらない）⇒ ファイルは 元の まま・印 なし・Ctrl+Alt+F9 の 句 なし・式の上の 句は 在る', async () => {
    const o = await 開く(true); 打つ(o.d, '0,1', 5);
    const { res, s, 言 } = await 保存(o);
    eq(res.変えた, false, '変えた'); eq(res.印, false, '印'); eq(s.B1.v, 20, 'B1');
    hasnt(言.句, 'Ctrl+Alt+F9', '句'); has(言.句, '式の マスなので', '句');
  });
  await T("K19 A1 3・B1 6・H1 は うちが 答えを 出せない '#NAME?' ⇒ 飛ばした 1・印 立つ（H1 は Excel が 開いて 計算）", async () => {
    const o = await 開く(); 打つ(o.d, '0,0', 3); 答え(o.d, '0,1', 6); 答え(o.d, '0,7', '#NAME?');
    const { res, s } = await 保存(o);
    eq(res.飛ばした数, 1, '飛ばした'); eq(res.印, true, '印'); eq(s.H1.v, 21, 'H1（ファイルは 古い 答え＝印で 計算し直す）');
  });
  await T("K20 窓（hairanai ①の6）B1 に 5 ⇒ 数 1・どこ Sheet1!B1／'007 は ①の3 で ①の6 は 出ない", async () => {
    const o = await 開く(); 打つ(o.d, '0,1', 5);
    const 出 = o.H.入らない物を数える(['Sheet1'], o.r.sheets, {}, 'xlsb', o.B.changedCells);
    const k6 = 出.中身.filter((x) => x.何.indexOf('式の マスに 打った 数') === 0);
    eq(k6.length, 1, '①の6 の 行'); eq(k6[0].数, 1, '数'); eq(k6[0].どこ, 'Sheet1!B1', 'どこ');
    const o2 = await 開く(); o2.d['0,1'] = Object.assign({}, o2.d['0,1'], { v: '007', f: '', d: '007', d字: true });
    const 出2 = o2.H.入らない物を数える(['Sheet1'], o2.r.sheets, {}, 'xlsb', o2.B.changedCells);
    eq(出2.中身.filter((x) => x.何.indexOf('式の マスに 打った 数') === 0).length, 0, "'007 の ①の6");
    eq(出2.中身.filter((x) => x.何.indexOf('字の マス') === 0).length, 1, "'007 の ①の3");
  });
  await T('K21 配列の 子 C2 に 9（溢れの 印の まま）⇒ 今まで 通り（c0j-c2 の 件・c1 は 変えない）', async () => {
    const o = await 開く(); o.d['1,2'] = Object.assign({}, o.d['1,2'], { v: 9, d: '9' });
    const { res } = await 保存(o);
    eq(res.式の上数, 0, '式の上数');
  });
  return 失敗;
}

const 壊しの表 = [
  ['値の鍵 を 渡さない', { book: ['if (値の鍵か(sh, k, val)) 値の鍵[k] = true;', ''] }, 'K1'],
  ['飛ばした を 門に 入れない', { book: ['書けない値数 + 飛ばした数 > 0 &&', '書けない値数 > 0 &&'] }, 'K8'],
  ['式の上の値か の .xlsb 除けを 残す', { book: ['if (!opened || !cell || 今空か(cell) || 溢れのマスか(cell)) return false;\n    if (typeof cell.f === \'string\' && cell.f.charAt(0) === \'=\') return false;\n    return !!(opened.式の控え', 'if (!opened || opened.kind === \'xlsb\' || !cell || 今空か(cell) || 溢れのマスか(cell)) return false;\n    if (typeof cell.f === \'string\' && cell.f.charAt(0) === \'=\') return false;\n    return !!(opened.式の控え'] }, 'K4'],
  ['式の上の 句 を 消す', { book: ['if (式上) 句.push(', 'if (false) 句.push('] }, 'K1'],
  ['飛ばした数 を 渡さない', { book: ['出.飛ばした数 = 飛ばした数; ', ''] }, 'K13b'],
  ['変えた を 見ない', { book: [" && r.変えた && ", ' && '] }, 'K18'],
  ['式の上だけの 板も 差し替える', { book: ['if (!(ed.done || []).length && !(ed.足した || []).length && !(ed.触れなかった || []).length) return;', ''] }, 'K18'],
  ['集め を 数えない', { book: ['飛ばした数 += (集め.誤りで飛ばした || []).length;', ''] }, 'K19'],
  ['①の6 を 消す', { hairanai: ['if (式上か && 元[s3.name] && 式上か(s3, k, v3)) {', 'if (false) {'] }, 'K20'],
  ['editSheet が 式の 記録に 書く', { edit: ['if (値の鍵 && 値の鍵[key] && FORMULA_IDS', 'if (false && FORMULA_IDS'] }, 'K1'],
];

if (process.argv.includes('--self-test')) {
  let 赤 = 0;
  for (const [名, 壊し, 狙い] of 壊しの表) {
    console.log('■ 壊す: ' + 名);
    const 失敗 = await 試す(壊し);
    const 当たり = 失敗.some((x) => x.startsWith(狙い + ' '));
    console.log(当たり ? '  ★捕まえた（' + 狙い + '）' : '  ✗ 捕まえない（' + 狙い + '）');
    if (!当たり) 赤++;
  }
  console.log(赤 ? '★self-test 赤 ' + 赤 : '★self-test 全部 捕まえた ' + 壊しの表.length + '/' + 壊しの表.length);
  process.exit(赤 ? 1 : 0);
} else {
  const 失敗 = await 試す();
  console.log(失敗.length ? '★赤 ' + 失敗.length : '★全部 緑');
  process.exit(失敗.length ? 1 : 0);
}
