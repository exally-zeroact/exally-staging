/* xlsb-jissuu-no-masu.test.mjs — ★.xlsb で RK に 入らない 数を 書いても 本が 出るか★（2026-12-18 c0e）
 *
 *  ★★何が 起きて いたか（本番 1daf22fe の 木で 再現）★★
 *    .xlsb の 空いた マス（記録の 無い マス）や 足した 板に 0.123・1e10・1/3・123456789012・-0.00001 を 打つと
 *    RKにする が 「この数は .xlsb の縮めた数に入りません」で 投げ ⇒ ★本が 1冊も 出なかった★（打った 物が 消える）
 *    また RK の ②（100倍）の 幅 1e-12 で 0.1+0.2 ⇒ 0.3、1e-13 ⇒ 0 と ★黙って 丸めて いた★
 *  ★★決め（紙 sadame_exally_c0e_xlsb_jissuu_2026-12-18.md v1.1）★★
 *    RK に ぴったり 入る 数だけ 記録2（12バイト・今と 同じ）／入らない 数は 記録5（16バイト・float64）
 *    ★実Excel で 開けて 値が ぴったり★（COM・試作と 叩き役で 測った）
 *  ★★見る 物★★
 *    J1 足した 板（xlsb板を作る）／J2 空いた マス（マスを足す）＝記録5・値 ぴったり・使った 範囲
 *    J3 RK に 入る 数は ★本番の 16進★（新しい lib で 作らない）／J4 今 丸めて いた 数は 記録5／J5 -0 は +0 の RK
 *  使い方: node tests/xlsb-jissuu-no-masu.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const 材料 = fs.readFileSync(path.join(ROOT, 'tests/fixtures/book-open-sample.xlsb'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊す) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 読む('lib/xlsb-edit.js', 壊す))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
  return m.exports;
}

const 入らない = [0.123, 1e10, -1e-5, 1 / 3, 123456789012];
const 丸めていた = [0.1 + 0.2, 1e-13, 5e-13, 1e-300];
/* ★本番 1daf22fe の RKにする で 引いた 16進（叩き役が 引き直した 数）★ */
const 本番のRK = [[-5, 0xffffffee], [-0.5, 0xffffff3b], [-123.45, 0xffff3f1f], [2 ** 29, 0x41c00000], [2 ** 29 - 1, 0x7ffffffe], [-(2 ** 29), 0x80000002], [-0, 0x00000002]];

function u32(d, at) { return new DataView(d.buffer, d.byteOffset, d.byteLength).getUint32(at, true); }
function f64(d, at) { return new DataView(d.buffer, d.byteOffset, d.byteLength).getFloat64(at, true); }
/* 板の 記録 から 行,列 ⇒ 記録 を 拾う */
function マスの表(E, recs) {
  const map = {}; let row = -1;
  for (const r of recs) {
    if (r.id === 0) { row = u32(r.data, 0); continue; }
    if (r.id === 2 || r.id === 5) map[row + ',' + u32(r.data, 0)] = r;
  }
  return map;
}
function 範囲(recs) { const r = recs.find((x) => x.id === 148); return r ? [u32(r.data, 0), u32(r.data, 4), u32(r.data, 8), u32(r.data, 12)] : null; }

async function 試す(壊す) {
  const E = 組む(壊す);
  let 失敗 = 0;
  const 見る = (名, ok, 詳) => { if (ok) console.log('  ok   ' + 名); else { 失敗++; console.log('  NG   ' + 名 + (詳 ? '  ' + 詳 : '')); } };
  const z0 = ZipSurgeon.read(材料);
  const 板名 = z0.names().filter((n) => /^xl\/worksheets\/sheet\d+\.bin$/.test(n)).sort();
  const 元 = new Uint8Array(await z0.bytes(板名[0]));
  const 見本 = E.parse(元, E.SHAPE.sheet).recs;

  /* 値 ⇒ 足した 板 と 空いた マス の 両方に 書いて 読み戻す */
  async function 書いて読む(値たち) {
    const 出 = { 足: null, 空: null, 足ERR: '', 空ERR: '' };
    try {
      const 足 = {}; 値たち.forEach((v, i) => { 足['A' + (i + 1)] = { v, t: 'n' }; });
      const recs = E.parse(E.xlsb板を作る(見本, 足), E.SHAPE.sheet).recs;
      出.足 = { 表: マスの表(E, recs), 範: 範囲(recs) };
    } catch (e) { 出.足ERR = e.message; }
    try {
      const cells = {}; 値たち.forEach((v, i) => { cells[(300 + i) + ',30'] = v; });
      const ed = E.editSheet(元, cells);
      if (!ed.ok) throw new Error(ed.why);
      const recs = E.parse(ed.bytes, E.SHAPE.sheet).recs;
      出.空 = { 表: マスの表(E, recs), 範: 範囲(recs) };
    } catch (e) { 出.空ERR = e.message; }
    return 出;
  }
  const 記録5で同じ = (r, v) => r && r.id === 5 && r.data.length === 16 && u32(r.data, 4) === 0 && Object.is(f64(r.data, 8), v);

  /* J1・J2 */
  {
    const o = await 書いて読む(入らない);
    見る('J1 足した 板に RK に 入らない 数 5つ ⇒ 投げない', !o.足ERR, o.足ERR);
    見る('J1 足した 板 ⇒ 記録5・値 ぴったり', !!o.足 && 入らない.every((v, i) => 記録5で同じ(o.足.表[i + ',0'], v)));
    見る('J2 空いた マスに 同じ 5つ ⇒ 投げない', !o.空ERR, o.空ERR);
    見る('J2 空いた マス ⇒ 記録5・値 ぴったり', !!o.空 && 入らない.every((v, i) => 記録5で同じ(o.空.表[(300 + i) + ',30'], v)));
    見る('J2 使った 範囲が 304 行・30 列 まで 広がる', !!(o.空 && o.空.範 && o.空.範[1] >= 304 && o.空.範[3] >= 30), JSON.stringify(o.空 && o.空.範));
  }
  /* J3・J5 ★RK に 入る 数は 本番と 同じ 16進★ */
  {
    const o = await 書いて読む(本番のRK.map((x) => x[0]));
    const 同じ = (表, 鍵, rk) => 表 && 表[鍵] && 表[鍵].id === 2 && 表[鍵].data.length === 12 && u32(表[鍵].data, 8) === rk && u32(表[鍵].data, 4) === 0;
    見る('J3/J5 足した 板 ⇒ 記録2・本番の 16進（-0 は +0）', !!o.足 && 本番のRK.every((x, i) => 同じ(o.足.表, i + ',0', x[1])), o.足ERR);
    見る('J3/J5 空いた マス ⇒ 記録2・本番の 16進（-0 は +0）', !!o.空 && 本番のRK.every((x, i) => 同じ(o.空.表, (300 + i) + ',30', x[1])), o.空ERR);
    本番のRK.forEach((x) => 見る('J3 RKにする(' + (Object.is(x[0], -0) ? '-0' : x[0]) + ') = ' + x[1].toString(16), E.RKにする(x[0]) === x[1]));
  }
  /* J4 ★今 黙って 丸めて いた 数★ */
  {
    const o = await 書いて読む(丸めていた);
    見る('J4 足した 板 0.1+0.2・1e-13・5e-13・1e-300 ⇒ 記録5 ぴったり（丸めない）', !!o.足 && 丸めていた.every((v, i) => 記録5で同じ(o.足.表[i + ',0'], v)), o.足ERR);
    見る('J4 空いた マス 同じ ⇒ 記録5 ぴったり', !!o.空 && 丸めていた.every((v, i) => 記録5で同じ(o.空.表[(300 + i) + ',30'], v)), o.空ERR);
  }
  return 失敗;
}

/* ★戻すと 赤に なる 決め★（--self-test）＝直しの 要の 字を 今の 形へ 戻す */
const 決め = [
  ['決め1 ② は ぴったり だけ（前の 幅 1e-12 に 戻す）', ['if (百 / 100 === 数 &&', 'if (Math.abs(百 / 100 - 数) < 1e-12 &&']],
  ['決め2 入らない 数は 記録5（記録2 に 戻す＝投げる）', ['if (rk === null) return 実数のマス(列, 数);', 'if (rk === null) rk = RKにする(数);']],
];

console.log('\n[xlsb-jissuu-no-masu] RK に 入らない 数を 書いても 本が 出るか（c0e）');
const 失敗 = await 試す(null);
if (process.argv.includes('--self-test')) {
  let 漏れ = 0;
  for (const [名, 壊す] of 決め) {
    console.log('\n[--self-test] ' + 名 + ' を 戻す');
    const f = await 試す(壊す);
    if (!f) { 漏れ++; console.log('  ★戻しても 緑★'); }
  }
  if (漏れ) { console.log('\n--self-test: 戻しても 緑 ' + 漏れ + '件'); process.exit(1); }
  console.log('\n--self-test: 決め ' + 決め.length + 'つ とも 戻すと 赤');
}
if (失敗) { console.log('\n赤 ' + 失敗); process.exit(1); }
console.log('\n緑');
