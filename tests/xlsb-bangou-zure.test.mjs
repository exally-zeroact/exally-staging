/* xlsb-bangou-zure.test.mjs — ★.xlsb で 空いた マスと 在る マスを 1回で 直しても 別の マスを 書き換えないか★（2026-12-19 c0f）
 *
 *  ★★何が 起きて いたか（本番 1daf22fe の 木で 再現）★★
 *    editSheet が 地図（locate）を 1回だけ 作り、マスを足す が 記録を 差し込む ⇒ 後の 在る マスの 番号が ずれる
 *    ⇒ ★1つ 前の 記録（別の マス・行の 頭）を 黙って 書き換えて いた★（客には 何も 出ない）
 *      {'0,40':5,'1,1':777} ⇒ B2 は 1 の まま・A2 の 字が 777 に
 *      {'0,40':5,'1,0':777} ⇒ 行の 頭が 潰れ 7→6・行1 が 行0 に 付く
 *  ★★決め（紙 sadame_exally_c0f_xlsb_bangou_zure_2026-12-19.md）★★ 在る マスを 先に 全部 直し、無い マスは 後で 足す
 *  ★値は RK に 入る 数だけ（整数・.5 刻み・1234.56）★＝c0e の 有る 無しで 同じ 結果
 *  使い方: node tests/xlsb-bangou-zure.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));

/* ★今の 1回 回し（直す 前の 形）★＝--self-test で 差し込む／Z4 の 比べる 相手 */
const 一回回し = [
  "    鍵たち.filter(function (key) { return map[key] !== undefined; })\n      .concat(鍵たち.filter(function (key) { return map[key] === undefined; }))\n      .forEach(",
  '    鍵たち.forEach(',
];
function 組む(壊す) {
  let s = fs.readFileSync(path.join(ROOT, 'lib/xlsb-edit.js'), 'utf8').replace(/\r\n/g, '\n');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個'); s = s.replace(壊す[0], 壊す[1]); }
  const m = { exports: {} };
  new Function('module', 'require', 'self', s)(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
  return m.exports;
}
async function 板たち(file) {
  const z = ZipSurgeon.read(fs.readFileSync(path.join(ROOT, 'tests/fixtures', file)));
  const ns = z.names().filter((n) => /^xl\/worksheets\/sheet\d+\.bin$/.test(n)).sort();
  const out = [];
  for (const n of ns) out.push({ name: file + ':' + n, bin: new Uint8Array(await z.bytes(n)) });
  return out;
}
const dvOf = (d) => new DataView(d.buffer, d.byteOffset, d.byteLength);
const u32 = (d, at) => dvOf(d).getUint32(at, true);
const hex = (d) => Buffer.from(d).toString('hex');

/* 記録 ⇒ { 頭: [行番号], マス: { '行,列': 記録 }, 他: [記録 の hex（行の 頭・マス・記録148 以外）] } */
function 読む(E, bin) {
  const recs = E.parse(bin, E.SHAPE.sheet).recs;
  const 頭 = [], マス = {}, 他 = [];
  let row = -1;
  for (const r of recs) {
    if (r.id === E.R.ROW) { row = E.rowOf(r); 頭.push(row); continue; }
    if (E.VALUE_IDS.indexOf(r.id) >= 0 || E.FORMULA_IDS.indexOf(r.id) >= 0) { マス[row + ',' + E.colOf(r)] = r; continue; }
    if (r.id === 148) continue;
    他.push(r.id + ':' + hex(r.data));
  }
  const 範 = recs.find((x) => x.id === 148);
  return { 頭, マス, 他, 範: 範 ? [0, 4, 8, 12].map((a) => u32(範.data, a)) : null };
}
/* 数の マスの 値（記録2＝RK／記録5＝float64） */
function 値(r) {
  if (!r) return undefined;
  if (r.id === 5) return dvOf(r.data).getFloat64(8, true);
  if (r.id === 2) {
    const rk = u32(r.data, 8);
    let v = (rk & 2) ? (rk | 0) >> 2 : dvOf(new Uint8Array(new BigUint64Array([BigInt(rk & 0xfffffffc) << 32n]).buffer)).getFloat64(0, true);
    return (rk & 1) ? v / 100 : v;
  }
  return undefined;
}
function mulberry32(a) { return function () { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

/* 直した 後の 正しさを 見る：狙いは 値 ぴったり・他の 元の マスは バイト 同じ・行の 頭＝元＋足した 行・範囲は 足した 鍵を 含む */
function 確かめる(E, 元bin, cells, ed) {
  if (!ed.ok) return '断られた ' + ed.why;
  const 元 = 読む(E, 元bin), 後 = 読む(E, ed.bytes);
  for (const k of Object.keys(cells)) {
    if (値(後.マス[k]) !== cells[k]) return k + ' が ' + 値(後.マス[k]) + '（' + cells[k] + ' の はず）';
  }
  for (const k of Object.keys(元.マス)) {
    if (k in cells) continue;
    if (!後.マス[k] || 後.マス[k].id !== 元.マス[k].id || hex(後.マス[k].data) !== hex(元.マス[k].data)) return '元の ' + k + ' が 変わった／消えた';
  }
  const 足した行 = [...new Set(Object.keys(cells).map((k) => +k.split(',')[0]))].filter((r) => 元.頭.indexOf(r) < 0);
  const 期待頭 = [...元.頭, ...足した行].sort((a, b) => a - b);
  if (JSON.stringify(後.頭) !== JSON.stringify(期待頭)) return '行の 頭 ' + JSON.stringify(後.頭) + ' ≠ ' + JSON.stringify(期待頭);
  if (Object.keys(後.マス).length !== Object.keys(元.マス).length + Object.keys(cells).filter((k) => !(k in 元.マス)).length) return 'マスの 数が 合わない';
  if (JSON.stringify(後.他) !== JSON.stringify(元.他)) return '行の 頭・マス 以外の 記録が 変わった';
  if (元.範 && 後.範) for (const k of Object.keys(cells)) { const [r, c] = k.split(',').map(Number); if (r < 後.範[0] || r > 後.範[1] || c < 後.範[2] || c > 後.範[3]) return '範囲が ' + k + ' を 含まない'; }
  return '';
}

async function 試す(壊す) {
  const E = 組む(壊す);
  const 元E = 組む(一回回し);
  let 失敗 = 0;
  const 見る = (名, 出) => { if (!出) console.log('  ok   ' + 名); else { 失敗++; console.log('  NG   ' + 名 + '  ' + 出); } };
  const 見本 = (await 板たち('book-open-sample.xlsb'))[0].bin;
  const 間 = (await 板たち('zero-height-gap-2026-11-08.xlsb'))[0].bin;

  /* Z1 */
  for (const v of [5, 7.5, 1234.56]) {
    const cells = { '0,40': v, '1,1': 777 };
    見る('Z1 {0,40:' + v + ', 1,1:777} ⇒ B2=777・A2 の 字は そのまま', 確かめる(E, 見本, cells, E.editSheet(見本, cells)));
  }
  /* Z2 行の 頭に 当たる 場合 */
  {
    const cells = { '0,40': 5, '1,0': 777 };
    見る('Z2 {0,40:5, 1,0:777} ⇒ 行の 頭 7・行1 が 残る', 確かめる(E, 見本, cells, E.editSheet(見本, cells)));
  }
  /* Z2b 間の 空いた 本で 新しい 行 */
  {
    const cells = { '3,0': 5, '4,0': 777 };
    見る('Z2b 間の 空いた 本 {3,0:5, 4,0:777} ⇒ 新しい 行3・4,0=777', 確かめる(E, 間, cells, E.editSheet(間, cells)));
  }
  /* Z3 乱数 200通り × 2冊 の 全部の 板 */
  {
    const 本たち = [...await 板たち('zero-height-gap-2026-11-08.xlsb'), ...await 板たち('cross-sheet-sample.xlsb')];
    let 回 = 0, 悪 = '';
    for (const 板 of 本たち) {
      const 元 = 読む(E, 板.bin);
      const 在る = Object.keys(元.マス).filter((k) => E.VALUE_IDS.indexOf(元.マス[k].id) >= 0);
      const 行たち = 元.頭.length ? 元.頭 : [0];
      const 最後 = Math.max(...行たち);
      for (let seed = 1; seed <= 200 && !悪; seed++) {
        const rnd = mulberry32(seed + 板.name.length * 1000);
        const cells = {};
        const 値をとる = () => Math.floor(rnd() * 2000 - 1000) / 2;           // ★整数か .5 刻み★
        const 選ぶ = 在る.slice().sort(() => rnd() - 0.5).slice(0, 5);
        for (const k of 選ぶ) cells[k] = 値をとる();
        let n = 0, guard = 0;
        while (n < 5 && guard++ < 500) {
          const r = Math.floor(rnd() * (最後 + 4)), c = Math.floor(rnd() * 12);
          const k = r + ',' + c;
          if (k in 元.マス || k in cells) continue;
          cells[k] = 値をとる(); n++;
        }
        const 鍵 = Object.keys(cells).sort(() => rnd() - 0.5);
        const 並べた = {}; for (const k of 鍵) 並べた[k] = cells[k];
        const 出 = 確かめる(E, 板.bin, 並べた, E.editSheet(板.bin, 並べた));
        if (出) 悪 = 板.name + ' seed ' + seed + ': ' + 出;
        回++;
      }
    }
    見る('Z3 乱数 ' + 回 + '通り（足す 5＋在る 5・順は ばらばら）', 悪);
  }
  /* Z4 混ざらない 時は 1回 回しと バイトが 同じ */
  {
    const 組 = [{ '1,1': 777, '2,1': 5 }, { '0,40': 5, '300,30': 7.5 }, { '3,0': 5, '20,2': 1.5 }];
    let 悪 = '';
    for (const [bin, cells] of [[見本, 組[0]], [見本, 組[1]], [間, 組[2]], [間, { '4,0': 777 }]]) {
      const a = E.editSheet(bin, cells), b = 元E.editSheet(bin, cells);
      if (!a.ok || !b.ok || hex(a.bytes) !== hex(b.bytes)) 悪 += JSON.stringify(cells) + ' ';
    }
    見る('Z4 在る だけ／足す だけ ⇒ 1回 回しと 同じ バイト', 悪);
  }
  return 失敗;
}

console.log('\n[xlsb-bangou-zure] 空いた マスと 在る マスを 1回で 直しても 別の マスを 書き換えないか（c0f）');
const 失敗 = await 試す(null);
if (process.argv.includes('--self-test')) {
  console.log('\n[--self-test] 1回 回しに 戻す');
  const f = await 試す(一回回し);
  if (!f) { console.log('\n--self-test: ★戻しても 緑★'); process.exit(1); }
  console.log('\n--self-test: 戻すと 赤 ' + f);
}
if (失敗) { console.log('\n赤 ' + 失敗); process.exit(1); }
console.log('\n緑');
