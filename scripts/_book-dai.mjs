/* _book-dai.mjs ･･･ 本物の js/book-open.js・lib/*・book.html の 関数を node で 動かす 台（tests/table-head.test.mjs から 出した・rels-order も 使う・2026-12-22）
 *  壊す＝[探す, 替える, ファイル] の 並び（ちょうど 1つ 当たらなければ 投げる）／古い＝git の commit（その 時の ファイルで 組む） */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
export const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
export const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
export const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));

const 控え読み = {};
export function 読む(file, 壊す, 古い) {
  const 鍵 = file + '|' + (古い || '');
  let s = 控え読み[鍵] || (控え読み[鍵] = (古い ? execFileSync('git', ['show', 古い + ':' + file], { cwd: ROOT, encoding: 'utf8', maxBuffer: 64 << 20 })
    : fs.readFileSync(path.join(ROOT, file), 'utf8')).split('\r\n').join('\n'));
  for (const b of (壊す || [])) {
    if (b[2] !== file) continue;
    const n = s.split(b[0]).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + b[0]);
    s = s.split(b[0]).join(b[1]);
  }
  return s;
}
export function 載せる(file, 壊す, 古い) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 読む(file, 壊す, 古い))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : p.startsWith('./') ? 載せる('lib/' + p.slice(2), 壊す, 古い) : require(p), {});
  return m.exports;
}
export function 組む(壊す, 古い, 足す = {}) {
  const box = { XLSX, ZipSurgeon, XlsxEdit: 載せる('lib/xlsx-edit.js', 壊す, 古い), XlsbEdit: 載せる('lib/xlsb-edit.js', 壊す, 古い), AyamariTeisuu: 載せる('lib/ayamari-teisuu.js', 壊す, 古い) };
  for (const 名 of Object.keys(足す)) box[名] = 載せる(足す[名], 壊す, 古い);
  new Function('self', 'window', 読む('js/book-open.js', 壊す, 古い))(box, box);
  return { BO: box.BookOpen, H: 載せる('lib/hairanai.js', 壊す, 古い), box };
}

export async function 開く(G, b, 名 = 'h.xlsx', 待つ = true) {
  G.BO.reset();
  const r = await G.BO.openFile({ name: 名, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
  if (待つ) await G.BO.c0i守りを待つ();
  return r.sheets;
}
export const 鍵 = (a1) => { const p = XLSX.utils.decode_cell(a1); return p.r + ',' + p.c; };
export function 打つ(G, sh, a1, v, d) {
  const k = 鍵(a1);
  sh.data[k] = Object.assign({}, sh.data[k] || {}, { v: String(v), f: String(v), d: d === undefined ? String(v) : d });
  delete sh.data[k].d字;
  G.BO.打った(sh, k);
}
export const 消す = (sh, a1) => { delete sh.data[鍵(a1)]; };
export const マス = (t, a) => (t.match(new RegExp('<c r="' + a + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')) || [''])[0];
/* ── book.html の 本物の 関数（with の 箱で 動かす・箱に 無い 名は 何も しない 関数） ── */
const 借りる = ['ctxInsertRow', 'ctxInsertCol', 'ctxDeleteRow', 'ctxDeleteCol', '_moveValidations', '_番号を写す', '_表の印を動かす', '_並べ替えの写し', 'sortRange', '並べ替えを決める',
  'セルを挿入', 'セルを削除', 'フォームで消す', '_pushRowColUndo', '_snapRowCol', '_板を写す', '_板の中身を置く', '_見た目を写す', '_rowcolの鏡', '_rowcolを戻す', '_挿入を控えに付ける'];
export function 画面(G, sheets, 壊す) {
  const 源 = 読む('book.html', 壊す);
  const 何も = () => undefined;
  const env = { sheets, activeSheet: 0, undoStack: [], redoStack: [], selR1: 0, selR2: 0, selC1: 0, selC2: 0, ROWS: 1000, COLS: 100, BookOpen: G.BO, hf: null, touchState: null,
    GridSort: 載せる('lib/grid-sort.js'), セルごとの棚: [], _選びを揃える: 何も, _挿入の試し: () => ({ 一覧: [], 板たち: [0], 書く: 何も }), _挿入を書いて流す: () => true,
    _座標の写しを作る: () => 何も, _結合を外して集める: () => [], _外へ押し出すなら断る: () => false, _フォームの下が同じ: () => true, _フォームは保護で断る: () => false, 表の箱: () => [],
    _物を写す: (o) => JSON.parse(JSON.stringify(o)), 写せる字か: () => false, window: {}, _フォーム: null, _空の行を消す: 何も,
    setCell: (r, c, v) => { sheets[env.activeSheet].data[r + ',' + c] = { v: v, f: v }; },
    document: { getElementById: (id) => env.欄[id] || (env.欄[id] = { style: {}, value: '', checked: false }) }, 欄: {} };
  const 箱 = new Proxy(env, { has: () => true, get: (o, k) => k === Symbol.unscopables ? undefined : k in o ? o[k] : k in globalThis ? globalThis[k] : 何も });
  for (const 名 of 借りる) {
    const i = 源.indexOf('\nfunction ' + 名 + '('); if (i < 0) throw new Error('book.html に 無い: ' + 名);
    env[名] = new Function('箱', 'with(箱){ return (' + 源.slice(i + 1, 源.indexOf('\n}', i) + 2) + '); }')(箱);
  }
  const 選ぶ = (a) => { const q = XLSX.utils.decode_range(a); env.selR1 = q.s.r; env.selR2 = q.e.r; env.selC1 = q.s.c; env.selC2 = q.e.c; };
  const e = { env,
    行を入れる: (a) => { 選ぶ(a); env.ctxInsertRow(); }, 列を入れる: (a) => { 選ぶ(a); env.ctxInsertCol(); },
    行を消す: (a) => { 選ぶ(a); env.ctxDeleteRow(); }, 列を消す: (a) => { 選ぶ(a); env.ctxDeleteCol(); },
    マスを入れる: (a, 向) => { 選ぶ(a); env.セルを挿入(向); }, マスを消す: (a, 向) => { 選ぶ(a); env.セルを削除(向); },
    並べる: (a, 向) => { 選ぶ(a); env.sortRange(向 || 'desc'); },
    窓で並べる: (a, 見出し, 列, 向) => { const q = XLSX.utils.decode_range(a); env.window._並べ替えの範囲 = { r1: q.s.r, r2: q.e.r, c1: q.s.c, c2: q.e.c };
      env.欄 = { sortHeader: { checked: 見出し }, sortKey1: { value: String(列) }, sortKey2: { value: '' }, sortDir1: { value: 向 || 'desc' }, sortDir2: { value: 'asc' } }; env.並べ替えを決める(); },
    フォームで消す: (a, 行) => { const q = XLSX.utils.decode_range(a); env._フォーム = { r1: q.s.r, r2: q.e.r, c1: q.s.c, c2: q.e.c, 今の行: 行 }; env.フォームで消す(); },
    戻す: () => { const op = env.undoStack.pop(); env.redoStack.push(env._rowcolの鏡(op)); env._rowcolを戻す(op); },
    やり直す: () => { const op = env.redoStack.pop(); env.undoStack.push(env._rowcolの鏡(op)); env._rowcolを戻す(op); } };
  return e;
}

