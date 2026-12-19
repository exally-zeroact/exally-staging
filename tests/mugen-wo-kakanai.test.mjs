/* mugen-wo-kakanai.test.mjs — ★開いた 本の 保存で 有限で ない 数（Infinity・-Infinity・NaN）を ファイルに 書かない★（2026-12-18 c0a v4）
 *
 * ★前に 起きて いた 事（テスト線 458029eb）★
 *   js/book-open.js collectValues は 字の 'Infinity' '1e400' を !isNaN(Number()) で 数に して <v>Infinity</v> を 書いた。
 *   ⇒ ★Excel が 開けない ファイル★（COM で 測った・scratchpad 879258140627/tk/o2.ps1。1e308 は 開ける）。
 *   （.xlsb の 側は 下の X1〜X8＝2026-12-19 c0a-xlsb・紙 sadame_exally_c0a_xlsb_v8_2026-12-19.md v9.1）
 * ★.xlsb（テスト線 1f91e05a）★ saveXlsb は Number(val) を そのまま 送り、式の 答え・実数の マス・空きマス・足した 板に
 *   Infinity を 書いて いた。誰も 言わなかった。
 *   決め＝書かない。ファイルの 記録が 式の マス⇒式数・他⇒値数。どちらか 在れば 「開いたら 計算する」印。
 *   帯は 保存の 後に 1回（BookOpen.保存の言葉）・頭の 数は 本当に 書いた 数。数は ★手で 書いた 期待値★。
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
import crypto from 'node:crypto';

const require = createRequire(import.meta.url);
const 根の引数 = process.argv.indexOf('--kijun');
/* --kijun <道>＝その 木の 書く 側で X6 の 本を 作り 指紋を 出す（期待値を 1f91e05a で 取る 為・試験 では 使わない） */
const ROOT = 根の引数 > 0 ? path.resolve(process.argv[根の引数 + 1]) : path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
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

  if (!process.argv.includes('--xlsx-dake')) await xlsbを試す(T, eq, XlsbEdit, BookOpen);
  return 失敗;
}

/* ══════════ .xlsb（c0a-xlsb） ══════════
 * 見本 book-open-sample.xlsb の 板1：0,0 ISST／1..5,1・1..5,2 RK／1..6,3 式の 数（記録9）／1..5,4 答えが 字の 式（記録8）／6,1 空き（BLANK）
 * 空きマス（記録 無し）は 9,0 等 */
const 見本xlsb = () => fs.readFileSync(path.join(ROOT, 'tests/fixtures/book-open-sample.xlsb'));
const 値マス = (v) => ({ v, f: '', d: String(v) });
const 式マス = (d, v = '') => ({ v, f: '=A1/0', d });
async function 部品(bytes, name) { const z = ZipSurgeon.read(bytes); return z.names().indexOf(name) < 0 ? null : new Uint8Array(await z.bytes(name)); }
const 同じ = (a, b) => !!a && !!b && Buffer.compare(Buffer.from(a), Buffer.from(b)) === 0;
const 指紋 = (b) => crypto.createHash('sha256').update(Buffer.from(b)).digest('hex').slice(0, 16);
async function 印が立つか(E, bytes) {
  const w = E.parse(await 部品(bytes, 'xl/workbook.bin'), E.SHAPE.workbook);
  const r = w.recs.find((x) => x.id === 157);
  return !!r && (r.data[25] & 1) === 1;
}
/* 記録157 を 抜いた 本（印が 立てられない 本） */
async function 印の無い本(E) {
  const z = ZipSurgeon.read(見本xlsb());
  const w = E.parse(new Uint8Array(await z.bytes('xl/workbook.bin')), E.SHAPE.workbook);
  z.replace('xl/workbook.bin', E.build(w.recs.filter((x) => x.id !== 157)));
  const o = await z.build(); return new Uint8Array(o.bytes || o);
}
async function xlsbで保存(BookOpen, 変える, 足す板, 元 = 見本xlsb()) {
  BookOpen.reset();
  const r = await BookOpen.openFile(fakeFile('x.xlsb', 元));
  Object.assign(r.sheets[0].data, 変える);
  if (足す板) r.sheets.push({ name: 'N', data: 足す板 });
  const res = await BookOpen.saveOpened(r.sheets);
  return { res, out: new Uint8Array(res.bytes || res), 元 };
}
/* X6 の 本たち＝★Infinity 等 が 無い★ 保存は 1f91e05a と 1バイトも 違わない */
const X6の組 = [
  ['字 abc', { '1,1': 打つ('abc') }],
  ['字 #N/A', { '1,1': 打つ('#N/A') }],
  ['式の 答え abc', { '1,3': 式マス('abc') }],
  ['式の 数 7', { '1,3': 式マス(7) }],
  ['値 7', { '1,1': 値マス(7) }],
  ['空き 整数・2桁・0.123', { '9,0': 値マス(3), '9,1': 値マス(1.25), '9,2': 値マス(0.123) }],
  ['足した 板 5', {}, { '0,0': 値マス(5) }],
];
/* ★1f91e05a で 作った 指紋★（node tests/mugen-wo-kakanai.test.mjs --kijun <1f91e05a の 木>） */
const X6の指紋 = {
  '字 abc': 'd82e6a2a76fa2b39',
  '字 #N/A': 'd82e6a2a76fa2b39',
  '式の 答え abc': 'd82e6a2a76fa2b39',
  '式の 数 7': '566c4e36437fab3e',
  '値 7': 'ff83ce35a785026e',
  '空き 整数・2桁・0.123': '28d621ca0607f117',
  '足した 板 5': 'ebec1ac167f5930e',
};

async function xlsbを試す(T, eq, XlsbEdit, BookOpen) {
  const E = XlsbEdit;
  const S1 = 'xl/worksheets/sheet1.bin';
  const 数 = (res, 式, 値) => { eq(res.非有限式数, 式, '式数'); eq(res.書けない値数, 値, '値数'); };

  await T('X1 値の 記録に Inf・-Inf・NaN・字 Infinity＋空きに Inf ⇒ 板は 元の まま・値5 式0・印', async () => {
    const { res, out, 元 } = await xlsbで保存(BookOpen, { '1,1': 値マス(Infinity), '1,2': 値マス(-Infinity), '2,1': 値マス(NaN), '2,2': 打つ('Infinity'), '9,0': 値マス(Infinity) });
    if (!同じ(await 部品(out, S1), await 部品(元, S1))) throw new Error('板1 が 変わった');
    数(res, 0, 5); eq(res.触れなかった数, 0, '触れなかった'); eq(res.書いた数, 0, '書いた数');
    eq(res.印, true, '印'); eq(await 印が立つか(E, out), true, 'workbook の 印');
  });

  await T('X2 式の 数（記録9）に Inf＋答えが 字の 式（記録8）に 字 Infinity ⇒ 板は 元の まま・式2・印・触れなかった0', async () => {
    const { res, out, 元 } = await xlsbで保存(BookOpen, { '1,3': 式マス(Infinity), '1,4': 打つ('Infinity') });
    if (!同じ(await 部品(out, S1), await 部品(元, S1))) throw new Error('板1 が 変わった');
    数(res, 2, 0); eq(res.触れなかった数, 0, '触れなかった'); eq(res.印, true, '印'); eq(await 印が立つか(E, out), true, 'workbook の 印');
  });

  await T('X2b 本の 式（.f）でも ファイルが 値の 記録・空き ⇒ 値2 式0（ファイルの 記録で 分ける）', async () => {
    const { res } = await xlsbで保存(BookOpen, { '1,1': 式マス(Infinity), '9,0': 式マス(Infinity) });
    数(res, 0, 2);
  });

  await T('X2c 記録157 の 無い 本 ⇒ 印 false（足した 板で workbook.bin が 差し替わっても false）', async () => {
    const 元 = await 印の無い本(E);
    const a = await xlsbで保存(BookOpen, { '1,3': 式マス(Infinity), '1,4': 打つ('Infinity') }, null, 元);
    数(a.res, 2, 0); eq(a.res.印, false, '印');
    if (!同じ(await 部品(a.out, S1), await 部品(元, S1))) throw new Error('板1 が 変わった');
    const b = await xlsbで保存(BookOpen, { '1,3': 式マス(Infinity) }, { '0,0': 値マス(5) }, 元);
    数(b.res, 1, 0); eq(b.res.印, false, '印（足した 板）');
  });

  await T('X3 字の マス（d字）の Infinity ⇒ 今の 道（0・0・印 なし）', async () => {
    const { res } = await xlsbで保存(BookOpen, { '1,1': Object.assign(打つ('Infinity'), { d字: true }) });
    数(res, 0, 0); eq(res.印, false, '印');
  });

  await T('X4 足した 板 Inf・字 Infinity・式(v 空)Inf ⇒ 書かない 値3／式 v=1/0 は hairanai が 言う＝0', async () => {
    const { res, out } = await xlsbで保存(BookOpen, {}, {
      '0,0': 値マス(Infinity), '1,0': 打つ('Infinity'), '2,0': 式マス(Infinity), '3,0': { v: '=1/0', f: '=1/0', d: Infinity }, '4,0': 値マス(5),
    });
    数(res, 0, 3); eq(res.書いた数, 1, '書いた数');
    const 板 = await 部品(out, 'xl/worksheets/sheet3.bin');
    const マス = E.parse(板, E.SHAPE.sheet).recs.filter((x) => E.VALUE_IDS.indexOf(x.id) >= 0 || E.FORMULA_IDS.indexOf(x.id) >= 0);
    eq(マス.length, 1, '足した 板の マス');
    eq(res.印, true, '印');
  });

  await T('X5 有限＋Inf ⇒ 板は 有限だけの 保存と 同じ・上の 行に 空きマスを 足しても 下の 記録9 は 式1', async () => {
    const a = await xlsbで保存(BookOpen, { '1,1': 値マス(7), '2,3': 式マス(Infinity), '9,0': 値マス(Infinity) });
    const a0 = await xlsbで保存(BookOpen, { '1,1': 値マス(7) });
    if (!同じ(await 部品(a.out, S1), await 部品(a0.out, S1))) throw new Error('板1 が 有限だけと 違う');
    数(a.res, 1, 1); eq(a.res.書いた数, 1, '書いた数');
    const b = await xlsbで保存(BookOpen, { '0,40': 値マス(5), '3,3': 式マス(Infinity) });
    const b0 = await xlsbで保存(BookOpen, { '0,40': 値マス(5) });
    if (!同じ(await 部品(b.out, S1), await 部品(b0.out, S1))) throw new Error('板1 が 有限だけと 違う（足した 後）');
    数(b.res, 1, 0); eq(b.res.書いた数, 1, '書いた数');
  });

  await T('X6 Infinity の 無い 保存は 1f91e05a と 同じ バイト', async () => {
    const 悪 = [];
    for (const [名, 変, 足] of X6の組) {
      const { out } = await xlsbで保存(BookOpen, 変, 足);
      if (X6の指紋[名] !== 指紋(out)) 悪.push(名 + ' ' + 指紋(out));
    }
    if (悪.length) throw new Error(悪.join('／'));
  });

  await T('X7 最後の 守り：editSheet に Inf・NaN ⇒ 書かず 投げず 書かなかった2／xlsb板を作る は 飛ばす', async () => {
    const z = ZipSurgeon.read(見本xlsb());
    const bin = new Uint8Array(await z.bytes(S1));
    const ed = E.editSheet(bin, { '1,1': Infinity, '9,0': NaN, '2,1': 3 });
    const ed0 = E.editSheet(bin, { '2,1': 3 });
    eq(ed.ok, true, 'ok'); eq(ed.書かなかった.length, 2, '書かなかった'); eq(ed.done.length, 1, 'done');
    if (!同じ(ed.bytes, ed0.bytes)) throw new Error('editSheet が Inf を 書いた');
    if (!同じ(E.xlsb板を作る(null, { A1: { v: Infinity, t: 'n' }, A2: { v: 3, t: 'n' } }), E.xlsb板を作る(null, { A2: { v: 3, t: 'n' } }))) throw new Error('xlsb板を作る が Inf を 書いた');
  });

  await T('X8 保存の言葉（帯）の 字・頭の 数＝本当に 書いた 数', async () => {
    const 言 = BookOpen.保存の言葉;
    const a = 言({ 書いた数: 2, 非有限式数: 1, 書けない値数: 0, 触れなかった数: 0, 印: true }, 3);
    eq(a.書いた数, 2, '書いた数'); eq(a.頭, '2か所 直して 書き出しました', '頭'); eq(a.ms, 8000, 'ms');
    eq(a.句[0], '1か所は 式の 答えが Infinity など＝書けません。Excel で 開くと 計算し直します（開いたら 計算する 印を 立てました）', '式・印');
    const b = 言({ 書いた数: 2, 非有限式数: 1, 書けない値数: 0, 印: false }, 3);
    eq(b.句[0], '1か所は 式の 答えが Infinity など＝書けず、古い 答えが 残って います。Excel で 開いて Ctrl+Alt+F9 で 計算し直して ください', '式・印なし');
    const c = 言({ 書いた数: 0, 非有限式数: 0, 書けない値数: 2, 印: true }, 2);
    eq(c.頭, '書き出しました（書けた マスは ありません）', '書いた0');
    eq(c.句[0], '2か所は Infinity など＝書けません（ファイルは 前の 値・空きの まま。それを 見る 式は Excel で 開くと 計算し直します）', '値・印');
    eq(c.書けなかった, 2, '書けなかった');
    const d = 言({ 書いた数: 1, 書けない値数: 1, 触れなかった数: 1, 印: false }, 3);
    eq(d.句.length, 2, '句の 数'); eq(d.ms, 11000, 'ms 2句');
    eq(d.句[0], '1か所は 形が 違う ので 触って いません（答えが 字の 式）。Excel で 開いて Ctrl+Alt+F9 で 計算し直して ください', '触れず・印なし');
    eq(d.句[1], '1か所は Infinity など＝書けません（ファイルは 前の 値・空きの まま。それを 見る 式の 答えは 古い まま。Excel で Ctrl+Alt+F9）', '値・印なし');
    eq(言({ bytes: new Uint8Array(1) }, 4).頭, '4か所 直して 書き出しました', 'xlsx は total');
    const r8 = await xlsbで保存(BookOpen, { '1,4': 値マス(5), '1,1': 値マス(7) });
    eq(言(r8.res, 2).頭, '1か所 直して 書き出しました', '記録8＋普通');
    const 字 = await xlsbで保存(BookOpen, { '1,2': Object.assign(打つ('001'), { d字: true }), '1,1': 値マス(7) });
    eq(言(字.res, 2).頭, '1か所 直して 書き出しました', '字＋普通');
  });
}

const 決め = [
  ['決め1 数は 有限の 物だけ', { bookOpen: ["var num = typeof val === 'number' ? (isFinite(val) ? val : null)\n        : (val !== '' && isFinite(Number(val)) ? Number(val) : null);", "var num = typeof val === 'number' ? val : (val !== '' && !isNaN(Number(val)) ? Number(val) : null);"] }],
  ['決め2 式の 数の 答え・数の マスは #NUM!', { bookOpen: ["if ((式 && !c0.d字) || typeof val === 'number') 誤り = '#NUM!';", ''] }],
  ['決め3 式の 数の 答えだけ（d字 の 式は 字）', { bookOpen: ["if ((式 && !c0.d字) || typeof val === 'number')", "if (式 || typeof val === 'number')"] }],
  ['決め4 非有限か は ±Infinity だけ（NaN の 字は 字）', { bookOpen: ['return n === Infinity || n === -Infinity;', 'return !isFinite(n);'] }],
  ['決め5 setCell の 最後の 守り', { xlsxEdit: ['} else if (!isFinite(Number(spec.v))) {', '} else if (false) {'] }],
  ['決め6 板のxml の 最後の 守り', { xlsxEdit: ['} else if (!isFinite(Number(v))) {', '} else if (false) {'] }],
];

const 決めxlsb = [
  ['決めX1 元の 板の Inf は 書かずに 分ける', { bookOpen: ['if (非有限か(val)) { 見る.push(k); return; }', ''] }],
  ['決めX2 式か は ファイルの 記録で', { xlsbEdit: ['return { key: key, 式: j !== undefined && FORMULA_IDS.indexOf(p.recs[j].id) >= 0 };', 'return { key: key, 式: false };'] }],
  ['決めX3 分けるのは 差し込みの 前', { xlsbEdit: ['書かなかった: 書かなかった, 非有限: 非有限, 式の上: 式の上 };', '書かなかった: 書かなかった, 非有限: (見るだけ || []).map(function (key) { var j = map[key]; return { key: key, 式: j !== undefined && FORMULA_IDS.indexOf(p.recs[j].id) >= 0 }; }), 式の上: 式の上 };'] }],
  ['決めX4 足した 板の Inf は 書かずに 数える', { bookOpen: ['              if (非有限か(val)) {\n', '              if (false) {\n'] }],
  ['決めX5 hairanai が 言った 物は 数えない', { bookOpen: ["if (!(typeof v0 === 'string' && v0 !== '' && isNaN(Number(v0)))) 書けない値数++;", '書けない値数++;'] }],
  ['決めX6 editSheet の 最後の 守り', { xlsbEdit: ["if (typeof cells[key] !== 'number' || !isFinite(cells[key])) { 書かなかった.push(key); return; }", ''] }],
  ['決めX7 xlsb板を作る の 最後の 守り', { xlsbEdit: ['if (!isFinite(v)) return;', ''] }],
  ['決めX8 書けない 物でも 印', { bookOpen: ['if (触れなかった数 + 非有限式数 + 書けない値数 + 飛ばした数 > 0 &&', 'if (触れなかった数 + 飛ばした数 > 0 &&'] }],
  ['決めX9 早く 返すのは 書けない 物が 0 の 時だけ', { bookOpen: ['if (!touched.length && 非有限式数 + 書けない値数 === 0)', 'if (!touched.length)'] }],
  ['決めX10 印は 立てる 関数の 答え', { bookOpen: ['touched.push(wbName); 印 = true; }', 'touched.push(wbName); }'] }],
  ['決めX11 印は workbook.bin の 差し替えで 見ない', { bookOpen: ['      var 印 = false;\n', '      var 印 = sheets.some(function (sh) { return opened.sheetNames.indexOf(sh.name) < 0; });\n'] }],
  ['決めX12 書いた数 は 書いた 所で 数える', { bookOpen: ['書いた数 += (ed.done || []).length + (ed.足した || []).length;', '書いた数 += Object.keys(cells).length;'] }],
  ['決めX13 帯は 印で 分ける', { bookOpen: ['var 印 = !!r.印, 句 = [];', 'var 印 = true, 句 = [];'] }],
];
決め.push(...決めxlsb);

if (根の引数 > 0) {
  /* ★期待値を 取る★（試験 では 無い） */
  const { BookOpen } = 組む({});
  for (const [名, 変, 足] of X6の組) { const { out } = await xlsbで保存(BookOpen, 変, 足); console.log("  '" + 名 + "': '" + 指紋(out) + "',"); }
  process.exit(0);
}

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
