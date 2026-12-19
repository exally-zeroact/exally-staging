/* xlsx-masu-tasu.test.mjs — ★開いた .xlsx で ファイルに <c> の 無い マスへ 打っても 保存できる★（2026-12-19 c0g）
 *
 * ★前に 起きて いた 事（本番 2983b710 まで）★ setCell が 「元のファイルにありません」と 投げ ★本 全部が 保存されなかった★。
 * ★決め（紙 sadame_exally_c0g_v3 / v2 / v1）★ 書式は 行(customFormat=1)＞列＞無し・行と マスは 番地の 順・dimension を 広げる。
 *   期待する 形は ★Excel が 書いた g3.xlsx（truth_g.ps1）を 手で 写した 物★＝うちの 出力から 作らない。
 *
 * 使い方: node tests/xlsx-masu-tasu.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));

function 壊して読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す && (壊す[2] || 'lib/xlsx-edit.js') === file) {
    const n = s.split(壊す[0]).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + 壊す[0]);
    s = s.replace(壊す[0], 壊す[1]);
  }
  return s;
}
function 組む(壊す) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 壊して読む('lib/xlsx-edit.js', 壊す))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
  const XE = m.exports;
  /* ★本物の js/book-open.js を 通す★（c0g v5.1 T12'・保存の 配線 saveXlsxLike→setValues の 足してよい まで） */
  const box = { XLSX, ZipSurgeon, XlsxEdit: XE };
  new Function('self', 'window', 壊して読む('js/book-open.js', 壊す) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  XE.BO = box.__BookOpen;
  return XE;
}

/* 手で 書いた 板の 中身で 本を 作る */
async function 本(dimCols, sheetData) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true })));
  const part = z.names().find((n) => /worksheets\/sheet1\.xml$/.test(n));
  let t = await z.text(part);
  t = t.replace(/<dimension\b[^>]*\/>/, '').replace(/<cols>[\s\S]*?<\/cols>/, '');
  t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, dimCols + sheetData);
  z.replaceText(part, t);
  const b = await z.build();
  return { bytes: b.bytes || b, part };
}
async function 打つ(XE, dimCols, sheetData, cells) {
  const { bytes, part } = await 本(dimCols, sheetData);
  const book = await XE.open(bytes);
  await XE.setValues(book, 'S', cells, { 足してよい: () => true });
  const o = await XE.save(book);
  const out = o.bytes || o;
  const t = await ZipSurgeon.read(out).text(part);
  return { t, sd: t.match(/<sheetData>([\s\S]*?)<\/sheetData>/)[1], dim: (t.match(/<dimension ref="([^"]*)"/) || [])[1], out };
}
const n = (v) => ({ v, t: 'n' });

/* g1 の 形（Excel truth_g）：B 列 style=1（0%）・D 列 style=3（@）・5行目 customFormat s=2（0.00）・A1=1・A9=9 */
const G1頭 = '<dimension ref="A1:D9"/><cols><col min="2" max="2" width="9" style="1"/><col min="4" max="4" width="9" style="3"/></cols>';
const G1 = '<sheetData><row r="1" spans="1:4"><c r="A1"><v>1</v></c></row><row r="5" spans="1:4" s="2" customFormat="1"/><row r="9" spans="1:4"><c r="A9"><v>9</v></c></row></sheetData>';

/* ★T12' T4 本物の book-open.js で 開いて 打って 保存★（tests/fixtures/book-open-sample.xlsx・1〜7行・spans 1:5・A1:E7） */
const FIXX = new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures/book-open-sample.xlsx')));
const 偽 = (b) => ({ name: 's.xlsx', arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
/* book.html の _打つ と 同じ 形：setCell は 毎回 新しい 箱（book.html data[key] = next）→ 前と 違う 箱なら 控える */
function 打つ箱(BO, sh, key, v, 断る, d) {
  const 前 = sh.data[key];
  if (!断る) sh.data[key] = Object.assign({}, 前 || {}, { v: String(v), f: String(v), d: String(d === undefined ? v : d) });   /* book.html setCell の next と 同じ 形 */
  if (sh.data[key] && sh.data[key] !== 前) BO.打った(sh, key);
}
async function 開いて(XE, 手) {
  const BO = XE.BO; BO.reset();
  const r = await BO.openFile(偽(FIXX));
  const sh = r.sheets[0];
  手(BO, sh);
  try { const res = await BO.saveOpened(r.sheets); return { out: res.bytes || res }; }
  catch (e) { return { msg: e.message }; }
}
const 止まる = (x) => x.msg && /ファイルに 無い マス（G2）へ 入った 物の 中に/.test(x.msg) ? '' : '止まらない ' + (x.msg || '保存した');
function T12d() {
  return [
    ["T12'a 打った 箱 → 保存・読み直すと 打った 値・spans 1:7・他の 部品は 同じ（T4）", async (XE) => {
      const x = await 開いて(XE, (BO, sh) => 打つ箱(BO, sh, '1,6', 42));
      if (x.msg) return '止まった ' + x.msg;
      const wb = XLSX.read(x.out, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      if (!ws.G2 || ws.G2.v !== 42) return 'G2 ' + JSON.stringify(ws.G2);
      const a = ZipSurgeon.read(FIXX), b = ZipSurgeon.read(x.out);
      const t = await b.text('xl/worksheets/sheet1.xml');
      if (!/<row r="2" spans="1:7"/.test(t)) return 'spans';
      const changed = a.entries.filter((e) => !b.index[e.name] || b.index[e.name].crc !== e.crc).map((e) => e.name);
      const 余計 = changed.filter((nm) => !/worksheets\/sheet1\.xml$|workbook\.xml$|sharedStrings\.xml$/.test(nm));
      return 余計.length ? '余計 ' + 余計.join(',') : '';
    }],
    ["T9 式を 無い マスに 打つ → 答えの 値で 入る・hairanai ①の5 が 1個 数える", async (XE) => {
      const H = require(path.join(ROOT, 'lib/hairanai.js'));
      let 数 = -1;
      const x = await 開いて(XE, (BO, sh) => {
        打つ箱(BO, sh, '1,6', '=1+1', false, '2');
        const r = H.入らない物を数える([sh.name], [sh], {}, 'xlsx', BO.changedCells);
        const 行 = r.中身.find((m) => /式（答えの 値で 入ります/.test(m.何));
        数 = 行 ? 行.数 : 0;
      });
      if (x.msg) return '止まった ' + x.msg;
      if (数 !== 1) return '①の5 ' + 数;
      const ws = XLSX.read(x.out, { type: 'array' });
      const c = ws.Sheets[ws.SheetNames[0]].G2;
      return c && c.v === 2 && !c.f ? '' : 'G2 ' + JSON.stringify(c);
    }],
    ["T12'b 打った 後 箱が 替わった（貼る 等）→ 止まる", async (XE) => 止まる(await 開いて(XE, (BO, sh) => { 打つ箱(BO, sh, '1,6', 42); sh.data['1,6'] = { v: '42', f: '', d: '42' }; }))],
    ["T12'c 同じ 値を 打った 下の 箱が 上へ 動いた（行の 削除・並べ替え・値も 同じ）→ 止まる", async (XE) => 止まる(await 開いて(XE, (BO, sh) => { 打つ箱(BO, sh, '1,6', 42); 打つ箱(BO, sh, '2,6', 42); sh.data['1,6'] = sh.data['2,6']; delete sh.data['2,6']; }))],
    ["T12'd 控えが 無い → 止まる", async (XE) => 止まる(await 開いて(XE, (BO, sh) => { sh.data['1,6'] = { v: '42', f: '', d: '42' }; }))],
    ["T12'e 箱の 中の v を その場で 替えた → 止まる", async (XE) => 止まる(await 開いて(XE, (BO, sh) => { 打つ箱(BO, sh, '1,6', 42); sh.data['1,6'].v = '43'; sh.data['1,6'].d = '43'; }))],
    ["T12'f 貼った 後 打つのを 断られた（保護）→ 控えない → 止まる", async (XE) => 止まる(await 開いて(XE, (BO, sh) => { sh.data['1,6'] = { v: '42', f: '', d: '42' }; 打つ箱(BO, sh, '1,6', 42, true); }))],
  ];
}

const 試験 = [
  ['T1 書式は 行＞列＞無し・行の 順・dimension（Excel g3 と 同じ）', async (XE) => {
    const r = await 打つ(XE, G1頭, G1, { B5: n(0.5), C5: n(0.5), B7: n(0.5), C7: n(0.5), C12: n(0.5) });
    const 期待 = [
      ['B5', '2'], ['C5', '2'], ['B7', '1'], ['C7', null], ['C12', null],
    ];
    for (const [a, s] of 期待) {
      const m = r.sd.match(new RegExp('<c r="' + a + '"([^>]*)>'));
      if (!m) return a + ' が 無い';
      const got = (m[1].match(/\bs="(\d+)"/) || [])[1] || null;
      if (got !== s) return a + ' s=' + got + '（期待 ' + s + '）';
    }
    const 行 = [...r.sd.matchAll(/<row r="(\d+)"/g)].map((m) => m[1]).join(',');
    if (行 !== '1,5,7,9,12') return '行の 順 ' + 行;
    if (r.dim !== 'A1:D12') return 'dimension ' + r.dim;
    if (!/<row r="5" spans="1:4" s="2" customFormat="1">/.test(r.sd)) return '5行目の 属性が 変わった';
    const wb = XLSX.read(r.out, { type: 'array' });
    if (wb.Sheets.S.C12.v !== 0.5 || wb.Sheets.S.A9.v !== 9) return '読み直しの 値';
    return '';
  }],
  ['T2 行の 中は 列の 順（A1,C1 の 間に B1）', async (XE) => {
    const r = await 打つ(XE, '<dimension ref="A1:C1"/>', '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>3</v></c></row></sheetData>', { B1: n(2) });
    const 並び = [...r.sd.matchAll(/<c r="([A-Z]+\d+)"/g)].map((m) => m[1]).join(',');
    return 並び === 'A1,B1,C1' ? '' : '並び ' + 並び;
  }],
  ['T3 自己閉じの 行・空の sheetData', async (XE) => {
    const a = await 打つ(XE, '<dimension ref="A1"/>', '<sheetData><row r="3" ht="20" customHeight="1"/></sheetData>', { B3: n(7) });
    if (!/<row r="3" ht="20" customHeight="1"><c r="B3"><v>7<\/v><\/c><\/row>/.test(a.sd)) return '自己閉じ ' + a.sd;
    if (a.dim !== 'A1:B3') return '1マスの dimension ' + a.dim;
    const b = await 打つ(XE, '', '<sheetData/>', { A2: n(5) });
    if (!/^<row r="2"><c r="A2"><v>5<\/v><\/c><\/row>$/.test(b.sd)) return '空 ' + b.sd;
    return '';
  }],
  ['T5 在る マス・隠れた 行は 触らない', async (XE) => {
    const sd = '<sheetData><row r="1" hidden="1"><c r="A1" s="4"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>';
    const r = await 打つ(XE, '<dimension ref="A1:A2"/>', sd, { B1: n(9) });
    if (!/<row r="1" hidden="1"><c r="A1" s="4"><v>1<\/v><\/c><c r="B1"><v>9<\/v><\/c><\/row>/.test(r.sd)) return '1行目 ' + r.sd;
    if (r.sd.indexOf('<row r="2"><c r="A2"><v>2</v></c></row>') < 0) return '2行目が 変わった';
    return '';
  }],
  ['T6 1MB の 板に 2,000マスを 足しても 3秒 以内', async (XE) => {
    let rows = '';
    for (let i = 1; i <= 14000; i++) rows += '<row r="' + (i * 2) + '"><c r="A' + (i * 2) + '"><v>' + i + '</v></c><c r="C' + (i * 2) + '"><v>' + i + '</v></c></row>';
    const cells = {};
    for (let i = 1; i <= 2000; i++) cells['B' + (i * 2)] = n(i);
    const 大きさ = Buffer.byteLength(rows);
    if (大きさ < 1000000) return '板が 1MB 未満 ' + 大きさ;
    const t0 = Date.now();
    const r = await 打つ(XE, '<dimension ref="A2:C28000"/>', '<sheetData>' + rows + '</sheetData>', cells);
    const ms = Date.now() - t0;
    if (!/<c r="A4000"><v>2000<\/v><\/c><c r="B4000"><v>2000<\/v><\/c><c r="C4000">/.test(r.sd)) return '並び';
    if (process.env.MS) console.log('T6 ' + 大きさ + 'B ' + ms + 'ms');
    return ms < 3000 ? '' : ms + 'ms';
  }],
  ['T12 足してよい が 無い・false の 無い マスは 声を 出して 止める（何も 書かない）・在る マスだけなら 書く', async (XE) => {
    const { bytes } = await 本('<dimension ref="A1"/>', '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>');
    for (const opts of [undefined, {}, { 足してよい: () => false }]) {
      const book = await XE.open(bytes);
      let msg = '';
      try { await XE.setValues(book, 'S', { A2: n(5) }, opts); } catch (e) { msg = e.message; }
      if (!/シート「S」の ファイルに 無い マス（A2）へ 入った 物の 中に、まだ 書き出せない 物/.test(msg)) return '止まらない ' + JSON.stringify(opts) + ' ' + msg;
    }
    const book2 = await XE.open(bytes);
    await XE.setValues(book2, 'S', { A1: n(7) });
    const o = await XE.save(book2);
    const wb = XLSX.read(o.bytes || o, { type: 'array' });
    return wb.Sheets.S.A1.v === 7 ? '' : '在る マスが 書けない';
  }],
  ['T10b 溢れる 式（原点だけ 打った 控え）＝溢れ先は 先に 飛ばす（止めない）・原点は 書く', async (XE) => {
    const { bytes, part } = await 本('<dimension ref="A1"/>', '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>');
    const book = await XE.open(bytes);
    const cells = { B1: { v: 1, t: 'n', 答え: true } };
    for (let i = 2; i <= 5; i++) cells['B' + i] = { v: i, t: 'n', 答え: true, 溢れ: true };
    try { await XE.setValues(book, 'S', cells, { 足してよい: (a) => a === 'B1' }); } catch (e) { return '止まった ' + e.message; }
    const o = await XE.save(book);
    const t = await ZipSurgeon.read(o.bytes || o).text(part);
    return /r="B1"/.test(t) && !/r="B2"/.test(t) ? '' : '原点か 溢れ先';
  }],
  ['T14 打つ 入口 9つが _打つ を 通る（setCell を 直に 呼ばない）', async () => {
    const b = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
    if (!/function _打つ\(r,c,v\)\{[\s\S]{0,200}?setCell\(r,c,v\);[\s\S]{0,120}?後 !== 前[\s\S]{0,80}?BookOpen\.打った\(sh, key\)/.test(b)) return '_打つ の 形';
    const 体 = (名) => { const i = b.indexOf('function ' + 名 + '('); if (i < 0) return null; const j = b.indexOf('\nfunction ', i + 10); return b.slice(i, j < 0 ? undefined : j); };
    const 赤 = [];
    for (const 名 of ['commitEdit', 'fkbCommit', '_帯を確定', 'insertLineBreak', 'pickValidValue', 'フォームを書き込む', '記号を入れる', 'リンクを決める']) {
      const t = 体(名);
      if (!t) { 赤.push(名 + ' 無い'); continue; }
      if (!/_打つ\(/.test(t) || /(^|[^_\w])setCell\(/.test(t)) 赤.push(名);
    }
    if (!/_打つ\(selR1, selC1, got\.formula\)/.test(b)) 赤.push('オートサム');
    return 赤.join(',');
  }],
  ['T13 在る 行の spans を 足した 列まで 広げる（左も 右も）', async (XE) => {
    const r = await 打つ(XE, '<dimension ref="B1:C1"/>', '<sheetData><row r="1" spans="2:3"><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c></row></sheetData>', { A1: n(9), E1: n(8) });
    return /<row r="1" spans="1:5">/.test(r.sd) ? '' : 'spans ' + r.sd.slice(0, 60);
  }],
  ...T12d(),
  ['T10 溢れ先の 無い マスは 足さない', async (XE) => {
    const r = await 打つ(XE, '<dimension ref="A1"/>', '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>', { A2: { v: 2, t: 'n', 答え: true, 溢れ: true }, B1: n(3) });
    if (/r="A2"/.test(r.sd)) return '溢れ先を 足した';
    return /<c r="B1"><v>3<\/v><\/c>/.test(r.sd) ? '' : 'B1 が 無い';
  }],
  ['T11 番地の 無い 行・<x:sheetData> は 声を 出して 止める', async (XE) => {
    for (const sd of ['<x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData>', '<sheetData><row><c><v>1</v></c></row></sheetData>', '<sheetData><row r="1"><c><v>1</v></c></row></sheetData>']) {
      let msg = '';
      try { await 打つ(XE, '', sd, { B5: n(1) }); } catch (e) { msg = e.message; }
      if (!/シート「S」の この シートの 形/.test(msg)) return '止まらない: ' + sd + ' → ' + msg;
    }
    /* 足さなくて よい 時は 今まで 通り（番地の 無い 行が 在っても 投げない） */
    try { await 打つ(XE, '', '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row><c><v>2</v></c></row></sheetData>', { A1: n(5) }); }
    catch (e) { return '足さないのに 止まった ' + e.message; }
    return '';
  }],
];

const 壊し方 = [
  ['(1) 列を 行より 先に 見る', ["if (/\\bcustomFormat=\"(?:1|true)\"/.test(行.属)) s =", "if (false) s ="], 'T1'],
  ['(2) dimension を 広げない', ["xml = xml.replace(/<dimension\\b", "xml = xml.replace(/<dimensionXX\\b"], 'T1'],
  ['(3) 行の 最後に 足す', ["if (ra && 列番号(ra) > p.c) { 入れ所", "if (false) { 入れ所"], 'T2'],
  ['(4) 溢れ先も 足す', ["if (sp.溢れ) { 飛ばす[addr] = true; return; }", ""], 'T10'],
  ['(6) 足してよい を 見ない', ['if (足してよい(addr)) 足す.push(addr); else 足せない.push(addr);', '足す.push(addr);'], 'T12'],
  ['(7) spans を 広げない', ['var a0 = Math.min(+mm[1], p.c), b0 = Math.max(+mm[2], p.c);', 'var a0 = +mm[1], b0 = +mm[2];'], 'T13'],
  ['(8) 箱が 同じかを 見ない', ['箱 && 箱 === 控.obj && 箱.v', '箱 && 箱.v', 'js/book-open.js'], "T12'c"],
  ['(9) v・f を 見ない', ['箱 === 控.obj && 箱.v === 控.v && 箱.f === 控.f', '箱 === 控.obj', 'js/book-open.js'], "T12'e"],
  ['(11) 溢れより 先に 足してよい を 見る', ['if (sp.溢れ) { 飛ばす[addr] = true; return; }', 'if (sp.溢れ && 足してよい(addr)) { 飛ばす[addr] = true; return; }'], 'T10b'],
  ['(10) 保存で 足してよい を 渡さない', ['{ 足してよい: function (a1) { return 打った箱か(sh, a1); } }', '{ 足してよい: function () { return true; } }', 'js/book-open.js'], "T12'd"],
  ['(5) 番地の 無い 行を 見ない', ["if (/<row\\b(?![^>]*?\\br=\")[^>]*>/.test(中) || /<c\\b(?![^>]*?\\br=\")[^>]*>/.test(中)) throw 形が無い();", ""], 'T11'],
];

async function 回す(XE) {
  const 赤 = [];
  for (const [名, f] of 試験) {
    let r;
    try { r = await f(XE); } catch (e) { r = '投げた: ' + e.message; }
    if (r) 赤.push(名 + ' … ' + r);
  }
  return 赤;
}

if (process.argv.includes('--self-test')) {
  let 空振り = 0;
  for (const [名, 壊す, 赤くなる] of 壊し方) {
    const 赤 = await 回す(組む(壊す));
    const ok = 赤.some((x) => x.startsWith(赤くなる));
    console.log((ok ? 'ok   ' : 'NG   ') + 名 + ' → ' + (ok ? 赤くなる + ' 赤' : '赤くならない'));
    if (!ok) 空振り++;
  }
  if (空振り) { console.log('self-test: 空振り ' + 空振り); process.exit(1); }
  console.log('self-test: ' + 壊し方.length + '/' + 壊し方.length);
} else {
  const 赤 = await 回す(組む());
  for (const x of 赤) console.log('NG  ' + x);
  console.log(赤.length ? '赤 ' + 赤.length + '/' + 試験.length : '緑 ' + 試験.length + '/' + 試験.length);
  process.exit(赤.length ? 1 : 0);
}
