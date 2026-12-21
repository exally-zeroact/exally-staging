/* keshita-masu.test.mjs — ★開いた .xlsx で 消した マス（Delete・行の 削除）を 保存で 本当に 消す★（2026-12-19 c0j-a / c0j-a3）
 *
 * ★前に 起きて いた 事（本番 d15405ed）★
 *   A1..A3=10,20,30 で A2 を Delete ⇒ 保存 ⇒ A2=20 の まま（黙って）。行2 を 消す ⇒ 10,30,30（同じ 行が 2つ）。
 *   因＝changedCells が「今 '' 」を 飛ばし（1117）・今の マス しか 歩かなかった。
 * ★決め（紙 sadame_exally_c0j_a_keshita_masu_v4 ／ sadame_exally_c0j_a3_keshita_kaku）★
 *   消す＝Excel の ClearContents と 同じ形（<c r s/>・s は 残す）。式を 消したら calcChain を 外す（rels の Type で 探す）。
 *   共有の 式の 元・配列の 範囲の 中は 書かず 数える（元を 消すと Excel が 開けない＝k6）。
 *   溢れだった マス（控えを 取った 時）が 空いても 消さない。答えが '' の 式を Delete したら 消す。
 *   期待は ★Excel の 実測（truth_j/k）と 手で 書いた 値★（うちの 作りから 作らない）。
 *
 * K11（作る 時に 1回・記録）2026-12-19 実Excel（COM）で KESHITA_DUMP の K2/K6/K7/K8b/K14 を 開いた ⇒ 5本 とも 開けた（修復 なし）。
 *   K6 B3 空・B1 =A1*2 残る／K8b D1 空／K14 板 2枚。台本 scratchpad 662285665694/k11.ps1。
 * 使い方: node tests/keshita-masu.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const XlsbEdit = require(path.join(ROOT, 'lib/xlsb-edit.js'));
const XlsbJitai = require(path.join(ROOT, 'lib/xlsb-jitai.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js', 壊し.xlsxEdit))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), {});
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, BookOpen: box.__BookOpen };
}

const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });

/** 手で 書いた 本。板ごとに sheetData の 中身。calcChain: Target の 字（無ければ 付けない） */
async function 手本(板たち, calcChain) {
  const wb = XLSX.utils.book_new();
  板たち.forEach((b) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), b.name));
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: false })));
  for (let i = 0; i < 板たち.length; i++) {
    const part = 'xl/worksheets/sheet' + (i + 1) + '.xml';
    let t = await z.text(part);
    t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, '<sheetData>' + 板たち[i].xml + '</sheetData>')
      .replace(/<dimension ref="[^"]*"\/>/, '');
    z.replaceText(part, t);
  }
  if (calcChain) {
    const 中 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/><c r="B2"/><c r="B3"/></calcChain>';
    z.addText('xl/calcChain.xml', 中);
    let rels = await z.text('xl/_rels/workbook.xml.rels');
    rels = rels.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="' + calcChain + '"/></Relationships>');
    z.replaceText('xl/_rels/workbook.xml.rels', rels);
    let ct = await z.text('[Content_Types].xml');
    ct = ct.replace('</Types>', '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>');
    z.replaceText('[Content_Types].xml', ct);
  }
  const b = await z.build();
  return b.bytes;
}
const 数 = (r, a) => '<c r="' + a + '"><v>' + r + '</v></c>';
/* 列A＝10,20,30 ／ 列B＝共有の 式 =A*2（B1 が 元） ／ C1:C2＝配列の 式 ／ D1＝答えが '' の 式 ／ E2＝書式だけ 付いた 値 */
const 基本 = '<row r="1">' + 数(10, 'A1') + '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>20</v></c>'
  + '<c r="C1"><f t="array" ref="C1:C2">A1:A2*3</f><v>30</v></c><c r="D1" t="str"><f>IF(A1&gt;100,1,"")</f><v></v></c></row>'
  + '<row r="2">' + 数(20, 'A2') + '<c r="B2"><f t="shared" si="0"/><v>40</v></c><c r="C2"><v>60</v></c><c r="E2" s="0"><v>7</v></c></row>'
  + '<row r="3">' + 数(30, 'A3') + '<c r="B3"><f t="shared" si="0"/><v>60</v></c></row>';

async function 中身(bytes, part = 'xl/worksheets/sheet1.xml') {
  const z = ZipSurgeon.read(bytes);
  const t = await z.text(part);
  return {
    z, xml: t,
    rels: await z.text('xl/_rels/workbook.xml.rels'),
    ct: await z.text('[Content_Types].xml'),
    calc: z.has('xl/calcChain.xml'),
    マス: (a) => { const m = t.match(new RegExp('<c\\b[^>]*?\\br="' + a + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')); return m ? m[0] : null; },
  };
}

async function 試す(壊し) {
  const { XlsxEdit, BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes, name = 'x.xlsx') => { BookOpen.reset(); return BookOpen.openFile(fakeFile(name, bytes)); };
  const 空 = () => ({ v: '', f: '', d: '' });   /* ★book.html の Delete（setCell(r,c,'')）と 同じ 形★ */
  /* ★KESHITA_DUMP=道 で 出した ファイルを 置く＝実Excel（COM）で 開けるかを 作る 時に 確かめる（K11）★ */
  const 置く = (名, b) => { if (process.env.KESHITA_DUMP && !壊し) fs.writeFileSync(path.join(process.env.KESHITA_DUMP, 名 + '.xlsx'), b); };
  const 保存 = (r) => BookOpen.saveOpened(r.sheets);

  await T('K1 A2 を Delete ⇒ <c r="A2"/>・読み戻すと A2 無し（前は 20 が 残った）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }], 'calcChain.xml'));
    r.sheets[0].data['1,0'] = 空();
    const res = await 保存(r), c = await 中身(res.bytes);
    eq(c.マス('A2'), '<c r="A2"/>', 'A2');
    eq(XLSX.read(res.bytes, { type: 'array' }).Sheets.S.A2, undefined, '読み戻し A2');
    eq(c.calc, true, '式で ない マスを 消しても calcChain は 残す');
    eq(res.書いた数, 1, '書いた数');
  });

  await T('K2 行2 を 消す（10,20,30）⇒ 10,30,空（前は 10,30,30）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: '<row r="1">' + 数(10, 'A1') + '</row><row r="2">' + 数(20, 'A2') + '</row><row r="3">' + 数(30, 'A3') + '</row>' }]));
    const d = r.sheets[0].data;
    d['1,0'] = d['2,0']; delete d['2,0'];   /* ★行を 詰める＝最後の 行の 鍵は 無くなる★ */
    const 出 = (await 保存(r)).bytes; 置く('K2', 出);
    const ws = XLSX.read(出, { type: 'array' }).Sheets.S;
    eq(ws.A1.v, 10, 'A1'); eq(ws.A2.v, 30, 'A2'); eq(ws.A3, undefined, 'A3');
  });

  await T('K3 書式付き E2 を Delete ⇒ <c r="E2" s="0"/>（Excel と 同じ・書式は 残す）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    r.sheets[0].data['1,4'] = 空();
    eq((await 中身((await 保存(r)).bytes)).マス('E2'), '<c r="E2" s="0"/>', 'E2');
  });

  await T('K6 共有の 子 B3 を Delete ⇒ 書く・calcChain の 部品・rels・型が 揃って 消える', async () => {
    const 元 = await 手本([{ name: 'S', xml: 基本 }], 'calcChain.xml');
    const r = await 開く(元);
    r.sheets[0].data['2,1'] = 空();
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K6', res.bytes);
    eq(c.マス('B3'), '<c r="B3"/>', 'B3');
    eq(c.calc, false, 'calcChain 部品'); eq(/calcChain/.test(c.rels), false, 'rels'); eq(/calcChain/.test(c.ct), false, '型');
    eq(c.マス('B1'), '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>20</v></c>', 'B1 の 元は そのまま');
    const z0 = ZipSurgeon.read(元);
    eq(await c.z.text('xl/styles.xml'), await z0.text('xl/styles.xml'), '触って いない 部品は 同じ');
  });

  await T('K7 共有の 元 B1 を Delete ⇒ 書かない・消せなかった 1・帯の 句', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }], 'calcChain.xml'));
    r.sheets[0].data['0,1'] = 空();
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K7', res.bytes);
    eq(c.マス('B1'), '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>20</v></c>', 'B1');
    eq(res.消せなかった数, 1, '消せなかった数');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.句.some((x) => /1か所は 共有の式の元・配列の式の中なので 書けません/.test(x)), true, '句');
    eq(言.書けなかった, 1, '書けなかった');
    eq(c.calc, true, '何も 消して いない＝calcChain は 残す');
  });

  await T('K7b 配列の 中 C2（開いた 時から 溢れ先）を Delete ⇒ 書かない（紙 a v4 §5＝Excel が 配列の 答えを 作り直す）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    eq(BookOpen.changedCells(r.sheets[0])['1,2'], undefined, '触る 前');
    r.sheets[0].data['1,2'] = 空();
    eq(BookOpen.changedCells(r.sheets[0])['1,2'], undefined, 'Delete 後も 出さない');
    const res = await 保存(r);
    eq(res.log && res.log.noChange, true, 'noChange');
  });

  await T('K7c 配列の 中 C2 に 5 を 打つ ⇒ 書かない・1（Excel も 配列の 一部は 変えさせない）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    r.sheets[0].data['1,2'] = { v: 5, f: '5', d: '5' };
    const res = await 保存(r);
    eq((await 中身(res.bytes)).マス('C2'), '<c r="C2"><v>60</v></c>', 'C2');
    eq(res.消せなかった数, 1, '数');
  });

  await T('K8 答えが \'\' の 式 D1 は 触らなければ 書かない', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    eq(BookOpen.changedCells(r.sheets[0])['0,3'], undefined, 'D1');
  });

  await T('K8b 答えが \'\' の 式 D1 を Delete ⇒ 消す（前は 式が 戻った）・calcChain も 外す', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }], 'calcChain.xml'));
    r.sheets[0].data['0,3'] = 空();
    const o8 = (await 保存(r)).bytes; 置く('K8b', o8);
    const c = await 中身(o8);
    eq(c.マス('D1'), '<c r="D1"/>', 'D1'); eq(c.calc, false, 'calcChain');
  });

  await T('K10 何も 変えない ⇒ 元の バイト列（noChange）', async () => {
    const 元 = await 手本([{ name: 'S', xml: 基本 }]);
    const r = await 開く(元);
    const res = await 保存(r);
    eq(res.log && res.log.noChange, true, 'noChange'); eq(res.bytes.length, 元.length, '長さ');
  });

  await T('K12 控えで 溢れの マスが 縮んで 空く ⇒ 書かない', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    const sh = r.sheets[0];
    sh.data['5,0'] = { v: 2, f: '', d: '2', _溢れ元: '4,0' };   /* ★うちの 計算で 溢れた マス★ */
    BookOpen.rebaseSheet(sh, {});                              /* ★人の 操作の 前の 1回★ */
    delete sh.data['5,0'];                                     /* ★_古い溢れを消す★ */
    eq(BookOpen.changedCells(sh)['5,0'], undefined, 'A6');
  });

  await T('K12b 台の 溢れが 外れて また 付く ⇒ 書かない', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    const sh = r.sheets[0];
    sh.data['6,0'] = { v: 3, f: '', d: '3', _台溢れ元: '4,0' };
    BookOpen.rebaseSheet(sh, {});
    delete sh.data['6,0'];
    eq(BookOpen.changedCells(sh)['6,0'], undefined, '外れた 時');
    sh.data['6,0'] = { v: 3, f: '', d: '3', _台溢れ元: '4,0' };
    eq(BookOpen.changedCells(sh)['6,0'], undefined, '付き直した 時');
  });

  await T('K12c A2=20 を Delete ⇒ そこへ 溢れて 縮む ⇒ 消す（順番に 左右されない）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    const sh = r.sheets[0], 除く = {};
    BookOpen.rebaseSheet(sh, 除く);
    sh.data['1,0'] = 空(); 除く['S|1,0'] = {};
    sh.data['1,0'] = { v: 9, f: '', d: '9', _溢れ元: '0,0' };   /* 溢れが 来る */
    delete sh.data['1,0'];                                       /* 縮む */
    eq(BookOpen.changedCells(sh)['1,0'], '', 'A2');
  });

  await T('K12d 行を 消して から 溢れが 縮む ⇒ 空いた 最後の 行は 消す', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: '<row r="1">' + 数(10, 'A1') + '</row><row r="2">' + 数(20, 'A2') + '</row><row r="3">' + 数(30, 'A3') + '</row>' }]));
    const sh = r.sheets[0], d = sh.data;
    BookOpen.rebaseSheet(sh, {});
    d['1,0'] = d['2,0']; d['2,0'] = { v: 1, f: '', d: '1', _溢れ元: '0,1' };
    delete d['2,0'];
    const ch = BookOpen.changedCells(sh);
    eq(ch['1,0'], 30, 'A2'); eq(ch['2,0'], '', 'A3');
  });

  await T('K13 板の 名に | ⇒ 正しい 板で 消す', async () => {
    const r = await 開く(await 手本([{ name: 'a|b', xml: 基本 }, { name: 'a', xml: 基本 }]));
    r.sheets[0].data['1,0'] = 空();
    const res = await 保存(r);
    eq((await 中身(res.bytes, 'xl/worksheets/sheet1.xml')).マス('A2'), '<c r="A2"/>', 'a|b の A2');
    eq((await 中身(res.bytes, 'xl/worksheets/sheet2.xml')).マス('A2'), '<c r="A2"><v>20</v></c>', 'a の A2');
  });

  await T('K14 板を 足す＋式を 消す ⇒ [Content_Types] に 足した 板が 在り calcChain が 無い', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }], 'calcChain.xml'));
    r.sheets[0].data['2,1'] = 空();
    r.sheets.push({ name: 'New', data: { '0,0': { v: 5, f: '5', d: '5' } } });
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K14', res.bytes);
    eq(/calcChain/.test(c.ct), false, 'calcChain の 型'); eq(/worksheets\/sheet2\.xml/.test(c.ct), true, '足した 板の 型');
    eq(res.書いた数, 2, '書いた数（消す 1＋足した 板 1）');
  });

  await T('K14b calcChain の Target が "/xl/calcChain.xml"（絶対） ⇒ 部品・型 とも 消える', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }], '/xl/calcChain.xml'));
    r.sheets[0].data['2,1'] = 空();
    const c = await 中身((await 保存(r)).bytes);
    eq(c.calc, false, '部品'); eq(/calcChain/.test(c.ct), false, '型'); eq(/calcChain/.test(c.rels), false, 'rels');
  });

  await T('K15 書いた数＝本当に 書いた 数（消す 2＋値 1＝3・無い マスを 消すは 数えない）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    const d = r.sheets[0].data;
    d['1,0'] = 空(); d['2,0'] = 空(); d['0,0'] = { v: 11, f: '11', d: '11' };
    eq((await 保存(r)).書いた数, 3, '保存');
    const book = await XlsxEdit.open(await 手本([{ name: 'S', xml: 基本 }]));
    await XlsxEdit.setValues(book, 'S', { A9: { 消す: true } });
    eq(book.書いた数, 0, '無い マス');
  });

  await T('K16 字の マスを Delete（d字 が 残る 形）⇒ 消す（空の 字を 書かない）', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: '<row r="1"><c r="A1" t="inlineStr"><is><t>abc</t></is></c></row>' }]));
    r.sheets[0].data['0,0'] = { v: '', f: '', d: '', d字: true };
    eq((await 中身((await 保存(r)).bytes)).マス('A1'), '<c r="A1"/>', 'A1');
  });

  await T('K17 A1 を 11 に ⇒ 共有の 元 B1・配列 C1・溢れ先 C2 の <v> は 新しい 答え（本番前 止め1・前は 古い 答えの まま）・書けなかった 0', async () => {
    const r = await 開く(await 手本([{ name: 'S', xml: 基本 }]));
    const d = r.sheets[0].data;
    d['0,0'] = { v: 11, f: '11', d: '11' }; d['0,1'].d = 22; d['0,2'].d = 33; d['1,2'].d = 99; d['1,2'].v = 99;   /* ★式の 答えは .d（valueOf）★ */
    const res = await 保存(r), c = await 中身(res.bytes);
    eq(c.マス('B1'), '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>22</v></c>', 'B1');
    eq(/<v>33<\/v>/.test(c.マス('C1')), true, 'C1 ' + c.マス('C1')); eq(/<f t="array" ref="C1:C2">/.test(c.マス('C1')), true, 'C1 の 式は そのまま');
    eq(/<v>99<\/v>/.test(c.マス('C2')), true, 'C2 ' + c.マス('C2'));
    eq(BookOpen.保存の言葉(res, 4).書けなかった, 0, '書けなかった');
  });

  return 失敗;
}

const 壊したち = [
  ['控えの 板を 歩かない', { bookOpen: ["Object.keys(板控).forEach(function (k) { if (!Object.prototype.hasOwnProperty.call(data, k)) keys.push(k); });", ''] }, 'K2'],
  ['溢れの 控えを 取らない', { bookOpen: ['if (溢れのマスか(sh.data[k])) opened.溢れの控え', 'if (false) opened.溢れの控え'] }, 'K12'],
  ['式の 控えを 取らない', { bookOpen: ["if (ws[a].f !== undefined && ws[a].f !== null && ws[a].f !== '') { 式の控え", 'if (false) { 式の控え'] }, 'K8b'],
  ['calcChain を 残す', { xlsxEdit: ['if (book.式を消した && book.relsXml)', 'if (false)'] }, 'K6'],
  ['守りを 外す', { xlsxEdit: ['if (!答えだけ && 守る(addr)) {', 'if (false) {'] }, 'K7'],
  ['答えも 守りで 飛ばす', { xlsxEdit: ['var 答えだけ = !!(cells[addr] && cells[addr].答え && !cells[addr].消す);', 'var 答えだけ = false;'] }, 'K17'],
];

if (process.argv.includes('--self-test')) {
  let 悪 = 0;
  for (const [名, 壊し, 期待] of 壊したち) {
    console.log('— 壊す: ' + 名);
    const 失敗 = await 試す(壊し);
    const 赤 = 失敗.some((x) => x.startsWith(期待 + ' '));
    console.log((赤 ? '  ★赤に なった★ ' : '  ✗ 赤に ならない ') + 期待);
    if (!赤) 悪++;
  }
  console.log(悪 ? '[self-test] NG ' + 悪 : '[self-test] OK（' + 壊したち.length + 'つ 全部 赤）');
  process.exit(悪 ? 1 : 0);
} else {
  const 失敗 = await 試す();
  console.log(失敗.length ? '失敗 ' + 失敗.length + ': ' + 失敗.join(' / ') : '全部 ok');
  process.exit(失敗.length ? 1 : 0);
}
