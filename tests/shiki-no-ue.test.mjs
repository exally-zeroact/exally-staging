/* shiki-no-ue.test.mjs — ★開いた .xlsx で 式の マスに 値を 打つと 保存で 式を 外す★（2026-12-19 c0j-b）
 *
 * ★前に 起きて いた 事（本番 dc64fae5）★
 *   B1 =A1*2 に 5 を 打って 保存 ⇒ <f>A1*2</f><v>5</v> ⇒ Excel が 開いて 計算し直し 20（打った 5 が 黙って 消えた）。
 *   答えと 同じ 20 を 打つと「変わって いない」で 書かれず 式の まま。因＝xlsx-edit setCell が fPart を いつも 残した。
 * ★決め（紙 sadame_exally_c0j_b_shiki_no_ue_v4）★
 *   控えで 式・今は 式で ない 値 ⇒ <f>・t・cm・vm を 外して 値を 書く・calcChain を 外す。
 *   共有の 式の 元・配列の 中は 書かず 数えて 帯で 言う（a3 の 守り）。.xlsb は 外の 話。
 *   期待は ★Excel の 実測（Excel 自身が 値を 打つと <f> が 消える）と 手で 書いた 値★。
 * K11（作る 時に 1回・記録）: SHIKI_DUMP=道 で K4/K16/K20 を 出し 実Excel（COM）で 開く。
 *   2026-12-19 実Excel で 3本 とも 開けた（修復 なし・CalculateFull 後）：K4 B1=5（式 無し）／K16 B3=7・B2 =A2*2 残る／K20 B1=abc・D2 空。
 * 使い方: node tests/shiki-no-ue.test.mjs [--self-test]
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

async function 手本(xml, calcChain = true) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: false })));
  const part = 'xl/worksheets/sheet1.xml';
  let t = await z.text(part);
  t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, '<sheetData>' + xml + '</sheetData>').replace(/<dimension ref="[^"]*"\/>/, '');
  z.replaceText(part, t);
  if (calcChain) {
    z.addText('xl/calcChain.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/><c r="B2"/><c r="B3"/><c r="C1"/></calcChain>');
    let rels = await z.text('xl/_rels/workbook.xml.rels');
    rels = rels.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>');
    z.replaceText('xl/_rels/workbook.xml.rels', rels);
    let ct = await z.text('[Content_Types].xml');
    ct = ct.replace('</Types>', '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>');
    z.replaceText('[Content_Types].xml', ct);
  }
  return (await z.build()).bytes;
}
const 数 = (r, a) => '<c r="' + a + '"><v>' + r + '</v></c>';
/* j1＝B1 =A1*2（ふつうの 式）／ k＝B2:B3 共有の 式 =A*2（B2 が 元）／ C1:C2 配列の 式／ D2 字 'abc' */
const 本 = '<row r="1">' + 数(10, 'A1') + '<c r="B1"><f>A1*2</f><v>20</v></c><c r="C1"><f t="array" ref="C1:C2">A1:A2*3</f><v>30</v></c></row>'
  + '<row r="2">' + 数(20, 'A2') + '<c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>40</v></c><c r="C2"><v>60</v></c><c r="D2" t="inlineStr"><is><t>abc</t></is></c></row>'
  + '<row r="3">' + 数(30, 'A3') + '<c r="B3"><f t="shared" si="0"/><v>60</v></c></row>';

async function 中身(bytes) {
  const z = ZipSurgeon.read(bytes), t = await z.text('xl/worksheets/sheet1.xml');
  return {
    z, rels: await z.text('xl/_rels/workbook.xml.rels'), ct: await z.text('[Content_Types].xml'), calc: z.has('xl/calcChain.xml'),
    マス: (a) => { const m = t.match(new RegExp('<c\\b[^>]*?\\br="' + a + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')); return m ? m[0] : null; },
  };
}

async function 試す(壊し) {
  const { BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes) => { BookOpen.reset(); return BookOpen.openFile(fakeFile('x.xlsx', bytes)); };
  const 打つ = (v) => ({ v, f: String(v), d: String(v) });   /* ★book.html で 打った 形（keshita-masu K7c と 同じ）★ */
  const 置く = (名, b) => { if (process.env.SHIKI_DUMP && !壊し) fs.writeFileSync(path.join(process.env.SHIKI_DUMP, 名 + '.xlsx'), b); };
  const 保存 = (r) => BookOpen.saveOpened(r.sheets);

  await T('K4 B1 =A1*2 に 5 ⇒ <f> 無し・<v>5</v>・calcChain の 部品・rels・型が 消え 他の 部品は 同じ', async () => {
    const 元 = await 手本(本);
    const r = await 開く(元);
    r.sheets[0].data['0,1'] = 打つ(5);
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K4', res.bytes);
    eq(c.マス('B1'), '<c r="B1"><v>5</v></c>', 'B1');
    eq(c.calc, false, 'calcChain 部品'); eq(/calcChain/.test(c.rels), false, 'rels'); eq(/calcChain/.test(c.ct), false, '型');
    const z0 = ZipSurgeon.read(元);
    eq(await c.z.text('xl/styles.xml'), await z0.text('xl/styles.xml'), 'styles は 同じ');
    /* workbook.xml は 保存が いつも 計算し直しの 印（fullCalcOnLoad）を 立てる＝比べない */
    eq(XLSX.read(res.bytes, { type: 'array', cellFormula: true }).Sheets.S.B1.f, undefined, '読み戻し 式 無し');
    eq(res.書いた数, 1, '書いた数');
  });

  await T('K5 B1 に 答えと 同じ 20 を 打つ ⇒ 式を 外す（前は「変わって いない」で 式の まま）', async () => {
    const r = await 開く(await 手本(本));
    r.sheets[0].data['0,1'] = 打つ(20);
    const res = await 保存(r);
    eq(!!(res.log && res.log.noChange), false, 'noChange で ない');
    eq((await 中身(res.bytes)).マス('B1'), '<c r="B1"><v>20</v></c>', 'B1');
  });

  await T('K5b B1 に 字 "abc" を 打つ ⇒ 式を 外して 字で 書く', async () => {
    const r = await 開く(await 手本(本));
    r.sheets[0].data['0,1'] = 打つ('abc');
    const b = (await 保存(r)).bytes, ws = XLSX.read(b, { type: 'array', cellFormula: true }).Sheets.S;
    eq(ws.B1.v, 'abc', 'B1 の 値'); eq(ws.B1.f, undefined, 'B1 の 式');
  });

  await T('K16 共有の 子 B3 に 7 ⇒ 書く（式 無し）・元 B2 は そのまま', async () => {
    const r = await 開く(await 手本(本));
    r.sheets[0].data['2,1'] = 打つ(7);
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K16', res.bytes);
    eq(c.マス('B3'), '<c r="B3"><v>7</v></c>', 'B3');
    eq(c.マス('B2'), '<c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>40</v></c>', 'B2');
    eq(res.消せなかった数, 0, '書けなかった 0');
  });

  await T('K17 共有の 元 B2 に 7 ⇒ 書かない・書けなかった 1・帯の 句', async () => {
    const r = await 開く(await 手本(本));
    r.sheets[0].data['1,1'] = 打つ(7);
    const res = await 保存(r), c = await 中身(res.bytes);
    eq(c.マス('B2'), '<c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>40</v></c>', 'B2');
    eq(res.消せなかった数, 1, '数');
    eq(BookOpen.保存の言葉(res, 1).句.some((x) => /1か所は 共有の式の元・配列の式の中なので 書けません/.test(x)), true, '句');
    eq(c.calc, true, '何も 外して いない＝calcChain は 残す');
  });

  await T('K18 配列の 元 C1 に 7 ⇒ 書かない・書けなかった 1', async () => {
    const r = await 開く(await 手本(本));
    r.sheets[0].data['0,2'] = 打つ(7);
    const res = await 保存(r), c = await 中身(res.bytes);
    eq(c.マス('C1'), '<c r="C1"><f t="array" ref="C1:C2">A1:A2*3</f><v>30</v></c>', 'C1');
    eq(res.消せなかった数, 1, '数');
  });

  await T('K20 字の マス（D2 "abc"）が 式の 番地 B1 へ 動く（並べ替え・行の 削除の 形）⇒ 式 無しの 字・D2 は 消す', async () => {
    const r = await 開く(await 手本(本));
    const d = r.sheets[0].data;
    d['0,1'] = d['1,3']; delete d['1,3'];
    const res = await 保存(r), c = await 中身(res.bytes); 置く('K20', res.bytes);
    const ws = XLSX.read(res.bytes, { type: 'array', cellFormula: true }).Sheets.S;
    eq(ws.B1.v, 'abc', 'B1'); eq(ws.B1.f, undefined, 'B1 の 式'); eq(c.マス('D2'), '<c r="D2"/>', 'D2 は 消す');
  });

  await T('K19 触って いない 式 B1 は 取り直しの 後も <f> を 残す（A1 だけ 打つ）', async () => {
    const r = await 開く(await 手本(本));
    const sh = r.sheets[0];
    sh.data['0,0'] = 打つ(11); sh.data['0,1'].d = 22;
    BookOpen.rebaseSheet(sh, { 'S|0,0': {} });
    const c = await 中身((await 保存(r)).bytes);
    eq(c.マス('A1'), '<c r="A1"><v>11</v></c>', 'A1');
    eq(/<f>A1\*2<\/f>/.test(c.マス('B1')), true, 'B1 ' + c.マス('B1'));
    eq(c.calc, true, 'calcChain は 残す');
  });

  await T('K19b 式の 上に 打った 後 取り直し（打った マスは 除く）⇒ 式を 外す 事は 消えない', async () => {
    const r = await 開く(await 手本(本));
    const sh = r.sheets[0];
    sh.data['0,1'] = 打つ(20);
    BookOpen.rebaseSheet(sh, { 'S|0,1': {} });
    eq((await 中身((await 保存(r)).bytes)).マス('B1'), '<c r="B1"><v>20</v></c>', 'B1');
  });

  return 失敗;
}

const 壊したち = [
  ['<f> を 残す', { xlsxEdit: ["      fPart = '';\n", ''] }, 'K4'],
  ['式の 控えを 見ない', { bookOpen: ["return !!(opened.式の控え || {})[sh.name + '|' + k];", 'return false;'] }, 'K5'],
  ['守りを 外す', { xlsxEdit: ['if (!答えだけ && 守る(addr)) {', 'if (false) {'] }, 'K17'],
];

if (process.argv.includes('--self-test')) {
  let 悪 = 0;
  for (const [名, 壊し, 期待] of 壊したち) {
    console.log('— 壊す: ' + 名);
    const 赤 = (await 試す(壊し)).some((x) => x.startsWith(期待 + ' '));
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
