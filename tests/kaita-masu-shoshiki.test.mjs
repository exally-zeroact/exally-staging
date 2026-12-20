/* kaita-masu-shoshiki.test.mjs — ★開いた .xlsx の 保存で、書いた マスの 画面の 表示形式を 書く★（2026-12-20 c0h v2）
 *
 * ★前に 起きて いた 事（本番 a376aa4d）★
 *   保存は 表示形式を 1つも 書かなかった（collectValues は 値だけ・xlsx-edit.js に styles の 道が 無い）。
 *   打った 2026/8/1・10%・1,234 が Excel で 46235・0.1・1234 に 戻った（黙って）。
 * ★決め（紙 sadame_exally_c0h_kaita_masu_no_shoshiki_v2_2026-12-20.md）★
 *   §1 書くのは ファイルの 書式が 標準（numFmtId 0）の マスだけ。書式が 在る マス（和暦57・"円"・%）は s を 触らない。
 *   §2 組み込みの 字は 元の 番号（'m/d/yy'＝14・'0%'＝9）。他は 自前（同じ 字は 使い回す・番号は 最大+1）。
 *   §3 元の xf を 写して numFmtId だけ 替える（塗り 等は 残す）・同じ 組は 1つ。足した 板も 同じ。
 *   §4 styles が 無い 時は 値を 書いて 数える（帯の 言葉）。
 *   期待は ★手で 書いた 表★（うちの 作りから 作らない）。実Excel で 開けるかは tests/kaita-masu-shoshiki-excel.ps1（作る 時に 1回）。
 * ★§5 実Excel（作る 時に 1回・記録）2026-12-20 COM で S5.xlsx（アプリの 字 80）と H1.xlsx を 開いた ⇒ 2本 とも 修復 なし・80字 とも NumberFormat が 同じ
 *   （Excel は 年/月/時 を "年" と 包み直し ¥ の 前に ! を 付ける＝見え方は 同じ）。'a h:mm' だけ Excel で「a 8:30」＝直して '[$-411]AM/PM h:mm'（午前 8:30）で 書く。
 *   H1: A1 2026/8/1・B1 10%・C1 1,234・D1 和暦 R8.8.1 の まま・F1 黄 の まま・G1 2026/8/1・H1 500円。
 * 使い方: node tests/kaita-masu-shoshiki.test.mjs [--self-test]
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
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js', 壊し.xlsxEdit))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), { XLSX });
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { XlsxEdit, BookOpen: box.__BookOpen };
}
const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });

/* ★手で 書いた styles★ cellXfs: 0 標準／1 和暦57／2 自前176 '#,##0"円"'／3 標準＋黄の 塗り（fillId 2）／4 0.00%（10）／5 日付14 */
const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
  + '<numFmts count="1"><numFmt numFmtId="176" formatCode="#,##0&quot;円&quot;"/></numFmts>'
  + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
  + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
  + '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>'
  + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
  + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
  + '<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
  + '<xf numFmtId="57" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
  + '<xf numFmtId="176" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
  + '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"><alignment horizontal="center"/></xf>'
  + '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
  + '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
  + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
const 行1 = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c><c r="C1"><v>1</v></c><c r="D1" s="1"><v>46000</v></c>'
  + '<c r="E1" s="2"><v>1</v></c><c r="F1" s="3"><v>1</v></c><c r="G1"><v>1</v></c><c r="H1"><v>1</v></c><c r="I1"><v>1</v></c>'
  + '<c r="J1" s="4"><v>1</v></c><c r="M1" s="5"><v>46000</v></c></row>';
const COLS = '<cols><col min="11" max="11" width="9" style="4" customWidth="1"/></cols>';

async function 手本({ styles = true } = {}) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[1]]), 'S');
  const z = ZipSurgeon.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: false })));
  const part = 'xl/worksheets/sheet1.xml';
  let t = await z.text(part);
  t = t.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, COLS + '<sheetData>' + 行1 + '</sheetData>').replace(/<dimension ref="[^"]*"\/>/, '');
  z.replaceText(part, t);
  if (styles) z.replaceText('xl/styles.xml', STYLES);
  else {
    let rels = await z.text('xl/_rels/workbook.xml.rels');
    rels = rels.replace(/<Relationship\b[^>]*\/styles"[^>]*\/>/, '');
    z.replaceText('xl/_rels/workbook.xml.rels', rels);
  }
  const b = await z.build();
  return b.bytes;
}

async function 読み戻す(bytes) {
  const z = ZipSurgeon.read(bytes);
  const 板 = await z.text('xl/worksheets/sheet1.xml');
  const st = z.has('xl/styles.xml') ? await z.text('xl/styles.xml') : '';
  const xfs = (st.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || ['', ''])[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
  const 自前 = {};
  (((st.match(/<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/) || ['', ''])[1]).match(/<numFmt\b[^>]*\/>/g) || []).forEach((n) => { 自前[n.match(/numFmtId="(\d+)"/)[1]] = n.match(/formatCode="([^"]*)"/)[1].replace(/&quot;/g, '"').replace(/&amp;/g, '&'); });
  const s番 = (xml, a) => { const m = xml.match(new RegExp('<c\\b[^>]*?\\br="' + a + '"[^>]*?(?:/>|>)')); if (!m) return null; const s = m[0].match(/\ss="(\d+)"/); return s ? +s[1] : 0; };
  const 書式 = (xml, a) => { const s = s番(xml, a); if (s === null) return null; const x = xfs[s] || ''; const id = +((x.match(/numFmtId="(\d+)"/) || [])[1] || 0); return id >= 164 ? 自前[id] : id; };
  return { z, 板, st, xfs, 自前, s: (a) => s番(板, a), 書式: (a) => 書式(板, a), 書式に: (xml, a) => 書式(xml, a),
    countAttr: +((st.match(/<cellXfs\b[^>]*\scount="(\d+)"/) || [])[1] || -1),
    numCount: +((st.match(/<numFmts\b[^>]*\scount="(\d+)"/) || [])[1] || -1) };
}

/* ★book.html の _打つ と 同じ 形★（新しい 箱・打った 控え）＋ 画面の 表示形式 */
function 打つ(BO, sh, key, v, numFmt, d) {
  const 前 = sh.data[key];
  sh.data[key] = Object.assign({}, 前 || {}, { v: String(v), f: String(v), d: String(d === undefined ? v : d) });
  if (numFmt !== undefined) sh.data[key].numFmt = numFmt;
  BO.打った(sh, key);
}

/* ★§5 アプリが cell.numFmt に 入れる 字の 全部★（作る 所＝book.html の FMT_DATE_TYPES／FMT_TIME_TYPES・釦 % , ¥・toggleDecimal・
   _桁で書式を作る（0〜30桁 × #,##0／0）・打った 時の 自動（yyyy/m/d yyyy-mm-dd・lib/typed-value.js の #,##0 #,##0.00）・Ctrl+; Ctrl+:・dateFmtForFormula）。
   ★足したら ここにも 足す★。実Excel（COM）で 開けて NumberFormat が 同じかは tests/kaita-masu-shoshiki-excel.ps1（S5.xlsx）。 */
/* ★Excel に 無い 字は 直して 書く★（手の 表・実Excel で 測った：'a h:mm' は Excel で「a 8:30」・直した 字は「午前 8:30」） */
const Excelの字 = { 'a h:mm': '[$-411]AM/PM h:mm' };
const アプリの字 = (() => {
  const a = ['m/d', 'mm/dd', 'yyyy/m/d', 'yyyy/mm/dd', 'yyyy-m-d', 'yyyy-mm-dd', 'yyyy年m月d日', 'yyyy年mm月dd日', 'm月d日', 'm月d日(aaa)',
    'h:mm', 'hh:mm', 'h時mm分', 'hh時mm分', 'h:mm AM/PM', 'a h:mm',
    '0%', '#,##0', '¥#,##0', '#,##0.0', '#,##0.00', '0', '0.0', '0.00'];
  for (let k = 0; k <= 30; k++) for (const 頭 of ['#,##0', '0']) a.push(k > 0 ? 頭 + '.' + '0'.repeat(k) : 頭);
  return [...new Set(a)];
})();

async function 試す(壊し) {
  const { BookOpen } = 組む(壊し);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes) => { BookOpen.reset(); return BookOpen.openFile(fakeFile('x.xlsx', bytes)); };
  const 置く = (名, b) => { if (process.env.SHOSHIKI_DUMP && !壊し) fs.writeFileSync(path.join(process.env.SHOSHIKI_DUMP, 名 + '.xlsx'), b); };

  /* 全部 打つ 1回（手の 表）
     A1 日付 yyyy/m/d → 自前（177）／B1 0% → 9／C1 #,##0 → 3／D1 和暦57 に 日付 → 57 の まま／E1 "円" に #,##0 → 176 の まま
     F1 黄の 塗り（標準）に 0% → 9・塗り 2・中寄せ 残る／G1 m/d/yy（14番から Ctrl+D）→ 14／H1 '#,##0"円"' → 176 を 使い回す
     I1 yyyy/m/d → A1 と 同じ xf／J1 0.00% に 0% → 10 の まま／K1 新しい マス（列 K は style 4＝0.00%）に 0% → 10 の まま
     L1 新しい マス（列の 書式 無し）に 0% → 9（B1 と 同じ xf）／M1 日付14 に yyyy/m/d → 14 の まま
     足した 板 N の B1 日付 yyyy/m/d → 自前 177 */
  const 全部 = async (bytes) => {
    const r = await 開く(bytes);
    const sh = r.sheets[0];
    打つ(BookOpen, sh, '0,0', 46235, 'yyyy/m/d', '2026/8/1');
    打つ(BookOpen, sh, '0,1', 0.1, '0%', '10%');
    打つ(BookOpen, sh, '0,2', 1234, '#,##0', '1,234');
    打つ(BookOpen, sh, '0,3', 46235, 'yyyy/m/d', '2026/8/1');
    打つ(BookOpen, sh, '0,4', 1234, '#,##0', '1,234');
    打つ(BookOpen, sh, '0,5', 0.05, '0%', '5%');
    打つ(BookOpen, sh, '0,6', 46235, 'm/d/yy', '2026/8/1');
    打つ(BookOpen, sh, '0,7', 500, '#,##0"円"', '500円');
    打つ(BookOpen, sh, '0,8', 46236, 'yyyy/m/d', '2026/8/2');
    打つ(BookOpen, sh, '0,9', 0.5, '0%', '50%');
    打つ(BookOpen, sh, '0,10', 0.25, '0%', '25%');
    打つ(BookOpen, sh, '0,11', 0.75, '0%', '75%');
    打つ(BookOpen, sh, '0,12', 46235, 'yyyy/m/d', '2026/8/1');
    r.sheets.push({ name: 'N', data: { '0,1': { v: '46235', f: '46235', d: '2026/8/1', numFmt: 'yyyy/m/d' } } });
    return { r, res: await BookOpen.saveOpened(r.sheets) };
  };

  await T('H1 標準の マスだけ 書式を 書く・書式の 在る マスは そのまま（手の 表）', async () => {
    const { res } = await 全部(await 手本());
    置く('H1', res.bytes);
    const o = await 読み戻す(res.bytes);
    eq(o.書式('A1'), 'yyyy/m/d', 'A1'); eq(o.書式('B1'), 9, 'B1'); eq(o.書式('C1'), 3, 'C1');
    eq(o.s('D1'), 1, 'D1 和暦の s'); eq(o.s('E1'), 2, 'E1 円の s');
    eq(o.書式('F1'), 9, 'F1');
    eq(o.書式('G1'), 14, 'G1 m/d/yy は 14 に 戻す'); eq(o.書式('H1'), '#,##0"円"', 'H1');
    eq(o.s('I1'), o.s('A1'), 'I1 は A1 と 同じ xf');
    eq(o.s('J1'), 4, 'J1'); eq(o.s('K1'), 4, 'K1 列の 書式'); eq(o.s('L1'), o.s('B1'), 'L1 は B1 と 同じ xf');
    eq(o.s('M1'), 5, 'M1');
  });

  await T('H2 cellXfs は 違う 組だけ 増える（6＋6＝12・count も 12）・自前は 177 だけ 足す', async () => {
    const { res } = await 全部(await 手本());
    const o = await 読み戻す(res.bytes);
    eq(o.xfs.length, 12, 'xf の 数'); eq(o.countAttr, 12, 'count');
    eq(Object.keys(o.自前).sort().join(','), '176,177', '自前の 番号'); eq(o.自前['177'], 'yyyy/m/d', '177'); eq(o.numCount, 2, 'numFmts count');
  });

  await T('H3 塗りの 在る 標準の マス F1 は 塗り・中寄せを 残して 番号だけ 替える', async () => {
    const { res } = await 全部(await 手本());
    const o = await 読み戻す(res.bytes);
    const x = o.xfs[o.s('F1')];
    eq(/fillId="2"/.test(x) && /applyFill="1"/.test(x) && /<alignment horizontal="center"\/>/.test(x) && /numFmtId="9"/.test(x) && /applyNumberFormat="1"/.test(x), true, 'F1 の xf ' + x);
  });

  await T('H4 足した 板 N の B1 は 日付の 自前（177）', async () => {
    const { res } = await 全部(await 手本());
    const o = await 読み戻す(res.bytes);
    const parts = o.z.names().filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).sort();
    const 板N = await o.z.text(parts[parts.length - 1]);
    eq(o.書式に(板N, 'B1'), 'yyyy/m/d', 'N!B1');
  });

  await T('H5 SheetJS で 読み戻すと 画面と 同じ 字（A1 2026/8/1・B1 10%・C1 1,234）', async () => {
    const { res } = await 全部(await 手本());
    const ws = XLSX.read(res.bytes, { type: 'array', cellNF: true }).Sheets.S;
    eq(ws.A1.z, 'yyyy/m/d', 'A1.z'); eq(ws.B1.z, '0%', 'B1.z'); eq(ws.C1.z, '#,##0', 'C1.z'); eq(ws.A1.v, 46235, 'A1.v');
  });

  await T('H6 帯と 数：書式を書いた数 9（A1 B1 C1 F1 G1 H1 I1 L1 N!B1）・言葉は「値と 表示形式（9か所）」', async () => {
    const { res } = await 全部(await 手本());
    eq(res.書式を書いた数, 9, '書式を書いた数'); eq(res.書式を書けなかった数, 0, '書けなかった');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.文.includes('値と 表示形式（9か所）を 書き換えました'), true, '文 ' + 言.文);
    eq(言.文.includes('値だけ書き換えました'), false, '値だけ と 言わない');
  });

  await T('H7 書式が 無ければ 今の 言葉（値だけ）', async () => {
    const r = await 開く(await 手本());
    打つ(BookOpen, r.sheets[0], '0,0', 7);
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式を書いた数, 0, '数');
    const 言 = BookOpen.保存の言葉(res, 1);
    eq(言.文.includes('値だけ書き換えました'), true, '文');
    const o = await 読み戻す(res.bytes);
    eq(o.xfs.length, 6, 'styles を 変えない'); eq(o.st, STYLES, 'styles.xml 1バイトも 同じ');
  });

  await T('H8 styles の 無い 本：値は 書いて 数える・帯で 言う', async () => {
    const r = await 開く(await 手本({ styles: false }));
    打つ(BookOpen, r.sheets[0], '0,0', 46235, 'yyyy/m/d', '2026/8/1');
    打つ(BookOpen, r.sheets[0], '0,1', 0.1, '0%', '10%');
    const res = await BookOpen.saveOpened(r.sheets);
    eq(res.書式を書いた数, 0, '書いた'); eq(res.書式を書けなかった数, 2, '書けなかった');
    eq(XLSX.read(res.bytes, { type: 'array' }).Sheets.S.A1.v, 46235, '値は 書いた');
    const 言 = BookOpen.保存の言葉(res, 2);
    /* ★c0h-L §7（12-20）★ c0h の 文は 置き換えた＝人が 決めた 表示形式（_自動書式 無し）は A の 句。「値は書きました」は 言わない */
    eq(言.文.includes('2か所の 書式（表示形式・太字・色・罫線など）の 変更は この ファイルに 保存できません'), true, '文 ' + 言.文);
    eq(言.文.includes('値は 書きました'), false, '値は書きました を 言わない');
  });

  await T('H9 アプリが 作る 表示形式の 字を 全部（§5）書いて 読み戻すと 同じ 字（組み込みは 同じ 字の 番号）', async () => {
    const r = await 開く(await 手本());
    const sh = r.sheets[0];
    アプリの字.forEach((fmt, i) => 打つ(BookOpen, sh, (i + 2) + ',0', 46235.5, fmt, 'x'));
    const res = await BookOpen.saveOpened(r.sheets);
    置く('S5', res.bytes);
    if (process.env.SHOSHIKI_DUMP) fs.writeFileSync(path.join(process.env.SHOSHIKI_DUMP, 'S5.json'), JSON.stringify(アプリの字.map((f) => Excelの字[f] || f)));
    eq(res.書式を書けなかった数, 0, '書けなかった');
    const o = await 読み戻す(res.bytes);
    const 表 = XLSX.SSF.get_table();
    const 違う = [];
    アプリの字.forEach((fmt, i) => {
      const g = o.書式('A' + (i + 3));
      const 書く字 = Excelの字[fmt] || fmt;
      const ok = typeof g === 'number' ? 表[g] === 書く字 : g === 書く字;
      if (!ok) 違う.push(fmt + '→' + JSON.stringify(g));
    });
    eq(違う.join(' / '), '', '違う 字');
  });

  await T('H10 条件付き書式（dxf）の 表示形式の 番号は 使い回さない（本番前 taiketsu 止め・実Excel の dxf は 19 に yyyy/m/d）', async () => {
    const 板 = STYLES.replace('<cellStyles', '<dxfs count="1"><dxf><numFmt numFmtId="19" formatCode="yyyy/m/d"/></dxf></dxfs><cellStyles')
      .replace('</cellStyles>', '</cellStyles>');
    const 元 = ZipSurgeon.read(await 手本());
    元.replaceText('xl/styles.xml', 板);
    const r = await 開く((await 元.build()).bytes);
    打つ(BookOpen, r.sheets[0], '0,0', 46235, 'yyyy/m/d', '2026/8/1');
    const res = await BookOpen.saveOpened(r.sheets);
    const o = await 読み戻す(res.bytes);
    eq(o.書式('A1'), 'yyyy/m/d', 'A1 は 自前の yyyy/m/d（19 で ない）');
    eq(Object.keys(o.自前).sort().join(','), '176,177', '自前は 177 を 足す');
    eq(/<dxf><numFmt numFmtId="19" formatCode="yyyy\/m\/d"\/><\/dxf>/.test(o.st), true, 'dxf は そのまま');
  });

  return 失敗;
}

if (process.argv.includes('--self-test')) {
  const 壊し = [
    ['§1 ファイルの 書式を 見ない', { xlsxEdit: ['if (bid !== 0) return null;', 'if (false) return null;'] }, 'H1'],
    ['§2 組み込みを 引かない', { xlsxEdit: ['    var id = 組み込みの番号(fmt);\n', '    var id = null;\n'] }, 'H1'],
    ['§3 同じ 組を 使い回さない', { xlsxEdit: ['if (Object.prototype.hasOwnProperty.call(書.控え, 鍵)) return 書.控え[鍵];', ''] }, 'H2'],
    ['§3 塗りを 捨てる', { xlsxEdit: ['var 新 = 新頭 + base.slice(頭.length);', 'var 新 = \'<xf numFmtId="\' + id + \'" applyNumberFormat="1"/>\';'] }, 'H3'],
    ['§3 足した 板に 書式を 渡さない', { xlsxEdit: ['zip.addText(部品, 板のxml(cells, 書式s));', 'zip.addText(部品, 板のxml(cells));'] }, 'H4'],
    ['§3 styles を 書き戻さない', { xlsxEdit: ['    書式を書き戻す(book);   /* ★c0h v2★ styles.xml は 1回だけ */', ''] }, 'H5'],
    ['§4 言葉を 値だけの まま', { bookOpen: ["var 尾 = 書式数 > 0 ?", "var 尾 = false ?"] }, 'H6'],
    ['§4 styles 無しで 数えない', { xlsxEdit: ["if (!書 || 書.無い || 書.読めない) { 書式の数え(book, addr, sheet, '書式の 部品が 読めない'); return null; }", 'if (!書 || 書.無い || 書.読めない) return null;'] }, 'H8'],
    ['§5 Excel に 無い 字を 直さない', { xlsxEdit: ['    if (Object.prototype.hasOwnProperty.call(Excelの字, fmt)) fmt = Excelの字[fmt];\n', ''] }, 'H9'],
    ['dxf の 番号を 使い回す', { xlsxEdit: ['re = /<numFmt\\b[^>]*\\/>/g;\n      while ((m = re.exec(中))) {', 're = /<numFmt\\b[^>]*\\/>/g;\n      while ((m = re.exec(xml))) {'] }, 'H10'],
    ['collectValues が 書式を 渡さない', { bookOpen: ['sp.書式 = c2.numFmt;', 'void 0;'] }, 'H1'],
  ];
  let 悪 = 0;
  for (const [名, 壊, 頭] of 壊し) {
    const 落ち = await 試す(壊);
    const 赤 = 落ち.some((l) => l.startsWith(頭 + ' '));
    console.log((赤 ? 'ok   ' : 'NG   ') + 名 + ' → ' + 頭 + (赤 ? ' 赤' : ' 緑のまま'));
    if (!赤) 悪++;
  }
  console.log('kaita-masu-shoshiki self-test: ' + (壊し.length - 悪) + '/' + 壊し.length);
  process.exit(悪 ? 1 : 0);
} else {
  const 落ち = await 試す();
  console.log('kaita-masu-shoshiki: ' + (10 - 落ち.length) + ' 緑 / ' + 落ち.length + ' 赤');
  process.exit(落ち.length ? 1 : 0);
}
