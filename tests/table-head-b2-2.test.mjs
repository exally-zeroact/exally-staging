/* table-head-b2-2.test.mjs — ★開いた .xlsx の 表の 見出しに 打った 字を 書き、列の 名と 式の 中の 表[列] も 替える★（2026-12-22 TABLE-HEAD-B2-2）
 *
 * 紙＝memory/sadame_exally_tablehead_b2_2_v3_2026-12-22.md（T1-T7）。
 * ★期待は 実Excel★：T2＝Excel が 同じ 本の 見出しを 替えて 書いた 式（fixtures/table-head/b2-1.json の b2）。他は 手で 書いた。
 * 使い方: node tests/table-head-b2-2.test.mjs [--self-test] [--com <置き場>]
 *   --com＝書いた 本と 期待（kitai.json）→ powershell -File tests/fixtures/table-head/com-b1.ps1 <置き場> が 実Excel で 開いて 式と 値を 比べる
 */
import fs from 'node:fs';
import path from 'node:path';
import { ROOT, ZipSurgeon, 組む, 開く, 鍵, 打つ, マス, 画面 } from '../scripts/_book-dai.mjs';

const COM先 = process.argv.includes('--com') ? process.argv[process.argv.indexOf('--com') + 1] : '', COM期待 = [];
const 読 = (p) => new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures', p)));
const 小本 = 読('c0i/hyou.xlsx'), 大本 = 読('table-head/b2-2-src.xlsx');   /* 小本＝表 T1_ A1:C5（name/kin/memo）／大本＝表 2つ・板 3つ・名前・条件付き書式・グラフ・ピボット */
const 式本 = JSON.parse(fs.readFileSync(path.join(ROOT, 'tests/fixtures/table-head/b2-1.json'), 'utf8')).b2;
const S = 'xl/worksheets/sheet1.xml', T = 'xl/tables/table1.xml', T2 = 'xl/tables/table2.xml', R = 'xl/worksheets/_rels/sheet1.xml.rels', C = '[Content_Types].xml', W = 'xl/workbook.xml';
const 見る = (ok, 言) => { if (!ok) throw new Error(言); };
const 投げる = async (f) => { try { await f(); } catch (e) { return String(e.message); } return ''; };
async function 本(元, 替え = [], 足す = []) {
  const z = ZipSurgeon.read(元), m = {};
  for (const [p, a, b] of 替え) {
    const x = m[p] === undefined ? await z.text(p) : m[p];
    if (x.split(a).length !== 2) throw new Error('材料の 替える所: ' + a);
    m[p] = x.split(a).join(b);
  }
  for (const p of Object.keys(m)) z.replaceText(p, m[p]);
  for (const [p, x] of 足す) z.addText(p, x);
  const o = await z.build(); return new Uint8Array(o.bytes || o);
}
const 解く = (s) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/_x000a_/gi, '\n');
const 名たち = (t) => [...t.matchAll(/<(?:\w+:)?tableColumn\b[^>]*?\sname="([^"]*)"/g)].map((m) => 解く(m[1]));
async function 式たち(z) {
  const 出 = [];
  for (const re of [/^xl\/tables\/table\d+\.xml$/, /^xl\/worksheets\/sheet\d+\.xml$/, /^xl\/workbook\.xml$/]) for (const n of z.names().filter((x) => re.test(x)).sort())
    for (const m of (await z.text(n)).matchAll(/<(f|calculatedColumnFormula|totalsRowFormula|definedName)(?:\s[^>]*[^\/>])?>([^<]*)</g)) 出.push(解く(m[2]));
  return 出;
}
const 断り数 = (G, sh) => G.BO.changedCells.書けない表(sh).length;
async function 書く(G, sheets, 名, 期待) {
  const r = await G.BO.saveOpened(sheets), out = new Uint8Array(r.bytes || r);
  if (COM先 && 期待) { const f = 'b2_' + String(COM期待.length + 1).padStart(2, '0') + '.xlsx'; fs.writeFileSync(path.join(COM先, f), out); COM期待.push({ f, 名, 表: 期待.表 || 1, 見: 期待.見 || {}, 値: 期待.値 || {}, 列: 期待.列 }); }
  return { out, z: ZipSurgeon.read(out) };
}
async function 変わった(a, b) { const x = ZipSurgeon.read(a), y = ZipSurgeon.read(b), 出 = []; for (const n of new Set([...x.names(), ...y.names()])) if (!x.has(n) || !y.has(n) || await x.text(n) !== await y.text(n)) 出.push(n); return 出.sort(); }

/* ── 材料の 替え ── */
const E1 = '<c r="E1"><v>1</v></c>', 式を = (f, 属 = '') => [S, E1, '<c r="E1"><f' + 属 + '>' + f + '</f><v>1</v></c>'], 後ろ = '<phoneticPr fontId="1"/>';
const 部品 = (名, 型, 中 = '<a/>') => [[[C, '</Types>', '<Override PartName="/' + 名 + '" ContentType="application/' + 型 + '"/></Types>']], [[名, 中]]];
const 表属 = (属) => [T, ' totalsRowCount="1"', ' ' + 属 + ' totalsRowCount="1"'], 列名 = (元, 新) => [T, ' name="' + 元 + '"', ' name="' + 新 + '"'];
const 表2 = (名, 中 = '') => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<x:table xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="2" name="' + 名 + '" displayName="' + 名 + '" ref="G1:H3" totalsRowShown="0"><x:autoFilter ref="G1:H3"/><x:tableColumns count="2"><x:tableColumn id="1" name="p"/><x:tableColumn id="2" name="q"' + (中 ? '>' + 中 + '</x:tableColumn>' : '/>') + '</x:tableColumns></x:table>';
const 二つの替え = [
  [S, E1 + '</row>', E1 + '<c r="G1" t="inlineStr"><is><t>p</t></is></c><c r="H1" t="inlineStr"><is><t>q</t></is></c></row>'],
  [S, '<c r="C2" t="s"><v>4</v></c></row>', '<c r="C2" t="s"><v>4</v></c><c r="G2"><v>1</v></c><c r="H2"><f>Futatsu_[[#This Row],[p]]*2</f><v>2</v></c></row>'],
  [S, '<c r="C3" t="s"><v>6</v></c></row>', '<c r="C3" t="s"><v>6</v></c><c r="G3"><v>5</v></c><c r="H3"><f>Futatsu_[[#This Row],[p]]*2</f><v>10</v></c></row>'],
  [S, '<tableParts count="1"><tablePart r:id="rId1"/>', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/>'], [S, '<dimension ref="A1:E5"/>', '<dimension ref="A1:H5"/>'],
  [R, '</Relationships>', '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table2.xml"/></Relationships>'],
  [C, '</Types>', '<Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>']];
const 計算列 = '<x:calculatedColumnFormula>Futatsu_[[#This Row],[p]]*2</x:calculatedColumnFormula>';
const 二つ = (名 = 'Futatsu_', 替え = []) => 本(小本, [...二つの替え, ...替え], [[T2, 表2(名, 計算列)]]);

/* ── T1 本の 調べ [名, 本の 可, 表の 可, 替え, 足す] ── */
const 定義 = (x) => [W, '<calcPr', '<definedNames>' + x + '</definedNames><calcPr'];
const T1表 = [
  ['その まま', true, true, []],
  ['INDIRECT の 字の 中の 表[列]', true, true, [[S, 後ろ, 後ろ + '<conditionalFormatting sqref="A2"><cfRule type="expression" priority="1"><formula>SUM(INDIRECT("T1_[kin]"))&gt;1</formula></cfRule></conditionalFormatting>']]],
  ['他の 本の 表', true, true, [式を('[1]!T9_[z]')]], ['板の 名に .', true, true, [式を("'a.b'!A1+T1_[kin]")]],
  ['板ごとの 同じ 名', true, true, [定義('<definedName name="aa" localSheetId="0">Sheet1!$E$1</definedName><definedName name="AA">T1_[kin]</definedName>')]],
  ...['vnd.ms-excel.slicerCache+xml', 'vnd.openxmlformats-officedocument.model+data', 'vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml', 'vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml'].map((t) => [t, false, null, ...部品('xl/nazo.xml', t)]),
  ['在る はずの 表の 部品が 無い', false, null, [[C, '</Types>', '<Override PartName="/xl/tables/table9.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>']]],
  ['読めない 字の 部品', false, null, ...部品('xl/nazo.xml', 'xml', '<a>\ufffd</a>')], ['UTF-8 で ない 部品', false, null, ...部品('xl/nazo.xml', 'xml', '<?xml version="1.0" encoding="UTF-16"?><a/>')],
  ['列の 数が 合わない', false, null, [[T, '<tableColumn id="3"', '<nazo id="3"']]],
  ['表の 名と 同じ 名前の 定義', false, null, [定義('<definedName name="t1_">Sheet1!$E$1</definedName>')]],
  ['知らない 表の 式', false, null, [式を('SUM(T9_[z])')]], ['無い 列の 式', false, null, [式を('SUM(T1_[z])')]],
  ['CDATA の 式', false, null, [式を('<![CDATA[SUM(T1_[kin])]]>')]], ['注釈の 在る 式', false, null, [式を('SUM(T1_[kin])<!--a-->')]], ['CR の 在る 式', false, null, [式を('SUM(T1_[kin])_x000D_')]], ['閉じない 式', false, null, [[S, '</f><v>6</v>', '<v>6</v>']]],
  ['頭の 付いた 板の 式', false, null, [[S, E1, '<c r="E1"><y:f>SUM(T1_[kin])</y:f></c>']]],
  ['条件付き書式', false, null, [[S, 後ろ, 後ろ + '<conditionalFormatting sqref="A2"><cfRule type="expression" priority="1"><formula>SUM(T1_[kin])&gt;1</formula></cfRule></conditionalFormatting>']]],
  ['入力規則', false, null, [[S, 後ろ, 後ろ + '<dataValidations count="1"><dataValidation type="list" sqref="J1"><formula1>T1_[kin]</formula1></dataValidation></dataValidations>']]],
  ['拡張の xm:f', false, null, [[S, '</worksheet>', '<extLst><ext><xm:f>T1_[kin]</xm:f></ext></extLst></worksheet>']]],
  ['グラフの c:f', false, null, ...部品('xl/charts/chart1.xml', 'vnd.openxmlformats-officedocument.drawingml.chart+xml', '<c:chart><c:f>T1_[kin]</c:f></c:chart>')],
  ['XML に つないだ 表', true, false, [表属('tableType="xml"')]], ['問い合わせの 列', true, false, [[T, 'name="memo"', 'queryTableFieldId="3" name="memo"']]],
  ['XML の 列', true, false, [[T, 'name="memo"/>', 'name="memo"><xmlColumnPr mapId="1" xpath="/a" xmlDataType="string"/></tableColumn>']]],
  ['分からない 字の 列', true, false, [列名('memo', '€')]], ['同じ 名の 列', true, false, [列名('memo', ' ＫＩＮ')]],
];

/* ── T2b 判定 [名, 替え, [[マス, 字], ...], 書けない 数] ── */
const 判定表 = [
  ['別の 字', [], [['C1', 'm2']], 0], ['日本語', [], [['C1', '合計']], 0], ['角・#', [], [['C1', 'a[1]#']], 0], ['255字', [], [['C1', 'z'.repeat(255)]], 0], ['3つ 全部', [], [['A1', 'x'], ['B1', 'y'], ['C1', 'z']], 0],
  ['空き', [], [['C1', ' m']], 1], ['数', [], [['C1', '5']], 1], ['256字', [], [['C1', 'z'.repeat(256)]], 1], ['測っていない 字', [], [['C1', '€']], 1], ['_x0041_', [], [['C1', '_x0041_']], 1],
  ['他の 列の 名', [], [['C1', 'NAME']], 1], ['他の 列の 名（全角）', [], [['C1', 'ｎａｍｅ']], 1], ['入れ替え', [], [['B1', 'memo'], ['C1', 'kin']], 2],
  ['同じ 新しい 名を 2つに', [], [['B1', 'aa'], ['C1', 'AA']], 2], ['他が 空けた 名', [], [['B1', 'aa'], ['C1', 'kin']], 1],
  ['見出しが ファイルで 式', [[S, '<c r="C1" t="s"><v>2</v></c>', '<c r="C1" t="str"><f>"memo"</f><v>memo</v></c>']], [['C1', 'm2']], 1],
  ['見出しに cm', [[S, '<c r="C1" t="s">', '<c r="C1" t="s" cm="1">']], [['C1', 'm2']], 1],
  ['見出しが 配列の 中', [[S, '<c r="B1" t="s"><v>1</v></c>', '<c r="B1" t="str"><f t="array" ref="B1:C1">A9:B9</f><v>kin</v></c>']], [['C1', 'm2']], 1],
  ['読めない 表が 同じ 板に', [[S, '<tableParts count="1"><tablePart r:id="rId1"/>', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId7"/>']], [['C1', 'm2']], 1],
  ['調べが だめな 本', [式を('SUM(T9_[z])')], [['C1', 'm2']], 1], ['XML に つないだ 表', [表属('tableType="xml"')], [['C1', 'm2']], 1],
];

const 試験 = {
  async T1(壊す) {
    const G = 組む(壊す), XE = G.box.XlsxEdit, 赤 = [];
    const 調 = async (b) => XE.改名の調べ(await XE.open(b));
    for (const [名, 可, 表可, 替え, 足す] of T1表) { const r = await 調(await 本(小本, 替え, 足す)); if (r.可 !== 可 || (可 && r.表たち[0].可 !== 表可)) 赤.push(名 + ' ' + r.可 + '/' + (r.表たち[0] && r.表たち[0].可)); }
    const 二 = await 調(await 二つ()); if (!二.可 || !二.表たち.every((t) => t.可) || 二.表たち.length !== 2) 赤.push('表 2つ');
    if ((await 調(await 本(小本, 二つの替え.slice(3), [[T2, 表2('t1_')]]))).可) 赤.push('同じ 名の 表');
    /* 長さ＝式ごとに 名指す 列の 数と 字数の 一番 長い 物 */
    const 長 = (await 調(await 本(小本, [式を('T1_[kin]+T1_[memo]+T1_[kin]')]))).表たち[0].長さ; if (JSON.stringify(長) !== '{"1":22,"3":27}') 赤.push('長さ ' + JSON.stringify(長));
    見る(!赤.length, 赤.length + '件 ' + 赤.join(' ／ '));
  },
  async T1b(壊す) {
    const G = 組む(壊す), 赤 = [];
    /* 8192字の 境＝いまの 字数 ＋ 名指す 列の 数 × 510 */
    const 長さの本 = (n, 尾) => 本(小本, [式を('"' + 'x'.repeat(n - 尾.length - 3) + '"&amp;' + 尾)]);
    const 組 = [];
    for (const [名, 替え, 手, 数] of 判定表) 組.push([名, await 本(小本, 替え), 手, 数]);
    組.push(['7682字＋510', await 長さの本(7682, 'T1_[memo]'), [['C1', 'm2']], 0], ['7683字＋510', await 長さの本(7683, 'T1_[memo]'), [['C1', 'm2']], 1], ['7172字＋510×2', await 長さの本(7172, 'T1_[memo]+T1_[kin]'), [['C1', 'm2']], 0], ['7173字＋510×2', await 長さの本(7173, 'T1_[memo]+T1_[kin]'), [['C1', 'm2']], 1]);
    for (const [名, b, 手, 数] of 組) {
      const s = await 開く(G, b); for (const [a, v] of 手) 打つ(G, s[0], a, v);
      if (断り数(G, s[0]) !== 数) { 赤.push(名 + ' ' + 断り数(G, s[0])); continue; }
      const { z } = await 書く(G, s), 後 = 名たち(await z.text(T)), 前 = 名たち(await ZipSurgeon.read(b).text(T));
      for (const [a, v] of 手) { const i = 'ABC'.indexOf(a[0]); if (数 === 0 ? 後[i] !== v : 数 === 手.length && 後[i] !== 前[i]) 赤.push(名 + ' 列の 名 ' + 後[i].slice(0, 20)); }
      if (名 === '他が 空けた 名' && 後.join() !== 'name,aa,memo') 赤.push(名 + ' ' + 後);
    }
    /* 画面は 配列の 中の 字を 溢れと 見て 先に 断る＝守り表だけでも 断るかを 直に 見る */
    const XE = G.box.XlsxEdit, k = await XE.open(await 本(小本, 判定表.find((x) => x[0] === '見出しが 配列の 中')[1])), 見 = (await XE.c0iの守り(k)).Sheet1; 見.改名 = await XE.改名の調べ(k);
    const 問 = (a, 名, 見出したち) => 見.表で書けないか(a, { 種: '字', 字: 名, 定数: true, 見出したち });
    if (問('C1', 'm2', ['name', 'kin', 'm2']) !== true || 問('A1', 'n2', ['n2', 'kin', 'memo']) !== false || 問('A1', 'n2', null) !== true) 赤.push('守り表だけ');
    見る(!赤.length, 赤.length + '件 ' + 赤.join(' ／ '));
  },
  async T2(壊す) {
    const G = 組む(壊す), 赤 = [], 断 = [], 元名 = ZipSurgeon.read(大本).names(); let 数 = 0;
    見る(JSON.stringify(await 式たち(ZipSurgeon.read(大本))) === JSON.stringify(式本.元.式.map((x) => x[1])), '材料の 式の 並び');
    for (const k of Object.keys(式本.後)) {
      const 後 = 式本.後[k], 名 = 後.表[0].列名たち[1], s = await 開く(G, 大本); 打つ(G, s[0], 'B1', 名);
      if (断り数(G, s[0])) { 断.push(k); continue; }
      const { out, z } = await 書く(G, s, k, k === 'r_caseonly' ? null : { 列: 後.表[0].列名たち, 値: { G1: 6, G2: 18, G5: 名, G6: 12, G8: 21, G9: 6, G10: 6, G12: 12, D5: 7, H3: 2, B1: 名 } });
      if (k === 'r_caseonly') { if (名たち(await z.text(T))[1] !== 'kin' || (await 変わった(大本, out)).some((n) => n === T || n === 'xl/worksheets/sheet2.xml')) 赤.push('大文字だけ＝マスだけ'); continue; }
      数++;
      if (JSON.stringify(await 式たち(z)) !== JSON.stringify(後.式.map((x) => x[1]))) 赤.push(k + ' 式');
      if (JSON.stringify([名たち(await z.text(T)), 名たち(await z.text(T2))]) !== JSON.stringify(後.表.map((t) => t.列名たち))) 赤.push(k + ' 列の 名 ' + 名たち(await z.text(T)));
      const 変 = await 変わった(大本, out); if (JSON.stringify(z.names()) !== JSON.stringify(元名) || 変.some((n) => ![S, 'xl/worksheets/sheet2.xml', T, W, 'xl/sharedStrings.xml'].includes(n))) 赤.push(k + ' 他の 部品 ' + 変);
    }
    if (断.sort().join() !== 'r_emoji,r_lead,r_num,r_x5f' || 数 !== 27) 赤.push('断る ' + 断 + ' 書いた ' + 数);
    見る(!赤.length, 赤.length + '件 ' + 赤.slice(0, 5).join(' ／ '));
  },
  /* 式の 中の 字 _x0041_（ファイルの 形は _x005F_x0041_）は 変わらない */
  async T2b(壊す) {
    const G = 組む(壊す), s = await 開く(G, await 本(小本, [式を('"_x005F_x0041_&lt;"&amp;SUM(T1_[kin])')])); 打つ(G, s[0], 'B1', 'kin2');
    見る(断り数(G, s[0]) === 0, '断った');
    const { z } = await 書く(G, s, 'T2b', { 値: { E1: '_x0041_<6' }, 列: ['name', 'kin2', 'memo'] }), t = await z.text(S);
    見る(/<f>&quot;_x005F_x0041_&lt;&quot;&amp;SUM\(T1_\[kin2\]\)<\/f>/.test(マス(t, 'E1')), マス(t, 'E1'));
  },
  async T3(壊す) {
    const G = 組む(壊す);
    /* 2つの 表・3つの 列・頭の 付いた 表・共有の 式（表[列] 入りの 共有は 実Excel が 元から 開けない）・配列の 式・集計の 札 を 1回の 保存で */
    const b = await 二つ('Futatsu_', [[S, '<v>10</v></c></row>', '<v>10</v></c><c r="J3"><f t="shared" ref="J3:J4" si="0">SUM(B2)</f><v>1</v></c></row>'],
      [S, '<c r="C4" t="s"><v>8</v></c></row>', '<c r="C4" t="s"><v>8</v></c><c r="J4"><f t="shared" si="0"/><v>2</v></c><c r="K4"><f t="array" ref="K4">SUM(T1_[kin]*2)</f><v>12</v></c></row>']]);
    for (const 名 of ['h.xlsx', 'h.xlsm']) {
      const s = await 開く(G, b, 名); 打つ(G, s[0], 'B1', 'k1'); 打つ(G, s[0], 'C1', 'm1'); 打つ(G, s[0], 'G1', "p'1"); 打つ(G, s[0], 'A5', 'fuda');
      見る(断り数(G, s[0]) === 0, 名 + ' 断った ' + 断り数(G, s[0]));
      const { z } = await 書く(G, s, 'T3', 名 === 'h.xlsx' && { 表: 2, 列: ['name', 'k1', 'm1', "p'1", 'q'], 値: { J3: 1, J4: 2, K4: 12, H2: 2, H3: 10, B5: 6, A5: 'fuda' } }), t = await z.text(S), 表 = await z.text(T), 二 = await z.text(T2);
      見る(名たち(表).join() === 'name,k1,m1' && 名たち(二).join() === "p'1,q", 名 + ' 列の 名 ' + 名たち(表) + ' ' + 名たち(二));
      見る(/<f t="shared" ref="J3:J4" si="0">SUM\(B2\)<\/f>/.test(t) && /<f t="shared" si="0"\/>/.test(t) && /<f t="array" ref="K4">SUM\(T1_\[k1\]\*2\)<\/f>/.test(t), 名 + ' 式の 属');
      見る((t.match(/Futatsu_\[\[#This Row\],\[p''1\]\]\*2/g) || []).length === 2 && /<x:calculatedColumnFormula>Futatsu_\[\[#This Row\],\[p''1\]\]\*2<\/x:calculatedColumnFormula>/.test(二), 名 + ' 計算の 列');
      見る(/name="name" totalsRowLabel="fuda"/.test(表), 名 + ' 札');
    }
  },
  /* 打ち直して 元に 戻した 見出し・大文字だけ＝表の 部品は 1バイトも 変わらない */
  async T4(壊す) {
    const G = 組む(壊す);
    for (const v of ['kin', 'KIN']) { const s = await 開く(G, 大本); 打つ(G, s[0], 'B1', 'x'); 打つ(G, s[0], 'B1', v); 打つ(G, s[0], 'A2', 'n9'); const 変 = await 変わった(大本, (await 書く(G, s)).out); 見る(!変.some((n) => /tables\/|sheet2/.test(n)), v + ' ' + 変); }
  },
  /* 書き手だけ（判定が 抜けた 時）＝壊れた 本を 出さず 投げる */
  async T5(壊す) {
    const G = 組む(壊す), XE = G.box.XlsxEdit, 板 = 'Sheet1';
    const 書 = async (b, 箱) => 投げる(async () => { const k = await XE.open(b); await XE.setValues(k, 板, 箱); await XE.save(k); });
    const 字 = (v) => ({ v, t: 's' }), 赤 = [];
    for (const [名, 替え, 箱] of [['他の 列の 名', [], { C1: 字('kin') }], ['空き', [], { C1: 字(' m') }], ['入れ替え', [], { B1: 字('memo'), C1: 字('kin') }], ['知らない 表の 式', [式を('SUM(T9_[z])')], { C1: 字('m2') }],
      ['読めない 表が 同じ 板に', [[S, '<tableParts count="1"><tablePart r:id="rId1"/>', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId7"/>']], { C1: 字('m2') }]]) { const m = await 書(await 本(小本, 替え), 箱); if (m !== '表を 書けません') 赤.push(名 + '「' + m + '」'); }
    const 良 = await 書(小本, { C1: 字('m2') }); if (良) 赤.push('書ける 名 ' + 良);
    見る(!赤.length, 赤.join(' ／ '));
  },
  /* 調べが 転んでも 見出しだけ 断り、集計の 札は 書ける */
  async T6(壊す) {
    const 赤 = [];
    for (const [名, f] of [['投げる', () => { throw new Error('x'); }], ['断る 約束', () => Promise.reject(new Error('x'))], ['関数が 無い', undefined]]) {
      const G = 組む(壊す); G.box.XlsxEdit.改名の調べ = f;
      const s = await 開く(G, 小本); 打つ(G, s[0], 'C1', 'm2'); 打つ(G, s[0], 'A5', 'fuda');
      if (断り数(G, s[0]) !== 1) 赤.push(名 + ' ' + 断り数(G, s[0]));
      const { z } = await 書く(G, s), t = await z.text(T); if (!/totalsRowLabel="fuda"/.test(t) || 名たち(t).join() !== 'name,kin,memo') 赤.push(名 + ' 札 ' + 名たち(t));
    }
    見る(!赤.length, 赤.join(' ／ '));
  },
  /* 調べを 手で 待たせる＝守り表は 先に 在り、見出しは まだ 断る。保存は 調べを 待って 書く */
  async T6b(壊す) {
    const G = 組む(壊す), XE = G.box.XlsxEdit, 本物 = XE.改名の調べ; let 放す; const 戸 = new Promise((x) => { 放す = x; });
    XE.改名の調べ = (b) => 戸.then(() => 本物(b));
    const s = await 開く(G, 小本, 'h.xlsx', false);
    for (let i = 0; i < 200 && !G.BO.current().c0i守り; i++) await new Promise((x) => setTimeout(x, 5));
    見る(!!G.BO.current().c0i守り, '守り表が 調べを 待って いる');
    打つ(G, s[0], 'C1', 'm2'); 打つ(G, s[0], 'A5', 'fuda'); 見る(断り数(G, s[0]) === 1, '調べの 前の 見出し ' + 断り数(G, s[0]));
    const 約 = G.BO.c0i守りを待つ().then(() => 書く(G, s)); /* book.html の 保存と 同じ 順 */ setTimeout(放す, 30);
    const 表 = await (await 約).z.text(T); 見る(名たち(表).join() === 'name,kin,m2' && /"fuda"/.test(表), '待った 後 ' + 名たち(表));
    /* ずれた 表は 今まで通り 先に 断る・戻せば 書ける */
    const t = await 開く(G, 小本), g = 画面(G, t, 壊す); 打つ(G, t[0], 'C1', 'm2'); g.行を入れる('E1:E1');
    見る(/ずれて います/.test(await 投げる(() => G.BO.saveOpened(t))), 'ずれ'); g.戻す(); 見る(名たち(await (await 書く(G, t)).z.text(T))[2] === 'm2', '戻した 後');
  },
};

const X = 'lib/xlsx-edit.js', B = 'js/book-open.js';
const 壊し方 = [
  ['改名を いつも 断る', ['&& 改名できる(表)', '&& false', X], 'T1b'],
  ['slicer の 本を 通す', ['slicerCache|', '', X], 'T1'], ['データモデルを 通す', ['model\\+data|', '', X], 'T1'], ['問い合わせを 通す', ['|queryTable|', '|', X], 'T1'],
  ['tableSingleCells を 通す', ['|tableSingleCells', '', X], 'T1'], ['無い 部品を 通す', [" || (k !== '他' && p !== undefined && !在[p.toLowerCase()])", '', X], 'T1'],
  ['読めない 字を 通す', ['/[\\u0000\\ufffd]/.test(x) || ', '', X], 'T1'], ['UTF-16 を 通す', [' || /^\\ufeff?<\\?xml[^>]*\\sencoding=["\'](?!utf-8["\'])/i.test(x)', '', X], 'T1'],
  ['同じ 名の 表を 通す', ["if (名簿['=' + 名]) だめ(); ", '', X], 'T1'], ['定義と 同じ 名を 通す', ["if (名簿['=' + 属性を戻す(n).toLowerCase()]) だめ();", '', X], 'T1'],
  ['他の 所の 名指しを 通す', ['(!替える && 所.length)', 'false', X], 'T1'], ['分からない 式を 通す', ['if (出 === null) だめ();', '', X], 'T1'],
  ['CDATA・注釈を 見ない', ["生.indexOf('<') >= 0 || ", '', X], 'T1'], ['CR を 見ない', ["字.indexOf('\\r') >= 0 || ", '', X], 'T1'],
  ['tableType を 見ない', ['!/\\stableType=/.test(頭) && ', '', X], 'T1'], ['queryTableFieldId を 見ない', ['\\squeryTableFieldId=|', '', X], 'T1'], ['xmlColumnPr を 見ない', ['|<(?:\\w+:)?xmlColumnPr\\b', '', X], 'T1'],
  ['同じ 鍵の 列を 通す', ["if (g === null || 見た['=' + g]) return false;", 'if (g === null) return false;', X], 'T1'],
  ['長さを 数えない', ['長[所.length] = Math.max', '長[1] = Math.max', X], 'T1'],
  ['8192 を 見ない', ['t.長さ[n] + n * 510 <= 8192', 'true', X], 'T1b'], ['名指す 数を 掛けない', ['+ n * 510', '+ 510', X], 'T1b'],
  ['新しい 名の 決まりを 見ない', ['!新しい列名にできるか(字) || ', '', X], 'T1b'], ['ファイルの 他の 名を 見ない', ['列名の鍵(名.trim()) !== 鍵 && ', '', X], 'T1b'],
  ['画面の 他の 名を 見ない', ['(他鍵 === null ? 他.toLowerCase() !== 小 : 他鍵 !== 鍵)', 'true', X], 'T1b'],
  ['見出しの 式・cm を 見ない', ['!個[String(addr).toUpperCase()] && !範(addr) && 見出し', '!範(addr) && 見出し', X], 'T1b'], ['配列の 中を 見ない', ['&& !範(addr) && 見出し', '&& 見出し', X], 'T1b'],
  ['読めない 表が 在っても 通す', ['return !守.不明 && 箱', 'return 箱', X], 'T1b'],
  ['列の 名を 書かない', ["' name=\"' + 札の字(替え[p.中][n]) + '\"'", 'g.match(/ name="[^"]*"/)[0]', X], 'T2'],
  ['名前の 定義を 替えない', ["種 === '本' && m[2] === 'definedName'", 'false', X], 'T2'], ['集計・計算の 式を 替えない', ['/^(?:calc|totals)/.test(m[2])', 'false', X], 'T1'],
  ['大文字だけで 改名する', ['if (w.字.toLowerCase() !== b.列[i].名.toLowerCase()) (book', 'if (w.字 !== b.列[i].名) (book', X], 'T2'],
  ['書く 時に _x を 逃がさない', ['出 += xml.slice(前, 始) + escF(新);', "出 += xml.slice(前, 始) + 新.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\"/g, '&quot;');", X], 'T2b'],
  ['頭の 付いた 要素を 見ない', ['re = /<((?:[^\\s<>\\/:]+:)?)(f|', 're = /<()(f|', X], 'T3'],
  ['書き手が 判定を しない', ["if (!見出しを替えられるか(調, 部, +i, 組[i].字, 後) || 式が残るか(book.dirty[組[i].板] || '', 組[i].addr)) だめ();", '', X], 'T5'],
  ['書き手が 読めない 表を 見ない', ["if (守.不明 && w.字", 'if (false && w.字', X], 'T5'],
  ['転んだ 調べで 守りも 失う', ['if (opened === op && 表) op.c0i守り = 表; return 改名を調べる(XE, 開いた本, 表);', 'return XE.改名の調べ(開いた本).then(function (調) { Object.keys(表).forEach(function (名) { 表[名].改名 = 調; }); if (opened === op) op.c0i守り = 表; });', B], 'T6'],
  ['守り表が 調べを 待つ', ["if (opened === op && 表) op.c0i守り = 表; return 改名を調べる(XE, 開いた本, 表); })", "return Promise.resolve(改名を調べる(XE, 開いた本, 表)).then(function () { if (opened === op && 表) op.c0i守り = 表; }); })", B], 'T6b'],
  ['保存が 調べを 待たない', ['return 改名を調べる(XE, 開いた本, 表);', '改名を調べる(XE, 開いた本, 表);', B], 'T6b'],
];

if (process.argv.includes('--self-test')) {
  let 悪い = 0;
  for (const [名, b, t] of 壊し方) {
    let 赤 = ''; try { await 試験[t]([b]); } catch (e) { 赤 = String(e.message); }
    const 良 = 赤 && !赤.startsWith('壊す所が') && !赤.startsWith('材料');
    if (!良) 悪い++;
    console.log((良 ? '✓ 赤に なる ' : '✗ 気づかない ') + t + ' ' + 名 + (赤 ? ' ／ ' + 赤.slice(0, 110) : ''));
  }
  console.log(悪い ? '✗ ' + 悪い + '本 気づかない' : '✓ ' + 壊し方.length + '本 全部 赤に なる'); process.exit(悪い ? 1 : 0);
} else {
  let 赤 = 0;
  for (const t of Object.keys(試験)) { try { await 試験[t]([]); console.log('✓ ' + t); } catch (e) { 赤++; console.log('✗ ' + t + ' ' + (e.stack || e).split('\n').slice(0, 3).join(' | ').slice(0, 1500)); } }
  if (COM先) fs.writeFileSync(path.join(COM先, 'kitai.json'), JSON.stringify(COM期待));
  console.log(赤 ? '✗ 赤 ' + 赤 : '✓ 全部 緑（調べ ' + T1表.length + '・判定 ' + (判定表.length + 4) + '・Excel の 名 27）'); process.exit(赤 ? 1 : 0);
}
