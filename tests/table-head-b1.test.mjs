/* table-head-b1.test.mjs — ★表の 集計の 行に 打った 字・消した マスは 表の 部品の 札（totalsRowLabel）も 直して 書く★（2026-12-22 TABLE-HEAD-B1）
 *
 * 紙＝memory/sadame_exally_tablehead_b1_v2_2026-12-22.md。★期待の 札は 実Excel が 書いた 部品（self.txt）から 手で 書いた★。
 * 使い方: node tests/table-head-b1.test.mjs [--self-test] [--com <置き場>]
 *   --com＝書いた 本と 期待（kitai.json）を 出す → powershell -File tests/fixtures/table-head/com-b1.ps1 <置き場> が 実Excel で 開いて 比べる
 */
import fs from 'node:fs';
import path from 'node:path';
import { ROOT, ZipSurgeon, 組む, 開く, 鍵, 打つ, 消す, マス } from '../scripts/_book-dai.mjs';

const COM先 = process.argv.includes('--com') ? process.argv[process.argv.indexOf('--com') + 1] : '';
const 読 = (p) => new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures', p)));
/* 実Excel が 作った hyou.xlsx＝表 A1:C5・集計 A5=札「集計」 B5=sum C5=無し／openpyxl の op3-shukei＝表 A2:B6・A6=札「kei」 B6=sum */
const 元本 = 読('c0i/hyou.xlsx'), 開本 = 読('rels-order/op3-shukei.xlsx');
const S = 'xl/worksheets/sheet1.xml', T = 'xl/tables/table1.xml', T2 = 'xl/tables/table2.xml', R = 'xl/worksheets/_rels/sheet1.xml.rels', C = '[Content_Types].xml';
const 見る = (ok, 言) => { if (!ok) throw new Error(言); };
async function 本(替え = [], 足す = []) {
  const z = ZipSurgeon.read(元本), m = {};
  for (const [p, a, b] of 替え) {
    const x = m[p] === undefined ? await z.text(p) : m[p];
    if (x.split(a).length !== 2) throw new Error('材料の 替える所: ' + a);
    m[p] = x.split(a).join(b);
  }
  for (const p of Object.keys(m)) z.replaceText(p, m[p]);
  for (const [p, x] of 足す) z.addText(p, x);
  const o = await z.build(); return new Uint8Array(o.bytes || o);
}
const 名札 = 'name="name" totalsRowLabel="集計"', 名和 = 'name="kin" totalsRowFunction="sum"', 名無 = 'name="memo"';
const 式子 = '<totalsRowFormula>SUM(B2:B4)</totalsRowFormula>', 計子 = '<calculatedColumnFormula>1+1</calculatedColumnFormula>';
const B5式 = '<f>SUBTOTAL(109,T1_[kin])</f><v>6</v></c>';
const 自前 = [[T, 名無 + '/>', 名無 + ' totalsRowFunction="custom">' + 式子 + '</tableColumn>'], [S, B5式, B5式 + '<c r="C5"><f>SUM(B2:B4)</f><v>6</v></c>']];
const 配列 = [[S, '<c r="B5">' + B5式, '<c r="B5"><f t="array" ref="B5:C5">SUBTOTAL(109,T1_[kin])</f><v>6</v></c><c r="C5"><v>6</v></c>']];
/* 2つ目の 表 G1:H3（集計 G3=札 k2・H3=無し） */
const 二つ = () => 本([
  [S, '<c r="E1"><v>1</v></c></row>', '<c r="E1"><v>1</v></c><c r="G1" t="inlineStr"><is><t>p</t></is></c><c r="H1" t="inlineStr"><is><t>q</t></is></c></row>'],
  [S, '<c r="C2" t="s"><v>4</v></c></row>', '<c r="C2" t="s"><v>4</v></c><c r="G2"><v>1</v></c><c r="H2"><v>2</v></c></row>'],
  [S, '<c r="C3" t="s"><v>6</v></c></row>', '<c r="C3" t="s"><v>6</v></c><c r="G3" t="inlineStr"><is><t>k2</t></is></c></row>'],
  [S, '<tableParts count="1"><tablePart r:id="rId1"/>', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/>'],
  [S, '<dimension ref="A1:E5"/>', '<dimension ref="A1:H5"/>'],
  [R, '</Relationships>', '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table2.xml"/></Relationships>'],
  [C, '</Types>', '<Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'],
], [[T2, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<x:table xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="2" name="Futatsu_" displayName="Futatsu_" ref="G1:H3" totalsRowCount="1"><x:autoFilter ref="G1:H2"/><x:tableColumns count="2"><x:tableColumn id="1" name="p" totalsRowLabel="k2"/><x:tableColumn id="2" name="q"/></x:tableColumns></x:table>']]);

const 列たち = (t) => (t.match(/<(?:\w+:)?tableColumn\b[\s\S]*?(?=<(?:\w+:)?tableColumn\b|<\/(?:\w+:)?tableColumns>)/g) || []).map((x) => x.replace(/ (?:id|xr3:uid)="[^"]*"/g, ''));
const 外 = (t) => t.replace(/<((?:\w+:)?)tableColumns\b[\s\S]*<\/\1tableColumns>/, '');
const 字の表 = (z) => (z.has('xl/sharedStrings.xml') ? z.text('xl/sharedStrings.xml') : Promise.resolve(''));
const 番号 = { 値: 0 };
async function 書く(G, sheets, 名, 期待) {
  const r = await G.BO.saveOpened(sheets), out = new Uint8Array(r.bytes || r), z = ZipSurgeon.read(out);
  if (COM先 && 期待) {
    const f = 'b1_' + String(++番号.値).padStart(2, '0') + '.xlsx'; fs.writeFileSync(path.join(COM先, f), out);
    COM期待.push({ f, 名, 表: 期待.表 || 1, 見: 期待.見 });
  }
  return { out, z, r, 板: await z.text(S), 表: await z.text(T), 字: await 字の表(z) };
}
const COM期待 = [];
const 逃 = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/* ── T1 [名, 替え, マス, 手, 書けない, マスが 変わる, 3列の タグ（手で）, 実Excel が 出す マスの 中身（null＝見ない）] ── */
const 札札 = '<tableColumn ' + 名札 + '/>', 札和 = '<tableColumn ' + 名和 + '/>', 札無 = '<tableColumn ' + 名無 + '/>', 札自 = '<tableColumn ' + 名無 + ' totalsRowFunction="custom">' + 式子 + '</tableColumn>';
const gk = (v) => (G, s, a) => 打つ(G, s, a, v), 式 = (f, d) => (G, s, a) => 打つ(G, s, a, f, d), 消 = (G, s, a) => 消す(s, a), 誤 = (G, s, a) => { s.data[鍵(a)] = { v: '#N/A', f: '#N/A', d: '#N/A' }; };
const 長 = 'x'.repeat(1001);
const T1表 = [
  ['無 字', [], 'C5', gk('gk'), 0, 1, [札札, 札和, '<tableColumn name="memo" totalsRowLabel="gk"/>'], 'gk'],
  ['無 TRUE は 字', [], 'C5', gk('TRUE'), 0, 1, [札札, 札和, '<tableColumn name="memo" totalsRowLabel="TRUE"/>'], 'TRUE'],
  ['無 1001字', [], 'C5', gk(長), 0, 1, [札札, 札和, 札無], 長], ['無 数', [], 'C5', gk('5'), 1, 0, [札札, 札和, 札無], ''], ['無 誤り', [], 'C5', 誤, 1, 0, [札札, 札和, 札無], ''],
  ['無 日付', [], 'C5', gk('2026/8/1'), 1, 0, [札札, 札和, 札無], ''],
  ['無 答えが 字の 式', [], 'C5', 式('="x"&"y"', 'xy'), 0, 1, [札札, 札和, 札無], 'xy'],
  ['札 字', [], 'A5', gk('goukei'), 0, 1, ['<tableColumn name="name" totalsRowLabel="goukei"/>', 札和, 札無], 'goukei'],
  ['札 TRUE は 字', [], 'A5', gk('TRUE'), 0, 1, ['<tableColumn name="name" totalsRowLabel="TRUE"/>', 札和, 札無], 'TRUE'],
  ['札 1001字', [], 'A5', gk(長), 1, 0, [札札, 札和, 札無], '集計'], ['札 数', [], 'A5', gk('5'), 1, 0, [札札, 札和, 札無], '集計'],
  ['札 答えが 字の 式', [], 'A5', 式('="x"&"y"', 'xy'), 1, 0, [札札, 札和, 札無], '集計'], ['札 消す', [], 'A5', 消, 0, 1, ['<tableColumn name="name"/>', 札和, 札無], ''],
  ['和 字', [], 'B5', gk('gk'), 0, 1, [札札, '<tableColumn name="kin" totalsRowLabel="gk"/>', 札無], 'gk'],
  ['和 1001字', [], 'B5', gk(長), 0, 1, [札札, 札和, 札無], 長], ['和 数', [], 'B5', gk('5'), 0, 1, [札札, 札和, 札無], '5'],
  ['和 消す', [], 'B5', 消, 0, 1, [札札, '<tableColumn name="kin"/>', 札無], ''],
  ['和 答えが 字の 式', [], 'B5', 式('="x"&"y"', 'xy'), 0, 1, [札札, 札和, 札無], null],
  ['自 字', 自前, 'C5', gk('gk'), 0, 1, [札札, 札和, '<tableColumn name="memo" totalsRowLabel="gk"></tableColumn>'], 'gk'],
  ['自 消す', 自前, 'C5', 消, 0, 1, [札札, 札和, '<tableColumn name="memo"></tableColumn>'], ''],
  ['自 1001字', 自前, 'C5', gk(長), 1, 0, [札札, 札和, 札自], '=SUM(B2:B4)'], ['自 数', 自前, 'C5', gk('5'), 1, 0, [札札, 札和, 札自], '=SUM(B2:B4)'],
  ['自 答えが 字の 式', 自前, 'C5', 式('="x"&"y"', 'xy'), 0, 1, [札札, 札和, 札自], null],
  ['知らない 関数 字', [[T, 'totalsRowFunction="sum"', 'totalsRowFunction="median2"']], 'B5', gk('gk'), 1, 0, [札札, '<tableColumn name="kin" totalsRowFunction="median2"/>', 札無], undefined],
];
/* ── T2 [字, 札の 字（手で・null＝札に できない）, 実Excel の マス] ── */
const T2表 = [
  ['a&b"<>\'', 'a&amp;b&quot;&lt;&gt;\'', 'a&b"<>\''], ['a\nb', 'a_x000a_b', 'a\nb'], ['a\rb', 'a_x000a_b', 'a\nb'], ['a\r\nb', 'a_x000a_b', 'a\nb'], ['a\tb', 'a_x0009_b', 'a\tb'],
  [' gk ', ' gk ', ' gk '], ['😀', '😀', '😀'], ['x'.repeat(1000), 'x'.repeat(1000), 'x'.repeat(1000)], ['"'.repeat(500) + '\n'.repeat(500), '&quot;'.repeat(500) + '_x000a_'.repeat(500), null],
  ['x'.repeat(32767), null, null], ['_x0041_', null, null], ['_x0041\nz', null, null], ['a\u0001b', null, undefined],
];
const 試験 = {
  async T1(壊す) {
    const G = 組む(壊す, undefined, { GridXlsx: 'lib/grid-xlsx.js', TypedValue: 'lib/typed-value.js' });
    for (const [名, 替え, a1, f, 断, 変, タグ, 中] of T1表) {
      const b = await 本(替え), z0 = ZipSurgeon.read(b), s0 = await z0.text(S), t0 = await z0.text(T), sh = await 開く(G, b);
      f(G, sh[0], a1);
      見る(G.BO.changedCells.書けない表(sh[0]).length === 断, 名 + '：断る 数');
      const o = await 書く(G, sh, 名, 中 === undefined ? null : { 見: { [a1]: 中 } });
      見る((マス(o.板, a1) !== マス(s0, a1)) === !!変, 名 + '：マス ' + マス(o.板, a1).slice(0, 200));
      見る(JSON.stringify(列たち(o.表)) === JSON.stringify(タグ), 名 + '：札 ' + JSON.stringify(列たち(o.表)).slice(0, 400));
      見る(外(o.表) === 外(t0), 名 + '：表の 他の 所');
      if (JSON.stringify(列たち(t0)) === JSON.stringify(タグ)) 見る(o.表 === t0, 名 + '：表の バイト');
    }
  },
  async T2(壊す) {
    const G = 組む(壊す, undefined, { GridXlsx: 'lib/grid-xlsx.js', TypedValue: 'lib/typed-value.js' });
    for (const [v, 札, 中] of T2表) for (const [a1, 替え, i, 他] of [['C5', [], 2, 0], ['A5', [], 0, 1], ['B5', [], 1, 0], ['C5', 自前, 2, 1]]) {
      const 名 = a1 + (替え.length ? '自' : '') + ' ' + JSON.stringify(v).slice(0, 30), b = await 本(替え), t0 = await ZipSurgeon.read(b).text(T), sh = await 開く(G, b);
      打つ(G, sh[0], a1, v);
      見る(G.BO.changedCells.書けない表(sh[0]).length === (札 === null ? 他 : 0), 名 + '：断る 数');
      const o = await 書く(G, sh, 名, 中 === undefined ? null : { 見: { [a1]: 中 } });
      if (札 === null) 見る(o.表 === t0, 名 + '：表を 触った');
      else { 見る(列たち(o.表)[i].split(' totalsRowLabel="' + 札 + '"').length === 2 && !/totalsRowF/.test(列たち(o.表)[i]), 名 + '：札 ' + 列たち(o.表)[i].slice(0, 200)); 見る(o.字.includes('>' + 逃(v) + '</t>') || o.字.includes('>' + 逃(v).replace(/"/g, '&quot;') + '</t>') || /[\r\n\t']/.test(v), 名 + '：マスの 字'); }
    }
  },
  /* 守りの 中（配列）＝マスも 表も そのまま */
  async T4(壊す) {
    const G = 組む(壊す), b = await 本(配列), z0 = ZipSurgeon.read(b), s0 = await z0.text(S), sh = await 開く(G, b);
    打つ(G, sh[0], 'B5', 'gk'); 打つ(G, sh[0], 'E1', 7);
    const o = await 書く(G, sh, '配列');
    見る(['B5', 'C5'].every((a) => マス(o.板, a) === マス(s0, a) && マス(s0, a)) && o.表 === await z0.text(T) && /<v>7</.test(マス(o.板, 'E1')), '配列の マス ' + マス(o.板, 'B5'));
    /* 配列の 中の <f> の 無い マス（C5）＝書き手へ 直に 渡す */
    const x = G.box.XlsxEdit, bk = await x.open(b); await x.setValues(bk, 'Sheet1', { C5: { v: 'gk', t: 's' } });
    const w = await x.save(bk), z = ZipSurgeon.read(new Uint8Array(w.bytes || w));
    見る(マス(await z.text(S), 'C5') === マス(s0, 'C5') && await z.text(T) === await z0.text(T), '配列の 中の C5 ' + マス(await z.text(S), 'C5'));
  },
  async T5(壊す) {
    const G = 組む(壊す), b = await 二つ(), z0 = ZipSurgeon.read(b), t1 = await z0.text(T), t2 = await z0.text(T2);
    if (COM先) { fs.writeFileSync(path.join(COM先, 'b1_moto2.xlsx'), b); COM期待.push({ f: 'b1_moto2.xlsx', 名: '2つの 表の 材料', 表: 2, 見: {} }); }
    let sh = await 開く(G, b);
    打つ(G, sh[0], 'A5', 'p1'); 打つ(G, sh[0], 'C5', 'p3'); 打つ(G, sh[0], 'G3', 'g'); 打つ(G, sh[0], 'H3', 'h');
    let o = await 書く(G, sh, '2つの 表', { 表: 2, 見: { A5: 'p1', C5: 'p3', G3: 'g', H3: 'h' } });
    見る(JSON.stringify(列たち(o.表)) === JSON.stringify(['<tableColumn name="name" totalsRowLabel="p1"/>', 札和, '<tableColumn name="memo" totalsRowLabel="p3"/>']), '1つ目 ' + 列たち(o.表));
    見る(await o.z.text(T2) === t2.replace('"k2"', '"g"').replace('name="q"/>', 'name="q" totalsRowLabel="h"/>'), '2つ目 ' + await o.z.text(T2));
    sh = await 開く(G, b); 打つ(G, sh[0], 'G3', 'g'); o = await 書く(G, sh, '片方'); 見る(o.表 === t1 && await o.z.text(T2) !== t2, '触って いない 表');
    /* 列の 計算の 式（calculatedColumnFormula）は 残す */
    const c = await 本([自前[1], [T, 名無 + '/>', 名無 + ' totalsRowFunction="custom">' + 計子 + 式子 + '</tableColumn>']]);
    sh = await 開く(G, c); 打つ(G, sh[0], 'C5', 'gk'); o = await 書く(G, sh, '計算の 列', { 見: { C5: 'gk' } });
    見る(列たち(o.表)[2] === '<tableColumn name="memo" totalsRowLabel="gk">' + 計子 + '</tableColumn>', '子 ' + 列たち(o.表)[2]);
  },
  async T6(壊す) {
    const G = 組む(壊す), t0 = await ZipSurgeon.read(元本).text(T);
    for (const [a, v] of [['E1', 'gk'], ['C2', 'gk'], ['A2', ''], ['E5', 'gk'], ['A5', '集計']]) {
      const sh = await 開く(G, 元本); if (v) 打つ(G, sh[0], a, v); else 消す(sh[0], a);
      見る((await 書く(G, sh, a)).表 === t0, a + '：表を 触った');
    }
  },
  async T7(壊す) {
    const G = 組む(壊す), t0 = await ZipSurgeon.read(元本).text(T); let sh = await 開く(G, 元本);
    打つ(G, sh[0], 'A5', 'x1');
    const o1 = await 書く(G, sh, '1回目'), o2 = await 書く(G, sh, '2回目');
    見る(o1.表 === o2.表 && /totalsRowLabel="x1"/.test(o2.表), '2回');
    打つ(G, sh[0], 'A5', 'x2'); 見る(/totalsRowLabel="x2"/.test((await 書く(G, sh, '打ち直し')).表), '打ち直し');
    打つ(G, sh[0], 'A5', '集計'); 見る((await 書く(G, sh, '戻す')).表 === t0, '戻す');
    /* 保存の 後（控えを 入れ替えた 後）に 式の 上を 打ち直す＝<f> が 残る ⇒ 表は 触らない */
    sh = await 開く(G, 元本); 打つ(G, sh[0], 'B5', 'q1'); G.BO.rebaseSheet(sh[0]); 打つ(G, sh[0], 'B5', 'q2');
    const o = await 書く(G, sh, '保存の 後に 打ち直し', { 見: {} });
    見る(!/<f/.test(マス(o.板, 'B5')) === /totalsRowLabel="q2"/.test(o.表) && (/<f/.test(マス(o.板, 'B5')) ? o.表 === t0 : true), '<f> と 札 ' + マス(o.板, 'B5'));
  },
  async T8(壊す) {
    const G = 組む(壊す), t0 = await ZipSurgeon.read(開本).text(T);
    let sh = await 開く(G, 開本); 打つ(G, sh[0], 'A6', 'goukei'); 打つ(G, sh[0], 'B6', 'gk');
    let o = await 書く(G, sh, 'openpyxl 字', { 見: { A6: 'goukei', B6: 'gk' } });
    見る(o.表 === t0.replace('totalsRowLabel="kei" />', 'totalsRowLabel="goukei"/>').replace('totalsRowFunction="sum" />', 'totalsRowLabel="gk"/>'), 'op3 字 ' + o.表);
    sh = await 開く(G, 開本); 消す(sh[0], 'A6'); 消す(sh[0], 'B6'); o = await 書く(G, sh, 'openpyxl 消す', { 見: { A6: '', B6: '' } });
    見る(o.表 === t0.replace(' totalsRowLabel="kei" />', '/>').replace(' totalsRowFunction="sum" />', '/>'), 'op3 消す ' + o.表);
  },
  /* 書いた 本を もう一度 Exally で 開くと 同じ 字・もう一度 打てる */
  async T9(壊す) {
    const G = 組む(壊す); let sh = await 開く(G, 元本);
    打つ(G, sh[0], 'A5', 'a&b\nc'); 打つ(G, sh[0], 'B5', 'gk');
    const o = await 書く(G, sh, '1'); sh = await 開く(G, o.out);
    見る(sh[0].data['4,0'].v === 'a&b\nc' && sh[0].data['4,1'].v === 'gk' && !/^=/.test(String(sh[0].data['4,1'].f || '')), '開き直し ' + JSON.stringify(sh[0].data['4,0']));
    打つ(G, sh[0], 'A5', 'z'); const o2 = await 書く(G, sh, '開き直して 打つ', { 見: { A5: 'z', B5: 'gk' } }); 見る(/totalsRowLabel="z"/.test(o2.表) && /totalsRowLabel="gk"/.test(o2.表), '2代目');
  },
  /* 列の 数が 合わない 時は 投げる（半分の 表を 出さない） */
  async T10(壊す) {
    const x = 組む(壊す).box.XlsxEdit; const s = '<tableColumns><tableColumn id="1" name="a"/></tableColumns>';
    let e = ''; try { x.札を書く(s, 0, 2, 'z'); } catch (y) { e = y.message; }
    見る(e === '表を 書けません' && /totalsRowLabel="z"/.test(x.札を書く(s, 0, 1, 'z')), '数が 合わない: ' + e);
    /* 札と 同じ 字（改行の 形だけ 違う）は 元の バイトの まま */
    const 同 = '<tableColumn totalsRowLabel="a_x000a_b" name="a" />'; 見る(x.札を書く(同, 0, 1, 'a\r\nb') === 同, '同じ 札 ' + x.札を書く(同, 0, 1, 'a\r\nb'));
  },
};

const X = 'lib/xlsx-edit.js', B = 'js/book-open.js';
const 壊し方 = [
  ['札を 書かない', ["if (札 !== null) 属 +=", "if (false) 属 +=", X], 'T1'],
  ['関数を 残す', [".replace(/\\stotalsRowFunction=\"[^\"]*\"/, '').replace(/\\s+$/, '')", ".replace(/\\s+$/, '')", X], 'T1'],
  ['前の 札を 残す', ["属 = 属.replace(/\\stotalsRowLabel=\"[^\"]*\"/, '')", '属 = 属', X], 'T1'],
  ['子の 式を 残す', ["(式有 ? 中.replace(式, '') : 中)", '中', X], 'T1'],
  ['1000字の 上限 無し', ['s.length >= 1 && s.length <= 1000', 's.length >= 1', X], 'T2'],
  ['往復を 比べない', [' && 属性を戻す(札の字(s)) === 改行を畳む(s);', ';', X], 'T2'],
  ['制御の 字を 通す', ["&& !/[\\u0000-\\u0008\\u000b\\u000c\\u000e-\\u001f\\ufffe\\uffff]/.test(s) ", '', X], 'T2'],
  ['CRLF を 畳まない', ["function 改行を畳む(s) { return String(s).replace(/\\r\\n?/g, '\\n'); }", 'function 改行を畳む(s) { return String(s); }', X], 'T2'],
  ['書き手だけ 上限を 見ない', [' && 札にできるか(q.v)) 札たち', ') 札たち', X], 'T1'],
  ['定数の 印を 見ない', ['箱.定数 === true && (!列.関数', '(!列.関数', X], 'T1'],
  ['定数の 印を いつも 真に', ['定数: !!sp.消す || !(', '定数: true || !(', B], 'T1'],
  ['式の 答えも 札に', ["&& !q.式 && !q.答え && !q.溢れ && 札", '&& 札', X], 'T1'],
  ['守りの マスでも 札を 直す', ["何: cells[addr] && cells[addr].消す ? '消す' : '値' });\n          return;", "何: '値' });\n          札たち.push({ addr: addr, 札: 'gk' }); return;", X], 'T4'],
  ['<f> の 残りを 見ない', ['if (当たり.length && !式が残るか(xml, w.addr))', 'if (当たり.length)', X], 'T7'],
  ['列を 1つ ずらす', ['i: p.c - 1 - b.c1, 数', 'i: p.c - b.c1, 数', X], 'T1'],
  ['2つ目の 直しが 1つ目を 消す', ['}, 元);\n          if (新 !== 元)', '}, 元); 新 = 札を書く(元, 組[部][0].i, 組[部][0].数, 組[部][0].札);\n          if (新 !== 元)', X], 'T5'],
  ['同じ 字でも 触る', ["属性を戻す(今[1]) === 改行を畳む(札))) return 全;", 'false)) return 全;', X], 'T10'],
  ['列の 数を 見ない', ["if (n + 1 !== 数) throw new Error('表を 書けません');", '', X], 'T10'],
];

const 引 = process.argv;
if (引.includes('--self-test')) {
  let 悪い = 0;
  for (const [名, b, t] of 壊し方) {
    let 赤 = ''; try { await 試験[t]([b]); } catch (e) { 赤 = String(e.message); }
    const 良 = 赤 && !赤.startsWith('壊す所が');
    if (!良) 悪い++;
    console.log((良 ? '✓ 赤に なる ' : '✗ 気づかない ') + t + ' ' + 名 + (赤 ? ' ／ ' + 赤.slice(0, 90) : ''));
  }
  console.log(悪い ? '✗ ' + 悪い + '本 気づかない' : '✓ ' + 壊し方.length + '本 全部 赤に なる'); process.exit(悪い ? 1 : 0);
} else {
  let 赤 = 0;
  for (const t of Object.keys(試験)) { try { await 試験[t]([]); console.log('✓ ' + t); } catch (e) { 赤++; console.log('✗ ' + t + ' ' + (e.stack || e).split('\n').slice(0, 3).join(' | ').slice(0, 900)); } }
  if (COM先) fs.writeFileSync(path.join(COM先, 'kitai.json'), JSON.stringify(COM期待));
  console.log(赤 ? '✗ 赤 ' + 赤 : '✓ 全部 緑（T1 ' + T1表.length + '・T2 ' + T2表.length * 4 + '）'); process.exit(赤 ? 1 : 0);
}
