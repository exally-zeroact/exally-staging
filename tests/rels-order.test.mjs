/* rels-order.test.mjs — ★openpyxl の 本（rels の 札が Type・Target・Id の 順）を 直して 書き出せる・表の 式を 読める★（2026-12-22 RELS-ORDER）
 *
 * 紙＝memory/sadame_exally_rels_order_v2_2026-12-22.md（T1-T10・T8b）。材料＝tests/fixtures/rels-order/（mk.py が openpyxl 3.1.5／2.4.11 で 作った）。
 * 期待は 手で 書いた 物・実Excel が 元の 本（kazari-hiraku3・zero-height-gap）に 出す 値・T4 だけ 直す 前の 部品（c71fd225）の 答え。
 *
 * 使い方: node tests/rels-order.test.mjs [--self-test] [--stamp] [--com <置き場>]
 *   --stamp＝T4 の 紙を git の c71fd225 の 部品で 作る／--com＝書いた 本と 期待を 出す（tests/fixtures/rels-order/com.ps1 が 実Excel で 開く）
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { ROOT, XLSX, ZipSurgeon, 載せる, 組む, 開く, 鍵, 打つ, マス, 画面 } from '../scripts/_book-dai.mjs';

const require = createRequire(import.meta.url);
const HFの箱 = require(path.join(ROOT, 'hyperformula.full.min.js')), HF = HFの箱.HyperFormula || HFの箱;
const 前の頭 = 'c71fd225', 置 = path.join(ROOT, 'tests/fixtures'), 前の紙 = path.join(置, 'rels-order/moto-c71fd225.json');
const COM先 = process.argv.includes('--com') ? process.argv[process.argv.indexOf('--com') + 1] : '', COM = {};
const S1 = 'xl/worksheets/sheet1.xml', S2 = 'xl/worksheets/sheet2.xml', 縁 = 'xl/_rels/workbook.xml.rels';
const 足す = { TableRefs: 'lib/table-refs.js', XlsxKazari: 'lib/xlsx-kazari.js', XlsxZukei: 'lib/xlsx-zukei.js', C0iMon: 'lib/c0i-mon.js' };
const 台 = (壊す, 古い) => 組む(壊す, 古い, 足す);
const 材 = (n) => new Uint8Array(fs.readFileSync(path.join(置, n)));
const 見る = (ok, 言) => { if (!ok) throw new Error(言); };
const 同じ = (a, b, 言) => 見る(JSON.stringify(a) === JSON.stringify(b), 言 + '：' + JSON.stringify(a) + ' 期待 ' + JSON.stringify(b));
const 字 = (b, p) => ZipSurgeon.read(b).text(p);
async function 替える(b, p, f) { const z = ZipSurgeon.read(b), t = await z.text(p), u = f(t); if (t === u) throw new Error('材料が 替わって いない: ' + p); z.replaceText(p, u); const o = await z.build(); return new Uint8Array(o.bytes || o); }
async function 保存(G, s, 名, 期待) {
  const r = await G.BO.saveOpened(s), b = new Uint8Array(r.bytes || r);
  if (COM先 && 名) { fs.writeFileSync(path.join(COM先, 'ro_' + 名 + '.xlsx'), b); COM[名] = 期待; }
  return { r, b };
}
async function 変わった部品(a, b) {
  const x = ZipSurgeon.read(a), y = ZipSurgeon.read(b), 出 = [];
  for (const p of new Set([...x.names(), ...y.names()])) if (!x.has(p) || !y.has(p) || await x.text(p) !== await y.text(p)) 出.push(p);
  return 出.sort();
}
const 投げる = async (f) => { try { await f(); } catch (e) { return String(e.message); } return ''; };
const 札 = (id, t, 後) => '<Relationship ' + (後 ? 'Target="' + t + '" Type="x/worksheet" Id="' + id + '"' : 'Id="' + id + '" Type="x/worksheet" Target="' + t + '"') + '/>';

/* T4：実Excel の 本 ＝ 板の 名・r:id・部品 と、表の 式の 直し先 */
async function 今の答え(壊す, 古い) {
  const XE = 載せる('lib/xlsx-edit.js', 壊す, 古い), TR = 載せる('lib/table-refs.js', 壊す, 古い), 出 = {}, 道 = [];
  (function 歩く(d) { for (const n of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, n.name); if (n.isDirectory()) { if (n.name !== 'rels-order') 歩く(p); } else if (/\.xls[xmb]$/.test(n.name)) 道.push(p); } })(置);
  for (const p of 道.sort()) {
    const b = new Uint8Array(fs.readFileSync(p)), k = path.extname(p).slice(1), 物 = {};
    if (k !== 'xlsb') try { 物.板 = (await XE.open(b)).sheets.map((s) => [s.name, s.rid, s.part].join('|')); } catch (e) { 物.板 = String(e.message); }
    try { const r = await TR.resolve(b, k, XLSX.read(b, { type: 'array', cellFormula: true }), ZipSurgeon); 物.式 = r.fixes; 物.数 = r.stats; } catch (e) { 物.式 = String(e.message); }
    出[path.relative(置, p).split('\\').join('/')] = 物;
  }
  return 出;
}

const 試験 = {
  async T1(壊す) {
    for (const [n, 共] of [['op3', false], ['op2', true]]) {
      const G = 台(壊す), 元 = 材('rels-order/' + n + '.xlsx');
      見る(/<Relationship [^>]*Target="[^"]*"[^>]* Id="/.test(await 字(元, 縁)), n + ' の 材料が Target 先で ない');
      見る(ZipSurgeon.read(元).has('xl/sharedStrings.xml') === 共, n + ' の 字の 置き場');
      同じ((await G.box.XlsxEdit.open(元)).sheets, [{ name: 'A', rid: 'rId1', part: S1 }, { name: 'B', rid: 'rId2', part: S2 }], n + ' 板の 一覧');
      const s = await 開く(G, 元); 打つ(G, s[0], 'B2', 9);
      const { b } = await 保存(G, s, n + '_kazu', { tables: 0, 'A!B2': '9.00', 'A!B4': '11', 'A!A1': 'name', 'B!A1': '5' });
      見る(/<v>9<\/v>/.test(マス(await 字(b, S1), 'B2')), n + ' B2 ' + マス(await 字(b, S1), 'B2'));
      const 変 = await 変わった部品(元, b); 見る(変.includes(S1) && 変.every((p) => p === S1 || p === 'xl/workbook.xml'), n + ' 他の 部品 ' + 変.join());
      const t = await 開く(G, 元); 打つ(G, t[1], 'A1', 7); 打つ(G, t[0], 'A2', 'かな');
      const u = (await 保存(G, t, n + '_ji', { tables: 0, 'A!A2': 'かな', 'B!A1': '7', 'A!B4': '3' })).b;
      見る(/<v>7<\/v>/.test(マス(await 字(u, S2), 'A1')), n + ' 2枚目');
    }
  },
  async T2(壊す) {
    const G = 台(壊す), 元 = 材('rels-order/op3.xlsx'), 並 = await 替える(元, 縁, (t) => t.replace(/<Relationship (Type="[^"]*") (Target="[^"]*") (Id="[^"]*") \/>/g, '<Relationship $3 $1 $2/>'));
    const 出 = []; for (const b of [元, 並]) { const s = await 開く(G, b); 打つ(G, s[0], 'B2', 9); 打つ(G, s[0], 'A3', 'x'); 出.push(await 字((await 保存(G, s)).b, S1)); }
    見る(出[0] === 出[1], 'Id が 先の 本と 出力が 違う');
  },
  async T3(壊す) {
    const G = 台(壊す), wb = (ids) => (t) => t.replace(/<sheets>[\s\S]*<\/sheets>/, '<sheets>' + ids.map((r, i) => '<sheet name="N' + r + '" sheetId="' + (i + 1) + '" r:id="rId' + r + '"/>').join('') + '</sheets>');
    const 縁を = (xs) => (t) => t.replace(/(<Relationships[^>]*>)[\s\S]*(<\/Relationships>)/, '$1' + xs.join('') + '$2');
    const 番 = [1, 10, 11, 2], 一覧 = async (xs) => { let b = await 替える(材('rels-order/op3.xlsx'), 'xl/workbook.xml', wb(番)); b = await 替える(b, 縁, 縁を(xs)); return (await G.box.XlsxEdit.open(b)).sheets.map((s) => s.name + '=' + s.part); };
    const 期待 = 番.map((r) => 'N' + r + '=xl/worksheets/s' + r + '.xml');
    同じ(await 一覧([11, 1, 2, 10].map((r) => 札('rId' + r, '/xl/worksheets/s' + r + '.xml', true))), 期待, 'Target 先');
    同じ(await 一覧([10, 2, 11, 1].map((r) => 札('rId' + r, 'worksheets/s' + r + '.xml', r % 2))), 期待, '混ぜた');
    同じ(await 一覧([...番.map((r) => 札('rId' + r, 'worksheets/s' + r + '.xml', true)), 札('rId1', 'worksheets/ato.xml', true)]), 期待, '同じ Id は 最初');
    同じ(await 一覧(['<Relationship Id="rId1" Type="x"/>', ...番.map((r) => 札('rId' + r, 'worksheets/s' + r + '.xml', true))]), 期待, 'Target の 無い 札は 飛ばす');
  },
  async T4(壊す) {
    const 紙 = JSON.parse(fs.readFileSync(前の紙, 'utf8')), 今 = await 今の答え(壊す), 名 = Object.keys(紙);
    見る(名.length >= 40 && 名.length === Object.keys(今).length, '本の 数 ' + 名.length + '/' + Object.keys(今).length);
    const 違 = 名.filter((k) => JSON.stringify(紙[k]) !== JSON.stringify(今[k])); 見る(!違.length, 前の頭 + ' と 違う ' + 違.slice(0, 5).join('／'));
  },
  async T5(壊す) {
    const G = 台(壊す), hf = HF.buildEmpty({ licenseKey: 'gpl-v3' }); hf.addSheet('A'); hf.addSheet('B'); G.box.hf = hf;   /* 打った 式の 門が 台を 見る */
    const s = await 開く(G, 材('rels-order/op3.xlsx')); 打つ(G, s[0], 'D2', '=B2*10', '10');
    const { b } = await 保存(G, s, 'shiki', { tables: 0, 'A!D2': '10', 'A!D2f': '=B2*10', 'A!B4': '3' });
    見る(/<f>B2\*10<\/f><v>10<\/v>/.test(マス(await 字(b, S1), 'D2')), 'D2 ' + マス(await 字(b, S1), 'D2'));
  },
  async T6(壊す) {
    const G = 台(壊す), XE = G.box.XlsxEdit, 元 = 材('rels-order/op3.xlsx');
    const 片 = await 替える(元, 縁, (t) => t.replace(' Id="rId2"', '')), k = await XE.open(片);
    同じ(k.sheets.map((x) => x.name), ['A'], 'Id の 無い 板は 飛ばす');
    同じ(await 投げる(() => XE.setValues(k, 'B', { A1: { v: 1, t: 'n' } })), 'そのシートがありません: B', '無い 板へ 書く');
    見る((await 投げる(async () => XE.open(await 替える(元, 縁, (t) => t.replace(/ Id="[^"]*"/g, ''))))).startsWith('シートが1枚も読み取れません'), '全部 無い');
    見る((await 投げる(async () => XE.open(await 替える(元, 縁, (t) => t.replace(/ Target="[^"]*"/g, ''))))).startsWith('シートが1枚も読み取れません'), 'Target が 無い');
  },
  async T8(壊す) {
    const G = 台(壊す);
    for (const [n, 式所, 式] of [['op3-hyou', 'E2', '=SUM(B3:B5)'], ['op3-shukei', 'B6', '=SUBTOTAL(109,B3:B5)']]) {
      const s = await 開く(G, 材('rels-order/' + n + '.xlsx')), d = s[0].data;
      同じ(d[鍵(式所)] && d[鍵(式所)].f, 式, n + ' 表の 名の 式');
      打つ(G, s[0], 'A2', 'zz'); 打つ(G, s[0], 'B3', 10); if (n === 'op3-shukei') 打つ(G, s[0], 'A6', 'betsu');
      const 断 = G.BO.changedCells.書けない表(s[0]); 同じ(断.slice().sort(), [], n + ' 書けない 所');   /* TABLE-HEAD-B2-2：見出しの 字は 書ける */
      d[鍵(式所)].d = '15';
      const { r, b } = await 保存(G, s, n, { tables: 1, 'A!A2': 'zz', 'A!B3': '10', ['A!' + 式所]: '15' }), t = await 字(b, S1), 元t = await 字(材('rels-order/' + n + '.xlsx'), S1);
      見る(マス(t, 'A2') !== マス(元t, 'A2') && /<(?:\w+:)?tableColumn\b[^>]* name="zz"/.test(await 字(b, 'xl/tables/table1.xml')), n + ' 見出しと 列の 名');
      /* TABLE-HEAD-B1：集計の 札に 打った 字は マスと 表の 部品の 両方に 書く */
      const 札 = /totalsRowLabel="betsu"/.test(await 字(b, 'xl/tables/table1.xml')); 見る(n === 'op3-shukei' ? 札 && マス(t, 'A6') !== マス(元t, 'A6') : !札 && マス(t, 'A6') === マス(元t, 'A6'), n + ' 集計の 札');
      同じ(r.表を書けなかった数, 断.length, n + ' 結果の 数');
      見る(/<v>10<\/v>/.test(マス(t, 'B3')), n + ' B3'); 見る(/\[kin\]\)<\/f><v>15<\/v>/.test(マス(t, 式所)), n + ' ' + マス(t, 式所));
    }
  },
  /* 行の 挿入・削除＝断る か、出した 本が 実Excel で 開く（COM） */
  async T8b(壊す) {
    const G = 台(壊す), 断り = async (n, f) => { const s = await 開く(G, 材('rels-order/' + n + '.xlsx')), g = 画面(G, s, 壊す); f(g); return 投げる(async () => { await 保存(G, s, n + '_gyou', { tables: 1 }); }); };
    見る(/^表（A!A2:B5）の 行か 列が ずれて います/.test(await 断り('op3-hyou', (g) => g.行を入れる('E1:E1'))), '見出しの 上へ 挿入');
    見る(/^表（A!A2:B6）の 行か 列が ずれて います/.test(await 断り('op3-shukei', (g) => g.行を消す('E4:E4'))), '集計の 在る 表の 本文を 消す');
    const 訳 = await 断り('op3-hyou', (g) => g.行を消す('E4:E4')); if (!COM先) return; console.log('  集計の 無い 表の 本文を 消す → ' + (訳 || '書き出した（COM で 見る）'));
  },
  async T9(壊す) {
    const G = 台(壊す), 飾 = (await 開く(G, 材('rels-order/op3-kazari.xlsx')))[0], A = 飾.data['0,0'], B = 飾.data['0,1'];
    /* 実Excel（COM）＝A1 太字・赤 255・上と 左に 中太の 線／B1 塗り 65535（黄） */
    同じ([A.bold, A.color, A.border, B.bgColor], [true, '#FF0000', { top: 2, left: 2 }, '#FFFF00'], '飾り');
    /* 実Excel（COM）＝隠れた 行 3・4・9・13から 下・B列 */
    const z = (await 開く(G, 材('rels-order/op3-zero-height.xlsx')))[0];
    同じ([Object.keys(z.hiddenRows), Object.keys(z.書いていない間 || {}), z.下を隠す, Object.keys(z.hiddenCols)], [['2'], ['3', '8'], 12, ['1']], '隠れた 行');
  },
  async T10(壊す) {
    const G = 台(壊す), s = await 開く(G, 材('rels-order/op3.xlsx')); s.push({ name: 'New', data: { '0,0': { v: '1', f: '1', d: '1' } }, rowH: {}, colW: {} });
    const { b } = await 保存(G, s, 'ita', { tables: 0, 'New!A1': '1', 'A!B4': '3', 'B!A1': '5' });
    同じ((await G.box.XlsxEdit.open(b)).sheets.map((x) => x.name), ['A', 'B', 'New'], '足した 板');
  },
};

const XEF = 'lib/xlsx-edit.js', TRF = 'lib/table-refs.js';
const 壊し方 = [
  ['板を 前の 形で 引く', ['var t = 関係の先(book.relsXml, rid);', `var t = (book.relsXml.match(new RegExp('<Relationship[^>]*Id="' + rx(rid) + '"[^>]*Target="([^"]+)"')) || [])[1];`, XEF], 'T1'],
  ['Id を 頭だけで 比べる', ['if (a && b && a[1] === id) return b[1];', 'if (a && b && a[1].indexOf(id) === 0) return b[1];', XEF], 'T3'],
  ['Target の 無い 札で 止まる', ['if (a && b && a[1] === id) return b[1];', 'if (a && a[1] === id) return b ? b[1] : null;', XEF], 'T3'],
  ['Id が 無くても 通す', ['if (a && b && a[1] === id) return b[1];', 'if (b && (!a || a[1] === id)) return b[1];', XEF], 'T6'],
  ['表を 前の 形で 引く', [`      (relsText.match(/<Relationship\\b[^>]*>/g) || []).forEach(function (t) {
        var a = t.match(/\\sId="([^"]+)"/), b = t.match(/\\sTarget="([^"]+)"/);`, `      (relsText.match(/<Relationship\\b[^>]*>/g) || []).forEach(function (t) {
        var x = /Id="([^"]+)"[^>]*Target="([^"]+)"/.exec(t), a = x && [0, x[1]], b = x && [0, x[2]];`, TRF], 'T8'],
  ['表の 板の 道を 直さない', [`relTarget[a[1]] = b[1].replace(/^\\/?xl\\//, '').replace(/^\\.\\.\\//, '');`, 'relTarget[a[1]] = b[1];', TRF], 'T8'],
];

const 引 = process.argv;
if (引.includes('--stamp')) {
  const o = await 今の答え([], 前の頭); fs.writeFileSync(前の紙, JSON.stringify(o, null, 1) + '\n'); console.log('本 ' + Object.keys(o).length);
} else if (引.includes('--self-test')) {
  let 悪い = 0;
  for (const [名, b, t] of 壊し方) {
    let 赤 = ''; try { await 試験[t]([b]); } catch (e) { 赤 = String(e.message); }
    const 良 = 赤 && !赤.startsWith('壊す所が'); if (!良) 悪い++;
    console.log((良 ? '✓ 赤に なる ' : '✗ 気づかない ') + t + ' ' + 名 + (赤 ? ' ／ ' + 赤.slice(0, 110) : ''));
  }
  console.log(悪い ? '✗ ' + 悪い + '本 気づかない' : '✓ ' + 壊し方.length + '本 全部 赤に なる'); process.exit(悪い ? 1 : 0);
} else {
  let 赤 = 0; if (COM先) fs.mkdirSync(COM先, { recursive: true });
  for (const t of Object.keys(試験)) { try { await 試験[t]([]); console.log('✓ ' + t); } catch (e) { 赤++; console.log('✗ ' + t + ' ' + (e.stack || e).split('\n').slice(0, 3).join(' | ')); } }
  if (COM先) fs.writeFileSync(path.join(COM先, 'kitai.json'), JSON.stringify(COM));
  console.log(赤 ? '✗ 赤 ' + 赤 : '✓ 全部 緑（' + Object.keys(試験).length + '）'); process.exit(赤 ? 1 : 0);
}
