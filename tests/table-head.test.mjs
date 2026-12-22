/* table-head.test.mjs — ★表（ListObject）の 見出し・集計の 行に Excel が 開けない 値を 書かない／表が ずれた 本を 書き出さない★（2026-12-22 TABLE-HEAD-A）
 *
 * 紙＝memory/sadame_exally_tablehead_a_v4_2026-12-22.md（T1-T11）。★期待は 実Excel COM の 答え（開けた／開けない）から 手で 書いた★。
 * 本物の js/book-open.js・lib/xlsx-edit.js・lib/hairanai.js と、book.html の 本物の 関数（行・列・マスの 挿入と 削除・並べ替え・フォームの 削除・控えの 戻し）を 通す。
 *
 * 使い方: node tests/table-head.test.mjs [--self-test] [--stamp] [--com <置き場>]
 *   --stamp＝T4 の 指紋を git の 94a945a5 の 部品で 作る（今の 出力から 作らない）／--com＝T1 で 書いた 本を 出す（tests/fixtures/table-head/com.ps1 が 実Excel で 開く）
 */
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { ROOT, XLSX, ZipSurgeon, 読む, 組む, 開く, 鍵, 打つ, 消す, マス, 画面 } from '../scripts/_book-dai.mjs';

const 前の頭 = '94a945a5', 指紋の紙 = path.join(ROOT, 'tests/fixtures/table-head/moto-94a945a5.json');
const COM先 = process.argv.includes('--com') ? process.argv[process.argv.indexOf('--com') + 1] : '';

/* ── 材料：実Excel が 作った hyou.xlsx（表 T1_ A1:C5・見出し name/kin/memo・集計 A5=札「集計」 B5=sum C5=無し・表の 外 E1=1） ── */
const 元本 = new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures/c0i/hyou.xlsx')));
const S = 'xl/worksheets/sheet1.xml', T = 'xl/tables/table1.xml', R = 'xl/worksheets/_rels/sheet1.xml.rels';
async function 本(替え = []) {
  const z = ZipSurgeon.read(元本), m = {};
  for (const [p, a, b] of 替え) {
    const x = m[p] === undefined ? await z.text(p) : m[p];
    if (x.split(a).length !== 2) throw new Error('材料の 替える所: ' + a);
    m[p] = x.split(a).join(b);
  }
  for (const p of Object.keys(m)) z.replaceText(p, m[p]);
  const o = await z.build();
  return new Uint8Array(o.bytes || o);
}
const 関数 = (w) => [T, 'totalsRowFunction="sum"', 'totalsRowFunction="' + w + '"'];
const 札を付ける = (l) => [T, 'name="memo"/>', 'name="memo" totalsRowLabel="' + l + '"/>'];
const 見出し名 = (属, 字) => [[T, 'name="memo"', 'name="' + 属 + '"'], [S, '<c r="C1" t="s"><v>2</v></c>', '<c r="C1" t="inlineStr"><is><t xml:space="preserve">' + 字 + '</t></is></c>']];
const 集計なし = [[T, ' totalsRowCount="1"', '']], 見出しなし = [[T, ' totalsRowCount="1"', ' headerRowCount="0" totalsRowCount="1"']];

const 板の字 = (b) => ZipSurgeon.read(b).text(S);
const 数 = (G, sh) => G.BO.changedCells.書けない表(sh).length;
const 見る = (ok, 言) => { if (!ok) throw new Error(言); };

/* ── T1：[名, 本の 替え, マス, 手, 書けない（真）／書ける（偽）]＝COM result1-4 から 手で ── */
const 手 = { 数5: (G, s, a) => 打つ(G, s, a, 5), 消す: (G, s, a) => 消す(s, a), 字: (v) => (G, s, a) => 打つ(G, s, a, v), 誤り: (G, s, a) => { s.data[鍵(a)] = { v: '#N/A', f: '#N/A', d: '#N/A' }; },
  式: (v, d) => (G, s, a) => 打つ(G, s, a, v, d) };
const T1表 = [
  ['見出し 別の 字（TABLE-HEAD-B2-2 から 書ける）', [], 'C1', 手.字('m2'), false], ['見出し 前に 空きの 在る 字', [], 'C1', 手.字(' m2'), true], ['見出し 大文字だけ 違う', [], 'C1', 手.字('MEMO'), false], ['見出し 改名できない 本でも 大文字だけは 書ける', 見出し名('€', '€'), 'A1', 手.字('NAME'), false], ['見出し 改名できない 本の 別の 字', 見出し名('€', '€'), 'A1', 手.字('m2'), true],
  ['見出し 数', [], 'C1', 手.数5, true], ['見出し 名が 5 で 数の 5', 見出し名('5', 'x'), 'C1', 手.数5, true], ['見出し 消す', [], 'C1', 手.消す, true], ['見出し 誤り', [], 'C1', 手.誤り, true],
  ['見出し 日付', [], 'C1', 手.字('2026/8/1'), true], ['見出し 1,234', 見出し名('1,234', 'x'), 'C1', 手.字('1,234'), true],
  ['見出し 式の 答えが 別の 字', [], 'C1', 手.式('="m"&"2"', 'm2'), true], ['見出し 式の 答えが 数', [], 'C1', 手.式('=1+4', '5'), true],
  ['見出し 他の 列の 名', [], 'C1', 手.字('NAME'), true],
  ['集計 sum に 数', [], 'B5', 手.数5, false], ['集計 sum に 字', [], 'B5', 手.字('gk'), false], ['集計 sum を 消す', [], 'B5', 手.消す, false], ['集計 sum に 誤り', [], 'B5', 手.誤り, false],
  ...['average', 'count', 'countNums', 'max', 'min', 'stdDev', 'var'].flatMap((w) => [['集計 ' + w + ' に 数', [関数(w)], 'B5', 手.数5, false], ['集計 ' + w + ' に 字', [関数(w)], 'B5', 手.字('gk'), false], ['集計 ' + w + ' を 消す', [関数(w)], 'B5', 手.消す, false]]),
  ['集計 custom に 数', [関数('custom')], 'B5', 手.数5, true], ['集計 custom に 字', [関数('custom')], 'B5', 手.字('gk'), false], ['集計 custom を 消す', [関数('custom')], 'B5', 手.消す, false],
  ['集計 知らない 関数', [関数('median2')], 'B5', 手.数5, true], ['集計 toString と いう 関数', [関数('toString')], 'B5', 手.数5, true],
  ['集計 none に 数', [関数('none')], 'B5', 手.数5, true], ['集計 none に 字', [関数('none')], 'B5', 手.字('gk'), false], ['集計 none に 札に できない 字（1001字）', [関数('none')], 'B5', 手.字('x'.repeat(1001)), false], ['集計 none を 消す', [関数('none')], 'B5', 手.消す, false],
  ['集計 無しに 数', [], 'C5', 手.数5, true], ['集計 無しに 字', [], 'C5', 手.字('gk'), false], ['集計 無しに 誤り', [], 'C5', 手.誤り, true], ['集計 無しに 日付', [], 'C5', 手.字('2026/8/1'), true],
  ['札に 別の 字', [], 'A5', 手.字('合計'), false], ['札に 札に できない 字（1001字）', [], 'A5', 手.字('x'.repeat(1001)), true], ['札に 数', [], 'A5', 手.数5, true], ['札を 消す', [], 'A5', 手.消す, false],
  ['札の 大文字だけ 違う', [札を付ける('Total')], 'C5', 手.字('TOTAL'), false], ['札と 同じ 字', [札を付ける('Total')], 'C5', 手.字('Total'), false],
  ['本文の マスは 自由', [], 'C2', 手.数5, false], ['表の 外は 自由', [], 'E1', 手.字('gk'), false],
];
const 不明の本 = () => 本([[R, 'tables/table1.xml', 'tables/table9.xml']]);
/* 読める 表の 他に 読めない 表が もう 1つ */
const 半分の本 = () => 本([[S, '<tableParts count="1"><tablePart r:id="rId1"/>', '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId7"/>']]);

/* ★断る 物（T7）★ [名, (画面, 板) => 手, 本の 替え] */
const 断る物 = [
  ['行を 表の 上に', (g) => g.行を入れる('E1:E1')], ['行を 本文に（集計が 下がる）', (g) => g.行を入れる('E3:E3')], ['行を 2行 本文に', (g) => g.行を入れる('E3:E4')],
  ['本文の 行を 消す（集計が 上がる）', (g) => g.行を消す('E3:E3')], ['見出しの 行を 消す', (g) => g.行を消す('E1:E1')], ['集計の 行を 消す', (g) => g.行を消す('E5:E5')],
  ['見出しを 含む 並べ替え（窓）', (g) => g.窓で並べる('A1:C4', false, 1, 'asc')], ['集計を 含む 並べ替え（窓）', (g) => g.窓で並べる('A2:C5', false, 1)], ['集計を 含む 並べ替え', (g) => g.並べる('B2:B5')],
  ['列を 中に 入れる', (g) => g.列を入れる('B1:B1')], ['列を 左に 入れる', (g) => g.列を入れる('A1:A1')], ['数だけの 列を 消す', (g) => g.列を消す('B1:B1')], ['1列の 表の 列を 消す', (g) => g.列を消す('A1:A1'), '1列'],
  ['マスを 見出しへ 下に 入れる', (g) => g.マスを入れる('B1:B1', 'down')], ['マスを 見出しへ 右に 入れる', (g) => g.マスを入れる('B1:B1', 'right')], ['本文の マスを 下に 入れる', (g) => g.マスを入れる('B3:B3', 'down')],
  ['見出しの マスを 上へ 消す', (g) => g.マスを消す('B1:B1', 'up')], ['見出しの マスを 左へ 消す', (g) => g.マスを消す('B1:B1', 'left')], ['本文の マスを 上へ 消す', (g) => g.マスを消す('B3:B3', 'up')],
  ['フォームで 消す（集計が 上がる）', (g) => g.フォームで消す('A1:C5', 2)],
  ['空の 見出しの 本で 行を 上に', (g) => g.行を入れる('E1:E1'), '空見出し'], ['列の 名が 読めない 表でも ずれは 見る', (g) => g.行を入れる('E1:E1'), '列なし'],
];
/* ★断らない 物（T8）★ */
const 通す物 = [
  ['打つ＋本文を 並べる＋戻す', (g, s, G) => { 打つ(G, s, 'E1', 9); g.窓で並べる('A2:C4', false, 1); g.戻す(); }],
  ['本文だけ 並べる', (g) => g.窓で並べる('A2:C4', false, 1)], ['見出しを 除いて 並べる', (g) => g.窓で並べる('A1:C4', true, 1)], ['sortRange で 本文', (g) => g.並べる('A2:C4')],
  ['動かす→戻す', (g) => { g.行を入れる('E1:E1'); g.戻す(); }], ['動かす→戻す→やり直す→戻す', (g) => { g.行を入れる('E1:E1'); g.戻す(); g.やり直す(); g.戻す(); }],
  ['行を 入れて 同じ 行を 消す', (g) => { g.行を入れる('E1:E1'); g.行を消す('E1:E1'); }], ['列を 入れて 同じ 列を 消す', (g) => { g.列を入れる('B1:B1'); g.列を消す('B1:B1'); }],
  ['見出しを 打ち直す（書けないと 数える だけ）', (g, s, G) => { 打つ(G, s, 'A1', 'kin'); 打つ(G, s, 'B1', 'memo'); 打つ(G, s, 'C1', 'x'); }],
  ['見出しを 他へ 写す', (g, s, G) => 打つ(G, s, 'E1', 'name')],
  ['行を 表の 下に', (g) => g.行を入れる('E6:E6')], ['列を 表の 右に', (g) => g.列を入れる('D1:D1')], ['表の 右の マスを 下に 入れる', (g) => g.マスを入れる('E1:E1', 'down')], ['集計の 右の マスを 左へ 消す', (g) => g.マスを消す('E5:E5', 'left')],
  ['集計の 無い 表の 本文に 行', (g) => g.行を入れる('E3:E3'), '集計なし'], ['見出しも 集計も 無い 表', (g) => g.行を入れる('E1:E1'), '両方なし'],
  ['フォームで 集計の 上まで', (g) => g.フォームで消す('A1:C4', 2)],
];
async function 動かす本(印) {
  if (印 === '1列') return 本([[T, 'ref="A1:C5"', 'ref="A1:A5"'], [T, 'ref="A1:C4"', 'ref="A1:A4"'], [T, /<tableColumn id="2"/.source, '<tableColumn id="2"']]);
  if (印 === '空見出し') return 本([[S, '<c r="C1" t="s"><v>2</v></c>', '']]);
  if (印 === '列なし') return 本([[T, '<tableColumn id="3"', '<nazo id="3"']]);
  if (印 === '集計なし') return 本(集計なし);
  if (印 === '両方なし') return 本([[T, ' totalsRowCount="1"', ' headerRowCount="0"']]);
  return 本();
}
async function 断られるか(G, sheets) {
  let e = null; try { await G.BO.saveOpened(sheets); } catch (x) { e = x; }
  const 文 = G.BO.ずれた表の断り(sheets);
  /* 他の 訳の 断り（c0g＝ファイルに 無い マスへ 動いた 物）は 今日の まま */
  if (文 ? !e || e.message !== 文 : e && e.message.startsWith('表（')) throw new Error('窓の 前と 保存で 断りが 違う: ' + (e && e.message) + ' / ' + 文);
  return 文;
}

/* ── T4：表の 無い 所・今まで 書けた 物は 1バイトも 変わらない（48本 × 4つの 手） ── */
function 材料の一覧() {
  const 出 = []; (function 歩く(d) { for (const n of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, n.name); if (n.isDirectory()) { if (n.name !== 'rels-order') 歩く(p); /* 94a945a5 では 開けない openpyxl の 本＝tests/rels-order.test.mjs が 見る */ } else if (/\.xls[xm]$/.test(n.name)) 出.push(p); } })(path.join(ROOT, 'tests/fixtures'));
  return 出.sort();
}
const T4の手 = { 数: (s, k) => { s.data[k] = Object.assign({}, s.data[k], { v: '12345', f: '12345', d: '12345' }); delete s.data[k].d字; }, 字: (s, k) => { s.data[k] = Object.assign({}, s.data[k], { v: 'てすと', f: 'てすと', d: 'てすと' }); }, 消す: (s, k) => { delete s.data[k]; }, 触らない: () => {} };
async function 指紋を取る(G, p, 名) {
  try {
    const sheets = await 開く(G, new Uint8Array(fs.readFileSync(p)), path.basename(p));
    const s = sheets[0], 表 = Object.keys(s.data).filter((k) => { const x = s.data[k]; return x && x.v !== undefined && x.v !== '' && !(typeof x.f === 'string' && x.f.charAt(0) === '='); });
    const k = 表[Math.floor(表.length / 2)];
    if (!k && 名 !== '触らない') return '空の 板';
    T4の手[名](s, k);
    const r = await G.BO.saveOpened(sheets), z = ZipSurgeon.read(new Uint8Array(r.bytes || r)), h = crypto.createHash('sha256');
    for (const n of z.names()) { h.update(n + '\0'); h.update(await z.bytes(n)); h.update('\0'); }
    return h.digest('hex').slice(0, 16);
  } catch (e) { return '断り ' + crypto.createHash('sha256').update(String(e && e.message)).digest('hex').slice(0, 8); }
}
async function 全部の指紋(G) {
  const 出 = {};
  for (const p of 材料の一覧()) for (const 名 of Object.keys(T4の手)) 出[path.relative(path.join(ROOT, 'tests/fixtures'), p).split('\\').join('/') + ' ' + 名] = await 指紋を取る(G, p, 名);
  return 出;
}

const 試験 = {
  async T1(壊す) {
    const G = 組む(壊す); let i = 0;
    for (const [名, 替え, a1, f, だめ] of T1表) {
      i++;
      const b = await 本(替え), 前 = マス(await 板の字(b), a1), sheets = await 開く(G, b);
      f(G, sheets[0], a1);
      見る(数(G, sheets[0]) === (だめ ? 1 : 0), 名 + '：書けない 数 ' + 数(G, sheets[0]));
      if (名 === '見出し 大文字だけ 違う' || !だめ) 見る(鍵(a1) in G.BO.changedCells(sheets[0]), 名 + '：書く 物に 無い');
      if (!a1.startsWith('E')) 打つ(G, sheets[0], 'E1', 77);   /* 他の マスは 今まで通り 書く */
      const r = await G.BO.saveOpened(sheets), out = new Uint8Array(r.bytes || r), 字 = await 板の字(out);
      if (だめ) 見る(マス(字, a1) === 前, 名 + '：元の バイトで ない ' + マス(字, a1)); else 見る(マス(字, a1) !== 前, 名 + '：書かれて いない');
      if (!a1.startsWith('E')) 見る(/<v>77<\/v>/.test(マス(字, 'E1')), 名 + '：他の マスが 書かれて いない');
      const 文 = G.BO.保存の言葉(r, 1);
      見る(/表の 見出し・集計の 行なので 書けません/.test(文.文) === だめ && 文.表を書けなかった === (だめ ? 1 : 0) && (文.種 === 'warn') === だめ || /数・日付に/.test(文.文), 名 + '：保存の 後の 言葉 ' + 文.文);
      if (COM先) fs.writeFileSync(path.join(COM先, 'th_' + String(i).padStart(2, '0') + '.xlsx'), out);
      if (COM先 && だめ) fs.writeFileSync(path.join(COM先, 'moto_' + String(i).padStart(2, '0') + '.xlsx'), b);   /* 手を 付ける 前の 本＝元から 開けない 材料を 見分ける */
    }
  },
  async T3(壊す) {
    const G = 組む(壊す);
    const 書けるか = async (替え, a1, v, 名) => { const s = (await 開く(G, await 本(替え)))[0]; 打つ(G, s, a1, v); return 数(G, s) === 0 ? '書ける' : '書けない'; };
    見る(await 書けるか(見出しなし, 'C1', 'zz') === '書ける', '見出しの 無い 表の 1行目は 本文');
    見る(await 書けるか(見出し名('R&amp;D', 'x'), 'C1', 'r&d') === '書ける', '&amp;');
    見る(await 書けるか(見出し名('a_x000a_b', 'x'), 'C1', 'a\nb') === '書ける', '_x000a_');
    見る(await 書けるか(見出し名('a_x005F_x000a_b', 'x'), 'C1', 'a_x000a_b') === '書ける', '_x005F_');
    見る(await 書けるか(見出し名('a&#10;b', 'x'), 'C1', 'a\nb') === '書ける', '&#10;');
    見る(await 書けるか([札を付ける('R&amp;D')], 'C5', 'R&D') === '書ける', '札の &amp;');
    見る(await 書けるか([[T, '<tableColumn id="3"', '<nazo id="3"']], 'C1', 'MEMO') === '書けない', '列の 数が 合わない 表は 全部 書けない');
    見る(await 書けるか([[T, '<tableColumn id="3"', '<nazo id="3"']], 'A1', 'NAME') === '書けない', '列の 数が 合わない 表は 残った 列の 名も 信じない');
    見る(await 書けるか([[T, '<tableColumn id="3"', '<nazo id="3"']], 'C2', 'q') === '書ける', '列の 数が 合わない 表でも 本文は 書ける');
    /* 頭の 付いた 名前空間 */
    const z = ZipSurgeon.read(元本); let t = await z.text(T);
    t = t.replace(/<(\/?)(table|autoFilter|tableColumns|tableColumn|tableStyleInfo)\b/g, '<$1x:$2').replace('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', 'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"');
    z.replaceText(T, t); const o = await z.build();
    const s = (await 開く(G, new Uint8Array(o.bytes || o)))[0]; 打つ(G, s, 'C1', 'NAME'); 見る(数(G, s) === 1, '頭の 付いた 名前空間');
    /* 窓の 数と どこ・0か所の 保存＝元の バイト */
    const h = G.H.入らない物を数える([s.name], [s], {}, 'xlsx', G.BO.changedCells).中身.find((x) => /^表の 見出し/.test(x.何));
    見る(h && h.数 === 1 && h.どこ === s.name + '!C1', '窓の 行 ' + JSON.stringify(h));
    const b = await 本(), s2 = await 開く(G, b); 打つ(G, s2[0], 'C1', 'NAME');
    const r = await G.BO.saveOpened(s2);
    見る(Buffer.compare(Buffer.from(r.bytes), Buffer.from(b)) === 0, '書けない 物だけ＝元の バイト');
    const 言 = G.BO.変えない時の言葉(r); 見る(言.表 === 1 && 言.種 === 'warn' && /1か所は 表の 見出し/.test(言.文), '変えない 時の 言葉 ' + 言.文);
    /* 式の まま の 集計は <v> だけ＝数えない（custom でも） */
    const s3 = (await 開く(G, await 本([関数('custom')])))[0]; s3.data['4,1'] = Object.assign({}, s3.data['4,1'], { d: '99' }); 見る(数(G, s3) === 0, 'ファイルの 式の まま');
  },
  async T4(壊す) {
    const 紙 = JSON.parse(fs.readFileSync(指紋の紙, 'utf8')), 今 = await 全部の指紋(組む(壊す));
    見る(Object.keys(紙).length === Object.keys(今).length && Object.keys(紙).length >= 40, '指紋の 数 ' + Object.keys(紙).length + '/' + Object.keys(今).length);
    const 違う = Object.keys(紙).filter((k) => 紙[k] !== 今[k]);
    見る(!違う.length, '94a945a5 と 違う: ' + 違う.slice(0, 5).join('／'));
  },
  async T7(壊す) {
    const G = 組む(壊す);
    for (const [名, f, 印] of 断る物) {
      if (印 === '1列') {
        const z = ZipSurgeon.read(元本); let t = await z.text(T);
        t = t.replace('ref="A1:C5"', 'ref="A1:A5"').replace('ref="A1:C4"', 'ref="A1:A4"').replace('count="3"', 'count="1"').replace(/<tableColumn id="[23]"[^>]*>/g, '');
        z.replaceText(T, t); const o = await z.build(), s = await 開く(G, new Uint8Array(o.bytes || o));
        f(画面(G, s, 壊す), s[0], G); 見る(/A1:A5/.test(await 断られるか(G, s)), 名 + '：断らない'); continue;
      }
      const s = await 開く(G, await 動かす本(印)), g = 画面(G, s, 壊す);
      f(g, s[0], G);
      const 文 = await 断られるか(G, s);
      見る(文.startsWith('表（' + s[0].name + '!A1:C5）の 行か 列が ずれて います'), 名 + '：断らない「' + 文 + '」');
      g.戻す(); 見る(await 断られるか(G, s) === '', 名 + '：戻しても 断る');
    }
    /* 板の 名は 逃がす（帯は HTML） */
    const s = await 開く(G, await 本()); G.BO.current().sheetNames[0] = '<b>&'; G.BO.current().c0i守り['<b>&'] = G.BO.current().c0i守り[s[0].name]; s[0].name = '<b>&';
    画面(G, s, 壊す).行を入れる('E1:E1'); 見る(G.BO.ずれた表の断り(s).includes('表（&lt;b&gt;&amp;!A1:C5）'), '板の 名を 逃がす');
  },
  /* 守りが 出来る 前に 動かした＝追えない＝断る。後から 動かしても 0 の まま */
  async T7b(壊す) {
    const G = 組む(壊す), s = await 開く(G, await 本(), 'h.xlsx', false);
    G.BO.current().c0i守り = null;
    const 約 = G.BO.current().c0i守りの約束, g = 画面(G, s, 壊す);
    g.行を入れる('E1:E1'); await 約; if (!G.BO.current().c0i守り) throw new Error('守りが 出来て いない');
    見る(s[0].見出しの印 === 0, '印 ' + JSON.stringify(s[0].見出しの印));
    見る(await 断られるか(G, s) !== '', '守りの 前に 動かした 物を 通した');
    g.行を入れる('E9:E9'); 見る(await 断られるか(G, s) !== '', '後から 表の 下を 動かすと 0 が「動いて いない」に 化けた');
    g.戻す(); g.戻す(); 見る(await 断られるか(G, s) === '', '戻しても 断る');
  },
  async T8(壊す) {
    const G = 組む(壊す);
    for (const [名, f, 印] of 通す物) {
      const s = await 開く(G, await 動かす本(印)), g = 画面(G, s, 壊す);
      f(g, s[0], G);
      見る(await 断られるか(G, s) === '', 名 + '：断った ' + G.BO.ずれた表の断り(s));
    }
    /* 別の 本・ゼロから・足した 板 */
    const b = await 本(), s = await 開く(G, b); s.push({ name: '新しい板', data: { '0,0': { v: '1', f: '1' } }, rowH: {}, colW: {} });
    const g = 画面(G, s, 壊す); g.env.activeSheet = 1; g.行を入れる('A1:A1'); 見る(!('見出しの印' in s[1]) && await 断られるか(G, s) === '', '足した 板');
    G.BO.reset(); const 裸 = [{ name: 'x', data: {}, rowH: {}, colW: {} }]; 画面(G, 裸, 壊す).行を入れる('A1:A1'); 見る(!('見出しの印' in 裸[0]), '開いた 本で ない');
  },
  /* ★マスを 動かす 所は 9つ・全部 印を 動かす★＝増えたら 赤 */
  async T9(壊す) {
    const 源 = 読む('book.html', 壊す), 塊 = {}; let 名 = '';
    for (const l of 源.split('\n')) { const m = l.match(/^(?:async )?function ([^\s(]+)\(/); if (m) 名 = m[1]; 塊[名] = (塊[名] || '') + l + '\n'; }
    const 呼ぶ = Object.keys(塊).filter((n) => n !== '_表の印を動かす' && /(?:^|[^A-Za-z_])_表の印を動かす\(/.test(塊[n])).sort();
    見る(呼ぶ.join() === ['_moveValidations', 'sortRange', 'セルを削除', 'セルを挿入', 'フォームで消す', '並べ替えを決める'].sort().join(), '印を 動かす 所 ' + 呼ぶ.join());
    const 動 = Object.keys(塊).filter((n) => /_moveValidations\(/.test(塊[n].replace(/^function[^\n]*/, ''))).sort();
    見る(動.join() === ['ctxDeleteCol', 'ctxDeleteRow', 'ctxInsertCol', 'ctxInsertRow'].join(), '行・列の 所 ' + 動.join());
    /* 板の data を マスごと 置き換える・別の 鍵へ 移す 所（挿入・削除・並べ替え）。setCell だけは 1マスに 打つ 所＝動かさない（同じ 書き方なので 名で 載せる・絞ると s.data[key] = next の 新しい 所を 見落とす） */
    const 移す = Object.keys(塊).filter((n) => /\bs\.data\s*=\s*nd\b|s\.data\[[^\]]+\] = 元2?;|\bdata\[k\] = 新\[|data\[key\] = next;/.test(塊[n])).sort();
    見る(移す.join() === ['ctxDeleteCol', 'ctxDeleteRow', 'ctxInsertCol', 'ctxInsertRow', 'setCell', 'sortRange', 'セルを削除', 'セルを挿入', '並べ替えを決める'].sort().join(), '生の マスを 動かす 所 ' + 移す.join());
  },
  async T10(壊す) {
    const G = 組む(壊す), 行 = (s) => G.BO.表不明の窓の行(s);
    let s = await 開く(G, await 不明の本()); 見る(行(s) === '', '触って いない 本で 言った');
    let g = 画面(G, s, 壊す); g.行を入れる('E1:E1');
    見る(行(s).startsWith('板' + s[0].name + ' の 表を 読めません。') && /挿入・削除・並べ替え/.test(行(s)), '動かした ' + 行(s));
    見る(await 断られるか(G, s) === '', '読めない 表は 断らない');
    g.戻す(); 見る(行(s) === '', '戻した 後も 言った');
    /* T10b 値は 変わらず 動かした 印だけ でも 言う */
    s = await 開く(G, await 不明の本()); 画面(G, s, 壊す).行を入れる('E60:E60'); 見る(!Object.keys(G.BO.changedCells(s[0])).length && 行(s) !== '', 'T10b 動かした だけ');
    /* 直した だけ */
    s = await 開く(G, await 不明の本()); 打つ(G, s[0], 'E1', 5); 見る(行(s) !== '', '直した だけ');
    const r = await G.BO.saveOpened(s), 文 = G.BO.保存の言葉(r, 1); 見る(/の 表を 読めません/.test(文.文) && 文.種 === 'warn', '保存の 後 ' + 文.文);
    /* 読める 表と 読めない 表が 同じ 板 */
    s = await 開く(G, await 半分の本()); 打つ(G, s[0], 'C1', 'zz'); 見る(数(G, s[0]) === 1, '半分：読める 表の 見出し');
    s = await 開く(G, await 半分の本()); 画面(G, s, 壊す).行を入れる('E1:E1'); 見る(await 断られるか(G, s) !== '' && 行(s) !== '', '半分：ずれ');
    /* 行の 数が 2 */
    s = await 開く(G, await 本([[T, 'totalsRowCount="1"', 'totalsRowCount="2"']])); 打つ(G, s[0], 'E1', 5); 見る(行(s) !== '' && await 断られるか(G, s) === '', '集計が 2行');
    /* 古い xlsx-edit.js（表たち が 無い） */
    s = await 開く(G, await 本()); const 守 = G.BO.current().c0i守り[s[0].name]; delete 守.表たち; 見る(行(s) === '', '古い 部品・触って いない'); 打つ(G, s[0], 'E1', 5); 見る(行(s) !== '', '古い 部品・直した');
    /* 表の 無い 本 */
    s = await 開く(G, new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures/c0i/t3.xlsx')))); 画面(G, s, 壊す).行を入れる('A1:A1'); 見る(行(s) === '' && !('見出しの印' in s[0]) && await 断られるか(G, s) === '', '表の 無い 板');
    /* .xlsb＝何も 言わない・何も 付けない */
    const xb = (function 探す(d) { for (const n of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, n.name); if (n.isDirectory()) { const q = 探す(p); if (q) return q; } else if (/\.xlsb$/.test(n.name)) return p; } return ''; })(path.join(ROOT, 'tests/fixtures'));
    if (xb) { s = await 開く(G, new Uint8Array(fs.readFileSync(xb)), 'a.xlsb'); 画面(G, s, 壊す).行を入れる('A1:A1'); 見る(行(s) === '' && !('見出しの印' in s[0]) && 数(G, s[0]) === 0 && G.BO.ずれた表の断り(s) === '', '.xlsb'); }
  },
  async T11(壊す) {
    const G = 組む(壊す), s = await 開く(G, await 本()), g = 画面(G, s, 壊す), 本物 = G.BO.見出しの印を動かす;
    G.BO.見出しの印を動かす = () => { throw new Error('x'); };
    g.行を入れる('E1:E1'); G.BO.見出しの印を動かす = 本物;
    見る(s[0].data['1,0'] && s[0].data['1,0'].v === 'name' && s[0].見出しの印 === 0, '動かす 操作が 終わって いない');
    見る(await 断られるか(G, s) !== '', '断らない'); g.戻す(); 見る(await 断られるか(G, s) === '', '戻しても 断る');
    G.BO.見出しの印を動かす(s[0], () => { throw new Error('y'); }); 見る(s[0].見出しの印 === 0, '中で 投げた');
  },
};

/* ★1か所ずつ 壊すと どれも 赤★ [名, [探す, 替える, ファイル], 赤に なる 試験] */
const BOF = 'js/book-open.js', XEF = 'lib/xlsx-edit.js', HF = 'lib/hairanai.js', BH = 'book.html';
const 壊し方 = [
  ['門を 見ない', ['if (!表に書けないか(sh, k, 値)) out[k] = 値;', 'if (true) out[k] = 値;', BOF], 'T1'],
  ['書けない 物を 数えない', ['(集め.書けない表 = 集め.書けない表 || []).push(k);', '集め.書けない表 = [];', BOF], 'T1'],
  ['見出しの 大小を 分ける', ['箱.字.toLowerCase() === 列.名.toLowerCase()', '箱.字 === 列.名', XEF], 'T1'],
  ['数の 見出しを 通す', ["return !(箱.種 === '字' && 箱.字.toLower", "return !(箱.種 !== '消す' && 箱.字.toLower", XEF], 'T1'],
  ['日付の 候補を 字と 見る', ["(sp.t === 's' && !sp.数なら ? '字'", "(sp.t === 's' ? '字'", BOF], 'T1'],
  ['custom を 通す', ["stdDev: 1, 'var': 1 }", "stdDev: 1, custom: 1, 'var': 1 }", XEF], 'T1'],
  ['none を 関数と 見る', ["if (列.関数 && 列.関数 !== 'none')", 'if (列.関数)', XEF], 'T1'],
  ['札を 見ない', ['(列.札 === null || 箱.字 === 列.札)', 'true', XEF], 'T1'],
  ['_xHHHH_ を 戻さない', ['return String.fromCharCode(parseInt(h, 16)); });', 'return a; });', XEF], 'T3'],
  ['列の 数を 見ない', ['if (列.length !== e0.c - s0.c + 1 || ', 'if (', XEF], 'T3'],
  ['式の まま を 見ない', ['if (箱.式のまま) return false;', '', XEF], 'T3'],
  ['窓で 言わない', ["if (表数) 中身.push(", "if (false) 中身.push(", HF], 'T3'],
  ['行・列で 印を 動かさない', ['  _表の印を動かす(s, function(r, c){\n    var n = _番号を写す(', '  (function(){})(s, function(r, c){\n    var n = _番号を写す(', BH], 'T7'],
  ['sortRange で 動かさない', ['  _表の印を動かす(s, _並べ替えの写し(順, 先頭, rng));\n', '', BH], 'T7'],
  ['窓の 並べ替えで 動かさない', ['  _表の印を動かす(sheets[activeSheet], _並べ替えの写し(順, 先頭, rng));\n', '', BH], 'T7'],
  ['マスの 挿入の 向きを 逆に', ['    if (下へ) return (c >= selC1', '    if (!下へ) return (c >= selC1', BH], 'T7'],
  ['フォームで 印を 動かさない', ['return r === f.今の行 ? null : [r - 1, c];', 'return [r, c];', BH], 'T7'],
  ['保存で 断らない', ['if (ずれ) return Promise.reject(new Error(ずれ));', '', BOF], 'T7'],
  ['0 を 動いて いないと 見る', ["if ('見出しの印' in sh && !sh.見出しの印) return;", 'if (!sh.見出しの印) delete sh.見出しの印;', BOF], 'T7b'],
  ['守りの 前の 動きを 忘れる', ['if (守.無い) { sh.見出しの印 = 0; return; }', 'if (守.無い) return;', BOF], 'T7b'],
  ['動いたら いつも 断る', ['番.some(function (k) { return 印[k] !== k; })', 'true', BOF], 'T8'],
  ['不明の 旗を 行の 後に 立てる', ["      if (守.表不明) sh.不明で動いた = 1;   /* ★下の「行が 無い」より 先★ */\n      var 番 = 表の印の番地(守);\n      if (!番.length) return;", "      var 番 = 表の印の番地(守);\n      if (!番.length) return;\n      if (守.表不明) sh.不明で動いた = 1;", BOF], 'T10'],
  ['読めない 表を 言わない', ["if (r && r.表不明の文) 句.push(", "if (false) 句.push(", BOF], 'T10'],
  ['転んだ 時に 印を 0 に しない', ['catch (e) { s.見出しの印 = 0; }', 'catch (e) { }', BH], 'T11'],
];

const 引 = process.argv;
if (引.includes('--stamp')) {
  fs.mkdirSync(path.dirname(指紋の紙), { recursive: true });
  const o = await 全部の指紋(組む([], 前の頭)); fs.writeFileSync(指紋の紙, JSON.stringify(o, null, 1) + '\n'); console.log('指紋 ' + Object.keys(o).length);
} else if (引.includes('--self-test')) {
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
  for (const t of Object.keys(試験)) { try { await 試験[t]([]); console.log('✓ ' + t); } catch (e) { 赤++; console.log('✗ ' + t + ' ' + (e.stack || e).split('\n').slice(0, 3).join(' | ')); } }
  console.log(赤 ? '✗ 赤 ' + 赤 : '✓ 全部 緑（T1 ' + T1表.length + '・T7 ' + 断る物.length + '・T8 ' + 通す物.length + '）'); process.exit(赤 ? 1 : 0);
}
