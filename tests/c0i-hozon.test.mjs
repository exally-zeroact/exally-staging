/* c0i-hozon.test.mjs — ★開いた .xlsx の 式の 無かった マスに 打った 式を <f> で 書く★（2026-12-22 c0i v12 紙 C T2）
 *
 * 紙＝memory/sadame_exally_c0i_a/b/c/d_v12_2026-12-22.md。本物の js/book-open.js・lib/xlsx-edit.js・lib/c0i-mon.js・lib/hairanai.js を 通す。
 * ★書かない 時は 今日（6196278d）と 部品の 中身が 1バイトも 違わない★＝tests/fixtures/c0i/hozon-6196278d.json の 指紋と 比べる。
 *   指紋は ★git の 6196278d の 部品で 同じ 手を 打って 作る★（node tests/c0i-hozon.test.mjs --stamp）＝今の 出力から 作らない。
 *
 * 使い方: node tests/c0i-hozon.test.mjs [--self-test] [--stamp] [--com <置き場>]
 *   --com＝T1b の 本を 書き出す → tests/fixtures/c0i/run-com-ab.ps1 <置き場> で 実Excel が 測り com-ab.jsonl に 残す
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const DiffPreview = require(path.join(ROOT, 'lib/diff-preview.js'));
const HFns = require(path.join(ROOT, 'hyperformula.full.min.js'));
const HF = HFns.HyperFormula || HFns;
const 今日の頭 = '6196278d';
const 指紋の紙 = path.join(ROOT, 'tests/fixtures/c0i/hozon-6196278d.json');

function 読む(file, 壊す, 古い) {
  let s = 古い ? execFileSync('git', ['show', 今日の頭 + ':' + file], { cwd: ROOT, encoding: 'utf8', maxBuffer: 64 << 20 }) : fs.readFileSync(path.join(ROOT, file), 'utf8');
  for (const b of (壊す || [])) {
    if ((b[2] || 'lib/xlsx-edit.js') !== file) continue;
    const n = s.split(b[0]).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + b[0]);
    s = s.replace(b[0], b[1]);
  }
  return s;
}
function 載せる(file, 壊す, 古い) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 読む(file, 壊す, 古い))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : p.startsWith('./') ? 載せる('lib/' + p.slice(2), 壊す, 古い) : require(p), {});
  return m.exports;
}
/* opts: 壊す（[[探す, 替える, ファイル]]）・古い（6196278d の 部品）・門なし・HFなし */
function 組む(opts = {}) {
  const 古い = !!opts.古い, 壊す = opts.壊す || [];
  const XE = 載せる('lib/xlsx-edit.js', 壊す, 古い);
  const box = { XLSX, ZipSurgeon, XlsxEdit: XE, AyamariTeisuu: 載せる('lib/ayamari-teisuu.js', 壊す, 古い) };
  if (!古い && !opts.門なし) box.C0iMon = 載せる('lib/c0i-mon.js', 壊す);
  if (!opts.HFなし) {
    const hf = HF.buildEmpty({ licenseKey: 'gpl-v3' });
    for (const nm of ['明細', 'まとめ', '新', 'Sheet1']) hf.addSheet(nm);
    box.hf = hf;
  }
  new Function('self', 'window', 読む('js/book-open.js', 壊す, 古い) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  const H = 載せる('lib/hairanai.js', 壊す, 古い);
  return { XE, BO: box.__BookOpen, H, box };
}

/* ── 本 ── */
const FIXX = new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures/book-open-sample.xlsx')));
/* 守りの 本：F2:F3 配列・H2 cm・I2:I3 共有・J2:J3 データテーブル・K2 表の 式（明細 シート） */
async function 守りの本() {
  const z = ZipSurgeon.read(FIXX);
  const part = 'xl/worksheets/sheet1.xml';
  let t = await z.text(part);
  t = t.replace('<dimension ref="A1:E7"/>', '<dimension ref="A1:K7"/>');
  t = t.replace(/(<row r="2" )spans="1:5"([^>]*>[\s\S]*?)<\/row>/, (a, h, b) => h + 'spans="1:11"' + b +
    '<c r="F2"><f t="array" ref="F2:F3">B2:B3*2</f><v>2</v></c><c r="H2" cm="1"><v>5</v></c>' +
    '<c r="I2"><f t="shared" ref="I2:I3" si="0">B2+1</f><v>2</v></c>' +
    '<c r="J2"><f t="dataTable" ref="J2:J3" dt2D="0" dtr="0" r1="B2"/><v>1</v></c><c r="K2"><f>SUM(T1[a])</f><v>0</v></c></row>');
  t = t.replace(/(<row r="3" )spans="1:5"([^>]*>[\s\S]*?)<\/row>/, (a, h, b) => h + 'spans="1:11"' + b +
    '<c r="F3"><v>4</v></c><c r="I3"><f t="shared" si="0"/><v>3</v></c><c r="J3"><v>1</v></c></row>');
  z.replaceText(part, t);
  const b = await z.build();
  return new Uint8Array(b.bytes || b);
}
const 偽 = (b) => ({ name: 's.xlsx', arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
/* book.html の _打つ と 同じ 形（tests/xlsx-masu-tasu.test.mjs と 同じ） */
function 打つ(BO, sh, key, v, d) {
  const 前 = sh.data[key];
  sh.data[key] = Object.assign({}, 前 || {}, { v: String(v), f: String(v), d: d === undefined ? String(v) : d });
  if (sh.data[key] !== 前) BO.打った(sh, key);
}
function 帯の5(G, sheets) {
  const r = G.H.入らない物を数える(sheets.map((s) => s.name), sheets, {}, 'xlsx', G.BO.changedCells);
  const 行 = r.中身.find((m) => /式（答えの 値で 入ります/.test(m.何));
  return 行 ? 行.数 : 0;
}
/* 開いて 手を 打って 保存（手 は 何度でも 保存できる 様に 保存の 関数を 渡す） */
async function 開いて(G, 手, 本 = FIXX, 前 = {}) {
  const BO = G.BO; BO.reset();
  const r = await BO.openFile(偽(本));
  if (BO.c0i守りを待つ) await BO.c0i守りを待つ();
  if (前.守り表を消す) BO.current().c0i守り = null;
  const 保存 = async () => { const res = await BO.saveOpened(r.sheets); return { out: new Uint8Array(res.bytes || res), res }; };
  return await 手(BO, r.sheets, 保存);
}
async function 板(out, part = 'xl/worksheets/sheet1.xml') { return ZipSurgeon.read(out).text(part); }
const マス = (t, a) => (t.match(new RegExp('<c r="' + a + '"[^>]*?(?:/>|>[\\s\\S]*?</c>)')) || [''])[0];
/* 指紋＝zip の 部品の 名と 展開した 中身（並びも 込み）。圧縮の バイトは 見ない（SHEETNAME：触らない 板は 元の 圧縮の まま 残す） */
async function 指紋(b) {
  const z = ZipSurgeon.read(b), h = crypto.createHash('sha256');
  for (const n of z.names()) { h.update(n + '\0'); h.update(await z.bytes(n)); h.update('\0'); }
  return h.digest('hex').slice(0, 16);
}

/* ── 今日（6196278d）と 比べる 手（名 → 手）。--stamp で 古い 部品に 同じ 手を 打って 指紋を 取る ── */
const 今日の手 = {
  '1 ファイルの 式 D2 を 直す': [FIXX, (BO, s) => 打つ(BO, s[0], '1,3', '=B2+C2', '1001')],
  '2 答えが 空': [FIXX, (BO, s) => 打つ(BO, s[0], '1,6', '=IF(B2,"",1)', '')],
  '3 答えが 誤り': [FIXX, (BO, s) => 打つ(BO, s[0], '1,6', '=1/0', '#DIV/0!')],
  '4 新しい 式（書かない 時）': [FIXX, (BO, s) => 打つ(BO, s[0], '1,6', '=B2*2', '2')],
  '5 共有の 子 I3 を 直す': ['守り', (BO, s) => 打つ(BO, s[0], '2,8', '=B3+5', '7')],
  '6 表の 式 K2 を 直す': ['守り', (BO, s) => 打つ(BO, s[0], '1,10', '=B2+1', '2')],
};
async function 今日の手を打つ(G, 名, 前) {
  const [本0, 手] = 今日の手[名];
  const 本 = 本0 === '守り' ? await 守りの本() : 本0;
  return 開いて(G, async (BO, s, 保存) => { 手(BO, s); return (await 保存()).out; }, 本, 前);
}
function 指紋を読む() {
  try { return JSON.parse(fs.readFileSync(指紋の紙, 'utf8')); } catch (e) { return null; }
}
async function 今日と同じか(G, 名, 前) {
  const 紙 = 指紋を読む();
  if (!紙 || !紙[名]) return '指紋が 無い（--stamp）' + 名;
  const out = await 今日の手を打つ(G, 名, 前);
  const 今 = await 指紋(out);
  return 今 === 紙[名] ? '' : '今日と 違う ' + 名 + ' ' + 今 + '≠' + 紙[名];
}

const 試験 = [
  ['T2a 空の マスに 打った 式 → <f> と 数の <v>・帯 ①の5 は 0・知らせの 数 1', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,6', '=b2*2', '2');
    const 帯 = 帯の5(G, s);
    const { out, res } = await 保存();
    const c = マス(await 板(out), 'G2');
    if (!/^<c r="G2"><f>B2\*2<\/f><v>2<\/v><\/c>$/.test(c)) return 'G2 ' + c;
    if (帯 !== 0) return '①の5 ' + 帯;
    if (res.式を書いた数 !== 1) return '式を書いた数 ' + res.式を書いた数;
    return '';
  })],
  ['T2b 値の マス C2 に 打った 式 → <f>・s は 残る', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,2', '=B2*2000', '2000');   /* 答えが ファイルの 値と 同じだと 変わった マスに 入らない（A§5 a） */
    const c = マス(await 板((await 保存()).out), 'C2');
    return /^<c r="C2" s="2"><f>B2\*2000<\/f><v>2000<\/v><\/c>$/.test(c) ? '' : 'C2 ' + c;
  })],
  ['T2c =1+1（答えが 字 "2"）→ <v>2</v> 数', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,6', '=1+1', '2');
    const c = マス(await 板((await 保存()).out), 'G2');
    return c === '<c r="G2"><f>1+1</f><v>2</v></c>' ? '' : 'G2 ' + c;
  })],
  ['T2d =A2&"x" → t="str"', async (G) => 開いて(G, async (BO, s, 保存) => {
    const a2 = String(s[0].data['1,0'].v);
    打つ(BO, s[0], '1,6', '=A2&"x"', a2 + 'x');
    const c = マス(await 板((await 保存()).out), 'G2');
    return c === '<c r="G2" t="str"><f>A2&amp;&quot;x&quot;</f><v>' + a2 + 'x</v></c>' ? '' : 'G2 ' + c;
  })],
  ['T2e 字の _x0041_ は escF で _x005F_ を 頭に（esc は 触らない）', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,6', '=CONCATENATE("_x0041_<",B2)', '_x0041_<1');
    const c = マス(await 板((await 保存()).out), 'G2');
    return c === '<c r="G2" t="str"><f>CONCATENATE(&quot;_x005F_x0041_&lt;&quot;,B2)</f><v>_x005F_x0041_&lt;1</v></c>' ? '' : 'G2 ' + c;
  })],
  ['T2f 書き出す→計算し直す→同じ マスを 直す→書き出す＝2回とも <f>（t7-2）', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,6', '=B2*2', '2');
    const a = マス(await 板((await 保存()).out), 'G2');
    if (a !== '<c r="G2"><f>B2*2</f><v>2</v></c>') return '1回目 ' + a;
    /* 計算し直して 控えを 取り直す（book.html:22836 と 同じ＝打った マスも 式の控え に 入る） */
    BO.rebaseSheet(s[0]);
    if (!BO.current().式の控え['明細|1,6']) return '取り直しで 式の控え に 入らない（試験の 前提）';
    打つ(BO, s[0], '1,6', '=B2*3', '3');
    const c = マス(await 板((await 保存()).out), 'G2');
    return c === '<c r="G2"><f>B2*3</f><v>3</v></c>' ? '' : '2回目 ' + c;
  })],
  ['T2g 足した 板の 式 → <f>', async (G) => 開いて(G, async (BO, s, 保存) => {
    const 新 = { name: '新', data: { '0,0': { v: '=1+2', f: '=1+2', d: '3' }, '0,1': { v: '=A1&"円"', f: '=A1&"円"', d: '3円' } } };
    s.push(新);
    const { out, res } = await 保存();
    const z = ZipSurgeon.read(out);
    const 部品 = z.names().filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).sort().pop();
    const t = await z.text(部品);
    if (マス(t, 'A1') !== '<c r="A1"><f>1+2</f><v>3</v></c>') return 'A1 ' + マス(t, 'A1');
    if (マス(t, 'B1') !== '<c r="B1" t="str"><f>A1&amp;&quot;円&quot;</f><v>3円</v></c>') return 'B1 ' + マス(t, 'B1');
    return res.式を書いた数 === 2 ? '' : '式を書いた数 ' + res.式を書いた数;
  })],
  ['T2h 配列の 子・cm・データテーブルの 子 → <f> 無し・印は 偽・帯 ①の5 は cm と データテーブルの 子 2（配列の 子は 開いた 時に 溢れ先の 印＝c0g の 今日の 数え方の まま）', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '2,5', '=B3*5', '10');   /* F3 配列の 子 */
    打つ(BO, s[0], '1,7', '=B2*10', '10');  /* H2 cm（答えは ファイルの 5 と 違う 値） */
    打つ(BO, s[0], '2,9', '=B3*7', '14');   /* J3 データテーブルの 子 */
    const 帯 = 帯の5(G, s);
    const out = (await 保存()).out;
    if (帯 !== 2) return '①の5 ' + 帯;
    for (const k of ['2,5', '1,7', '2,9']) if (G.BO.changedCells.c0iで書くか(s[0], k)) return '印が 真 ' + k;
    if (/<f>B3\*5|<f>B2\*10|<f>B3\*7/.test(await 板(out))) return '<f> を 書いた';
    return '';
  }, await 守りの本())],
  ['T2i 書き手の 守り（印を 通った 後でも cm・配列の 中・<f> の 在る マスには 書かない・c0i守り に 数える）', async (G) => {
    const XE = G.XE;
    const book = await XE.open(await 守りの本());
    await XE.setValues(book, '明細', {
      H2: { v: 5, t: 'n', 答え: true, 式: 'B2*5' }, F3: { v: 10, t: 'n', 答え: true, 式: 'B3*5' }, D2: { v: 1, t: 'n', 答え: true, 式: 'B2' },
    });
    const o = await XE.save(book);
    const t = await 板(new Uint8Array(o.bytes || o));
    if (/<f>B2\*5|<f>B3\*5|<f>B2</.test(t)) return '<f> を 書いた';
    const n = (book.c0i守り || []).length;
    return n === 3 ? '' : 'c0i守り ' + n;
  }],
  ['T2j 書かない 時は 今日（6196278d）と 1バイトも 同じ：ファイルの 式を 直す・（門が 無い 時の）答えが 空・誤り', async (G, 作り直す) => {
    const r1 = await 今日と同じか(G, '1 ファイルの 式 D2 を 直す'); if (r1) return r1;
    /* c0i-2 から 空・誤りの 式は <f> で 書く（T1a）＝今日と 同じなのは 書けない 時だけ */
    for (const 名 of ['2 答えが 空', '3 答えが 誤り']) { const r = await 今日と同じか(作り直す({ 門なし: true }), 名); if (r) return r; }
    return '';
  }],
  ['T2k 共有の 子・表の 式を 直す → 今日と 同じ（<f> は 元の まま）', async (G) => {
    for (const 名 of ['5 共有の 子 I3 を 直す', '6 表の 式 K2 を 直す']) { const r = await 今日と同じか(G, 名); if (r) return r; }
    return '';
  }],
  ['T2l 門が 無い・HF が 無い・守り表が 出来ていない・古い 書き手（旗 無し）→ 今日と 同じ・帯 ①の5 が 数える', async (G, 作り直す) => {
    for (const [訳, o, 前] of [['門なし', { 門なし: true }], ['HFなし', { HFなし: true }], ['守り表なし', {}, { 守り表を消す: true }],
      ['旗なし', { 壊す: [['c0i: 2 };', 'c0i: 0 };']] }]]) {
      const G2 = 作り直す(o);
      const r = await 今日と同じか(G2, '4 新しい 式（書かない 時）', 前);
      if (r) return 訳 + ' ' + r;
      const 帯 = await 開いて(G2, async (BO, s) => { 打つ(BO, s[0], '1,6', '=B2*2', '2'); return 帯の5(G2, s); }, FIXX, 前);
      if (帯 !== 1) return 訳 + ' ①の5 ' + 帯;
    }
    return '';
  }],
  ['T2m 門を 通らない 式（XLOOKUP・SUM(A1:A3*B1:B3)）→ <f> 無し・帯 ①の5 が 2', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,6', '=XLOOKUP(1,B2:B6,C2:C6)', '1000');
    打つ(BO, s[0], '2,6', '=SUM(B2:B3*C2:C3)', '5000');
    const 帯 = 帯の5(G, s);
    const t = await 板((await 保存()).out);
    if (/<f>XLOOKUP|<f>SUM\(B2/.test(t)) return '<f> を 書いた';
    return 帯 === 2 ? '' : '①の5 ' + 帯;
  })],
];

/* ══ ★★c0i-2 (a)(b)：答えが 空・元と 同じ・誤りの 新しい 式★★（2026-12-22・紙 sadame_exally_c0i2_ab_v4 T1〜T7）══
     書ける（F）＝<f> で 書く／書けない（N）＝ファイルに 触らず 数えて 言う */
const 表の本 = new Uint8Array(fs.readFileSync(path.join(ROOT, 'tests/fixtures/c0i/hyou.xlsx')));   /* 実Excel が 作った（mk-hyou.ps1） */
/* [名, 本, 鍵, 番地, 式, 答え, 書かれる <c>（手で 書いた）, Excel の 式, Excel の 見え（計算し直した 後）, 箱に 足す 印] */
const F = [
  ['kara', FIXX, '1,6', 'G2', '=IF(B2,"",1)', '', '<c r="G2" t="str"><f>IF(B2,&quot;&quot;,1)</f><v></v></c>', '=IF(B2,"",1)', ''],
  ['kara-ue', FIXX, '1,2', 'C2', '=IF(B2,"",1)', '', '<c r="C2" s="2" t="str"><f>IF(B2,&quot;&quot;,1)</f><v></v></c>', '=IF(B2,"",1)', ''],
  ['onaji', FIXX, '1,2', 'C2', '=B2*1000', '1000', '<c r="C2" s="2"><f>B2*1000</f><v>1000</v></c>', '=B2*1000', '1000'],
  ['div0', FIXX, '1,6', 'G2', '=1/0', '#DIV/0!', '<c r="G2" t="e"><f>1/0</f><v>#DIV/0!</v></c>', '=1/0', '#DIV/0!'],
  ['div0-ue', FIXX, '1,2', 'C2', '=B2/0', '#DIV/0!', '<c r="C2" s="2" t="e"><f>B2/0</f><v>#DIV/0!</v></c>', '=B2/0', '#DIV/0!'],
  ['value', FIXX, '1,6', 'G2', '=A2*1', '#VALUE!', '<c r="G2" t="e"><f>A2*1</f><v>#VALUE!</v></c>', '=A2*1', '#VALUE!'],
  ['ref', FIXX, '1,6', 'G2', '=VLOOKUP(1,B2:C3,5,FALSE)', '#REF!', '<c r="G2" t="e"><f>VLOOKUP(1,B2:C3,5,FALSE)</f><v>#REF!</v></c>', '=VLOOKUP(1,B2:C3,5,FALSE)', '#REF!'],
  ['num', FIXX, '1,6', 'G2', '=(-1)^0.5', '#NUM!', '<c r="G2" t="e"><f>(-1)^0.5</f><v>#NUM!</v></c>', '=(-1)^0.5', '#NUM!'],
  ['na', FIXX, '1,6', 'G2', '=MATCH(99,B2:B6,0)', '#N/A', '<c r="G2" t="e"><f>MATCH(99,B2:B6,0)</f><v>#N/A</v></c>', '=MATCH(99,B2:B6,0)', '#N/A'],
  ['name', FIXX, '1,6', 'G2', '=B2*2', '#NAME?', '<c r="G2" t="e"><f>B2*2</f><v>#NAME?</v></c>', '=B2*2', '2'],
  ['null', FIXX, '1,6', 'G2', '=B2*2', '#NULL!', '<c r="G2" t="e"><f>B2*2</f><v>#NULL!</v></c>', '=B2*2', '2'],
  ['mugen', FIXX, '1,6', 'G2', '=B2*2', 'Infinity', '<c r="G2" t="e"><f>B2*2</f><v>#NUM!</v></c>', '=B2*2', '2'],
  ['ji-na', FIXX, '1,6', 'G2', '="#N/A"', '#N/A', '<c r="G2" t="str"><f>&quot;#N/A&quot;</f><v>#N/A</v></c>', '="#N/A"', '#N/A', { d字: true }],
  ['hyou-naka', 表の本, '2,1', 'B3', '=IF(E1,"",1)', '', '<c r="B3" t="str"><f>IF(E1,&quot;&quot;,1)</f><v></v></c>', '=IF(E1,"",1)', ''],
  ['hyou-naka-e', 表の本, '2,1', 'B3', '=E1/0', '#DIV/0!', '<c r="B3" t="e"><f>E1/0</f><v>#DIV/0!</v></c>', '=E1/0', '#DIV/0!'],
];
function Fを打つ(BO, s, 行) { 打つ(BO, s[0], 行[2], 行[4], 行[5]); if (行[9]) Object.assign(s[0].data[行[2]], 行[9]); }
async function 換えた本(手, part = 'xl/worksheets/sheet1.xml', 元 = FIXX) {
  const z = ZipSurgeon.read(元), t = await z.text(part), u = 手(t);
  if (u === t) throw new Error('本を 換えられない（試験の 前提）');
  z.replaceText(part, u);
  const b = await z.build();
  return new Uint8Array(b.bytes || b);
}
const 同じ字 = (a, b) => a.length === b.length && Buffer.compare(Buffer.from(a), Buffer.from(b)) === 0;
const 帯の行 = (G, s, re) => G.H.入らない物を数える(s.map((x) => x.name), s, {}, 'xlsx', G.BO.changedCells).中身.find((m) => re.test(m.何));
const 窓の数 = (G, s) => DiffPreview.build({ sheets: s, changedCells: G.BO.changedCells, base: G.BO.current().base || {}, edited: {} }).total;
const Nの帯 = /^式（書けません・ファイルは 前の 値か 空きの まま）$/;
/* N＝書けない。隣 C2 に 2000 を 打つ/打たない の 2通り */
async function Nを見る(G, 名, 本, 鍵, 番地, 式, 答え, o = {}) {
  let e = await 開いて(G, async (BO, s, 保存) => {
    if (o.貼る) s[0].data[鍵] = { v: 式, f: 式, d: 答え }; else 打つ(BO, s[0], 鍵, 式, 答え);
    const m = 帯の行(G, s, Nの帯);
    if (!m || m.数 !== 1 || m.どこ !== s[0].name + '!' + 番地) return '帯 ' + JSON.stringify(m);
    if (帯の5(G, s) !== 0) return '①の5 にも 出る';
    if (窓の数(G, s) !== 0) return '窓が 出る ' + 窓の数(G, s);
    const { out, res } = await 保存();
    if (!同じ字(out, 本)) return 'バイトが 元と 違う';
    if (res.式を書けなかった数 !== 1) return '数 ' + res.式を書けなかった数;
    const 言 = BO.変えない時の言葉(res);
    if (言.種 !== 'warn' || 言.式 !== 1 || !言.文.includes('変える 値は ありません') || !言.文.includes('1個の 式は 書けませんでした（ファイルは 前の 値か 空きの まま）')) return '言葉 ' + JSON.stringify(言);
    return '';
  }, 本, o.前);
  if (e || o.隣なし) return e && 名 + '：' + e;
  const 前 = マス(await 板(本), 番地);
  e = await 開いて(G, async (BO, s, 保存) => {
    if (o.貼る) s[0].data[鍵] = { v: 式, f: 式, d: 答え }; else 打つ(BO, s[0], 鍵, 式, 答え);
    打つ(BO, s[0], '2,1', '77');   /* B3 */
    if (窓の数(G, s) !== 1) return '窓の 数 ' + 窓の数(G, s);
    const { out, res } = await 保存();
    const t = await 板(out);
    if (!/<v>77<\/v>/.test(マス(t, 'B3'))) return '隣 B3 ' + マス(t, 'B3');
    if (マス(t, 番地) !== 前) return 番地 + ' が 変わった ' + マス(t, 番地);
    const 言 = BO.保存の言葉(res, 1);
    if (言.書いた数 !== 1 || 言.書けなかった !== 1 || 言.種 !== 'warn' || !言.文.includes('1個の 式は 書けませんでした（ファイルは 前の 値か 空きの まま）')) return '隣の 言葉 ' + JSON.stringify(言);
    return '';
  }, 本, o.前);
  return e && 名 + '（隣あり）：' + e;
}

試験.push(
  ['T1a F の 種類ごと → 手で 書いた <c>・窓 1・帯 ①の5 も ①の7 も 0', async (G) => {
    for (const 行 of F) {
      const e = await 開いて(G, async (BO, s, 保存) => {
        Fを打つ(BO, s, 行);
        if (窓の数(G, s) !== 1) return '窓 ' + 窓の数(G, s);
        if (帯の5(G, s) !== 0) return '「答えの 値で 入ります」と 言う';
        if (帯の行(G, s, Nの帯)) return '書けないと 言う';
        const { out, res } = await 保存();
        const c = マス(await 板(out), 行[3]);
        if (c !== 行[6]) return c;
        if (res.式を書いた数 !== 1 || res.式を書けなかった数 !== 0) return '数 ' + res.式を書いた数 + '/' + res.式を書けなかった数;
        return '';
      }, 行[1]);
      if (e) return 行[0] + '：' + e;
    }
    return '';
  }],
  ['T1b 実Excel（com-ab.jsonl）＝今の <c> を 開けた・直しの 記録 無し・式・計算し直した 見え', async () => {
    const 記 = {};
    for (const l of fs.readFileSync(path.join(ROOT, 'tests/fixtures/c0i/com-ab.jsonl'), 'utf8').split('\n').filter(Boolean)) { const o = JSON.parse(l); 記[o.id] = o; }
    for (const 行 of F) {
      const o = 記[行[0]];
      if (!o) return 行[0] + ' が 無い（測り直す）';
      if (o.c !== 行[6]) return 行[0] + ' 古い 測り ' + o.c;
      if (!o.opened || o.repaired || o.err) return 行[0] + ' ' + JSON.stringify(o);
      if (o.formula !== 行[7] || o.recalc !== 行[8]) return 行[0] + ' ' + o.formula + ' ' + o.recalc;
      if (行[1] === 表の本 && o.tables !== 1) return 行[0] + ' 表 ' + o.tables;
    }
    return '';
  }],
  ['T1c 足した 板の 空・誤りの 式 → <f>', async (G) => 開いて(G, async (BO, s, 保存) => {
    s.push({ name: '新', data: { '0,0': { v: '=IF(1,"",1)', f: '=IF(1,"",1)', d: '' }, '0,1': { v: '=1/0', f: '=1/0', d: '#DIV/0!' } } });
    const z = ZipSurgeon.read((await 保存()).out);
    const t = await z.text(z.names().filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).sort().pop());
    if (マス(t, 'B1') !== '<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>') return 'B1 ' + マス(t, 'B1');
    return マス(t, 'A1') === '<c r="A1" t="str"><f>IF(1,&quot;&quot;,1)</f><v></v></c>' ? '' : 'A1 ' + マス(t, 'A1');
  })],
  ['T2n 書けない 訳ごと → 元の バイト・帯 1・窓 0・言葉／隣を 直した 時は 隣だけ 書く', async (G, 作り直す) => {
    const 守 = await 守りの本();
    const 列 = [
      ['名前入り', FIXX, '1,2', 'C2', '=IFERROR(B2*TaxRate,"")', ''],
      ['門の 外の 関数', FIXX, '1,2', 'C2', '=XLOOKUP(9,B2:B6,C2:C6,"")', ''],
      ['うちだけの 誤り', FIXX, '1,2', 'C2', '=B2*2', '#CYCLE!'],
      ['配列の 元の 隣の cm', 守, '1,7', 'H2', '=B2*5', '5'],
      ['データテーブルの 子', 守, '2,9', 'J3', '=B2*1', '1'],
      ['表の 見出し', 表の本, '0,2', 'C1', '=IF(E1,"",1)', ''],
      ['表の 集計の 行', 表の本, '4,2', 'C5', '=1/0', '#DIV/0!'],
    ];
    for (const a of 列) { const e = await Nを見る(G, ...a); if (e) return e; }
    for (const [訳, o, 前] of [['門なし', { 門なし: true }], ['HFなし', { HFなし: true }], ['守り表なし', {}, { 守り表を消す: true }]]) {
      const e = await Nを見る(作り直す(o), 訳, FIXX, '1,2', 'C2', '=IF(B2,"",1)', '', { 前 }); if (e) return e;
    }
    return '';
  }],
  ['T3 番地の 無い 行・中に マスの 入った 形・貼った 箱・小文字の 番地 → 保存は 止まらず N', async (G) => {
    const 行無し = await 換えた本((t) => t.replace('<row r="7" ', '<row '));
    const 入れ子 = await 換えた本((t) => t.replace('<c r="B7" s="3"/><c r="C7" s="3"/>', '<c r="B7" s="3"><c r="C7" s="3"/></c>'));
    const 小 = await 換えた本((t) => t.replace('<c r="C2" s="2">', '<c r="c2" s="2">'));
    let e = await Nを見る(G, '番地の 無い 行', 行無し, '1,6', 'G2', '=IF(B2,"",1)', ''); if (e) return e;
    e = await Nを見る(G, '入れ子', 入れ子, '6,1', 'B7', '=IF(B2,"",1)', '', { 隣なし: true }); if (e) return e;
    e = await Nを見る(G, '貼った 箱', FIXX, '1,6', 'G2', '=IF(B2,"",1)', '', { 貼る: true }); if (e) return e;
    return Nを見る(G, '小文字', 小, '1,2', 'C2', '=IF(B2,"",1)', '');
  }],
  ['T4 rels の Id が 無い（板を 引けない）本に 書けない 式だけ → 元の バイト', async (G) => {
    const 本 = await 換えた本((t) => t.replace(/ Id="[^"]*"/g, ''), 'xl/_rels/workbook.xml.rels');
    return Nを見る(G, 'Id無し', 本, '1,2', 'C2', '=IF(B2,"",1)', '', { 隣なし: true });
  }],
  /* ★RELS-ORDER★ 前は この 本も 板を 引けず 式を 書けなかった（T4 と 同じ 帯）。今は Id が 先の 本と 同じ 物が 出る */
  ['T4b rels が openpyxl の 並び（Target が 先）の 本 → 式も 書け、Id が 先の 本と 同じ 板', async (G) => {
    const 本 = await 換えた本((t) => t.replace(/ (Id="[^"]*") (Type="[^"]*") (Target="[^"]*")/g, ' $2 $3 $1'), 'xl/_rels/workbook.xml.rels'), 出 = [];
    for (const b of [FIXX, 本]) { const e = await 開いて(G, async (BO, s, 保存) => { 打つ(BO, s[0], '1,2', '=IF(B2,"",1)', ''); const { out, res } = await 保存(); 出.push([await 板(out), res.式を書いた数, res.式を書けなかった数]); return ''; }, b); if (e) return e; }
    if (出[1][1] !== 1 || 出[1][2]) return '数 ' + 出[1].slice(1).join('/');
    return 出[0][0] === 出[1][0] && /<f>IF\(B2,/.test(マス(出[1][0], 'C2')) ? '' : 'C2 ' + マス(出[1][0], 'C2');
  }],
  ['T7 消した マスは 今まで 通り 空に・式で ない 字の Infinity は 字の まま', async (G) => 開いて(G, async (BO, s, 保存) => {
    打つ(BO, s[0], '1,2', '', '');
    打つ(BO, s[0], '2,2', 'Infinity');
    const { out, res } = await 保存();
    const t = await 板(out), c2 = マス(t, 'C2'), c3 = マス(t, 'C3');
    if (/<v>|<f>/.test(c2)) return 'C2 ' + c2;
    const 字表 = await 板(out, 'xl/sharedStrings.xml'), 番 = (c3.match(/^<c r="C3" s="2" t="s"><v>(\d+)<\/v><\/c>$/) || [])[1];
    if (番 === undefined || !/>Infinity</.test((字表.match(/<si>[\s\S]*?<\/si>/g) || [])[番] || '')) return 'C3 ' + c3;
    return res.式を書けなかった数 === 0 ? '' : '数 ' + res.式を書けなかった数;
  })],
);

const 壊し方 = [
  ['ファイルの式 を 生きた 式の控え から 取る', ['if (!opened.ファイルの式 || opened.ファイルの式[sh.name + \'|\' + k]) return null;', 'if (!opened.式の控え || opened.式の控え[sh.name + \'|\' + k]) return null;', 'js/book-open.js'], 'T2f'],
  ['escF の 代わりに esc', ["var fx = '<f>' + escF(spec.式) + '</f>'", "var fx = '<f>' + esc(spec.式) + '</f>'"], 'T2e'],
  ['旗を 見ない（印と 守り表の 2か所）', [['if (!opened.c0i守り || !root.XlsxEdit || root.XlsxEdit.c0i !== 2) return null;', 'if (!opened.c0i守り || !root.XlsxEdit) return null;', 'js/book-open.js'],
    ["if (!XE || XE.c0i !== 2 || typeof XE.c0iの守り !== 'function') return;", "if (!XE || typeof XE.c0iの守り !== 'function') return;", 'js/book-open.js']], 'T2l'],
  ['書き手の 守りを 飛ばす', ["if (hasF || /\\s(?:cm|vm)=\"/.test(attrs) ||", "if (false ||"], 'T2i'],
  ['字の 答えに t="str" を 付けない', ["if (spec.t === 's') { tf = ' t=\"str\"';", "if (spec.t === 's') { tf = '';"], 'T2d'],
  ['門が 無いと 通す（fail-open）', ["if (!C || typeof C.書けるか !== 'function' || !H ||", "if (!C) return cell.f.slice(1);\n    if (typeof C.書けるか !== 'function' || !H ||", 'js/book-open.js'], 'T2l'],
  ['守り表を 見ない', ['if (!守 || 守(a1)) return null;', '', 'js/book-open.js'], 'T2h'],
  ['帯が 書いた 式も 数える', ['if (typeof 変わったマス.c0iで書くか === \'function\' && 変わったマス.c0iで書くか(s5, k)) return;', '', 'lib/hairanai.js'], 'T2a'],
  ['c0i-2 うちだけの 誤りも 書く', ['if (うちだけの誤りか(val)) return null;', '', 'js/book-open.js'], 'T2n'],
  ['c0i-2 落とした 新しい 式を 数えない', ['else if (集め) (集め.書けない新式', 'else if (false) (集め.書けない新式', 'js/book-open.js'], 'T2n'],
  ['c0i-2 書ける 物も 落とした まま（今日の 穴）', ['if (落ちる新式を書けるか(sh, k)) 入れる(答え);', 'if (false) 入れる(答え);', 'js/book-open.js'], 'T1a'],
  ['c0i-2 書けない 物も 変わった マスに 入れる', ['if (落ちる新式を書けるか(sh, k)) 入れる(答え);', '入れる(答え); if (0) 0;', 'js/book-open.js'], 'T2n'],
  ['c0i-2 空の 答えの 式を 消した マスに する', ["if (val === '' && 今空か(sh.data[k])) {", "if (val === '') {", 'js/book-open.js'], 'T1a'],
  ['c0i-2 答えが 字の 式も 誤りに する', ['var 誤り = 字の式 ? null :', 'var 誤り = false ? null :', 'js/book-open.js'], 'T1a'],
  ['c0i-2 置けるか を 見ない', ['.置けるか(a1, 打った箱か(sh, a1)) === true;', '.置けるか !== null;', 'js/book-open.js'], 'T3'],
  ['c0i-2 入れ子の 形を 見ない', ['if (読めない[a.toUpperCase()]) return false;', ''], 'T3'],
  ['c0i-2 貼った 箱も 足す', ['足せる && !!打った;', '足せる;'], 'T3'],
  ['c0i-2 表の 見出し・集計の 行を 守らない', ['|| 範(addr) || !p || 帯(p);', '|| 範(addr) || !p;'], 'T2n'],
  ['c0i-2 表の 集計の 行だけ 守らない', ['if (b.t) 帯.push(', 'if (false) 帯.push('], 'T2n'],
  ['c0i-2 書き手が 誤りの 式を 拒む', ["|| spec.t === 'b' || spec.t === 'e')", "|| spec.t === 'b')"], 'T1a'],
  ['c0i-2 足した 板で 誤りの 式を 字に する', ["else if (t === 'e') 出 += 頭f + ' t=\"e\"><f>'", "else if (t === 'e') 出 += 頭f + ' t=\"str\"><f>'"], 'T1c'],
  ['c0i-2 窓で 言わない', ['if (無数) 中身.push(', 'if (false) 中身.push(', 'lib/hairanai.js'], 'T2n'],
  ['c0i-2 変えない 時に 言わない', ['if (式句.length) {', 'if (false) {', 'js/book-open.js'], 'T2n'],
  ['c0i-2 保存の 後に 言わない', ['句 = 句.concat(式句);', '', 'js/book-open.js'], 'T2n'],
  ['足した 板で 式を 見ない', ['if (c.中 && c.中.式 && v !== null', 'if (false && c.中 && c.中.式 && v !== null'], 'T2g'],
];

async function 回す(作り直す) {
  const 赤 = [];
  for (const [名, f] of 試験) {
    let r;
    try { r = await f(作り直す({}), 作り直す); } catch (e) { r = '投げた: ' + (e && e.stack || e); }
    if (r) 赤.push(名 + '：' + r);
  }
  return 赤;
}

if (process.argv.includes('--stamp')) {
  const 紙 = {};
  for (const 名 of Object.keys(今日の手)) {
    const a = await 指紋(await 今日の手を打つ(組む({ 古い: true }), 名));
    const b = await 指紋(await 今日の手を打つ(組む({ 古い: true }), 名));
    if (a !== b) { console.log('同じ 手で 指紋が 揺れる ' + 名); process.exit(1); }
    紙[名] = a;
  }
  fs.mkdirSync(path.dirname(指紋の紙), { recursive: true });
  fs.writeFileSync(指紋の紙, JSON.stringify(紙, null, 1) + '\n');
  console.log('stamp ' + Object.keys(紙).length + ' 本（' + 今日の頭 + '）');
} else if (process.argv.includes('--com')) {
  const 置き場 = process.argv[process.argv.indexOf('--com') + 1], 字 = {};
  fs.mkdirSync(置き場, { recursive: true });
  for (const 行 of F) {
    const out = await 開いて(組む(), async (BO, s, 保存) => { Fを打つ(BO, s, 行); return (await 保存()).out; }, 行[1]);
    字[行[0]] = マス(await 板(out), 行[3]);
    fs.writeFileSync(path.join(置き場, 行[0] + '__' + 行[3] + '.xlsx'), out);
  }
  fs.writeFileSync(path.join(置き場, 'cells.json'), JSON.stringify(字));
  console.log('com ' + F.length + ' 本 → ' + 置き場);
} else if (process.argv.includes('--self-test')) {
  let 空振り = 0;
  for (const [名, 壊す, 赤くなる] of 壊し方) {
    const 束 = Array.isArray(壊す[0]) ? 壊す : [壊す];
    const 赤 = await 回す((o) => 組む(Object.assign({}, o, { 壊す: 束.concat(o.壊す || []) })));
    const ok = 赤.some((x) => x.startsWith(赤くなる)) && !赤.some((x) => x.includes('壊す所が '));   /* 壊す 所が 無い＝空振り（赤と 数えない） */
    console.log((ok ? 'ok   ' : 'NG   ') + 名 + ' → ' + (ok ? 赤くなる + ' 赤' : '赤くならない'));
    if (!ok) 空振り++;
  }
  if (空振り) { console.log('self-test: 空振り ' + 空振り); process.exit(1); }
  console.log('self-test: ' + 壊し方.length + '/' + 壊し方.length);
} else {
  const 赤 = await 回す(組む);
  for (const x of 赤) console.log('NG  ' + x);
  console.log(赤.length ? '赤 ' + 赤.length + '/' + 試験.length : '緑 ' + 試験.length + '/' + 試験.length);
  process.exit(赤.length ? 1 : 0);
}
