/* c0i-mon.test.mjs — ★c0i の 門（lib/c0i-mon.js 書けるか）を 本物の Excel と 突き合わせる★（2026-12-22 c0i v12 紙 C T1・紙 B）
 *
 * 正＝Excel。行ごとに ★本物の 道（book-open → xlsx-edit・HF が 答え）で ファイルを 書き★、そのファイルを Excel COM が 開いて 記した 物
 *   （tests/fixtures/c0i/com.jsonl＝run-com.ps1 が 書く）と 比べる。★Excel の 値を 期待の 側に 写さない★（期待は HF の 答え）。
 * 受け入れ（紙 C T1・ここで 決めた 物の 外は 不可）：門が ok の 行は 開ける・修復なし・.Formula2 に '@' 無し・
 *   字の 並びが 同じ（両方 同じ 均し＝シートの 引用符を 落とす・'' → '・シート名は 大小 無視・".." の 外は 大文字）・
 *   .Value2 が HF の 答え（数 1e-9・字 そのまま・真偽・TODAY/NOW は 型と 1日 以内）。
 * 古い 記し：今日の 書き手の <f>/<v> が 記した 時と 違えば 赤「COM で 取り直せ」。
 * 表の 突き合わせ（紙 B Build check）：W ∩ XLFN = ∅・数は arity(_ref).tsv で 受かる（測って いない 数は 上下と 偶奇）・
 *   Ref の 位置 == {0..n-1} \ pos.tsv・pos.tsv に 無い 名に Ref 無し・MIN_VER 無し。
 *
 * 使い方: node tests/c0i-mon.test.mjs [--self-test]
 *         node tests/c0i-mon.test.mjs --make-com <出す所>   ＝ 門 ok の 行の ファイルと want.tsv を 書く
 *         powershell -File tests/fixtures/c0i/run-com.ps1 <出す所> tests/fixtures/c0i/com.jsonl
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const FIX = path.join(ROOT, 'tests/fixtures/c0i');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const HFns = require(path.join(ROOT, 'hyperformula.full.min.js'));
const HF = HFns.HyperFormula || HFns;
const EF = require(path.join(ROOT, 'exally-formula.js'));
EF.registerExallyFunctions(HFns);   /* 本番と 同じ（afureru.test.mjs:69） */
const XlsxIO = require(path.join(ROOT, 'lib/xlsx-io.js'));
const ExcelVersion = require(path.join(ROOT, 'lib/excel-version.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  for (const b of (壊す || [])) {
    if ((b[2] || 'lib/c0i-mon.js') !== file) continue;
    const n = s.split(b[0]).length - 1;
    if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + b[0]);
    s = s.replace(b[0], b[1]);
  }
  return s;
}
function 載せる(file, 壊す) {
  const m = { exports: {} };
  new Function('module', 'require', 'self', 読む(file, 壊す))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : p.startsWith('./') ? 載せる('lib/' + p.slice(2), 壊す) : require(p), {});
  return m.exports;
}

/* ── 本（データ S と 名の 難しい シート） ── */
const 板 = [
  ['S', [[1, 4, 7], [2, 5, 8], [3, 6, 9]]],
  ['売上 1', [[21]]], ['売上1', [[11]]], ['4月', [[4]]], ['TRUE', [[1]]], ['DAYS', [[2]]],
  /* O'Brien は 置かない：xlsx-edit.js:209 が シート名の &apos; を 戻さず 保存が 止まる（c0i の 外の 穴・コンサルの 一覧へ 12-22） */
];
function 元の本() {
  const wb = XLSX.utils.book_new();
  for (const [nm, aoa] of 板) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), nm);
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', bookSST: true }));
}
function HFを建てる() {
  const o = {};
  for (const [nm, aoa] of 板) o[nm] = aoa;
  return HF.buildFromSheets(o, { licenseKey: 'gpl-v3', useArrayArithmetic: true, smartRounding: false, maxRows: 1048576, maxColumns: 18278 });   /* book.html:1861 と 同じ */
}
function 組む(壊す) {
  const C = 載せる('lib/c0i-mon.js', 壊す);
  const XE = 載せる('lib/xlsx-edit.js', 壊す);
  const hf = HFを建てる();
  const box = { XLSX, ZipSurgeon, XlsxEdit: XE, C0iMon: C, hf, AyamariTeisuu: 載せる('lib/ayamari-teisuu.js', 壊す) };
  new Function('self', 'window', 読む('js/book-open.js', 壊す) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return { C, XE, BO: box.__BookOpen, hf };
}
const 門 = (G, text) => G.C.書けるか(text, { sheets: G.hf.getSheetNames(), validate: (t) => G.hf.validateFormula(t) });

/* ── 行（[式, 門の 期待 ok]） ── */
const 繰 = (a, n) => Array.from({ length: n }, () => a);
const 例 = {   /* 名 → [最少の 引数, 最多の 引数, 1つ 多い] */
  SUM: ['A1:A3', 255], PRODUCT: ['A1:A3', 255], AVERAGE: ['A1:A3', 255], MIN: ['A1:A3', 255], MAX: ['A1:A3', 255],
  COUNT: ['A1:A3', 255], COUNTA: ['A1:A3', 255], AND: ['A1:A3', 255], OR: ['A1:A3', 255], CONCATENATE: ['"a"', 255],
};
const 間の空白 = ['=SUM(100 200)', '=1 000', '=A1 B1', '=SUM(A1:A3 A2:B3)', '="a" "b"', '=(1) (2)'];
function 行を作る() {
  const R = [];
  const ok = (f) => R.push([f, true]), ng = (f) => R.push([f, false]);
  /* W の 名を 最少・最多・外の 数で */
  for (const [n, [a, max]] of Object.entries(例)) {
    ok('=' + n + '(' + a + ')'); ok('=' + n + '(' + 繰(a, max).join(',') + ')'); ng('=' + n + '(' + 繰(a, max + 1).join(',') + ')'); ng('=' + n + '()');
    ok('=' + n + '(' + 繰(a, 8).join(',') + ')'); ok('=' + n + '(' + 繰(a, 100).join(',') + ')');
  }
  const 固 = [
    ['ROUND', ['A1/7', '2']], ['ROUNDUP', ['A1/7', '2']], ['ROUNDDOWN', ['A1/7', '2']], ['MOD', ['C1', 'A2']], ['TEXT', ['A1', '"0.00"']],
    ['IFERROR', ['A1/0', '5']], ['EDATE', ['DATE(2026,1,31)', '1']], ['EOMONTH', ['DATE(2026,1,31)', '1']],
    ['INT', ['A1/3']], ['ABS', ['-A1']], ['NOT', ['FALSE']], ['LEN', ['"abc"']], ['TRIM', ['" a "']], ['UPPER', ['"ab"']], ['LOWER', ['"AB"']],
    ['VALUE', ['"12"']], ['YEAR', ['DATE(2026,3,4)']], ['MONTH', ['DATE(2026,3,4)']], ['DAY', ['DATE(2026,3,4)']],
    ['MID', ['"abcdef"', '2', '3']], ['DATE', ['2026', '1', '5']],
  ];
  for (const [n, args] of 固) { ok('=' + n + '(' + args.join(',') + ')'); ng('=' + n + '(' + args.concat(['1']).join(',') + ')'); if (args.length > 1) ng('=' + n + '(' + args.slice(0, -1).join(',') + ')'); }
  const 幅 = [   /* 名・最少・足せる 物 */
    ['IF', ['A1>1', '"y"'], ['"n"']], ['SUMIF', ['A1:A3', '">1"'], ['B1:B3']], ['AVERAGEIF', ['A1:A3', '">1"'], ['B1:B3']],
    ['VLOOKUP', ['A2', 'A1:B3', '2'], ['FALSE']], ['HLOOKUP', ['1', 'A1:C2', '2'], ['FALSE']], ['MATCH', ['2', 'A1:A3'], ['0']],
    ['LEFT', ['"abc"'], ['2']], ['RIGHT', ['"abc"'], ['2']], ['WEEKDAY', ['DATE(2026,1,5)'], ['2']],
  ];
  for (const [n, a, b] of 幅) { ok('=' + n + '(' + a.join(',') + ')'); ok('=' + n + '(' + a.concat(b).join(',') + ')'); ng('=' + n + '(' + a.concat(b, ['1']).join(',') + ')'); ng('=' + n + '(' + a.slice(0, -1).join(',') + ')'); }
  ok('=COUNTIF(A1:A3,">1")'); ng('=COUNTIF(A1:A3,">1",1)'); ng('=COUNTIF(A1:A3)');
  ok('=SUMIFS(B1:B3,A1:A3,">1")'); ok('=SUMIFS(B1:B3,A1:A3,">1",C1:C3,"<9")'); ng('=SUMIFS(B1:B3,A1:A3,">1",C1:C3)');
  ok('=SUMIFS(B1:B3' + ',A1:A3,">0"'.repeat(127) + ')'); ng('=SUMIFS(B1:B3' + ',A1:A3,">0"'.repeat(128) + ')'); ok('=SUMIFS(B1:B3' + ',A1:A3,">0"'.repeat(4) + ')');
  ok('=COUNTIFS(A1:A3,">1")'); ok('=COUNTIFS(A1:A3,">1",B1:B3,"<6")'); ng('=COUNTIFS(A1:A3,">1",B1:B3)');
  ok('=COUNTIFS(' + 繰('A1:A3,">0"', 127).join(',') + ')'); ng('=COUNTIFS(' + 繰('A1:A3,">0"', 128).join(',') + ')');
  ok('=TODAY()'); ok('=NOW()'); ng('=TODAY(1)'); ok('=TODAY()-DATE(2026,1,1)');
  /* 位置ごとの 形（S・R・Ref）と 範囲の 置き場 */
  ok('=SUMIF(A1,">0")'); ng('=SUMIF(A1+1,">0")'); ng('=SUMIF(A1:A3,A1:A3)'); ok('=SUMIF(A1:A3,A1)'); ng('=SUMIFS(A1:A3,5,">0")');
  ng('=SUM(A1:A3*B1:B3)'); ng('=SUM(A1:A3+1)'); ng('=A1:A3'); ng('=SUM((A1:A3))'); ng('=IF(A1:A3>1,1,2)'); ng('=-A1:A3');
  ok('=VLOOKUP(A2,A1:B3,2)'); ng('=VLOOKUP(A1:A3,A1:B3,2)'); ok('=VLOOKUP(1,A1:B1,1)');   /* 1行の 表（HF は 1マスの 表だと #VALUE!＝Excel は 1・c0i の 外・12-22）*/ ok('=MATCH(2,A1:A3)'); ok('=COUNTIF(A1:A3,A1)');
  ok('=SUM(A:A)'); ok('=SUM(1:1)'); ng('=A:A'); ok('=SUM(A1,B1:C2,3)'); ok('=COUNTIF(A1:A3,">"&A1)'); ok('=SUMIF(A1:A3,">1",B1:B3)');
  ng('=INDEX(A1:A3,1)'); ng('=XLOOKUP(1,A1:A3,B1:B3)'); ng('=売上'); ng('=SUM(T1[a])'); ng('=SUM({1,2})'); ng('=#N/A'); ng('=SUM(S:TRUE!A1)');
  ng("='無い'!A1"); ng('=IFNA(A1,1)'); ng('=CONCAT("a","b")'); ng('=ROW()'); ng('=OFFSET(A1,1,1)'); ng('=AVERAGEIFS(A1:A3,A1:A3,">0")');
  ng('=LET(x,1,x)'); ng('=R1C1'); ng('=A1#'); ng('=@A1'); ng('=SUM(A1;B1)');
  /* 小文字・空白（canon） */
  ok('=sum(a1:a3)'); ok('= SUM( A1 , B1 )'); ok('=1 + 1'); ok('=- 1'); ok('=if(a1>1,"Yes","no")'); ok('=a1=1'); ok('=A1 &"x"');
  /* シート名 */
  ok("='売上 1'!A1"); ng('=売上1!A1'); ok("='4月'!A1"); ok("='TRUE'!A1"); ok('=DAYS!A1'); ng("='O''Brien'!A1"); ng("=SUM('売上 1'!A1,売上1!A1)"); ok("=SUM('売上 1'!A1,'売上1'!A1)");
  ng('=4月!A1'); ng('=売上 1!A1'); ok('=s!a1'); ok("='s'!A1+1"); ok('=TRUE!A1');
  /* 字の 中の 制御の 字・_x0041_ */
  ok('=LEN("a\u0001b")'); ok('=LEN("_x0041_")'); ok('="_x0041_"&A1'); ok('="<a&b>"&A1'); ng('="x""y"&A1');
  /* N1（2つの 被演算子の 間の 空白） */
  for (const t of 間の空白) ng(t);
  /* 番地の 端 */
  ok('=XFD1+1'); ok('=XFD1048576+1'); ng('=XFE1'); ng('=ZZZ1'); ng('=A1048577'); ng('=A0');
  /* G7 日付・時刻らしい 字 */
  ng('=COUNTIF(A1:A3,">=1/2/2026")'); ng('=VALUE("1/2/2026")'); ng('="13/1/2026"+0'); ng('="12:00"+0'); ng('=VALUE("2026年1月")'); ng('=VALUE("1.2.3")');
  ok('=COUNTIF(A1:A3,">0")'); ok('=VALUE("5")'); ok('=VALUE("-1.5")'); ok('=COUNTIF(A1:A3,"<=2.5")'); ok('=LEN("abc-def")');
  /* G5 長さ・深さ */
  ok('=LEN("' + 'a'.repeat(255) + '")'); ng('=LEN("' + 'a'.repeat(256) + '")');
  ok('=' + '('.repeat(64) + '1' + ')'.repeat(64)); ng('=' + '('.repeat(65) + '1' + ')'.repeat(65));
  ok('=' + 繰('A1', 1000).join('+')); ng('=' + 繰('A1', 2800).join('+'));
  /* 式で ない */
  ng('='); ng('1+1'); ng(''); ng('=SUM(1,)'); ng('=SUM(,1)'); ng('=SUM(1'); ng('="abc');
  /* 演算子 */
  ok('=A1^2'); ok('=A1%'); ok('=A1<>B1'); ok('=A1<=B1'); ok('=A1>=B1'); ok('=(A1+B1)*C1/2-1'); ok('=-(-A1)'); ok('="a"&"b"&A1');
  return R;
}

/* ── 本物の 道で 書く（S!E1 に 打つ・答えは HF） ── */
const 偽 = (b) => ({ name: 's.xlsx', arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });
/* 画面の 入口の 元からの 穴（c0i の 外・コンサルへ 12-22）：convertFormula が シート名 TRUE を TRUE() に 化かす（#REF!／式で なくなる）。
   この 行は 生の HF で 答えを 作る（Excel が 正しく 開くかを 見る 行）。小文字 =true は 画面も 生も #NAME? なので 行に 置かない */
const 画面の穴 = new Set(["='TRUE'!A1", '=TRUE!A1']);
function 答え(G, text) {
  let v;
  try { v = G.hf.calculateFormula(画面の穴.has(text) ? text : EF.convertFormula(text), G.hf.getSheetId('S')); }   /* 画面と 同じ 入口（book.html:3034＝TRUE/FALSE → TRUE()/FALSE() 等） */ catch (e) { return { 誤り: true }; }
  if (v && typeof v === 'object') return { 誤り: true, v: v.value || String(v) };
  return { v };
}
function 画面の値(v) { return typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v; }
const 元 = 元の本();
async function 書く(G, text) {
  const BO = G.BO; BO.reset();
  const r = await BO.openFile(偽(元));
  await BO.c0i守りを待つ();
  const sh = r.sheets.find((s) => s.name === 'S');
  const a = 答え(G, text);
  const d = a.誤り ? (a.v || '#VALUE!') : 画面の値(a.v);
  const 前 = sh.data['0,4'];
  sh.data['0,4'] = Object.assign({}, 前 || {}, { v: text, f: text, d });
  BO.打った(sh, '0,4');
  const 印 = BO.changedCells.c0iで書くか(sh, '0,4');
  const res = await BO.saveOpened(r.sheets);
  const out = new Uint8Array(res.bytes || res);
  const z = ZipSurgeon.read(out);
  const wbx = await z.text('xl/workbook.xml');
  /* S は 1枚目 */
  const t = await z.text(z.names().filter((n) => /worksheets\/sheet1\.xml$/.test(n))[0]);
  const c = (t.match(/<c r="E1"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/) || [''])[0];
  return { 印, out, f: (c.match(/<f>([\s\S]*?)<\/f>/) || [])[1] ?? null, v: (c.match(/<v>([\s\S]*?)<\/v>/) || [])[1] ?? null, 答: a, wbx };
}

/* ── 均し（両方 同じ） ── */
function 均す(f) {
  let s = String(f).replace(/^=/, ''), out = '', i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (ch === '"') { let j = i + 1; for (;;) { if (j >= s.length) break; if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } break; } j++; } out += s.slice(i, j + 1); i = j + 1; continue; }
    if (ch === "'") { let j = i + 1, nm = ''; for (;;) { if (j >= s.length) break; if (s[j] === "'") { if (s[j + 1] === "'") { nm += "'"; j += 2; continue; } break; } nm += s[j]; j++; } out += nm.toUpperCase(); i = j + 1; continue; }
    out += ch.toUpperCase(); i++;
  }
  return out;
}
function XMLを戻す(s) {
  return s == null ? s : s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
    .replace(/_x([0-9A-Fa-f]{4})_/g, (m, h, o, all) => String.fromCharCode(parseInt(h, 16)));
}
/* escF の 逆（_x005F_ の 次の _xHHHH_ は 字の まま） */
function escFを戻す(s) {
  if (s == null) return s;
  s = s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  return s.replace(/_x005F_(_x[0-9A-Fa-f]{4}_)|_x([0-9A-Fa-f]{4})_/g, (m, lit, h) => lit || String.fromCharCode(parseInt(h, 16)));
}

/* ── 表の 突き合わせ（紙 B Build check） ── */
function 表(file) {
  return Object.fromEntries(fs.readFileSync(path.join(FIX, file), 'utf8').replace(/^\uFEFF/, '').trim().split(/\r?\n/).map((l) => l.split('\t')).map(([a, b]) => [a, (b || '').split(',').filter(Boolean).map(Number)]));
}
function 位置表() {
  const o = {};
  for (const l of fs.readFileSync(path.join(FIX, 'pos.tsv'), 'utf8').replace(/^\uFEFF/, '').trim().split(/\r?\n/)) {
    const [n, k, s] = l.split('\t'); (o[n] = o[n] || {})[+k] = (s || '').split(',').filter(Boolean).map(Number);
  }
  return o;
}
function 表の突き合わせ(G) {
  const 赤 = [], W = G.C.W, A = 表('arity.tsv'), Rf = 表('arity_ref.tsv'), P = 位置表();
  const 期待W = JSON.parse(fs.readFileSync(path.join(FIX, 'w.json'), 'utf8'));
  const 名 = Object.keys(W).sort();
  if (名.join(',') !== Object.keys(期待W).sort().join(',')) 赤.push('W の 名が w.json と 違う ' + 名.filter((n) => !期待W[n]).concat(Object.keys(期待W).filter((n) => !W[n])).join(','));
  const XL = new Set(XlsxIO.xlfnNames);
  for (const n of 名) {
    const w = W[n];
    if (期待W[n] && (期待W[n][0] !== w.min || 期待W[n][1] !== w.max)) 赤.push(n + ' 数 ' + w.min + '..' + w.max + '（w.json ' + 期待W[n] + '）');
    if (XL.has(n)) 赤.push(n + ' は _xlfn');
    if (ExcelVersion.MIN_VER[n]) 赤.push(n + ' は 版が 要る');
    const 測 = new Set([...(A[n] || []), ...(Rf[n] || [])]);
    if (!測.size) { 赤.push(n + ' が 表に 無い'); continue; }
    const 測列 = [...測].sort((a, b) => a - b);
    for (let k = w.min; k <= w.max; k++) {
      if (w.数の決め && !w.数の決め(k)) continue;
      if (測.has(k)) continue;
      const 下 = 測列.filter((m) => m < k && (!w.数の決め || m % 2 === k % 2)), 上 = 測列.filter((m) => m > k && (!w.数の決め || m % 2 === k % 2));
      if (!下.length || !上.length) { 赤.push(n + ' の ' + k + ' は 測って いない'); break; }
    }
    if (w.max > Math.max(...測列)) 赤.push(n + ' 最多 ' + w.max + ' が 測った 物より 多い');
    /* Ref の 位置 */
    if (P[n]) {
      for (const k of Object.keys(P[n]).map(Number)) {
        if (k < w.min || k > w.max || (w.数の決め && !w.数の決め(k))) continue;
        const S = new Set(P[n][k]);
        for (let i = 0; i < k; i++) { const 要 = S.has(i) ? 'S' : 'Ref', 有 = w.kind(i, k) === 'Ref' ? 'Ref' : 'S'; if (要 !== 有) 赤.push(n + '(' + k + ') の ' + i + ' 番目 ' + 有 + '（表 ' + 要 + '）'); }
      }
    } else {
      for (let k = w.min; k <= Math.min(w.max, 7); k++) for (let i = 0; i < k; i++) if (w.kind(i, k) === 'Ref') 赤.push(n + ' の ' + i + ' 番目が Ref（pos.tsv に 無い）');
    }
  }
  return 赤;
}

/* ── 回す ── */
function COMを読む() {
  const p = path.join(FIX, 'com.jsonl'), w = path.join(FIX, 'want.tsv');
  if (!fs.existsSync(p) || !fs.existsSync(w)) return null;
  const com = {}, want = {};
  for (const l of fs.readFileSync(p, 'utf8').replace(/^\uFEFF/, '').split(/\r?\n/)) if (l.trim()) { const o = JSON.parse(l); com[o.id] = o; }
  for (const l of fs.readFileSync(w, 'utf8').split(/\r?\n/)) if (l) { const [id, f, v] = l.split('\t'); want[id] = { f: JSON.parse(f), v: JSON.parse(v) }; }
  return { com, want };
}
/* ★記した 日から 経った 日数★＝TODAY/NOW の Excel の 答えは 記した 日の 物（12-24 CI：記した 2日後に 3行 赤＝何も 変えて いなくても 毎日 赤）
   com-day.txt は run-com.ps1 が com.jsonl と 一緒に 書く（Excel の 日の 番号）。許す 幅は 1日の まま */
const 記した日 = Number(fs.readFileSync(path.join(FIX, 'com-day.txt'), 'utf8').trim());
if (!(記した日 > 46000)) throw new Error('com-day.txt が 読めない');
const 今 = new Date();
const 経った = Math.round((Date.UTC(今.getFullYear(), 今.getMonth(), 今.getDate()) - Date.UTC(1899, 11, 30)) / 864e5) - 記した日;
const 日の式 = (t) => /TODAY\(|NOW\(/i.test(t);
function 値が合うか(x, a, text) {
  const e = a.v;
  if (日の式(text)) return typeof x === 'number' && typeof e === 'number' && Math.abs(x + 経った - e) <= 1 ? '' : '日 ' + x + '＋' + 経った + '日≠' + e;
  if (typeof e === 'number') return typeof x === 'number' && Math.abs(x - e) <= 1e-9 * Math.max(1, Math.abs(e)) ? '' : '数 ' + x + '≠' + e;
  if (typeof e === 'boolean') return x === e ? '' : '真偽 ' + x + '≠' + e;
  return x === e ? '' : '字 ' + JSON.stringify(x) + '≠' + JSON.stringify(e);
}

async function 回す(壊す, 出す所) {
  const G = 組む(壊す), 赤 = [], 行 = 行を作る(), C = 出す所 ? null : COMを読む(), 欲しい = [];
  if (!出す所 && !C) return ['com.jsonl・want.tsv が 無い（--make-com と run-com.ps1）'];
  if (行.length < 200) 赤.push('行が ' + 行.length + '（200 未満）');
  赤.push(...表の突き合わせ(G));
  /* G6 は HF の validateFormula も 弾く＝門 だけでも 弾くかを 別に 見る（validate を 通しに して） */
  for (const t of 間の空白) { const g = G.C.書けるか(t, { sheets: G.hf.getSheetNames(), validate: () => true }); if (g.ok) 赤.push('rG6 門だけで 通る ' + JSON.stringify(t)); }
  let 番 = 0, okの数 = 0;
  for (const [text, 期待] of 行) {
    const id = 'r' + String(番++).padStart(3, '0');
    const g = 門(G, text);
    if (g.ok !== 期待) { 赤.push(id + ' 門 ' + JSON.stringify(text.slice(0, 60)) + ' ' + g.ok + '（期待 ' + 期待 + '）' + g.why); continue; }
    if (!期待) continue;
    okの数++;
    const w = await 書く(G, text);
    if (w.答.誤り) { 赤.push(id + ' HF の 答えが 誤り ' + text.slice(0, 60) + ' ' + w.答.v); continue; }
    if (!w.印 || w.f == null) { 赤.push(id + ' <f> を 書かない ' + text.slice(0, 60)); continue; }
    if (出す所) { fs.writeFileSync(path.join(出す所, id + '.xlsx'), w.out); 欲しい.push([id, JSON.stringify(w.f), JSON.stringify(日の式(text) ? null : w.v)].join('\t')); continue; }
    const want = C.want[id], com = C.com[id];
    if (!want || !com) { 赤.push(id + ' COM の 記しが 無い（tests/fixtures/c0i/run-com.ps1 で 取り直せ）'); continue; }
    if (want.f !== w.f || (want.v !== null && want.v !== w.v)) { 赤.push(id + ' COM で 取り直せ（tests/fixtures/c0i/run-com.ps1）書き手が 変わった ' + w.f.slice(0, 60)); continue; }
    if (!com.opened) { 赤.push(id + ' Excel が 開けない ' + text.slice(0, 60) + ' ' + (com.err || '')); continue; }
    if (com.repaired) { 赤.push(id + ' Excel が 修復 ' + text.slice(0, 60)); continue; }
    if (String(com.formula2).includes('@')) { 赤.push(id + ' Formula2 に @ ' + com.formula2.slice(0, 60)); continue; }
    const 書いた = 均す(escFを戻す(w.f)), 読んだ = 均す(com.formula);
    if (書いた !== 読んだ) { 赤.push(id + ' 字が 違う ' + 書いた.slice(0, 60) + ' ≠ ' + 読んだ.slice(0, 60)); continue; }
    const 値 = 値が合うか(com.value, w.答, text);
    if (値) 赤.push(id + ' 値 ' + text.slice(0, 60) + ' ' + 値);
  }
  if (出す所) { fs.writeFileSync(path.join(FIX, 'want.tsv'), 欲しい.join('\n') + '\n'); console.log('書いた ' + 欲しい.length + ' 本 → ' + 出す所); }
  else if (Object.keys(C.com).length !== okの数) 赤.push('COM の 行 ' + Object.keys(C.com).length + ' ≠ 門 ok ' + okの数 + '（取り直せ）');
  return 赤;
}

const 壊し方 = [
  ['W に 名を 足す（INDEX）', ["足す(['TODAY', 'NOW'], 0, 0, 全部('S'));", "足す(['TODAY', 'NOW'], 0, 0, 全部('S')); 足す(['INDEX'], 2, 3, 全部('R'));"], 'W の 名'],
  ['形 R → S（SUM）', ["足す(['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'AND', 'OR'], 1, 255, 全部('R'));", "足す(['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'AND', 'OR'], 1, 255, 全部('S'));"], 'r000'],
  ['演算子の 下の 範囲を 通す', ["function 被演算子(n) { if (n.k === 'range') だめ('範囲が 演算子の 下（G1）'); }", 'function 被演算子(n) { }'], 'r'],
  ['シートを 見ない', ["if (toks[i].頭 && !名[toks[i].頭名.toLowerCase()]) return { ok: false, why: 'シートが 無い（G2）' };", ''], 'r'],
  /* G6 だけを 壊す 物は 置かない：同じ 行を 形の 読み（余りが 在る・形が 違う）と HF の validateFormula も 弾く＝3重で G6 だけ 外しても 赤に ならない（12-22 測った）。門だけで 弾くかは rG6 が 見る */
  ['日付らしい 字を 通す', ["だめ('日付らしい 字（G7）');", "0;"], 'r'],
  ['番地の 端を 見ない', ['var 列の上 = 16384, 行の上 = 1048576;', 'var 列の上 = 18278, 行の上 = 9999999;'], 'r'],
  ['SUMIFS の 偶奇を 見ない', ['function (n) { return n % 2 === 1; });', 'null);'], 'r'],
];

if (process.argv.includes('--make-com')) {
  const 出す所 = process.argv[process.argv.indexOf('--make-com') + 1];
  if (!出す所) { console.log('出す所 が 要る'); process.exit(1); }
  fs.mkdirSync(出す所, { recursive: true });
  const 赤 = await 回す(null, 出す所);
  for (const x of 赤) console.log('NG  ' + x);
  process.exit(赤.length ? 1 : 0);
} else if (process.argv.includes('--self-test')) {
  let 空振り = 0;
  for (const [名, 壊す, 赤くなる] of 壊し方) {
    const 赤 = await 回す([壊す]);
    const ok = 赤.some((x) => x.startsWith(赤くなる));
    console.log((ok ? 'ok   ' : 'NG   ') + 名 + ' → ' + (ok ? '赤 ' + 赤.length : '赤くならない'));
    if (!ok) 空振り++;
  }
  if (空振り) { console.log('self-test: 空振り ' + 空振り); process.exit(1); }
  console.log('self-test: ' + 壊し方.length + '/' + 壊し方.length);
} else {
  const 赤 = await 回す(null);
  for (const x of 赤) console.log('NG  ' + x);
  const n = 行を作る().length;
  console.log(赤.length ? '赤 ' + 赤.length + '（行 ' + n + '）' : '緑 行 ' + n);
  process.exit(赤.length ? 1 : 0);
}
