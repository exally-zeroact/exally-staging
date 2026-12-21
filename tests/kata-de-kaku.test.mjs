/* kata-de-kaku.test.mjs — ★開いた .xlsx に 打った 日付・1,234 を Excel と 同じ 数で 書く／書けない 時は 数えて 言う★（2026-12-20 c0h-D）
 *
 * ★前に 起きて いた 事（4a075530）★
 *   開いた .xlsx の 標準の マスに 2026/8/1・1,234 と 打って 保存すると ★字★ で 書かれ、Excel の SUM が 黙って 飛ばした。
 * ★決め（紙 sadame_exally_c0h_D_v7_2026-12-20.md＋v7.1）★
 *   W1 形は 日付（通し日 61 以上）と 桁区切り（ー ― － を 含まない）だけ
 *   W2 候補は 元の 板の 字に なる マス（式・溢れ・足した 板 は 除く）。v7.1＝画面の 書式では 絞らない（空きに 打つと 自動で yyyy/m/d が 付く）
 *   W3 数で 書くのは ファイルの 書式が 標準・1904 で ない 日付・表示形式を 本当に 書けた・画面で 別の 形を 選んで いない 時だけ
 *   W4 それ以外は 字＋数える（数えないのは 最初の 区分に @ が 在る 書式＝Excel も 字）／W5 帯の 句・黄・履歴
 * ★期待は 実Excel COM★（scratchpad 289614838251/gd m6 m9 m10.txt・数は 手で 書いた）。
 * ★試しの ファイルは Excel COM で 作った★（tests/fixtures/kata-de-kaku/・general col-at fmts d1904 は 下の .ps1、empty-fmt は gd から）:
 *   $x=New-Object -ComObject Excel.Application; general= A1:A12=0, B1 '=A1+1'; col-at= A1:A12=0, 列C '@'・行5 '@'・A1 '@';
 *   fmts= A1..A6 に '#,##0' 'yyyy/m/d' '0%' '_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ '(41) '@"様"' '@' で 0;
 *   d1904= Workbook.Date1904=$true, A1:A12=0。全部 SaveAs(...,51)。nostyles は general から styles の 繋ぎを 外して 作る。
 * 使い方: node tests/kata-de-kaku.test.mjs [--self-test]
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const FX = path.join(ROOT, 'tests/fixtures/kata-de-kaku');
const XLSX = require(path.join(ROOT, 'lib/xlsx.full.min.js'));
const ZipSurgeon = require(path.join(ROOT, 'lib/zip-surgeon.js'));
const XlsbEdit = require(path.join(ROOT, 'lib/xlsb-edit.js'));
const XlsbJitai = require(path.join(ROOT, 'lib/xlsb-jitai.js'));
const AT = require(path.join(ROOT, 'lib/ayamari-teisuu.js'));
const GridXlsx = require(path.join(ROOT, 'lib/grid-xlsx.js'));
const TypedValue = require(path.join(ROOT, 'lib/typed-value.js'));

function 読む(file, 壊す) {
  let s = fs.readFileSync(path.join(ROOT, file), 'utf8');
  if (壊す) { const n = s.split(壊す[0]).length - 1; if (n !== 1) throw new Error('壊す所が ' + n + '個: ' + file + ' / ' + 壊す[0].slice(0, 50)); s = s.replace(壊す[0], 壊す[1]); }
  return s;
}
function 組む(壊し = {}, { 道具無し = false } = {}) {
  const XlsxEdit = (() => {
    const m = { exports: {} };
    new Function('module', 'require', 'self', 読む('lib/xlsx-edit.js', 壊し.xlsxEdit))(m, (p) => p.includes('zip-surgeon') ? ZipSurgeon : require(p), { XLSX });
    return m.exports;
  })();
  const box = { XLSX, ZipSurgeon, XlsxEdit, XlsbEdit, XlsbJitai, AyamariTeisuu: AT };
  if (!道具無し) { box.GridXlsx = GridXlsx; box.TypedValue = TypedValue; }
  new Function('self', 'window', 読む('js/book-open.js', 壊し.bookOpen) + '\n;self.__BookOpen = self.BookOpen;')(box, box);
  return box.__BookOpen;
}
function 手本(名) {
  const f = path.join(FX, 名 + '.xlsx');
  if (!fs.existsSync(f)) throw new Error('試しの ファイルが 無い: ' + f);
  return new Uint8Array(fs.readFileSync(f));
}
async function styles無し() {
  const z = ZipSurgeon.read(手本('general'));
  let rels = await z.text('xl/_rels/workbook.xml.rels');
  const 前 = rels;
  rels = rels.replace(/<Relationship\b[^>]*\/styles"[^>]*\/>/, '');
  if (rels === 前) throw new Error('styles の 繋ぎが 見つからない');
  z.replaceText('xl/_rels/workbook.xml.rels', rels);
  return (await z.build()).bytes;
}
const fakeFile = (name, b) => ({ name, arrayBuffer: () => Promise.resolve(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)) });

/* ★book.html の setCell と 同じ 形★＝v は 打った 字の まま（WebKit 実測 gd/run.txt）・空きには 自動の 表示形式 */
function 打つ(BO, sh, key, s, { numFmt, auto } = {}) {
  const 前 = sh.data[key];
  sh.data[key] = Object.assign({}, 前 || {}, { v: s, f: s, d: s });
  if (numFmt !== undefined && !(前 && 前.numFmt)) { sh.data[key].numFmt = numFmt; if (auto) sh.data[key]._自動書式 = true; }
  BO.打った(sh, key);
}
const 句 = (n) => n + 'か所は 数・日付に 直せず 字で 書きました（Excel で 打ち直して下さい）';

async function 試す(壊し, opt) {
  const BO = 組む(壊し, opt);
  const 失敗 = [];
  const T = async (名, f) => { try { await f(); console.log('  ok  ' + 名); } catch (e) { 失敗.push(名); console.log('  NG  ' + 名 + ' ： ' + e.message); } };
  const eq = (a, b, w) => { if (a !== b) throw new Error(w + ': ' + JSON.stringify(a) + ' ≠ ' + JSON.stringify(b)); };
  const 開く = async (bytes) => { BO.reset(); return BO.openFile(fakeFile('x.xlsx', bytes)); };
  const 読み直す = (bytes, 板) => { const wb = XLSX.read(bytes, { type: 'array', cellNF: true }); return wb.Sheets[板 || wb.SheetNames[0]]; };
  const 数か = (c, n, w) => { eq(c && c.t, 'n', w + ' t'); eq(c.v, n, w + ' v'); };
  const 字か = (c, s, w) => { eq(c && c.t, 's', w + ' t'); eq(c.v, s, w + ' v'); };

  await T('K1 標準の マス：日付・桁区切りは 数（Excel と 同じ）・境の 字は 字・数えない・帯は 静か', async () => {
    const r = await 開く(手本('general')); const sh = r.sheets[0];
    打つ(BO, sh, '0,0', '2026/8/1'); 打つ(BO, sh, '1,0', '2026-8-1'); 打つ(BO, sh, '2,0', '1,234');
    打つ(BO, sh, '3,0', '1,234.5'); 打つ(BO, sh, '4,0', '１，２３４'); 打つ(BO, sh, '5,0', '1899/12/31');
    打つ(BO, sh, '6,0', 'ー１２３'); 打つ(BO, sh, '7,0', '－１，２３４');
    打つ(BO, sh, '12,0', '2026/8/1', { numFmt: 'yyyy/m/d', auto: true });     /* ★空きに 打つ＝画面が 自動で 付ける（v7.1）★ */
    打つ(BO, sh, '13,0', '1,234', { numFmt: '#,##0', auto: true });
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    数か(ws.A1, 46235, 'A1'); eq(XLSX.SSF.is_date(ws.A1.z), true, 'A1 日付の 形 ' + ws.A1.z);
    数か(ws.A2, 46235, 'A2'); eq(XLSX.SSF.is_date(ws.A2.z), true, 'A2 日付の 形 ' + ws.A2.z);
    数か(ws.A3, 1234, 'A3'); eq(ws.A3.z, '#,##0', 'A3 形');
    数か(ws.A4, 1234.5, 'A4'); eq(ws.A4.z, '#,##0.00', 'A4 形');
    数か(ws.A5, 1234, 'A5');
    字か(ws.A6, '1899/12/31', 'A6'); 字か(ws.A7, 'ー１２３', 'A7'); 字か(ws.A8, '－１，２３４', 'A8');
    数か(ws.A13, 46235, 'A13 空き'); eq(XLSX.SSF.is_date(ws.A13.z), true, 'A13 形 ' + ws.A13.z);
    数か(ws.A14, 1234, 'A14 空き'); eq(ws.A14.z, '#,##0', 'A14 形');
    eq(res.型を直せなかった数, 0, '数え');
    const 言 = BO.保存の言葉(res, 10);
    eq(言.文.includes('字で 書きました'), false, '句 無し'); eq(言.種, '', '黄に しない'); eq(言.型を直せなかった数, 0, '言葉の 数');
  });

  await T('K2 字の 書式（マス・列・行 の @）は 字・数えない（Excel も 字＝m6 m9）', async () => {
    const r = await 開く(手本('col-at')); const sh = r.sheets[0];
    打つ(BO, sh, '0,0', '1,234'); 打つ(BO, sh, '0,2', '2026/8/1', { numFmt: 'yyyy/m/d', auto: true }); 打つ(BO, sh, '4,1', '1,234', { numFmt: '#,##0', auto: true });
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    字か(ws.A1, '1,234', 'A1 マス@'); 字か(ws.C1, '2026/8/1', 'C1 列@'); 字か(ws.B5, '1,234', 'B5 行@');
    eq(res.型を直せなかった数, 0, '数え');
  });

  await T('K3 空き 書式（empty-fmt の @ の 空き・#,##0 の 空き）', async () => {
    const r = await 開く(手本('empty-fmt')); const sh = r.sheets[0];
    打つ(BO, sh, '0,0', '1,234'); 打つ(BO, sh, '0,1', '2026/8/1');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    字か(ws.A1, '1,234', 'A1 @'); 字か(ws.B1, '2026/8/1', 'B1 #,##0');
    eq(res.型を直せなかった数, 1, '数え（B1 だけ）');
  });

  await T('K4 書式の 在る マス（#,##0・日付・%・会計41）は 字＋数える・@"様" @ は 数えない・帯に 句＋黄', async () => {
    const r = await 開く(手本('fmts')); const sh = r.sheets[0];
    ['0,0', '1,0', '2,0', '3,0', '4,0', '5,0'].forEach((k) => 打つ(BO, sh, k, '1,234'));
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    for (const a of ['A1', 'A2', 'A3', 'A4', 'A5', 'A6']) 字か(ws[a], '1,234', a);
    eq(res.型を直せなかった数, 4, '数え');
    const 言 = BO.保存の言葉(res, 6);
    eq(言.文.includes(句(4)), true, '句 ' + 言.文); eq(言.種, 'warn', '黄'); eq(言.型を直せなかった数, 4, '言葉の 数');
  });

  await T('K5 1904 の 本：日付は 字＋数える・1,234 は 数', async () => {
    const r = await 開く(手本('d1904')); const sh = r.sheets[0];
    打つ(BO, sh, '0,0', '2026/8/1'); 打つ(BO, sh, '1,0', '1,234');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    字か(ws.A1, '2026/8/1', 'A1'); 数か(ws.A2, 1234, 'A2');
    eq(res.型を直せなかった数, 1, '数え');
  });

  await T('K6 styles の 無い 本：字＋数える', async () => {
    const r = await 開く(await styles無し()); const sh = r.sheets[0];
    打つ(BO, sh, '0,0', '2026/8/1'); 打つ(BO, sh, '1,0', '1,234');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    字か(ws.A1, '2026/8/1', 'A1'); 字か(ws.A2, '1,234', 'A2');
    eq(res.型を直せなかった数, 2, '数え');
  });

  await T('K7 画面で 人が 別の 表示形式（0.00）を 選んだ 標準の マス：字＋数える（v7.1）', async () => {
    const r = await 開く(手本('general')); const sh = r.sheets[0];
    sh.data['0,0'] = Object.assign({}, sh.data['0,0'], { numFmt: '0.00' });
    打つ(BO, sh, '0,0', '1,234');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    字か(ws.A1, '1,234', 'A1'); eq(res.型を直せなかった数, 1, '数え');
  });

  await T('K8 式の 答え・溢れの マスは 触らない（字の まま・数えない）', async () => {
    const r = await 開く(手本('general')); const sh = r.sheets[0];
    sh.data['0,1'] = Object.assign({}, sh.data['0,1'], { f: '="2026/"&"8/1"', v: '2026/8/1', d: '2026/8/1', d字: true }); BO.打った(sh, '0,1');
    sh.data['8,0'] = Object.assign({}, sh.data['8,0'], { v: '1,234', d: '1,234', _溢れ元: '0,5' }); BO.打った(sh, '8,0');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes);
    eq(ws.B1.t, 's', 'B1 t'); eq(ws.B1.f, 'A1+1', 'B1 ファイルの 式 残る（答えだけ 書く）');
    eq(ws.A9 && ws.A9.t, 's', 'A9 溢れ t');
    eq(res.型を直せなかった数, 0, '数え');
  });

  await T('K9 足した 板は 今日の まま（字・数えない＝c0h-D4）', async () => {
    const r = await 開く(手本('general'));
    const 新 = { name: '足し', data: {} };
    r.sheets.push(新);
    打つ(BO, 新, '0,0', '2026/8/1');
    const res = await BO.saveOpened(r.sheets); const ws = 読み直す(res.bytes, '足し');
    字か(ws.A1, '2026/8/1', '足し A1'); eq(res.型を直せなかった数, 0, '数え');
  });

  await T('K10 book.html の 履歴に 数を 残す', async () => {
    const bh = fs.readFileSync(path.join(ROOT, 'book.html'), 'utf8');
    eq(bh.includes('型を直せなかった: 言葉.型を直せなかった数'), true, '履歴');
  });

  return 失敗;
}

async function 道具無しで() {
  const BO = 組む({}, { 道具無し: true });
  BO.reset(); const r = await BO.openFile(fakeFile('x.xlsx', 手本('general'))); const sh = r.sheets[0];
  打つ(BO, sh, '0,0', '2026/8/1');
  const res = await BO.saveOpened(r.sheets);
  const ws = XLSX.read(res.bytes, { type: 'array' }).Sheets.Sheet1;
  const ok = ws.A1.t === 's' && res.型を直せなかった数 === 1;
  console.log('  ' + (ok ? 'ok' : 'NG') + '  K11 道具（GridXlsx・TypedValue）が 無い：字＋数える ： ' + ws.A1.t + ' / ' + res.型を直せなかった数);
  return ok ? [] : ['K11'];
}

if (process.argv.includes('--self-test')) {
  const 壊し = [
    ['W1 通し日 61 の 線を 外す', { bookOpen: ['n >= 61) ?', 'n >= 0) ?'] }, 'K1'],
    ['W1 ー ― － を 見ない', { bookOpen: ["if (/[ー―－]/.test(s)) return null;", ''] }, 'K1'],
    /* W2 足した 板の 印は 板を足す が 数ならを 読まない ので 外しても 見えない（二重の 守り）＝K9 が 結果を 見る */
    ['W2 式を 見ない', { bookOpen: ['if (!式3 && !溢れのマスか(c3)) {', 'if (!溢れのマスか(c3)) {'] }, 'K8'],
    ['W3 ファイルの 書式を 見ない', { xlsxEdit: ['if (bid !== 0) {\n      var code', 'if (false) {\n      var code'] }, 'K4'],
    ['W3 1904 を 見ない', { xlsxEdit: ["if (数.形 === 'date' && /<workbookPr", "if (false && /<workbookPr"] }, 'K5'],
    ['W3 画面の 別の 形を 見ない', { xlsxEdit: ["&& spec.書式 !== 数.書式) return", "&& false) return"] }, 'K7'],
    ['W4 @ も 数える', { xlsxEdit: ['if (code !== null && 字の書式か(code)) return null;', ''] }, 'K2'],
    ['W4 数えない', { xlsxEdit: ["(book.型を直せなかった = book.型を直せなかった || []).push({ sheet: sheet, addr: addr, 訳: 訳 }); return null;", 'return null;'] }, 'K4'],
    ['W5 数を 渡さない', { bookOpen: ['出.型を直せなかった数 = (book.型を直せなかった || []).length;', ''] }, 'K4'],
    ['W5 句を 言わない', { bookOpen: ["if (型数) 句.push(", "if (false) 句.push("] }, 'K4'],
    ['W5 黄に しない', { bookOpen: ["種: (書式句.length || 型数 || 式句.length) ? 'warn' : '',", "種: (書式句.length || 式句.length) ? 'warn' : '',"] }, 'K4'],
    ['W2 数ならを 付けない（直りの 本体）', { bookOpen: ['if (候補) sp0.数なら = 候補;', ''] }, 'K1'],
  ];
  let 悪 = 0;
  for (const [名, 壊, 頭] of 壊し) {
    const 落ち = await 試す(壊);
    const 赤 = 落ち.some((l) => l.startsWith(頭 + ' '));
    console.log((赤 ? 'ok   ' : 'NG   ') + 名 + ' → ' + 頭 + (赤 ? ' 赤' : ' 緑のまま'));
    if (!赤) 悪++;
  }
  /* 道具が 無い 時に 数えない（失敗を 黙って null）⇒ K11 赤 */
  {
    const BO2 = 組む({ bookOpen: ["typeof T.parseTyped !== 'function') return { 失敗: true };", "typeof T.parseTyped !== 'function') return null;"] }, { 道具無し: true });
    BO2.reset(); const r = await BO2.openFile(fakeFile('x.xlsx', 手本('general'))); 打つ(BO2, r.sheets[0], '0,0', '2026/8/1');
    const res = await BO2.saveOpened(r.sheets); const 赤 = res.型を直せなかった数 !== 1;
    console.log((赤 ? 'ok   ' : 'NG   ') + 'W2 道具 無しを 数えない → K11' + (赤 ? ' 赤' : ' 緑のまま')); if (!赤) 悪++;
  }
  console.log('kata-de-kaku self-test: ' + (壊し.length + 1 - 悪) + '/' + (壊し.length + 1));
  process.exit(悪 ? 1 : 0);
} else {
  const 落ち = (await 試す()).concat(await 道具無しで());
  console.log('kata-de-kaku: ' + (落ち.length ? 'NG ' + 落ち.join(',') : 'all ok'));
  process.exit(落ち.length ? 1 : 0);
}
